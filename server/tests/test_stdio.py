"""End-to-end: start the real server process over stdio and drive it like Claude would.

Set OUTLOOK_MCP_BINARY to a built outlook-mcp executable to test that instead of the source.
"""

import json
import os
import sys
from pathlib import Path

import anyio
from mcp.client import Client
from mcp.client.stdio import StdioServerParameters

SRC = str(Path(__file__).resolve().parents[1] / "src")


def test_full_order_flow_over_stdio(tracker_path):
    env = {**os.environ, "OUTLOOK_MCP_BACKEND": "fake", "OUTLOOK_MCP_TRACKER": str(tracker_path), "PYTHONPATH": SRC}
    binary = os.environ.get("OUTLOOK_MCP_BINARY")
    params = (StdioServerParameters(command=binary, args=[], env=env) if binary
              else StdioServerParameters(command=sys.executable, args=["-m", "outlook_mcp"], env=env))

    async def run():
        async with Client(params) as c:
            names = {t.name for t in (await c.list_tools()).tools}
            assert {"outlook_status", "list_folders", "list_messages", "get_messages", "get_attachment_text",
                    "save_attachments", "orders_tracker_info", "scan_order_candidates", "record_orders"} <= names

            async def call(name, **args):
                r = await c.call_tool(name, args)
                assert not r.is_error, r.content
                return r.structured_content or json.loads(r.content[0].text)

            scan = await call("scan_order_candidates", since="2026-11-01")
            ids = [x["id"] for x in scan["candidates"]]
            msgs = await call("get_messages", ids=ids)
            assert len(msgs["messages"]) == len(ids)
            res = await call("record_orders", processed_message_ids=ids, orders=[{
                "order_no": "PO-1001", "counterparty": "ACME SIA", "amount": 1240,
                "currency": "EUR", "status": "Shipped", "source_message_ids": ids[:2]}])
            assert res["created"] == ["PO-1001"]
            info = await call("orders_tracker_info")
            assert info["orders"] == 1 and info["processed_emails"] == len(ids)
            again = await call("scan_order_candidates", since="2026-11-01")
            assert again["candidates"] == []

            prompts = (await c.list_prompts()).prompts
            assert {p.name for p in prompts} == {"update-orders", "track-orders", "choose-excel-file",
                                                 "orders-report", "check-outlook", "record-delivery",
                                                 "collect-contacts", "set-start-date"}
            quick = (await c.get_prompt("update-orders", {})).messages[0].content.text
            assert "QUICK UPDATE" in quick and "project_no" in quick

            dl = await call("record_deliveries", deliveries=[{
                "delivery_date": "2026-11-20", "delivery_note_no": "PZ-77", "supplier": "ACME SIA",
                "order_no": "PO-1001", "lines": [{"item": "AL profile 40x40", "quantity": 20, "unit": "pcs"}]}])
            assert dl["lines_added"] == 1 and dl["orders_marked_arrived"] == ["PO-1001"]
            assert (await call("list_deliveries", search="PZ-77"))["total"] == 1
            ct = await call("record_contacts", contacts=[{"company": "ACME SIA", "name": "Anna Berzina",
                                                          "email": "anna@acme.example", "source_message_ids": ids[:1]},
                                                         {"name": "Me", "email": "boss@example.com"}])
            assert ct["contacts_added"] == ["Anna Berzina"]  # own-domain colleague skipped
            assert (await call("list_contacts"))["total"] == 1

            orders = await call("list_orders", statuses=["Delivered"])
            assert [o["Order No"] for o in orders["orders"]] == ["PO-1001"]

            other = tracker_path.parent / "shared" / "Orders.xlsx"
            other.parent.mkdir()
            chosen = await call("set_tracker_file", path=str(other))
            assert chosen["changed"] and chosen["path"] == str(other)
            assert (await call("orders_tracker_info"))["path"] == str(other)
            pr = await c.get_prompt("track-orders", {"instructions": "only 2026"})
            text = pr.messages[0].content.text
            assert "project_no" in text and "only 2026" in text and not text.startswith("---")

            bad = await c.call_tool("get_messages", {"ids": ["nope"]})
            assert bad.is_error

    anyio.run(run)
    assert tracker_path.exists()
