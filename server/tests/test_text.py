import zipfile

from openpyxl import Workbook

from outlook_mcp.text import clean_body, extract_text, truncate


def test_strips_outlook_reply_header():
    body = "Confirmed, ships Monday.\r\n\r\nFrom: Anna\r\nSent: Monday\r\nTo: Me\r\nSubject: x\r\n\r\nold text"
    text, removed = clean_body(body)
    assert text == "Confirmed, ships Monday."
    assert removed


def test_strips_latvian_reply_header_and_gt_quotes():
    body = "Paldies!\nNo: Anna <a@b.lv>\nNosūtīts: pirmdiena\nold"
    assert clean_body(body)[0] == "Paldies!"
    assert clean_body("hi\n> quoted\nbye")[0] == "hi\nbye"


def test_keeps_quotes_when_asked():
    body = "hi\nFrom: A\nSent: B\nold"
    assert "old" in clean_body(body, strip_quoted=False)[0]


def test_truncate():
    assert truncate("abcdef", 3) == ("abc\n[... truncated ...]", True)
    assert truncate("abc", 3) == ("abc", False)


def test_extract_xlsx_csv_docx(tmp_path):
    wb = Workbook()
    wb.active.append(["Item", "Qty"])
    wb.active.append(["Bolt", 5])
    wb.save(tmp_path / "o.xlsx")
    assert "Bolt\t5" in extract_text(tmp_path / "o.xlsx")

    (tmp_path / "o.csv").write_text("a;b\n1;2\n", encoding="utf-8")
    assert "1\t2" in extract_text(tmp_path / "o.csv")

    with zipfile.ZipFile(tmp_path / "o.docx", "w") as z:
        z.writestr("word/document.xml", "<w:document><w:p><w:r><w:t>Order 42</w:t></w:r></w:p></w:document>")
    assert extract_text(tmp_path / "o.docx") == "Order 42"
