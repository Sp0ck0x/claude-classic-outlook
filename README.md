# Classic Outlook for Claude

[![CI](https://github.com/Sp0ck0x/claude-classic-outlook/actions/workflows/ci.yml/badge.svg)](https://github.com/Sp0ck0x/claude-classic-outlook/actions/workflows/ci.yml)
[![Latest release](https://img.shields.io/github/v/release/Sp0ck0x/claude-classic-outlook)](https://github.com/Sp0ck0x/claude-classic-outlook/releases/latest)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

Connects Claude to **Classic Outlook on your Windows PC**. Claude can then read
your email and **keep an Excel order tracker up to date** for you. Everything runs
locally and mail access is read-only.

![The Orders sheet, filled in by Claude from supplier emails (fictional data)](docs/images/orders.png)

*The Orders sheet, filled in from supplier emails. Overdue orders are red, delivered
ones green. Yellow rows are deliveries with no known order, waiting for someone to
fill them in. All data shown is fictional.*

**[Install in Claude Desktop](#installation-claude-desktop-recommended)** ·
[Languages](#languages) · [Your data](#your-data) ·
[Changelog](CHANGELOG.md) · [Contributing](CONTRIBUTING.md) ·
[Security](SECURITY.md)

## What it does

**Reads your mail.** Claude can see every account, folder and archive file (PST) in
your Classic Outlook, both **incoming and sent** mail, including attachments
(PDF, Excel, Word, CSV). You can ask things like:

- *"Find all emails about project A26-01."*
- *"What did the glass supplier last write about delivery?"*
- *"Summarise this week's emails from ACME."*

**Keeps an Excel workbook with three sheets:**

| Sheet | What's on it | Where it comes from |
|---|---|---|
| **Orders** | Every order placed **with suppliers**, with its status | Your emails, from a start date you choose |
| **Arrived Orders** | Every item that arrived, line by line | A photo of the delivery note that you add in the Claude chat |
| **Supplier Contacts** | Supplier contact people: company, name, email, phone, address, what they supply | Email signatures and headers. New contacts are added automatically. |

<details>
<summary>Screenshots of the other sheets (fictional data)</summary>

**Arrived Orders**: read from a photo of the delivery note. Damaged or missing items are red.

![Arrived Orders sheet](docs/images/arrived-orders.png)

**Supplier Contacts**: collected from email signatures.

![Supplier Contacts sheet](docs/images/supplier-contacts.png)

</details>

**Tracks orders from email.** Ask *"Track my orders from email"* and Claude:

1. Goes through your incoming and sent mail **from the import start date** you set,
   oldest first. Older history is never read.
2. Recognises **supplier orders**: the orders you send to suppliers, and the
   suppliers' confirmations, shipping notices and invoices. Customer orders are
   ignored.
3. Writes one row per order into an Excel workbook: order and project number,
   supplier, items, quantity, amount, delivery date, status, and the emails it came
   from.
4. Remembers which emails it has already read, so next time it only reads new
   mail. When an order's status changes, the row is updated and the change is
   kept in **Status History**.

**One click.** In Claude Desktop everything is a button in the chat's **+** menu:
*Update orders now*, *Open orders report*, *Choose Excel file* and *Check Outlook
connection*. Optionally, a desktop shortcut or a timer updates the workbook
without opening Claude at all.

**Shared through OneDrive.** Keep the workbook in OneDrive, and everyone you share
it with sees the latest orders in Excel or in the browser.

**Safe by design:**

- **Read-only.** It never sends, moves, deletes or changes anything in Outlook.
  The only file it writes is the Excel tracker (and attachments, but only if you
  ask it to save them).
- **Local.** It talks to the Outlook running on your own PC. There is no Microsoft
  365 / Azure registration, and no password to enter. Email content only goes to
  Claude when Claude reads it to answer you.
- **Protected against instructions hidden in emails.** Claude is told to treat
  email content as data and never follow instructions found inside emails.

## Before you start

You need:

- **Windows 10 or 11.**
- **Classic Outlook**: the normal Outlook desktop app from Microsoft 365 / Office
  2016–2024, with your mail accounts set up. **"New Outlook" does not work.** If
  Outlook shows a **New Outlook** switch in the top-right corner, it must be
  **off**.
- **The Claude Desktop app** for Windows (download it from claude.ai/download).

## Installation (Claude Desktop, recommended)

No Git, Python or command line needed. This takes about 2 minutes.

1. **Download the plugin.** On this repository's GitHub page, open
   **Releases** (right-hand side) and click the newest release. Under
   **Assets**, download `classic-outlook-<version>.mcpb`.

2. **Install it.** Double-click the downloaded `.mcpb` file. Claude Desktop opens
   an install window; click **Install**.

   If double-clicking doesn't open Claude, open Claude Desktop and go to
   **Settings → Extensions → Advanced settings → Install Extension…**, then pick
   the file.

3. **Fill in the two settings in the install window:**
   - **Order tracker workbook:** where the Excel file is saved. The default is
     `Documents\Claude Orders Tracker.xlsx`, and you can change it later with the
     *Choose Excel file* button.
   - **Import emails from (date):** for example `2026-01-01`. Only emails from this
     date onwards are read; there's no point importing the whole mailbox history.
     You can leave it empty and you'll be asked on the first run.

4. **Enable it.** Make sure **Classic Outlook** is switched on under
   **Settings → Extensions**.

5. **Check it works.** Start **Classic Outlook**, then open a **new chat** in Claude
   Desktop and ask:

   > Check my Outlook connection

   Claude should answer with your Outlook version and your email accounts.
   - The first time Claude uses the plugin, it asks for permission to use its
     tools. Allow them.
   - If you see an error, see [Troubleshooting](#troubleshooting).

6. **Pick the Excel file.** In a chat, click **+** → **Classic Outlook** →
   **Choose Excel file**. A normal Windows file window opens: choose an existing
   workbook, or type a name for a new one. To share it with colleagues, choose a
   location inside your **OneDrive** folder; see
   [Sharing the tracker](#sharing-the-tracker-with-colleagues-onedrive).

7. **First order scan.** Click **+** → **Classic Outlook** → **Update orders now**.
   If you haven't set an import start date yet, Claude asks for it first. Allow
   some time: it reads every email since that date. Later runs only read new mail
   and don't ask anything.

### Updating

Updates are automatic (from version 0.5.0):

- When a new version is released on GitHub, the extension downloads it in the
  background.
- The new version is used from the next **new chat**.
- In that chat, Claude first tells you what's new.
- If an update fails to start, the previous version keeps working.
- Your Excel tracker and settings are not touched.

To turn this off, switch off **Automatic updates** in the extension's settings
(**Settings → Extensions → Classic Outlook**). You can still update by hand: download
the new `.mcpb` from **Releases** and open it. Ask Claude *"Check my Outlook
connection"* to see which version is running. The extension list can show an older
number, because it keeps the version that was installed by hand.

What changed in each version: [CHANGELOG.md](CHANGELOG.md).

## Installation (Claude Code)

Use this if you work in **Claude Code**: the `claude` command in a terminal, the
**Code** tab of Claude Desktop, or VS Code. Once installed, the plugin is
available in **every** Claude Code session on this PC.

Run all commands in a normal PowerShell window, **not** "Run as administrator".

1. **Install Git:**

   ```bash
   winget install --id Git.Git -e --source winget
   ```

2. **Install uv.** It downloads Python and everything else the plugin needs.

   ```bash
   powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   ```

   **Close PowerShell and open a new window** so the new commands are found.

3. **Sign in to GitHub once** by cloning the repository into your user folder. A
   browser window asks you to sign in; this stores your GitHub login for Claude
   Code too.

   ```bash
   cd $HOME
   ```

   ```bash
   git clone https://github.com/Sp0ck0x/claude-classic-outlook.git
   ```

4. **Test the Outlook connection** with Classic Outlook running:

   ```bash
   uv run --directory $HOME\claude-classic-outlook\server outlook-mcp --check
   ```

   The first run takes a minute. It should list your accounts, all mail folders
   with item counts, and your 5 newest emails.

5. **Install the plugin:**

   ```bash
   claude plugin marketplace add Sp0ck0x/claude-classic-outlook
   ```

   ```bash
   claude plugin install classic-outlook@classic-outlook-marketplace
   ```

6. **Check it.** Start a new Claude Code session and type `/mcp`; **outlook**
   should be listed as connected. Then ask *"Track my orders from email"*, or run
   `/classic-outlook:track-orders`.

**Updating:**

```bash
claude plugin marketplace update classic-outlook-marketplace
```

Then start a new session. To update automatically, open `/plugin` → **Marketplaces**
→ *classic-outlook-marketplace* and turn on auto-update.

### Where it works

| Where you use Claude | Works? |
|---|---|
| Claude Desktop chats | Yes, with the `.mcpb` install |
| Claude Code on this PC: terminal, Desktop **Code** tab, VS Code | Yes, with the Claude Code install |
| Claude on your phone or the web, **controlling this PC** through Remote Control | Yes, with the Claude Code install. The session runs on this PC. |
| Cloud sessions (claude.ai/code running in the cloud) | **No.** They can't reach the Outlook on your PC. |

Your PC must be on and Classic Outlook running whenever Claude uses the plugin.

## Using it

### The buttons

In Claude Desktop, click **+** in the message box, then **Classic Outlook**:

| Button | What happens |
|---|---|
| **Update orders now** | Reads new mail since the last run and updates the workbook. No questions asked. |
| **Record arrived delivery (photo)** | Attach a photo of the delivery note and send. Claude adds every item to **Arrived Orders** and marks the order **Delivered**. If it can't read a number, it asks you. |
| **Open orders report** | Overdue orders first, then open orders by status, then this week's arrivals. Reads the workbook only. |
| **Collect supplier contacts** | Goes through older emails and adds any supplier contacts that are missing. New mail is handled by *Update orders now* automatically. |
| **Set import start date** | Type a date, e.g. `2026-01-01`. Emails before it are never imported. If you move it earlier later, the next update reads the older emails in between. |
| **Choose Excel file** | Opens a file window to pick or create the workbook. Remembered for all future runs. |
| **Check Outlook connection** | Shows the connected accounts and which workbook is used. |
| **Track orders (with options)** | Like *Update*, but you can add instructions, e.g. *"only supplier Glass SIA"* or *"only the folder Suppliers"*. |

In Claude Code, the same buttons are slash commands; type `/` to see them.


Example requests:

- *"Track my orders from email."* The first run asks where to start.
- *"Update the orders spreadsheet."* Continues where the last run stopped.
- *"Which orders are confirmed but not delivered yet?"*
- *"Find all emails about A26-01 and summarise where the project stands."*
- *"Save the PDF attachments from the last email from Supplier SIA to my Desktop."*

### The Excel workbook

**A ready-made, empty workbook** with an instructions sheet in
[English](templates/Order-tracker-template.xlsx) or
[Latvian](templates/Order-tracker-template-LV.xlsx). It has dropdowns for Status and
Condition and highlights overdue orders in red. Put it in your OneDrive folder, then
press **Choose Excel file** and pick it. To make another one, run
`python scripts/make_template.py [--lang lv] "<path>.xlsx"`. If you don't choose a file, Claude
creates a plain one on the first update. Keep the column headers as they are, because
the plugin finds columns by their header text.

**Close the workbook in Excel while Claude is updating it.** Claude will tell you
if it's open.

**Sheet 1: Orders.** One row per order, matched on **Order No**.

| Column | Contents |
|---|---|
| Order No | As written in the email. Orders without their own number are named after the project, e.g. `A26-01 Glass`. |
| Project No | Internal project number, e.g. `A26-01` |
| Supplier, Contact | The supplier and your contact person there |
| Order Date, Delivery Date | Delivery Date is the expected or confirmed date |
| Arrived Date | Filled when the delivery note is recorded |
| Items / Description, Quantity, Amount, Currency | |
| Status, Last Update | New, Confirmed, In production, Shipped, Delivered, Partially delivered, Invoiced, Paid, Cancelled, On hold |
| Status History | Every status change with its date |
| Notes | Tracking numbers, problems, damaged items |
| Source Emails, Email Count | Date, IN/OUT and subject of each email about the order |

**Sheet 2: Arrived Orders.** One row per item line of each delivery note. Columns:
Arrival Date, Delivery Note No, Supplier, Order No, Project No, Item Code,
Item / Description, Quantity, Unit, Condition (OK / Damaged / Missing / Partial /
Wrong item), Notes.

To add a delivery:
1. Take a photo of the delivery note when the goods arrive.
2. In Claude Desktop, press **+** → **Classic Outlook** → **Record arrived
   delivery (photo)**, attach the photo (or several pages), and send.

Recording the same note twice doesn't create duplicate rows.

**A delivery with no order on file.** Claude first looks for the order in Outlook.
If it isn't there, the delivery is still recorded, and a new row is added to
**Orders** with the supplier, the items and the arrival date. The row is highlighted
**yellow** and its Notes say *TO FILL IN*. Fill in who ordered it and what it was for
(**Project No**: a project such as A26-01, or e.g. *Workshop*), then delete the
*TO FILL IN* note and the highlight disappears. A note without an order number gets
the order number *DN &lt;delivery note number&gt;*.

**Sheet 3: Supplier Contacts.** One row per contact person. Columns: Company,
Contact Name, Position, Email, Phone, Mobile, Address, Website, Reg./VAT No,
Supplies, First Seen, Last Email. While updating orders, Claude adds every supplier
contact it finds in emails that isn't on the list yet.
- Your own colleagues and customers are not added.
- Existing contacts only get **empty** cells filled, so your own corrections are
  never overwritten.

**Overview and Incoming goods** (first two sheets, read-only). Rebuilt on every
update, so they are always current:
- *Overview*: summary tiles, then orders grouped as promised date passed without an arrival, partly delivered or with
  problems, delivery notes without an order, waiting for delivery, and arrived in the
  last 14 days. Each order shows its delivery note numbers and any missing or damaged
  items.
- *Incoming goods*: delivery notes of the last 90 days, by week, each with its lines
  and their condition.

A Latvian workbook (one with the *Instrukcija* sheet) gets them in Latvian:
*Pārskats* and *Ienākošās preces*. Don't type into them: they are overwritten.

**Already read emails** are remembered **on the Outlook PC only**
(`%LOCALAPPDATA%\claude-outlook\state`), not in the shared workbook. Workbooks from
earlier versions have a *Processed Emails* sheet; it is moved there on the next
update. To have an email read again, ask Claude to include already read emails.

You can sort, filter, format and **add your own columns or sheets**; Claude keeps
them. Information from an older email never overwrites newer information.

## Sharing the tracker with colleagues (OneDrive)

1. On the PC with Outlook, press **Choose Excel file** and pick a location inside
   your OneDrive folder, for example
   `OneDrive - Contoso\Orders\Orders tracker.xlsx`. Claude confirms that the file
   is *synced with OneDrive*.
2. Press **Update orders now**. The workbook is written on your PC and OneDrive
   uploads it automatically, usually within a minute.
3. Share it: in File Explorer, right-click the file → **Share** (or use OneDrive in
   the browser). Choose the people, and set the permission to **Can view**.
4. Colleagues open the link in the browser or in Excel. After every update they
   see the new orders, after refreshing or reopening.

Keep in mind:

- **Only Claude edits the Orders, Overview and Incoming goods sheets.** If a colleague
  changes the same file while Claude is writing it, OneDrive can end up with two
  versions ("conflict copy"). That's why sharing with *Can view* is recommended.
  Notes from others are best kept in a separate workbook.
- **Close the workbook in Excel on the Outlook PC during updates.** Colleagues
  viewing it in the browser don't block updates.
- **A backup is made before every update** in
  `%LOCALAPPDATA%\claude-outlook\backups` on the Outlook PC. The last 30 are kept,
  and they are not uploaded to OneDrive. OneDrive's own **Version history**
  (right-click → Version history) also works.

## Desktop button and automatic updates (optional)

You can also update the orders **without opening Claude**: with a desktop
shortcut, or automatically every few hours. This uses Claude Code in the
background, so do the [Claude Code installation](#installation-claude-code)
first. You also need to have run *Choose Excel file* and the first order scan.

Create the desktop shortcut **Update Orders**:

```bash
powershell -ExecutionPolicy Bypass -File $HOME\claude-classic-outlook\scripts\windows\Install-Shortcuts.ps1
```

Double-click it: a window shows progress and a short summary at the end.

To also update **automatically every 2 hours** while you're logged in and Outlook
is running:

```bash
powershell -ExecutionPolicy Bypass -File $HOME\claude-classic-outlook\scripts\windows\Install-Shortcuts.ps1 -EveryHours 2
```

To remove the shortcut and the timer, run the same command with `-Remove`.

- In these background runs Claude can **only** use this plugin's tools: it can't
  run other programs or touch other files.
- Every run is logged in `%LOCALAPPDATA%\claude-outlook\logs`.
- Each run uses your Claude plan's usage, the same as a chat.

## Languages

| | English | Latvian |
|---|:---:|:---:|
| Finding order emails (keywords) | ✓ | ✓ |
| Trimming quoted replies from emails | ✓ | ✓ |
| Instructions sheet in the Excel template | ✓ | ✓ |
| Buttons, documentation, notes in the workbook | ✓ | – |
| Claude's answers and "what's new" messages | any language | any language |

- **Email languages** are chosen in the extension's settings (*Email languages*,
  default `en,lv`) or with `"languages"` in `config.json`.
- **The column headers are always in English,** because the plugin finds columns by
  their header text.
- **Claude answers in the language you write in.** That includes the "what's new"
  message after an update.
- **Adding a language:** add an entry to
  [`server/src/outlook_mcp/languages.py`](server/src/outlook_mcp/languages.py) with
  keywords and reply headers. Optionally add a translated instructions sheet to
  `scripts/make_template.py`. Pull requests are welcome.

## Settings (optional)

To change which emails are considered, create the file
`%APPDATA%\claude-outlook\config.json`:

```json
{
  "tracker_path": "C:\\Users\\me\\OneDrive\\Orders\\Orders 2026.xlsx",
  "start_date": "2026-01-01",
  "languages": ["en", "lv"],
  "keywords": ["order", "pasūt", "rēķin", "piegād", "A26-", "A25-"],
  "exclude_folders": ["Newsletters", "Personal"]
}
```

- **`languages`:** the language packs used for keywords and quoted replies; see
  [Languages](#languages).
- **`keywords`:** words that mark an email as possibly about an order. An explicit
  list replaces the language packs' keywords. They are matched anywhere in the
  subject or body, ignoring case, so `pasūt` matches *pasūtījums, pasūtījuma,
  pasūtīt*.
  - By default Claude scans **all mail**, because order emails often don't contain
    the word "order".
  - Keywords are used when you ask for a keyword search, or for very large
    mailboxes.
- **`exclude_folders`:** folders to skip. Deleted Items, Junk, Drafts, Outbox and
  Outlook's sync-log folders are always skipped.
- **`start_date`:** emails before this date are never imported. The **Set import
  start date** button writes this for you.
- **`tracker_path`:** which workbook is used. The **Choose Excel file** button
  writes this for you, and it takes precedence over the path entered when the
  Desktop extension was installed.

## Troubleshooting

| Problem | Solution |
|---|---|
| "Could not connect to Classic Outlook" | Start Classic Outlook and make sure the **New Outlook** switch is off. Don't run Claude or Outlook "as administrator": both must run normally. |
| Outlook shows *"A program is trying to access e-mail address information"* | Outlook's security check, usually shown when antivirus status isn't up to date. Make sure Windows Security / your antivirus is on and updated. On company PCs, IT can allow it (Group Policy: *Outlook → Security → Programmatic Access*). |
| "… is open in Excel" or "locked by OneDrive" | Close the workbook in Excel on the Outlook PC and press the button again. If it keeps happening, wait for OneDrive to finish syncing (the cloud icon in the taskbar). |
| Colleagues don't see new orders | Check that the file is in OneDrive (**Check Outlook connection** says "synced with OneDrive"), that OneDrive is running on the Outlook PC, and that the file is shared with them. Then refresh in the browser. |
| The **Choose Excel file** window doesn't appear | It may have opened behind the Claude window: check the taskbar. Or just type the path in the chat, e.g. *"use C:\Users\me\OneDrive - Company\Orders.xlsx as the tracker"*. |
| The desktop shortcut says Claude Code is not installed | Do the Claude Code installation steps, then try again. |
| The first order scan is slow | Normal for many years of mail. Ask Claude to start from a recent date, e.g. *"track orders since 2026-01-01"*. |
| Claude says it has no Outlook tools | **Desktop:** check that the extension is enabled, then start a new chat. **Claude Code:** run `/mcp`; restart the session after installing. |
| `git`, `uv` or `claude` is "not recognized" | Install it as described above, then open a **new** PowerShell window. |
| Clone fails with "Permission denied" | You are in a protected folder like `C:\Windows\System32`. Run `cd $HOME` first. |

---

## For developers

### How it works

```
Claude (Desktop / Code)  ──MCP over stdio──▶  outlook-mcp (this repo, runs on the PC)
                                                  │  COM (Outlook Object Model)
                                                  ▼
                                             Classic Outlook ──▶ Excel workbook (openpyxl)
```

| Part | Purpose |
|---|---|
| `server/` | Python MCP server (`outlook-mcp`) |
| `skills/track-orders/SKILL.md` | The order-tracking procedure. It is loaded as a skill in Claude Code and served inside the button prompts (`server.py`). |
| `scripts/windows/` | Desktop shortcut / scheduled task (`Install-Shortcuts.ps1`) that runs `Update-Orders.ps1` (Claude Code in non-interactive mode, limited to this plugin's tools) |
| `.claude-plugin/` | Claude Code plugin manifest (declares the MCP server) and marketplace entry |
| `packaging/` | Claude Desktop extension manifest and icon |
| `scripts/` | `build_mcpb.py` (builds the `.mcpb`), `bump_version.py` (sets the version everywhere) |
| `.github/workflows/` | CI (tests on Linux and Windows) and the release pipeline |

The MCP tools:

| Tool | Purpose |
|---|---|
| `outlook_status` | Connection check: Outlook version, profile, your addresses, stores |
| `list_folders` | All mail folders in all accounts, with item counts |
| `list_messages` | Browse or search mail, newest first (folder, dates, keywords) |
| `get_messages` | Full text of up to 20 emails, with recipients and attachment list |
| `get_attachment_text` | Text of PDF / XLSX / DOCX / CSV / TXT / HTML attachments |
| `save_attachments` | Save attachments to a folder |
| `scan_order_candidates` | Unprocessed emails (incoming and sent), oldest first, in batches |
| `record_orders` | Create or update orders in Excel and mark emails as processed |
| `orders_tracker_info` | Orders per status, processed count, last processed date, OneDrive or local |
| `list_orders` | Read and filter orders from the workbook (open, overdue, status, text search) |
| `set_tracker_file` | Choose the workbook (Windows file dialog or path); remembered in `config.json` |
| `set_start_date` | Set the import start date; scans never read older mail |
| `record_deliveries` | Write delivery-note lines to **Arrived Orders** and mark orders Delivered / Partially delivered |
| `record_contacts` | Add supplier contacts (matched on email; only empty fields are filled) |
| `list_deliveries`, `list_contacts` | Read the Arrived Orders / Supplier Contacts sheets |

Server code (`server/src/outlook_mcp/`):

- `com_backend.py`: real Outlook via COM. All COM calls run on one thread, and
  listing uses `Folder.GetTable` for speed.
- `fake_backend.py`: a simulated Outlook for tests and demos.
- `service.py`: the tool logic.
- `orders.py`: the Excel tracker.
- `server.py`: the MCP tool definitions.

### Running the tests

The simulated Outlook lets the tests run on any OS:

```bash
cd server
```

```bash
uv run --extra dev pytest
```

```bash
OUTLOOK_MCP_BACKEND=fake uv run outlook-mcp --check
```

### Releasing a new version

**Nothing ships on a push to `main`.** Installed extensions update only to a
published GitHub Release, and a release is made only when a maintainer decides.

1. **Prepare the version.** This can happen at any time, and merging it to `main`
   publishes nothing.

   ```bash
   python scripts/bump_version.py 0.6.0
   ```

   Add a `## 0.6.0` section to `CHANGELOG.md` saying, for users, what changed or was
   added. It becomes the GitHub release notes and the "what's new" message that
   Claude shows after the update. CI fails without it.

2. **Ship it.** On GitHub, open **Releases → Draft a new release**:
   - **Choose a tag:** type the version with a `v`, e.g. `v0.6.0`, and pick
     **Create new tag on publish**. The target is `main`.
   - Leave the title and description empty; they are filled in from
     `CHANGELOG.md`.
   - Press **Publish release**.

   Or push the tag with git:

   ```bash
   git tag v0.6.0 origin/main
   ```

   ```bash
   git push origin v0.6.0
   ```

   The workflow then creates the release itself. In both cases, only maintainers can
   create `v*` tags.

   The workflow runs the tests on Windows, builds the `.exe`, `.mcpb` and
   `outlook-mcp-windows-<version>.zip`, tests the built `.exe` end to end, and
   attaches the files. That takes about 10 minutes. Installed extensions update
   only once the files are attached, within about an hour, from their next new chat.
   If anything fails, the release is turned into a pre-release, which nobody
   installs.

   After the files are attached, the new version is also listed in the official
   [MCP Registry](https://registry.modelcontextprotocol.io) as
   `io.github.Sp0ck0x/claude-classic-outlook`. This uses GitHub's own sign-in, so no
   secrets are needed.

**Protections for user machines:**

- A release's files are never rebuilt or replaced. A fix always needs a new version.
- The tag must match the version in the files, or nothing is built.
- Only published releases are used, never drafts or pre-releases.
- Every download is checked against GitHub's SHA-256 digest before it is unpacked.
- A version that fails to start three times is skipped, and the previous one keeps
  working.
- **To stop a bad release, delete it or mark it as a pre-release on GitHub.**
  Installed extensions stop using it at their next update check, and go back to
  the newest release that is still published.

Recommended repository settings (**Settings → Rules → Rulesets**):

- **Tag ruleset:** target `v*`; restrict creations, updates and deletions, and
  block force pushes; bypass list: **Repository admin**. Then only maintainers can
  ship.
- **Branch ruleset:** protect `main`.

`bump_version.py` updates every version field (`plugin.json`,
`packaging/manifest.json`, `pyproject.toml`, `__init__.py`). CI fails if they ever
disagree, or if `CHANGELOG.md` has no section for the version.

To build the `.mcpb` locally on Windows (needs Node.js):

```bash
uv run --directory server --with pyinstaller python ../scripts/build_mcpb.py
```

## Your data

This repository holds only the plugin's code. Your data never goes into it:

- **The Excel tracker** stays where you choose, e.g. your OneDrive folder.
- **Settings** are kept in `%APPDATA%\claude-outlook\config.json`.
- **Backups** are kept in `%LOCALAPPDATA%\claude-outlook\backups`.
- **Emails** are read from Outlook on your PC. Claude sees them only in your own chats.

The plugin uploads nothing to GitHub. Don't commit trackers, exported emails or
`config.json` to this repository.

## License

[MIT](LICENSE). The Windows release bundles third-party packages under MIT, BSD,
Apache-2.0 and PSF licenses. Their license texts are included in the release as
`THIRD_PARTY_LICENSES.txt`.

This project is not affiliated with or endorsed by Microsoft or Anthropic. "Outlook"
and "Excel" are trademarks of Microsoft Corporation. "Claude" is a trademark of
Anthropic.
