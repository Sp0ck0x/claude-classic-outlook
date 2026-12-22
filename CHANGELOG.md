# Changelog

Each version has a `## <version>` section. Its text becomes the GitHub release notes, and after an update
Claude shows it to users as a "what's new" message, in their own language. Write it for users: short and plain.

## 0.6.0

- **New overview sheets** at the front of the workbook, rebuilt on every update and easy to read on any screen:
  - **Overview** (Latvian: *Pārskats*): summary tiles, then orders grouped as promised date passed without an arrival, partly delivered
    or with problems, delivery notes without an order, waiting for delivery, and arrived in the last 14 days. Each order
    shows its delivery note numbers and any missing or damaged items.
  - **Incoming goods** (Latvian: *Ienākošās preces*): delivery notes of the last 90 days by week, with their lines
    and condition.
- Both sheets have **filter and sort buttons** on the header row: find everything for a project, a supplier or the
  person who ordered it. On *Incoming goods* every line keeps its delivery's supplier, order and project, so a
  filter shows the whole delivery.
- **The list of already read emails is no longer in the shared workbook.** It is kept on the Outlook PC only.
  The *Processed Emails* sheet of an existing workbook is moved there automatically on the next update.

## 0.5.2

- **Languages: English and Latvian.** The documentation, buttons and notes in the workbook are now in English.
  Order emails are recognised in English and Latvian; choose them with the new **"Email languages"** setting
  (default: both). The Excel template comes with an instructions sheet in English or Latvian. Claude still
  answers in your language.
- Orders created from a delivery note with no known order now say **"TO FILL IN"** and are numbered
  **"DN <delivery note no.>"**. Rows marked by earlier versions stay highlighted until you fill them in.

## 0.5.1

- **Safer updates.** A new version is released only when a maintainer deliberately publishes it. Ordinary changes
  to the code never reach your PC.
- If a released version turns out to be faulty and is withdrawn, PCs go back to the previous version by themselves
  at the next check.

## 0.5.0

- **Automatic updates.** The plugin checks GitHub for a new version, downloads it and uses it from the next new chat.
  No more installing by hand. If an update fails, the previous version keeps working. It can be turned off in the
  plugin's settings ("Automatic updates").
- **"What's new" message.** After each update, Claude tells you in its first reply what changed or was added.
- **The plugin version** is now shown by "Check Outlook connection".
- The repository is public under the MIT license. Your data (Excel file, emails, settings) still stays only on your
  PC and in your OneDrive.

## 0.4.3

- OneDrive shared folders and SharePoint libraries (for example folders colleagues share with you) are now
  recognised as OneDrive instead of "this PC only".

## 0.4.2

- When a delivery note arrives but no order is found, a **yellow** row is created on the Orders sheet for someone
  to fill in by hand.

## 0.4.1

- A ready-made Excel template with dropdowns, colours and an instructions sheet.
- New entries always go into the first empty row, even if the sheet is pre-formatted.

## 0.4.0

- Import start date: emails are read only from a date you choose.
- Only supplier orders are tracked.
