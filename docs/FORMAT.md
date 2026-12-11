# Data format

Two kinds of JSON file (UTF-8) travel between Excel and the phone, sent by Zalo / email / USB; no network needed.

## "Settings" sheet in the project file

The add-in reads only this sheet to know which tables and columns to export/import. From A1 down there are two
blocks, found by the keyword in column A:

```
Project name | <value or formula>
Sync folder  | <optional: folder synced by Google Drive for desktop, e.g. G:\My Drive\SiteUpdate\Demo>

TABLES
Table id | Title  | Sheet        | Header row | First data row | Type  | ID column | Name column    | Filter columns         | Info columns
panels   | Panels | Installation | 9          | 12             | Fixed | ID        | PANEL NAME NEW | GROUP, FLOOR, LOCATION | PANEL TYPE, DESCRIPTION

COLUMNS
Table id | Column name     | Excel column | Group        | Type | Access | Options | Required
panels   | Put in position |              | INSTALLATION | Date | Input  |         |
panels   | Delivery status |              | Initial      | Mark | Input  | o       |
```

- **Sync folder** (optional, right below *Project name*, outside the TABLES / COLUMNS blocks): a folder that Google
  Drive for desktop (or any sync tool) keeps in step with the phones. **Export to Phone** then saves straight into its
  `to-phone` subfolder (older exports of the same project there are deleted, so the phone sees one file), and
  **Import Updates** imports every new file in `from-phone` (files already in the *Import Log* are skipped; duplicates
  of the same batch, like Drive's `name (1).json`, count once). Both subfolders are created if missing. Leave empty to
  save / pick files yourself. Phones open the export from Drive in the file picker and share update files to Drive.
- **Column name** is matched against the cells of the *Header row*, case-insensitive, treating line breaks / repeated
  spaces as one space. If two columns share a name, give the column letter in **Excel column** (e.g. `AB`).
- **Type** (table): `Fixed` (only existing rows can be edited) or `Append` (the phone may add new rows, e.g. Pending).
- **ID column**: header of the column holding a stable row id. If missing, the add-in creates it in the first empty
  column to the right and hides it; rows without an id get one (`<prefix><number>`, prefix = first letter of the
  table id, upper-case). Don't edit this column by hand.
- **Name column**: the row's display name on the phone (rename freely, the app matches by ID).
- **Filter / Info columns**: view only; filter = gets a filter on the phone, info = shown under the name.
- **Type** (column): `Date` (*Options* = extra buttons besides Today, e.g. `N/A` for a step a panel does not have;
  written as text and counted as done), `Mark` (value written when done goes in *Options*, default `o`), `Text`, `Number`,
  `Choice` (*Options* = values separated by `;`), `Row:<table id>` (pick a row of another table; writes that row's name).
- **Access**: `Input` or `View only` (exports the displayed value, formula results included; never written back).
- **Required**: `x` = must not be empty when adding a new row.

The sample Settings sheet (`samples/sample_project.xlsx`) also helps you fill it in: yellow cells must match your
file, white cells are optional, grey cells are usually left as is; clicking a cell shows what it means; Type / Access /
Table type are drop-down lists; and a **Status** column (K for TABLES, I for COLUMNS, self-contained formulas: when you insert a row,
copy the Status cell from the row above) shows ✔ or ✘ with the reason as you type. The add-in ignores these extra columns. Copy the whole sheet
into your project file (right-click the tab → Move or Copy → Create a copy). **Check Settings** stays the final check.

Data ends at the last row with text in the *Name column* (Fixed tables) or in the *ID column* / an Input column
(Append tables).

The older Vietnamese keywords are still accepted: sheet `Cài đặt`, `Tên dự án`, `BẢNG` / `CỘT`, `Cố định` / `Thêm dòng`,
`Ngày` / `Dấu` / `Chữ` / `Số` / `Chọn` / `Dòng:`, `Nhập` / `Chỉ xem`.

## Excel → phone: `<project>_<yyyymmdd-hhmm>.json`

```json
{
  "format": "site-update/1",
  "exportId": "E20261206-143000-1234",
  "exportedAt": "2026-12-06T14:30:00",
  "project": "…",
  "tables": [{
    "id": "panels", "title": "Panels", "kind": "fixed",
    "nameField": "PANEL NAME NEW", "filters": ["GROUP"], "extras": ["PANEL TYPE"],
    "fields": [{ "name": "Put in position", "group": "INSTALLATION", "type": "date", "access": "input",
                 "options": [], "mark": "", "required": false, "link": "" }],
    "rows": [{ "id": "P0001", "v": { "PANEL NAME NEW": "MV-A01", "Put in position": "2026-11-09" } }]
  }],
  "imported": ["B-d7k2-20261206-160500"]
}
```

`imported` = batch IDs already in the *Import Log* (newest first, at most 1000).
`type`: `date | mark | text | number | choice | link`. Dates are always `yyyy-mm-dd`. Empty cells have no key in `v`.

## Phone → Excel: `update_<user>_<yyyymmdd-hhmm>.json`

```json
{
  "format": "site-update-changes/1",
  "batchId": "B-<device>-<time>",
  "device": "d7k2", "user": "Huy", "createdAt": "2026-12-06T16:05:00", "basedOn": "E20261206-143000-1234",
  "changes": [{ "table": "panels", "row": "P0001", "field": "Leveling and fixing",
                "old": "", "new": "2026-12-06", "at": "2026-12-06T15:40:00" }],
  "newRows": [{ "table": "pending", "id": "N-d7k2-0003", "at": "…", "v": { "Description": "…" } }]
}
```

- `old` = the value the phone saw when it loaded the export. One change per cell (the latest value).
- On import: Excel cell = `old` → write `new`; = `new` → skip (already the same); anything else → **conflict**, not
  written, listed in the *Needs Review* sheet. Formula cells are never written.
- A `batchId` already imported (found in the *Import Log* sheet) → the whole file is skipped. Several files are
  imported in `createdAt` order.
- When the phone loads a new export, a sent change is dropped when its batch is listed in `imported`, once Excel has
  its new value, **or** once
  Excel has a value different from both its old and new value (edited in Excel since, or a conflict): Excel is the
  master copy. A sent change whose cell still has the old value keeps waiting (blue dot) until the file is imported.
- New rows (`newRows`) are added at the end of the table, copying the formats + formulas of the row above; `id` is
  kept as the row ID.
