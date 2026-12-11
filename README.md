# Site Update: site data entry on the phone, formulas stay in Excel

The project Excel file (panels, steps, pending items) stays the master copy on the PC. The phone is only for data
entry and works offline:

```
Excel ── [Export to Phone] ──> .json file ──(Zalo/email/USB)──> phone app
app   ── update .json file ──(Zalo/email/USB)──> Excel [Import Updates]
```

- Which tables / columns can be edited is declared in the **Settings** sheet of the Excel file: change files or add
  columns without touching code.
- The add-in only writes to columns marked "Input", **never writes formula cells**, sends cells changed in two
  places to the **Needs Review** sheet, and records every change in the **Import Log** sheet. Several people can
  send updates.
- After each import the written cells are outlined in orange (a temporary conditional-format rule, so real borders
  and colors are untouched). **Show Last Import** / **Clear Highlights** on the ribbon turn it on and off.
- Format details: [docs/FORMAT.md](docs/FORMAT.md).

| Path | Contents |
|---|---|
| `addin/src/*.bas` | VBA source of the add-in (UTF-8; `build.mjs` converts non-ASCII text into a form the VBA editor can read) |
| `addin/build.ps1` | Packages → `dist/SiteUpdate.xlam` (adds a **Site Update** tab to the Excel ribbon) |
| `dist/SiteUpdate.xlam` | The add-in to install |
| `samples/sample_project.xlsx` | Sample file with fake data + a sample Settings sheet (made by `tools/make-sample.ps1`) |
| `tools/test-addin.ps1` | End-to-end test: check Settings → export → 3 fake update files (conflict, formula cell) → import |
| `app/` | Phone app (offline PWA): `store.js` = logic (test: `node --test tests/`), `app.js` = UI. Bump `VERSION` in `app/sw.js` after changes |

## Installing the add-in

1. Copy `SiteUpdate.xlam` to a fixed folder (e.g. `Documents\Excel Add-ins`).
2. Right-click the file → Properties → tick **Unblock** (if shown) → OK. Windows blocks macros in files received by email / Zalo.
3. Excel → File → Options → Add-ins → Manage: Excel Add-ins → Go… → Browse… → pick the file → OK.
4. A **Site Update** tab appears on the ribbon. To update: close Excel and copy the new file over the old one.

Settings sheets written with the older Vietnamese keywords (sheet "Cài đặt", BẢNG / CỘT, Ngày / Dấu / Nhập...) are still accepted.

## Build / test (needs Excel, Node)

Excel must temporarily allow *Trust access to the VBA project object model* (File → Options → Trust Center → Trust
Center Settings → Macro Settings) while building/testing; turn it off afterwards.

```powershell
powershell -ExecutionPolicy Bypass -File addin\build.ps1
powershell -ExecutionPolicy Bypass -File tools\test-addin.ps1 $env:TEMP\su-test
```
