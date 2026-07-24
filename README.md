# SWTableConvertor

### Excel → SOLIDWORKS General Table — without copy-paste pain

**SWTableConvertor** is a Windows desktop tool for design and drafting engineers who need tabular data from Excel on a SOLIDWORKS drawing — fast, repeatable, and format-aware.

Build BOM notes, revision lists, process tables, inspection data, or custom schedules in Excel. Preview them. One click inserts a **General Table** into the **active drawing sheet**.

---

## Why engineers use it

| Pain today | With SWTableConvertor |
|---|---|
| Re-typing cells into a General Table | Load `.xlsx` and insert in seconds |
| Lost bold / italic / alignment | Optional format transfer from Excel |
| Wrong sheet / wrong range | Sheet picker + Excel-style range (`A1:F20`) |
| Guessing what will land on the drawing | Live preview grid before insert |

No macros. No Excel plug-in. No SOLIDWORKS add-in install. The app talks to a **running** SOLIDWORKS session via COM.

---

## How it works

```text
  ┌──────────────┐      ┌─────────────────────┐      ┌──────────────────────────┐
  │  Excel .xlsx │ ───► │  Preview + options  │ ───► │  Active .slddrw General  │
  │  sheet/range │      │  (headers, formats) │      │  Table on current sheet  │
  └──────────────┘      └─────────────────────┘      └──────────────────────────┘
```

1. Open SOLIDWORKS and activate a **drawing** (`.slddrw`).
2. Launch **SWTableConvertor**.
3. Browse to your `.xlsx`, pick a sheet, optionally set a range.
4. Review the preview. Toggle headers / bold-italic / alignment as needed.
5. Click **Insert into SOLIDWORKS**.

The table is placed near the upper-left of the sheet (~20 mm × 260 mm from the origin in model units). Drag it into place like any other annotation.

---

## Requirements

| Component | Detail |
|---|---|
| OS | Windows 10 / 11 (x64) |
| Runtime | .NET Framework 4.8 |
| SOLIDWORKS | Installed and **running**; a **drawing** must be the active document |
| Excel input | `.xlsx` only (OOXML). Legacy `.xls` is not supported |
| Permissions | Drawing must be editable (not read-only / not locked out of sheet edit) |

SOLIDWORKS Interop DLLs ship under `lib/` (or are resolved from the default install path at build/runtime).

---

## Features

- **Sheet discovery** — lists all worksheets in the workbook  
- **Smart range** — auto-detects the used data region, or accept `A1:G25`  
- **Header row** — treat the first row as column headers (or generate `Column A`, `Column B`, …)  
- **Format transfer** — keep **bold / italic** and horizontal **alignment** from Excel cells  
- **Live preview** — DataGridView shows values and formatting before insert  
- **Smart column widths** — widths derived from content length (clamped ~18–150 mm)  
- **Activity log** — timestamps for load / parse / COM insert steps  
- **Open Excel** — jump back to the source file with one click  

---

## Quick start (engineers)

### Run a pre-built binary

1. Start **SOLIDWORKS** → open or create a drawing → leave it active.  
2. Run `SWTableConvertor.exe`.  
3. **Browse…** → select your `.xlsx`.  
4. Choose **Sheet**, set **Range** if needed, click **Reload**.  
5. Confirm options:  
   - **Headers in 1st row**  
   - **Keep Bold / Italic**  
   - **Keep Alignment**  
6. Click **Insert into SOLIDWORKS**.  
7. Find the new General Table on the current sheet and move/resize as required.

> **Tip:** Keep the drawing in sheet-edit mode (not locked into a view sketch). If insert fails, check the log pane for the exact COM message.

### Build from source

```powershell
# Option A — PowerShell build script (uses csc.exe)
.\build.ps1

# Option B — MSBuild
msbuild SWTableConvertor.csproj /p:Configuration=Release
```

Output: `bin\SWTableConvertor.exe` (plus Interop DLLs copied next to it).

---

## Excel input notes

| Topic | Behavior |
|---|---|
| File type | `.xlsx` only (ZIP/OOXML). No Excel COM automation required to read |
| Empty cells | Preserved as blank cells in the grid and table |
| Shared strings | Resolved correctly from `xl/sharedStrings.xml` |
| Booleans | Exported as `TRUE` / `FALSE` |
| Formulas | Cached calculated values are used when present in the file |
| Styles | Bold, italic, and horizontal alignment from cell styles |

**Range syntax:** `StartCell:EndCell` — e.g. `B2:H40`. Invalid ranges fall back to the auto-detected used range on **Reload** only when you pass a valid range string.

---

## SOLIDWORKS insert behavior

| Setting | Effect |
|---|---|
| Active document | Must be a drawing (`swDocDRAWING`) |
| Table type | General Table (`InsertGeneralTableAnnotation`) |
| Header position | Top |
| Placement | Coordinates `(0.02 m, 0.26 m)` — typical A4/A3-friendly start point |
| Column width | Content-based, 18–150 mm |
| Row height | Default 7.5 mm |
| Alignment off | Whole table centered horizontally / middle vertically |
| Alignment on | Per-cell left / center / right from Excel |

The drawing is marked modified after a successful insert (unsaved changes expected).

---

## Project layout

```text
SWTableConvertor/
├── Program.cs              # Entry point + Interop assembly resolve
├── MainForm.cs             # UI, preview, orchestration
├── ExcelReader.cs          # .xlsx OOXML reader (values + styles)
├── SolidWorksInserter.cs   # COM insert into active drawing
├── AssemblyInfo.cs         # Version / product metadata
├── SWTableConvertor.csproj # .NET Framework 4.8 WinForms project
├── build.ps1               # One-shot compile with csc.exe
├── lib/                    # SolidWorks.Interop.* DLLs
└── docs/
    └── ARCHITECTURE.md     # Technical design notes
```

Deep dive for developers and API automation folks: **[docs/ARCHITECTURE.md](docs/ARCHITECTURE.md)**.

---

## Troubleshooting

| Symptom | Likely cause | Fix |
|---|---|---|
| “SOLIDWORKS is not running” | No COM session | Start SOLIDWORKS first |
| “not a drawing” | Part/assembly is active | Activate a `.slddrw` |
| Table creation failed | Sheet edit locked / read-only | Unlock sheet; save as editable |
| Empty preview | Blank sheet or bad range | Clear range or set e.g. `A1:D20` → **Reload** |
| Missing Interop DLL | Runtime can’t find SW assemblies | Keep `lib\` DLLs next to the EXE, or install SOLIDWORKS in the default path |
| Formats missing | Options unchecked / style not in Excel | Enable **Keep Bold / Italic** and **Keep Alignment**; ensure styles are applied in Excel |

---

## Version

| Field | Value |
|---|---|
| Product | SWTableConvertor |
| Version | 0.0.1.0 |
| Author | Yurii Milienin |
| Published | 2026-06-17 |

---

## License / contribution

Use and extend as needed for your drafting workflow. Prefer pull requests that keep the engineer-facing UX simple: load → preview → insert.
