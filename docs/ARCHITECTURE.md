# Architecture & Code Documentation

Technical reference for **SWTableConvertor** — how Excel data is read, previewed, and inserted into SOLIDWORKS as a General Table.

Audience: software engineers extending the tool, and SOLIDWORKS automation specialists who need COM/API details.

---

## 1. Overview

SWTableConvertor is a **.NET Framework 4.8** Windows Forms (`WinExe`) application. It does **not** run as a SOLIDWORKS add-in. Instead it:

1. Parses `.xlsx` files directly (OOXML / ZIP + XML) — no Microsoft Excel COM required.
2. Shows a preview in a WinForms `DataGridView`.
3. Connects to a **running** SOLIDWORKS instance via `Marshal.GetActiveObject("SldWorks.Application")`.
4. Inserts a **General Table** into the **active drawing** using `IModelDocExtension.InsertGeneralTableAnnotation`.

```text
┌─────────────┐     ┌──────────────┐     ┌────────────────────┐     ┌──────────────────┐
│  Program.cs │────►│  MainForm.cs │────►│  ExcelReader.cs    │────►│ ExcelTable model │
│  (entry)    │     │  (UI / flow) │     │  (OOXML parse)     │     └────────┬─────────┘
└─────────────┘     └──────┬───────┘     └────────────────────┘              │
                           │                                                 │
                           │          ┌────────────────────────┐             │
                           └─────────►│ SolidWorksInserter.cs  │◄────────────┘
                                      │ (COM / General Table)  │
                                      └────────────────────────┘
```

---

## 2. Modules

### 2.1 `Program.cs` — entry & Interop resolve

- `[STAThread]` WinForms entry point.
- Registers `AppDomain.CurrentDomain.AssemblyResolve` so `SolidWorks.Interop.*` can load from:
  1. The application base directory (next to the EXE), then
  2. Default install path: `C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\`

This keeps builds portable when Interop DLLs are copied beside the EXE (`build.ps1` does this).

### 2.2 `MainForm.cs` — UI orchestration

Responsibilities:

| Area | Behavior |
|---|---|
| File pick | `OpenFileDialog` filtered to `*.xlsx` |
| Workbook load | Background `Task` → `ExcelReader.GetSheets` |
| Sheet load | Background `Task` → `ExcelReader.ReadSheet` |
| Preview | Populates grid; applies bold/italic/alignment styles |
| Insert | Calls `SolidWorksInserter.InsertIntoActiveDrawing` on UI thread |
| Busy state | Disables controls; marquee progress while reading Excel |
| Log | Timestamped messages in a Consolas text box |

Key UI options (checkboxes):

- **Headers in 1st row** → passed as `firstRowIsHeader` to reader and inserter  
- **Keep Bold / Italic** → `importFontStyles`  
- **Keep Alignment** → `importAlignment`  

Footer metadata is read from assembly attributes (`AssemblyVersion`, `AssemblyCompany`, `AssemblyCopyright`).

Helper type: `DoubleBufferedDataGridView` — reduces flicker on large tables.

### 2.3 `ExcelReader.cs` — OOXML reader

Pure managed reader: opens the `.xlsx` as a `ZipArchive` and parses SpreadsheetML XML.

#### Public types

| Type | Role |
|---|---|
| `ExcelCell` | `Value`, `Bold`, `Italic`, `Alignment` (`left` / `center` / `right` / `general`) |
| `ExcelSheetInfo` | Sheet `Name` + ZIP `TargetPath` (e.g. `xl/worksheets/sheet1.xml`) |
| `ExcelTable` | `RangeAddress`, `Headers`, `Rows` (`List<List<ExcelCell>>`) |

#### Public API

```csharp
List<ExcelSheetInfo> GetSheets(string xlsxPath);

ExcelTable ReadSheet(
    string xlsxPath,
    ExcelSheetInfo sheetInfo,
    string rangeStr = null,      // e.g. "A1:F20"; null = auto used-range
    bool firstRowIsHeader = true);

void ParseCellReference(string cellRef, out int row, out int col); // 0-based
string GetCellReference(int row, int col);
string GetColumnName(int col);
bool TryParseRange(string rangeStr, out int startRow, out int startCol, out int endRow, out int endCol);
```

#### Read pipeline (`ReadSheet`)

1. Load **shared strings** (`xl/sharedStrings.xml`).
2. Load **styles** (`xl/styles.xml`): fonts → bold/italic; `cellXfs` → fontId + horizontal alignment.
3. Load worksheet cells (`//d:c`):
   - Types handled: shared string (`t="s"`), inline string (`inlineStr`), formula string (`str`), boolean (`b`), numeric/default.
   - Style index `s` maps to bold/italic/alignment.
4. Compute bounding box from non-empty cells, or use user range.
5. Materialize `Headers` + `Rows`. If headers are off, synthetic headers `Column A`, `Column B`, … are created for grid/insert sizing.

**Note:** Excel Automation is **not** used. Formula results depend on values already cached in the file.

### 2.4 `SolidWorksInserter.cs` — COM insertion

Static helper used only when inserting.

```csharp
string InsertIntoActiveDrawing(
    ExcelTable table,
    bool firstRowIsHeader,
    bool importFontStyles,
    bool importAlignment,
    Action<string> log);
```

#### Connection & guards

1. `Marshal.GetActiveObject("SldWorks.Application")` — fails if SW is not running.  
2. Active doc must exist and be `swDocDRAWING`.  
3. Cast to `IDrawingDoc`; read current sheet name for the success message.

#### Table creation

```csharp
ext.InsertGeneralTableAnnotation(
    false,   // UseAnchorPoint = false → use X/Y
    0.02,    // X (meters)
    0.26,    // Y (meters)
    (int)swTableHeaderPosition_e.swTableHeader_Top,
    "",      // default general table template
    rowCount,
    colCount);
```

`rowCount` includes the header row when `firstRowIsHeader` is true.

#### Cell fill & formatting (`FillTable` / `ApplyFormatting`)

1. Write header row (row 0) and data rows via `set_Text2`.  
2. Optional per-cell alignment via `set_CellTextHorizontalJustification` / vertical middle.  
3. Optional bold/italic via `GetCellTextFormat` / `SetCellTextFormat`.  
4. If alignment import is off, set whole-table center / middle justification.  
5. Column widths from max character length:  
   `width = clamp(maxChars * 0.0022 + 0.006, 0.018, 0.150)` meters.  
6. Row heights fixed at `0.0075` m (7.5 mm).

Formatting COM calls are wrapped in empty `catch` blocks so a single unsupported property does not abort the whole insert.

---

## 3. Data flow (end-to-end)

```text
User selects .xlsx
        │
        ▼
ExcelReader.GetSheets ──► ComboBox sheet list
        │
User selects sheet / range / options
        │
        ▼
ExcelReader.ReadSheet ──► ExcelTable
        │
        ▼
MainForm.PopulatePreviewGrid ──► DataGridView
        │
User clicks Insert
        │
        ▼
SolidWorksInserter.InsertIntoActiveDrawing
        │
        ├── GetActiveObject(SldWorks)
        ├── Validate drawing
        ├── InsertGeneralTableAnnotation
        └── Fill cells + formats + sizes
                │
                ▼
        Success message + dirty drawing
```

---

## 4. Build system

### Project (`SWTableConvertor.csproj`)

- ToolsVersion 4.0 / classic csproj  
- Target: **.NET Framework 4.8**  
- Output: `bin\SWTableConvertor.exe`  
- References: WinForms, Compression, Xml, `SolidWorks.Interop.sldworks`, `SolidWorks.Interop.swconst` (`EmbedInteropTypes=False`)

### `build.ps1`

Locates `csc.exe` under .NET Framework 4.0.30319, compiles all root `*.cs` files, resolves Interop from `lib\` or SOLIDWORKS install path, copies Interop DLLs into `bin\`.

### CI (`.github/workflows/build.yml`)

Runs on `windows-latest` with MSBuild for `main`/`master` pushes and PRs.

---

## 5. SOLIDWORKS API surface used

| API | Purpose |
|---|---|
| `Marshal.GetActiveObject("SldWorks.Application")` | Attach to running session |
| `ISldWorks.ActiveDoc` | Active model |
| `IModelDoc2.GetType` / `GetTitle` / `GetPathName` / `GetSaveFlag` | Document checks & status |
| `IDrawingDoc.GetCurrentSheet` | Sheet name for logging |
| `IModelDocExtension.InsertGeneralTableAnnotation` | Create General Table |
| `TableAnnotation.set_Text2` | Cell text |
| `TableAnnotation.set_CellTextHorizontalJustification` | Cell H-align |
| `TableAnnotation.set_CellTextVerticalJustification` | Cell V-align |
| `TableAnnotation.GetCellTextFormat` / `SetCellTextFormat` | Bold / italic |
| `TableAnnotation.SetColumnWidth` / `SetRowHeight` | Geometry |
| `TableAnnotation.TextHorizontalJustification` / `TextVerticalJustification` | Table-wide fallback |

Constants from `SolidWorks.Interop.swconst`: document types, table header position, text justification, row/column size change behavior.

---

## 6. Extending the tool

### Change default insert position

Edit coordinates in `SolidWorksInserter.InsertIntoActiveDrawing` (`0.02`, `0.26` meters). Consider reading sheet size from `ISheet.GetProperties` for smarter placement.

### Support `.xls`

Would require Excel COM or a third-party BIFF reader. Current design intentionally stays OOXML-only for zero Excel dependency.

### Preserve more formatting

`ExcelReader.ReadStyles` currently maps bold, italic, and horizontal alignment. Fill colors, borders, or font names would need additional style XML parsing and matching SOLIDWORKS table cell APIs (availability varies by SW version).

### Batch / silent mode

Extract a thin CLI that calls `ExcelReader` + `SolidWorksInserter` without WinForms. Keep COM on an STA thread.

### Unit testing Excel parsing

`ExcelReader` is static and file-based — good candidate for tests with fixture `.xlsx` files under `tests/fixtures/`. SOLIDWORKS insert paths typically need integration tests on a machine with SW installed.

---

## 7. Known limitations

- Windows + .NET Framework 4.8 only.  
- `.xlsx` only; no CSV/TSV UI path yet.  
- Requires an already-running SOLIDWORKS session (does not start SW).  
- Active document must be a drawing.  
- Insert position is fixed; user repositions manually after insert.  
- Some table format COM setters may no-op on certain SW versions (failures are swallowed per cell).  
- Very large sheets load fully into memory (XML DOM).  

---

## 8. Versioning

Defined in `AssemblyInfo.cs`:

- `AssemblyTitle`: SOLIDWORKS General Table Convertor  
- `AssemblyProduct`: SWTableConvertor  
- `AssemblyVersion` / `AssemblyFileVersion`: `0.0.1.0`  
- `AssemblyCompany`: Yurii Milienin  
- `AssemblyCopyright`: `2026-06-17` (used as published date in the UI footer)
