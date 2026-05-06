# ExcelExport4D Architecture

**Version:** 1.0.0 — 2026-05-03

ExcelExport4D is a focused Delphi library for exporting tabular `TDataSet`
content to Excel.

It is organized around a shared core and two concrete backends:

- `ExcelExport4D.Com` — drives Microsoft Excel through COM automation.
- `ExcelExport4D.Xlsx` — generates native `.xlsx` files through OpenXML.

The library is intentionally not a full spreadsheet manipulation framework. Its
scope is tabular dataset export with explicit formatting rules, field exclusion,
storage semantics, progress reporting and backend-specific rendering.

This document complements the README by describing the mechanism from the
inside: how the public API flows into the core, how rules are resolved, how sheet
contexts are built, how each backend renders output, and where the main
lifecycle and platform boundaries are.

---

## 1. Architectural map

```mermaid
flowchart TD
    Caller[Caller / Application code]

    subgraph Public["Public facade / fluent API"]
        direction TB
        Entry[TExcelExport / TExcelExportXlsx]
        Api[IExcelExport]
        Methods["Methods:<br/>FromDataSet<br/>WithTitle<br/>AddSheet<br/>SaveAs<br/>ModeFields<br/>RuleByFieldType<br/>RuleByFieldName<br/>Execute"]
    end

    subgraph Core["Core (ExcelExport4D.Core)"]
        direction TB
        Base[TExcelExportBase]
        Validation[Validation]
        Filtering["Field filtering<br/>SkipTagged / ExcludeFieldNames / ExcludeFieldTypes"]
        Rules["Rule resolution<br/>by FieldType -> by FieldName"]
        Storage["Storage semantics<br/>StoreAsText / StoreAsNumber / NumberFormat"]
        SheetContext["Sheet context builder<br/>NormalizeSheetName / BuildSheetContext"]
        Progress[Progress callback]
        Lifecycle["Lifecycle<br/>ValidateBeforeExecute -> DoBeginExport -> DoRenderSheet(s) -> DoEndExport"]
    end

    Decision{Backend selected}

    subgraph Com["COM backend (ExcelExport4D.Com)"]
        direction TB
        ExcelInstalled[Microsoft Excel installed]
        Ole[OLE Automation]
        VarArray[Batch write via VarArray]
        TextPreformat["Pre-write text formatting<br/>for StoreAsText"]
        ComFormat["Apply headers / borders / widths / AutoFit"]
        ComResult["Result:<br/>visible Excel workbook<br/>or saved .xlsx file"]
    end

    subgraph Xlsx["OpenXML backend (ExcelExport4D.Xlsx)"]
        direction TB
        SheetXml[Generate worksheet XML]
        WorkbookXml[Generate workbook / styles / rels]
        InlineText[Inline strings for StoreAsText]
        NumericText[Numeric conversion for StoreAsNumber]
        Zip[Zip package via System.Zip]
        TempMove[Temporary file -> final .xlsx]
        XlsxResult["Result:<br/>headless .xlsx file"]
    end

    subgraph Modes["Export modes<br/>shared by both backends"]
        direction TB
        DataMode["Data mode<br/>exports dataset rows"]
        FieldsMode["Fields mode<br/>exports field structure<br/>(FieldName, FieldType,<br/>FieldSize, DisplayName)"]
    end

    ExcelUi[Excel UI / workbook]
    XlsxFile[.xlsx file]

    Caller --> Entry
    Entry --> Api
    Api --> Base

    Base --> Validation
    Validation --> Filtering
    Filtering --> Rules
    Rules --> Storage
    Storage --> SheetContext
    SheetContext --> Progress
    Progress --> Lifecycle

    Lifecycle --> Decision

    Decision -->|Windows + Excel installed| ExcelInstalled
    ExcelInstalled --> Ole
    Ole --> VarArray
    VarArray --> TextPreformat
    TextPreformat --> ComFormat
    ComFormat --> ComResult
    ComResult --> ExcelUi

    Decision -->|No Excel required| SheetXml
    SheetXml --> WorkbookXml
    WorkbookXml --> InlineText
    InlineText --> NumericText
    NumericText --> Zip
    Zip --> TempMove
    TempMove --> XlsxResult
    XlsxResult --> XlsxFile

    SheetContext -.-> Modes
```

### Reading the map

- **Caller / Application code**: the form, service, controller, data module or
  business workflow that configures and executes an export.

- **Public facade / fluent API**: the user-facing entry point. On Windows,
  `TExcelExport.New` resolves to the COM backend. `TExcelExportXlsx.New` always
  targets the OpenXML backend.

- **Core** (`ExcelExport4D.Core`): owns the shared contract, fluent API, rule
  system, field exclusion, storage semantics, sheet-name normalization, context
  construction, validation and lifecycle orchestration.

- **Backend selected**: the concrete instance determines how the already
  resolved sheet context will be rendered.

- **COM backend** (`ExcelExport4D.Com`): renders through Microsoft Excel using
  OLE Automation. It is intended for interactive Windows desktop workflows where
  Excel is installed and may be shown to the user.

- **OpenXML backend** (`ExcelExport4D.Xlsx`): renders `.xlsx` files directly
  using generated XML parts packaged through `System.Zip`. It is intended for
  file generation without requiring Excel.

- **Supported export modes**:
  - data mode exports dataset records as worksheet rows;
  - fields mode exports a compact field-structure sheet.

---

## 2. Main export lifecycle

```mermaid
sequenceDiagram
    autonumber
    participant Caller
    participant Export as IExcelExport
    participant Core as TExcelExportBase
    participant Backend as Concrete backend
    participant DataSet as TDataSet
    participant Output as Excel / .xlsx

    Caller->>Export: Configure fluent chain
    Caller->>Export: Execute

    Export->>Core: ValidateBeforeExecute
    Core->>Core: validate sheet list
    Core->>Core: validate datasets
    Core->>Core: validate SaveAs extension when present

    Core->>Backend: DoBeginExport
    Backend->>Backend: allocate backend resources

    loop each sheet request
        Core->>Core: CollectExportFields
        Core->>Core: ResolveStyle for each field
        Core->>Core: NormalizeSheetName
        Core->>Core: BuildSheetContext
        Core->>Backend: DoRenderSheet(context)
        Backend->>DataSet: scan records / fields
        Backend->>Backend: render backend-specific output
    end

    Core->>Backend: DoEndExport(True)
    Backend->>Output: save file or hand workbook to user
```

If rendering fails after the backend has successfully started, the core calls:

```text
DoEndExport(False)
```

This lets the backend release resources and avoid leaking Excel instances or
temporary files.

If `DoBeginExport` itself fails, the core does not call `DoEndExport`; partial
startup cleanup is the responsibility of the backend that failed during startup.

---

## 3. Public facade and platform boundary

`ExcelExport4D.pas` is intentionally small. It re-exports the public core types
and, on Windows only, exposes the COM backend alias:

```delphi
TExcelExport = ExcelExport4D.Com.TExcelExportCom;
```

This keeps the facade useful in two scenarios:

- Windows desktop applications can import `ExcelExport4D` and use
  `TExcelExport.New` for the COM backend.
- Non-Windows projects can still import `ExcelExport4D` for core types and
  interfaces without pulling COM/OLE units.

For native `.xlsx` generation, applications import:

```delphi
uses
  ExcelExport4D,
  ExcelExport4D.Xlsx;
```

and instantiate:

```delphi
TExcelExportXlsx.New
```

### Why this matters

The COM backend is Windows-only and requires Microsoft Excel installed. The
OpenXML backend has no Excel dependency. Keeping the facade platform-safe avoids
forcing non-Windows projects to compile COM units they do not use.

---

## 4. Core responsibilities

`TExcelExportBase` implements the shared `IExcelExport` contract and owns the
state used by every backend.

Its responsibilities are:

- sheet list management;
- export mode selection;
- title and global options;
- field exclusions;
- rule registration;
- rule merging;
- default number formats;
- storage semantics;
- sheet-name normalization;
- field-context construction;
- dataset validation, including active datasets and non-unidirectional
  datasets in data mode;
- progress callback dispatch;
- template-method lifecycle orchestration.

The core does not write Excel cells, XML, ZIP parts, or COM objects. It prepares
a resolved `TSheetRenderContext` and gives it to the backend.

---

## 5. Rules and style resolution

Rules can target:

- a `TFieldType`;
- a specific field name.

Rule resolution happens once per field when the sheet context is built.

```mermaid
flowchart TD
    Field[TField] --> TypeRules[Apply matching FieldType rules]
    TypeRules --> NameRules[Apply matching FieldName rules]
    NameRules --> Resolved[TResolvedStyle]
    Resolved --> Context[TFieldContext]
```

### Rule precedence

Rules are merged in this order:

1. rules by `FieldType`;
2. rules by `FieldName`.

Field-name rules are more specific. They override only the attributes they
explicitly set. They do not clear inherited attributes unless they set a new
value.

### Why the resolution happens before rendering

Backends should not need to understand the rule system. They receive
`TFieldContext` records that already contain effective formatting and storage
decisions.

This keeps the COM and OpenXML renderers focused on output generation.

---

## 6. Storage semantics

ExcelExport4D separates visual formatting from stored value type.

This distinction is important because Excel may reinterpret values during import
or COM assignment. For example, long numeric-looking strings may become numbers
and appear in scientific notation.

### `NumberFormat`

`NumberFormat` controls how Excel displays the value.

It does not, by itself, guarantee that the value is stored as text or number.

### `StoreAsText`

`StoreAsText(True)` forces the value to be written as text, even if the source
field is numeric, date/time or numeric-looking text.

Examples:

- customer codes with leading zeros;
- apartment numbers;
- postal codes;
- phone numbers;
- long identifiers;
- compact date/time strings that must not become scientific notation.

When no explicit number format is provided, the core forces the effective format
to `@` for text storage.

### `StoreAsNumber`

`StoreAsNumber(True)` attempts to convert textual values to real Excel numbers.

The conversion order is:

1. `Int64`;
2. invariant floating-point;
3. current-locale floating-point fallback.

This makes invariant numeric text deterministic across machines while still
supporting legacy/localized textual numeric values as a fallback.

### Precedence

If both `StoreAsText(True)` and `StoreAsNumber(True)` apply to the same column,
`StoreAsText(True)` wins.

This prevents accidental conversion of values that must remain textual.

---

## 7. Sheet context

`BuildSheetContext` creates the backend-facing description of one sheet.

It resolves:

- final sheet name;
- exportable fields;
- effective styles per field;
- default date/time formats;
- memo wrapping behavior;
- explicit widths;
- auto-fit behavior;
- storage semantics;
- data mode vs fields mode.

```mermaid
flowchart TD
    Request[TSheetRequest] --> Fields[Collect exportable fields]
    Fields --> Styles[Resolve style per field]
    Styles --> Names[Normalize and deduplicate sheet name]
    Names --> Context[TSheetRenderContext]
    Context --> Backend[DoRenderSheet]
```

### Sheet-name normalization

Sheet names are normalized to Excel rules:

- empty names are replaced with a generated fallback;
- forbidden characters are replaced;
- names are truncated to 31 characters;
- duplicate names are deduplicated with numeric suffixes;
- a safety counter prevents theoretical infinite loops during deduplication.

Automatic deduplication is intentional. It lets simple exports work without
forcing the caller to handle every naming edge case.

---

## 8. Data mode

Data mode exports dataset records.

The backend receives:

- a title;
- header labels;
- field contexts;
- data rows.

### Dataset cursor preservation

When possible, the current dataset position is restored after export.

The implementation captures a bookmark before scanning and restores it in the
cleanup path. The bookmark is initialized defensively and freed when captured.

### Row counting

Backends need row counts for progress reporting. The COM backend also needs the
count to allocate the `VarArray`.

The implementation uses:

- `RecordCount` when the dataset is sequenced and `RecordCount >= 0`;
- manual scanning as fallback.

This keeps local datasets efficient while preserving compatibility with datasets
where `RecordCount` is not reliable.

---

## 9. Fields mode

Fields mode exports a lightweight field-structure sheet instead of records.

Fields mode still requires an active dataset. The exported structure is derived
from the current field set.

When `ModeFields(False)` is used, the generated sheet contains:

```text
FieldName
```

When `ModeFields(True)` is used, the generated sheet contains:

```text
FieldName
FieldType
FieldSize
DisplayName
```

This is intentionally a compact structural overview. It is not a complete schema
analysis tool and does not attempt to export every `TField` property.

---

## 10. COM backend

The COM backend renders through a locally installed Microsoft Excel instance.

```mermaid
sequenceDiagram
    autonumber
    participant Core as TExcelExportBase
    participant COM as TExcelExportCom
    participant Excel as Microsoft Excel
    participant Sheet as Worksheet

    Core->>COM: DoBeginExport
    COM->>Excel: CreateOleObject('Excel.Application')
    COM->>Excel: disable ScreenUpdating / EnableEvents
    COM->>Excel: switch Calculation to manual
    COM->>Excel: apply configured DisplayAlerts
    COM->>Excel: create workbook

    Core->>COM: DoRenderSheet(context)
    COM->>Sheet: acquire or create sheet
    COM->>COM: build 2D VarArray for batch write
    COM->>Sheet: pre-format StoreAsText columns as Text
    COM->>Sheet: Range.Value := VarArray
    COM->>Sheet: apply headers, formats, widths, borders, AutoFit

    Core->>COM: DoEndExport(success)
    alt SaveAs configured
        COM->>Excel: SaveAs .xlsx
        COM->>Excel: Quit / release references
    else ShowAfterExport
        COM->>Excel: Visible := True
        COM->>Excel: hand workbook to user
    else cleanup
        COM->>Excel: Close workbook / Quit
    end
```

### Important COM-specific behavior

- The backend uses late-bound `OleVariant` COM automation.
- It writes data using a batch `VarArray`, not cell-by-cell assignment.
- It pre-formats `StoreAsText` columns before `Range.Value` assignment to avoid
  Excel auto-converting numeric-looking text.
- Cleanup deliberately swallows COM cleanup exceptions when there is no useful
  recovery path and the priority is avoiding leaked Excel processes.
- If Microsoft Excel cannot be started, the backend raises a clearer backend
  error message.

---

## 11. OpenXML backend

The OpenXML backend generates `.xlsx` files without Microsoft Excel.

```mermaid
sequenceDiagram
    autonumber
    participant Core as TExcelExportBase
    participant Xlsx as TExcelExportXlsx
    participant Parts as XML parts
    participant Zip as System.Zip
    participant File as .xlsx file

    Core->>Xlsx: DoBeginExport
    Xlsx->>Xlsx: initialize style cache and buffers

    Core->>Xlsx: DoRenderSheet(context)
    Xlsx->>Parts: generate worksheet XML
    Xlsx->>Parts: collect sheet names and sheet XML

    Core->>Xlsx: DoEndExport(success)
    Xlsx->>Parts: build workbook.xml
    Xlsx->>Parts: build styles.xml
    Xlsx->>Parts: build relationships and content types
    Xlsx->>Zip: write package to temporary file
    Xlsx->>File: move temporary file to final .xlsx
```

### Important OpenXML-specific behavior

- `SaveAs(filename)` is required.
- There is no visible Excel instance.
- Values with `StoreAsText(True)` are emitted as inline strings.
- Values with `StoreAsNumber(True)` are converted before being emitted as numeric
  cells.
- Workbook parts are generated in memory before being written to the final ZIP
  package.
- The final file is written through a temporary package first, then moved into
  place after successful generation. If package writing or final replacement
  fails, the temporary file is removed when possible.
- XML escaping sanitizes invalid control characters to avoid producing
  unreadable workbooks.

### Memory boundary

The OpenXML backend is not a streaming writer in this version. It builds
worksheet XML strings in memory before packaging them.

This is appropriate for practical tabular exports, but not for extremely large
datasets that require constant-memory streaming.

---

## 12. File handling

`SaveAs` requires the `.xlsx` extension.

This avoids producing an OpenXML workbook with a legacy extension inconsistent
with its content, such as `.xls`.

For OpenXML, the backend writes a temporary `.xlsx` package and then moves it to
the final path after successful generation. On Windows, an overwrite-capable
system move is used to reduce the risk of losing the existing target file during
replacement.

---

## 13. Progress callback

Backends throttle progress notifications using the shared
`ExcelProgressNotifyStep` constant.

The callback receives:

```delphi
procedure(ACurrent, ATotal: Integer)
```

where:

- `ACurrent` is the number of records already processed;
- `ATotal` is the number of records expected for the sheet.

The callback is intended for UI progress bars, logs and diagnostics. It is not a
cancellation mechanism.

---

## 14. Field handling summary

The core gives each backend a resolved list of fields. Each field has:

- original `TField`;
- effective number format;
- effective alignment;
- wrap-text decision;
- effective width;
- auto-fit decision;
- storage semantics;
- original resolved style.

Backends then decide how to map that context to their own output model:

- COM maps it to Excel ranges, `NumberFormat`, `HorizontalAlignment`,
  `WrapText`, `ColumnWidth` and `AutoFit`.
- OpenXML maps it to XML cell types, `cellXfs`, number format IDs, inline
  strings and sheet column definitions.

---

## 15. Error and cleanup model

The core coordinates the lifecycle, but cleanup is backend-specific.

### Core guarantee

If the backend successfully starts, `DoEndExport` is called even when rendering
fails.

### Backend responsibility

If backend startup fails inside `DoBeginExport`, that backend must clean up any
partially allocated resources before re-raising the exception.

### COM cleanup

The COM backend releases workbook and Excel references through helper routines.
Cleanup exceptions are swallowed when escaping would create more harm than value
during an already failing cleanup path.

### OpenXML cleanup

The OpenXML backend closes the ZIP file, releases buffers and removes temporary
files when package writing or final replacement fails.

---

## 16. Extension points

A future backend can be created by inheriting from `TExcelExportBase` and
implementing:

```delphi
procedure DoBeginExport; override;
procedure DoRenderSheet(const AContext: TSheetRenderContext); override;
procedure DoEndExport(ASucceeded: Boolean); override;
```

The new backend receives the same resolved `TSheetRenderContext` as the COM and
OpenXML backends.

This means a future backend does not need to reimplement:

- field filtering;
- rule resolution;
- storage semantics;
- sheet-name normalization;
- progress callback storage;
- mode selection;
- validation shared by the core.

Possible future backends could include CSV, HTML table, ODS or a streaming
OpenXML backend. These are not part of the current version.

Template-driven generation is a possible future direction, but it is not part
of the current version. Its final design may become a separate layer or an
optional extension rather than a regular backend.

---

## 17. Practical interpretation

ExcelExport4D can be understood as four roles:

1. **Public API**  
   The fluent configuration surface used by application code.

2. **Core**  
   The deterministic contract layer: validation, rules, exclusions, sheet
   contexts and lifecycle orchestration.

3. **Backend**  
   The environment-specific renderer: COM or OpenXML.

4. **Output**  
   Either a visible Excel workbook, a saved Excel file through COM, or a
   generated `.xlsx` file through OpenXML.

If those four roles are clear, the rest of the mechanism becomes easier to
reason about.

---

## 18. Reading guidance

Use the diagrams in this order:

1. **Architectural map** — understand the major parts and ownership boundaries.
2. **Main export lifecycle** — follow a configured export from `Execute` to
   backend finalization.
3. **Rules and style resolution** — understand how field rules become effective
   backend instructions.
4. **Sheet context** — understand the handoff from core to backend.
5. **COM backend** — understand the Excel automation path.
6. **OpenXML backend** — understand the headless `.xlsx` generation path.
7. **Error and cleanup model** — understand which layer owns which cleanup
   responsibility.
8. **Extension points** — understand how a future backend would plug into the
   core.

---

*This document complements the README by describing the mechanism from the
inside. For project-level information, see [README.md](../README.md).*
