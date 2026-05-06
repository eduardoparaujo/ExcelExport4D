# ExcelExport4D — Practical Guide

**Version:** 1.0.0 — 2026-05-03

This guide shows how to use **ExcelExport4D** in Delphi applications to export `TDataSet` data to Excel, using either the **COM** backend or the **OpenXML** backend.

The focus of this document is practical usage: choosing the correct backend, configuring rules, excluding fields, controlling whether values are stored as text or numbers, generating multiple sheets, and avoiding common pitfalls.

For a project overview, see [README.md](../README.md).  
For internal architecture details, see [Architecture.md](Architecture.md).

---

## 1. What ExcelExport4D solves

In Delphi applications, it is common to deliver data to users in Excel format. This often ends up being implemented with:

- COM automation written directly inside forms;
- cell-by-cell writing;
- duplicated formatting code;
- technical fields exported by mistake, such as internal keys, audit fields, `RowVersion`, integration payloads or binary data;
- values such as customer codes, product codes, serial numbers or external identifiers being automatically converted by Excel;
- a dependency on Excel being installed even when the application only needs to generate a file.

**ExcelExport4D** organizes this scenario into a small and explicit mechanism:

- it receives a `TDataSet`;
- applies field exclusions;
- resolves formatting rules;
- decides how each value should be stored;
- hands the rendering work to a concrete backend: COM or OpenXML.

The goal is not to replace Excel or create a complete spreadsheet manipulation library. The goal is to export tabular data predictably.

---

## 2. What COM and OpenXML are

ExcelExport4D provides two backends. Before choosing between them, it is useful to understand what each one represents.

### COM

**COM** (*Component Object Model*) is a Windows technology that allows one application to control another application installed on the machine.

In the case of Excel, this means your Delphi application creates a real Microsoft Excel instance and sends commands to it: create a workbook, fill worksheets, apply formatting, save a file, or show the window to the user. ExcelExport4D organizes this process through a fluent API; the installed Excel application performs the final automation.

Practical consequences:

- Excel must be installed;
- the backend only makes sense on Windows;
- the installed Excel application creates, formats and saves the workbook, while ExcelExport4D coordinates the data, rules and export options;
- features such as AutoFit are executed by Excel;
- it is appropriate for interactive desktop workflows.

### OpenXML

**OpenXML** is the file format used by `.xlsx` files. In practice, a `.xlsx` file is a ZIP package containing internal XML files that describe the workbook, worksheets, cells, styles and relationships.

Generating a `.xlsx` through OpenXML means building that package directly, without opening or automating Excel.

Practical consequences:

- Excel is not required;
- it can be used in non-interactive scenarios;
- it is appropriate for saving, attaching, archiving or returning files;
- AutoFit must be estimated by the library itself;
- the file is generated directly by the application.

With these two concepts in mind, choosing the backend becomes clearer.

---

## 3. Choosing the backend

Both backends share the same fluent API, but they solve different problems.

### Use COM when

- the application runs on Windows;
- Microsoft Excel is installed;
- the user wants to see the workbook after export;
- Excel is a natural part of the workflow;
- the user will review, adjust, print or continue working with the workbook.

Class:

```delphi
TExcelExport.New
```

### Use OpenXML when

- the application only needs to generate a `.xlsx` file;
- Excel may not be installed;
- the file will be saved, attached, sent or archived;
- the process is non-interactive;
- the export runs in a service, scheduled routine, API or batch process.

Class:

```delphi
TExcelExportXlsx.New
```

Practical rule:

> If you only need a `.xlsx` file, start with OpenXML. Use COM when interaction with the installed Excel application is part of the workflow.

---

## 4. Installation

Add the `src` folder to your project’s **Search Path**.

For COM:

```delphi
uses
  ExcelExport4D;
```

For OpenXML:

```delphi
uses
  ExcelExport4D,
  ExcelExport4D.Xlsx;
```

On Windows, `ExcelExport4D` exposes `TExcelExport` as an alias for the COM backend.

On non-Windows platforms, the facade still exposes the core types and interfaces without pulling COM/OLE units. To generate `.xlsx` files, use `ExcelExport4D.Xlsx` and `TExcelExportXlsx.New`.

---

## 5. First examples

The following two examples show the minimal use of each backend.

### Open in Excel through COM

```delphi
TExcelExport.New
  .FromDataSet(FDMemTable1)
  .WithTitle('Customers')
  .Execute;
```

This example:

- uses the COM backend;
- creates a worksheet from the dataset;
- hands the workbook to Excel according to the backend’s default behavior.

### Generate a `.xlsx` file through OpenXML

```delphi
TExcelExportXlsx.New
  .FromDataSet(FDMemTable1)
  .WithTitle('Customers')
  .SaveAs('customers.xlsx')
  .Execute;
```

This example:

- does not require Excel to be installed;
- generates a `.xlsx` file at the specified path;
- does not open any Excel window.

The essential difference between the two is that OpenXML always needs `SaveAs(...)`, because it does not control a visible Excel instance.

---

## 6. Exporting with basic rules

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .WithTitle('Orders')
  .SaveAs('orders.xlsx')
  .HeaderBold(True)
  .HeaderAlignment(xhaCenter)
  .BorderBlock(True)
  .GlobalAutoFit(True)
  .Execute;
```

These options configure the general appearance:

- `HeaderBold(True)` makes the header row bold;
- `HeaderAlignment(xhaCenter)` centers the titles;
- `BorderBlock(True)` applies borders to the exported block;
- `GlobalAutoFit(True)` tries to automatically adjust columns.

Important difference:

- in COM, AutoFit is performed by Excel itself;
- in OpenXML, AutoFit is heuristic.

---

## 7. Rules by field type

Use type-based rules when several fields of the same type should follow the same pattern.

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .SaveAs('orders.xlsx')

  .RuleByFieldType(ftCurrency)
    .Alignment(xhaRight)
    .NumberFormat('#,##0.00')
    .AutoFit(True)
    .Done

  .RuleByFieldType(ftMemo)
    .Alignment(xhaLeft)
    .WrapText(True)
    .Width(45)
    .Done

  .Execute;
```

In this example:

- `ftCurrency` fields are right-aligned and formatted with two decimal places;
- `ftMemo` fields use word wrap and an explicit width.

---

## 8. Rules by field name

Use field-name rules when one specific column needs its own behavior.

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .SaveAs('orders.xlsx')

  .RuleByFieldName('CreatedAt')
    .Alignment(xhaCenter)
    .NumberFormat('yyyy-mm-dd hh:mm:ss')
    .AutoFit(True)
    .Done

  .Execute;
```

Field-name rules are more specific than type-based rules.

The resolution order is:

1. rules by `FieldType`;
2. rules by `FieldName`.

A field-name rule overrides only the attributes it explicitly defines. It does not automatically clear other attributes inherited from a field-type rule.

---

## 9. Column headers

In data export mode, the header of each Excel column uses the `DisplayLabel` of the corresponding `TField`.

Example:

```delphi
FDMemTable1.FieldByName('CustomerName').DisplayLabel := 'Customer';
FDMemTable1.FieldByName('CreatedAt').DisplayLabel := 'Created At';
```

In this case, the field is still named `CustomerName` in the dataset, but the exported Excel column appears as `Customer`.

If `DisplayLabel` is not configured, the usual `TField` behavior is to use the field name as the visual label.

Important: rules and exclusions still use the field name.

```delphi
.RuleByFieldName('CustomerName')
.ExcludeFieldName('InternalCode')
```

In other words:

- `DisplayLabel` controls the text displayed in the spreadsheet header;
- `FieldName` controls rules, exclusions and technical field identification.

---

## 10. Excluding fields

Exclusions are cumulative.

### Exclude by `Tag`

```delphi
.SkipTagged(-2)
```

Useful when the field itself already carries the mark that it should not be exported.

Example:

```delphi
FDMemTable1.FieldByName('InternalCode').Tag := -2;
```

Then:

```delphi
TExcelExportXlsx.New
  .FromDataSet(FDMemTable1)
  .SkipTagged(-2)
  .SaveAs('export.xlsx')
  .Execute;
```

### Exclude by name

```delphi
.ExcludeFieldNames(['DebugInfo', 'RowVersion'])
```

Use this when technical fields are known by name.

### Exclude by type

```delphi
.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
```

Use this to exclude types that usually do not make sense in a tabular spreadsheet.

A realistic example combines all three:

```delphi
.SkipTagged(-2)
.ExcludeFieldNames(['DebugInfo', 'RowVersion'])
.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
```

---

## 11. Storage semantics

This is one of the most important parts of ExcelExport4D.

Imagine a `CustomerCode` field with the value `00123`. If this value is sent to Excel without care, Excel may automatically convert it to the number `123`, removing the leading zeros.

This is the central point: in Excel, **visual appearance** and **storage type** are not the same thing.

A value may look like text but be stored as a number.  
A number may look formatted but be stored as a string.  
Codes with leading zeros may be automatically changed by Excel.

For that reason, ExcelExport4D separates three concepts:

- `NumberFormat(...)` — defines how the value is displayed;
- `StoreAsText(True)` — forces the value to be stored as text;
- `StoreAsNumber(True)` — attempts to convert and store the value as a number.

---

## 12. `NumberFormat(...)`

`NumberFormat` defines how Excel should display the value.

Common examples:

```delphi
.NumberFormat('#,##0.00')             // number with thousand separator and two decimals
.NumberFormat('0.00%')                // percentage with two decimals
.NumberFormat('yyyy-mm-dd')           // ISO date
.NumberFormat('dd/mm/yyyy')           // Brazilian date format
.NumberFormat('hh:mm:ss')             // time
.NumberFormat('yyyy-mm-dd hh:mm:ss')  // ISO date and time
```

`NumberFormat` is a formatting rule. It controls the visual presentation of the cell, not the storage decision. To control storage, use `StoreAsText` or `StoreAsNumber`.

Avoid currency symbols in generic examples unless the context requires them. For international documentation and demos, neutral formats such as `#,##0.00` reduce locale and font ambiguity.

---

## 13. `StoreAsText(True)`

Use `StoreAsText(True)` when the value must remain text, regardless of appearance.

Typical examples:

- customer codes;
- product codes;
- codes with leading zeros;
- postal codes;
- phone numbers;
- apartment numbers;
- serial numbers;
- external identifiers;
- long numeric values, such as barcodes;
- compact date/time strings that must not become numbers.

Example:

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryCustomers)
  .SaveAs('customers.xlsx')

  .RuleByFieldName('CustomerCode')
    .StoreAsText(True)
    .AutoFit(True)
    .Done

  .Execute;
```

If `StoreAsText(True)` is used without `NumberFormat(...)`, ExcelExport4D forces the text format `@`.

In the COM backend, columns marked with `StoreAsText` are pre-formatted as text before the bulk write, reducing the risk of automatic conversion by Excel.

---

## 14. `StoreAsNumber(True)`

Use `StoreAsNumber(True)` when the dataset stores a number as text and you want the spreadsheet to receive a real number when conversion is possible.

Example:

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .SaveAs('orders.xlsx')

  .RuleByFieldName('AmountAsText')
    .NumberFormat('#,##0.00')
    .StoreAsNumber(True)
    .AutoFit(True)
    .Done

  .Execute;
```

This is useful for:

- sums;
- numeric sorting;
- formulas;
- charts;
- manual totals in Excel.

Conversion tries, in this order: `Int64`, invariant numeric format, and finally the current regional settings as fallback.

---

## 15. Precedence between `StoreAsText` and `StoreAsNumber`

If both are configured for the same column, `StoreAsText(True)` wins.

This is intentional: preserving text is safer than accidentally converting an identifier into a number.

Example:

```delphi
.RuleByFieldName('CustomerCode')
  .StoreAsNumber(True)
  .StoreAsText(True)
  .Done
```

Result: the value will be exported as text.

---

## 16. Field types

The general rule is simple: numeric types become numbers, textual types become text, and temporal types become date/time values. Exceptions and details are listed below.

### Native handling

| Type | Handling |
|---|---|
| `ftBoolean` | Exported as configurable text. Default: `Yes` / `No`. |
| `ftDate` | Exported as an Excel date, default format `yyyy-mm-dd`. |
| `ftTime` | Exported as an Excel time, default format `hh:mm:ss`. |
| `ftDateTime` | Exported as an Excel date/time, default format `yyyy-mm-dd hh:mm:ss`. |
| `ftTimeStamp` | Exported as an Excel date/time, default format `yyyy-mm-dd hh:mm:ss`. |
| `ftSmallint`, `ftInteger`, `ftWord`, `ftLargeint`, `ftAutoInc`, `ftByte`, `ftShortint`, `ftLongWord` | Exported as numbers. |
| `ftFloat`, `ftBCD`, `ftFMTBcd` | Exported as numbers. |
| `ftCurrency` | Exported as a number. |
| `ftString`, `ftWideString` | Exported as text, unless `StoreAsNumber(True)` is used. |
| `ftMemo`, `ftWideMemo` | Exported as text. Commonly used with `WrapText(True)` and explicit width. |

### Recommended exclusions

| Type | Recommendation |
|---|---|
| `ftBlob` | Exclude with `ExcludeFieldTypes`. |
| `ftGraphic` | Exclude with `ExcludeFieldTypes`. |
| `ftStream` | Exclude with `ExcludeFieldTypes`. |

Example:

```delphi
.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
```

### Other types

Other types are exported using textual representation when the `TField` provides one.

For special fields such as GUID, JSON, XML, bytes or driver-specific types, validate the result in your project and apply field-name rules when needed.

---

## 17. Multi-sheet

You can create a workbook with multiple sheets.

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryPending)
  .WithTitle('Orders')
  .AddSheet('Closed', qryClosed)
  .AddSheet('Cancelled', qryCancelled)
  .SaveAs('orders.xlsx')
  .Execute;
```

`FromDataSet` defines the dataset of the first sheet. Each `AddSheet` call adds an extra sheet to the workbook.

Sheet names are normalized:

- maximum 31 characters;
- invalid characters are replaced;
- duplicate names receive an automatic suffix.

---

## 18. Fields mode

Besides record export, ExcelExport4D can export the basic field structure.

### Field names only

```delphi
TExcelExport.New
  .FromDataSet(qryOrders)
  .WithTitle('Order Fields')
  .ModeFields(False)
  .Execute;
```

### Field names with basic metadata

```delphi
TExcelExport.New
  .FromDataSet(qryOrders)
  .WithTitle('Order Fields')
  .ModeFields(True)
  .Execute;
```

With `ModeFields(True)`, the worksheet includes:

- `FieldName`;
- `FieldType`;
- `FieldSize`;
- `DisplayName`.

This mode is a compact field overview, not a full schema analysis.

---

## 19. Progress callback

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .SaveAs('orders.xlsx')
  .OnProgress(
    procedure(ACurrent, ATotal: Integer)
    begin
      ProgressBar.Max := ATotal;
      ProgressBar.Value := ACurrent;
    end)
  .Execute;
```

The callback receives:

- `ACurrent`: processed records;
- `ATotal`: expected total record count.

It is meant for UI, logs or diagnostics. It is not a cancellation mechanism.

### About threads

The callback runs on the same thread that called `Execute`.

If the export runs on the UI thread, updating `ProgressBar` directly as in the example works.

If the export runs in a separate thread, use `TThread.Synchronize` or `TThread.Queue` inside the callback before touching UI controls.

---

## 20. Saving files

`SaveAs(...)` requires a `.xlsx` extension.

```delphi
.SaveAs('orders.xlsx')
```

The library rejects other extensions to avoid generating an OpenXML workbook with an extension inconsistent with its content.

In the OpenXML backend, the package is first written to a temporary file and then moved to the final destination after success.

---

## 21. Performance and volume

The two backends have different performance profiles.

### COM

COM has a significant fixed cost:

- starting an Excel instance;
- establishing OLE communication;
- controlling workbook and worksheets;
- closing Excel or handing it to the user.

Batch writing through `VarArray` greatly reduces the cost compared to cell-by-cell writing, but the COM boundary still exists.

COM remains the best choice when the user needs to interact with Excel immediately after export, or when Excel's own visual behavior is part of the workflow.

### OpenXML

OpenXML does not start Excel. It generates XML and packages the `.xlsx` file directly.

When the goal is only to generate a file, OpenXML tends to be more appropriate and often more efficient, especially because it avoids Excel startup and COM communication.

Even so, the current OpenXML backend builds workbook parts in memory before writing the final file. It is not a constant-memory streaming writer.

Practical guidelines:

- prefer OpenXML when the application only needs to generate a `.xlsx` file;
- prefer OpenXML in server, scheduled, batch, API or container scenarios;
- prefer COM when the user needs to open and work with Excel immediately;
- prefer COM when you want features such as AutoFit to be executed by Excel itself.

These are practical guidelines, not performance guarantees. Measure in your own scenario before making final architectural decisions.

---

## 22. Recommended complete example

```delphi
procedure ExportOrders(const ADataSet: TDataSet; const AFileName: string);
begin
  TExcelExportXlsx.New
    .FromDataSet(ADataSet)
    .WithTitle('Orders')
    .SaveAs(AFileName)

    .SkipTagged(-2)
    .ExcludeFieldNames(['DebugInfo', 'RowVersion'])
    .ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])

    .BooleanText('Yes', 'No')
    .HeaderBold(True)
    .HeaderAlignment(xhaCenter)
    .BorderBlock(True)
    .GlobalAutoFit(True)

    .RuleByFieldType(ftCurrency)
      .Alignment(xhaRight)
      .NumberFormat('#,##0.00')
      .AutoFit(True)
      .Done

    .RuleByFieldType(ftMemo)
      .Alignment(xhaLeft)
      .WrapText(True)
      .Width(45)
      .Done

    .RuleByFieldName('CreatedAt')
      .Alignment(xhaCenter)
      .NumberFormat('yyyy-mm-dd hh:mm:ss')
      .AutoFit(True)
      .Done

    .RuleByFieldName('CustomerCode')
      .StoreAsText(True)
      .AutoFit(True)
      .Done

    .RuleByFieldName('AmountAsText')
      .NumberFormat('#,##0.00')
      .StoreAsNumber(True)
      .AutoFit(True)
      .Done

    .Execute;
end;
```

---

## 23. Common mistakes

### Using COM when you only need to generate a file

If the application only needs a `.xlsx`, prefer `TExcelExportXlsx`.

COM requires Excel to be installed and depends on the user’s local environment.

### Using `NumberFormat('@')` assuming it always forces text

`NumberFormat` is formatting. To guarantee text storage, use:

```delphi
.StoreAsText(True)
```

### Forgetting `SaveAs` in OpenXML

The OpenXML backend always needs a destination file.

```delphi
.SaveAs('export.xlsx')
```

### Exporting technical fields by mistake

In this guide, "technical fields" means fields that help the application work but should usually not appear in a spreadsheet delivered to the user, such as internal keys, audit fields, `RowVersion`, integration payloads, blobs, streams or system-only codes.

Use exclusions:

```delphi
.SkipTagged(-2)
.ExcludeFieldNames(['DebugInfo', 'RowVersion'])
.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
```

### Expecting features outside the scope

ExcelExport4D is not a complete Excel manipulation library. It does not read existing workbooks, use templates, generate charts or calculate formulas.

---

## 24. Limitations

This version is focused on tabular export.

It does not try to:

- read or edit existing `.xlsx` files;
- append to an existing workbook;
- use templates;
- generate charts;
- generate pivot tables;
- calculate formulas;
- create formulas automatically;
- apply conditional formatting;
- merge cells;
- manipulate images;
- create complex reports with multiple blocks per sheet;
- act as a streaming writer for extremely large datasets.

These boundaries are intentional. ExcelExport4D exists to export datasets to spreadsheets predictably, not to be a complete Excel manipulation library.

---

## 25. Next steps

After mastering the basic usage, see also:

- [README.md](../README.md) for the project overview;
- [Architecture.md](Architecture.md) for internal details;
- [examples/BasicDemo](../examples/BasicDemo) for manual validation and visual examples.

---

## 26. Practical summary

Use **COM** when the user needs to work with Excel immediately.

Use **OpenXML** when the application only needs to generate a `.xlsx` file.

Use type-based rules for general behavior.

Use field-name rules for specific exceptions.

Use `StoreAsText(True)` when preserving the textual value is more important than enabling calculation.

Use `StoreAsNumber(True)` when text represents a number and needs to behave as a number in Excel.

Use exclusions to prevent technical, internal or binary fields from entering the spreadsheet.

That is the core of ExcelExport4D.
