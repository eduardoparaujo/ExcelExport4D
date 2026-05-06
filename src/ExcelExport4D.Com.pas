// SPDX-License-Identifier: MIT
// Copyright (c) 2026 Eduardo P. Araujo
// https://github.com/eduardoparaujo/ExcelExport4D

{*
  Unit   : ExcelExport4D.Com
  Purpose: COM backend for ExcelExport4D. Drives a locally installed
           Microsoft Excel instance through OLE Automation and renders
           datasets using batch VarArray writes for practical performance.

  Part of the ExcelExport4D runtime library.

  Author        : Eduardo P. Araujo
  Created       : 2026-05-03
  Last modified : 2026-05-03
  Version       : 1.0.0

  Sections:
    1 - COM utility helpers
    2 - Backend factory and Excel constant mapping
    3 - Value conversion and storage semantics
    4 - Header, border, column formatting and auto-fit
    5 - Data-sheet rendering
    6 - Fields-mode rendering
    7 - Sheet acquisition
    8 - Backend lifecycle: begin, render and end

  Notes:
    - This backend is Windows-only and requires Microsoft Excel to be
      installed on the target machine.

    - The backend uses late-bound OleVariant COM automation and keeps Excel
      type-library constants local to avoid requiring generated Excel units.

    - The backend temporarily sets Excel's SheetsInNewWorkbook preference
      to 1 while creating the workbook, then restores the previous value
      during DoEndExport. This keeps generated workbooks predictable while
      minimizing changes to the user's Excel environment.

    - Data export is performed through a 2D VarArray and a single Range.Value
      assignment for the header and data block.

    - StoreAsText columns are pre-formatted as text before the bulk write.
      This prevents Excel from auto-converting long numeric-looking strings
      into numbers or scientific notation.

    - Cleanup paths deliberately swallow COM cleanup exceptions where there
      is no useful recovery action and the priority is releasing references
      and avoiding leaked Excel processes.

    - For headless generation without Excel installed, use
      ExcelExport4D.Xlsx instead.

  History:
    1.0.0 — 2026-05-03 — Initial public release candidate.
      • Added COM backend using Microsoft Excel automation.
      • Added batch VarArray rendering for data sheets.
      • Added fields-mode rendering with optional basic field metadata.
      • Added SaveAs support using Excel OpenXML workbook format.
      • Added hidden export, visible export and handoff-to-user behavior.
      • Added friendly error when Microsoft Excel cannot be started.
      • Added StoreAsText pre-write formatting to prevent Excel auto-conversion.
      • Added invariant-first numeric conversion for StoreAsNumber.
      • Added explicit cleanup guards for stale or unavailable COM references.
      • Added safer bookmark initialization and sequenced dataset row counting.
*}

unit ExcelExport4D.Com;

interface

uses
  System.Classes,
  System.Generics.Collections,
  System.SysUtils,
  System.Variants,
  Data.DB,
  ExcelExport4D.Core;

type
  /// <summary>
  ///   COM-based backend that drives a locally installed Microsoft Excel
  ///   instance. Windows-only. Requires Excel to be installed on the
  ///   target machine.
  /// </summary>
  /// <remarks>
  ///   For headless exports without Excel installed, use
  ///   TExcelExportXlsx (the OpenXML backend) instead.
  /// </remarks>
  TExcelExportCom = class(TExcelExportBase)
  strict private
    FExcelApp: OleVariant;
    FWorkbook: OleVariant;
    FSavedSheetsInNewWorkbook: Integer;
    FHasSavedSetting: Boolean;

    function ExcelAlignValue(AValue: TExcelHAlign): Integer;
    function TryConvertToNumeric(const AValue: string;
      out ANumericValue: Variant): Boolean;

    procedure ApplyHeaderStyle(const AWorksheet: OleVariant;
      AFieldCount: Integer);
    procedure ApplyBorders(const AWorksheet: OleVariant;
      ALastRow, ALastCol: Integer);
    procedure ApplyColumnFormatting(const AWorksheet: OleVariant;
      const AFields: TArray<TFieldContext>; ADataRowCount: Integer);
    procedure ApplyPreWriteTextFormatting(const AWorksheet: OleVariant;
      const AFields: TArray<TFieldContext>; ADataRowCount: Integer);
    procedure ApplyAutoFit(const AWorksheet: OleVariant;
      const AFields: TArray<TFieldContext>);

    function FieldValueForCell(AField: TField;
      const AFC: TFieldContext): Variant;

    procedure RenderDataSheet(const AContext: TSheetRenderContext;
      const AWorksheet: OleVariant);
    procedure RenderFieldsSheet(const AContext: TSheetRenderContext;
      const AWorksheet: OleVariant);

    function AcquireSheet(const AContext: TSheetRenderContext): OleVariant;

  protected
    procedure DoBeginExport; override;
    procedure DoRenderSheet(const AContext: TSheetRenderContext); override;
    procedure DoEndExport(ASucceeded: Boolean); override;

  public
    /// <summary>
    ///   Factory method. Returns a new IExcelExport bound to the COM
    ///   backend.
    /// </summary>
    class function New: IExcelExport;
  end;

implementation

uses
  ComObj,
  System.Math,
  System.TypInfo;

const
  // Excel COM enumerations - see the Microsoft Office Object Model reference:
  // https://learn.microsoft.com/office/vba/api/excel(constants)

  // Horizontal alignment - Excel.XlHAlign.
  xlHAlignGeneral = 1;
  xlHAlignLeft    = -4131;
  xlHAlignCenter  = -4108;
  xlHAlignRight   = -4152;

  // Border line styles, weights and color index.
  // Excel.XlLineStyle / Excel.XlBorderWeight / ColorIndex.
  xlContinuous      = 1;
  xlThin            = 2;
  xlColorIndexBlack = 1;

  // Calculation modes - Excel.XlCalculation.
  xlCalculationAutomatic = -4105;
  xlCalculationManual    = -4135;

  // File format - Excel.XlFileFormat.
  xlOpenXMLWorkbook = 51;

{ =================== }
{ == COM utilities == }
{ =================== }

procedure SafeVarClear(var AValue: OleVariant);
begin
  try
    if not VarIsEmpty(AValue) and not VarIsNull(AValue) then
      VarClear(AValue);
  except
    // VarClear can raise if the underlying COM object is already gone
    // (e.g. Excel was closed mid-export). Forcing Unassigned guarantees
    // the variable ends up in a safe, released state either way.
    AValue := Unassigned;
  end;
end;

procedure DetachExcelToUser(var AExcelApp, AWorkbook: OleVariant);
begin
  try
    if not VarIsEmpty(AExcelApp) and not VarIsNull(AExcelApp) then
    begin
      AExcelApp.Visible := True;
      AExcelApp.DisplayAlerts := True;
      AExcelApp.UserControl := True;
    end;
  except
    // Swallowed on purpose: we are handing Excel back to the user. If any of
    // these COM calls fail (Excel already closed by the user, reference gone
    // stale, etc.) there is nothing useful we can do - we must not let an
    // exception escape a cleanup path.
  end;

  SafeVarClear(AWorkbook);
  SafeVarClear(AExcelApp);
end;

procedure ShutdownExcel(var AExcelApp, AWorkbook: OleVariant);
begin
  try
    if not VarIsEmpty(AWorkbook) and not VarIsNull(AWorkbook) then
      AWorkbook.Close(False);
  except
    // Swallowed on purpose: shutdown path. Close(False) may fail if the
    // workbook is already gone, if a SaveAs partially failed, or if Excel
    // was killed externally. We still want to try to Quit the application
    // and release both references below.
  end;

  try
    if not VarIsEmpty(AExcelApp) and not VarIsNull(AExcelApp) then
    begin
      AExcelApp.DisplayAlerts := True;
      AExcelApp.Quit;
    end;
  except
    // Swallowed on purpose: shutdown path. Even if Quit fails we must reach
    // SafeVarClear below so the COM references are released and we do not
    // leak an Excel process when the caller is already on an error flow.
  end;

  SafeVarClear(AWorkbook);
  SafeVarClear(AExcelApp);
end;

{ ===================== }
{ == TExcelExportCom == }
{ ===================== }

class function TExcelExportCom.New: IExcelExport;
begin
  Result := TExcelExportCom.Create;
end;

function TExcelExportCom.ExcelAlignValue(AValue: TExcelHAlign): Integer;
begin
  case AValue of
    xhaLeft:   Result := xlHAlignLeft;
    xhaCenter: Result := xlHAlignCenter;
    xhaRight:  Result := xlHAlignRight;
  else
    Result := xlHAlignGeneral;
  end;
end;

function TExcelExportCom.TryConvertToNumeric(const AValue: string;
  out ANumericValue: Variant): Boolean;
var
  LText: string;
  LInt64: Int64;
  LFloat: Double;
begin
  Result := False;
  ANumericValue := Unassigned;
  LText := Trim(AValue);

  if LText = EmptyStr then
    Exit;

  if TryStrToInt64(LText, LInt64) then
  begin
    ANumericValue := LInt64;
    Exit(True);
  end;

  // Prefer invariant parsing first so StoreAsNumber behaves
  // consistently across machines. Locale parsing remains as a fallback
  // for legacy datasets that store numbers in the user's local format.
  if TryStrToFloat(LText, LFloat, TFormatSettings.Invariant) then
  begin
    ANumericValue := LFloat;
    Exit(True);
  end;

  if TryStrToFloat(LText, LFloat) then
  begin
    ANumericValue := LFloat;
    Exit(True);
  end;
end;

// Returns the value written into a VarArray cell.
// Receives the TFieldContext that already carries the resolved style coming
// from the core.
function TExcelExportCom.FieldValueForCell(AField: TField;
  const AFC: TFieldContext): Variant;
var
  LDateTime: TDateTime;
  LText: string;
  LNumeric: Variant;
begin
  Result := Null;

  if not Assigned(AField) or AField.IsNull then
    Exit;

  if AField.DataType = ftBoolean then
  begin
    if AField.AsBoolean then
      Result := FTrueText
    else
      Result := FFalseText;
    Exit;
  end;

  // Storage semantics override native type handling when requested.
  // The value is deliberately written as text even if the dataset field is
  // numeric, date/time or otherwise normally exportable as a native value.
  if AFC.StoreAsText then
  begin
    Result := AField.AsString;
    Exit;
  end;

  // Dates go as Double (Excel serial date) - native.
  if AField.DataType in [ftDate, ftTime, ftDateTime, ftTimeStamp] then
  begin
    LDateTime := AField.AsDateTime;
    if SameValue(LDateTime, EncodeDate(1899, 12, 30)) then
      Result := Null
    else
      Result := LDateTime;
    Exit;
  end;

  if AField.DataType in [ftSmallint, ftInteger, ftWord, ftLargeint, ftAutoInc,
                         ftByte, ftShortint, ftLongWord] then
  begin
    Result := AField.AsLargeInt;
    Exit;
  end;

  if AField.DataType in [ftFloat, ftBCD, ftFMTBcd] then
  begin
    Result := AField.AsFloat;
    Exit;
  end;

  if AField.DataType = ftCurrency then
  begin
    Result := AField.AsCurrency;
    Exit;
  end;

  if AField.DataType in [ftMemo, ftWideMemo] then
  begin
    LText := AField.AsString;
    if AFC.StoreAsNumber and TryConvertToNumeric(LText, LNumeric) then
      Exit(LNumeric);
    Result := LText;
    Exit;
  end;

  // Text by default.
  LText := AField.Text;

  if AFC.StoreAsNumber and TryConvertToNumeric(LText, LNumeric) then
    Exit(LNumeric);

  Result := LText;
end;

{ ======================================================= }
{ == Applying styles via COM (by column, keeps speed)  == }
{ ======================================================= }

procedure TExcelExportCom.ApplyHeaderStyle(const AWorksheet: OleVariant;
  AFieldCount: Integer);
var
  LLastCol: Integer;
  LRange: OleVariant;
begin
  if AFieldCount <= 0 then
    Exit;

  LLastCol := ExcelLayoutFirstCol + AFieldCount - 1;
  LRange := AWorksheet.Range[AWorksheet.Cells[ExcelLayoutHeaderRow, ExcelLayoutFirstCol],
                             AWorksheet.Cells[ExcelLayoutHeaderRow, LLastCol]];

  if FHeaderBold then
    LRange.Font.Bold := True;

  if FHeaderAlignment <> xhaDefault then
    LRange.HorizontalAlignment := ExcelAlignValue(FHeaderAlignment);
end;

procedure TExcelExportCom.ApplyBorders(const AWorksheet: OleVariant;
  ALastRow, ALastCol: Integer);
var
  LRange: OleVariant;
begin
  if not FBorderBlock then
    Exit;
  if (ALastRow < ExcelLayoutHeaderRow) or (ALastCol < ExcelLayoutFirstCol) then
    Exit;

  LRange := AWorksheet.Range[
    AWorksheet.Cells[ExcelLayoutHeaderRow, ExcelLayoutFirstCol],
    AWorksheet.Cells[ALastRow, ALastCol]
  ];

  LRange.Borders.LineStyle := xlContinuous;
  LRange.Borders.Weight := xlThin;
  LRange.Borders.ColorIndex := xlColorIndexBlack;
end;

procedure TExcelExportCom.ApplyPreWriteTextFormatting(const AWorksheet: OleVariant;
  const AFields: TArray<TFieldContext>; ADataRowCount: Integer);
var
  I: Integer;
  LColIndex: Integer;
  LFirstDataRow: Integer;
  LLastDataRow: Integer;
  LRange: OleVariant;
begin
  if ADataRowCount <= 0 then
    Exit;

  // Excel COM may auto-convert numeric-looking strings during a bulk
  // Range.Value assignment. StoreAsText must format the target cells as
  // text before values are written, otherwise values such as 20260410081512
  // may become numbers and show as scientific notation.
  LFirstDataRow := ExcelLayoutFirstDataRow;
  LLastDataRow := ExcelLayoutFirstDataRow + ADataRowCount - 1;

  for I := 0 to High(AFields) do
  begin
    if not AFields[I].StoreAsText then
      Continue;

    LColIndex := ExcelLayoutFirstCol + I;

    LRange := AWorksheet.Range[
      AWorksheet.Cells[LFirstDataRow, LColIndex],
      AWorksheet.Cells[LLastDataRow, LColIndex]
    ];

    LRange.NumberFormat := '@';
  end;
end;

procedure TExcelExportCom.ApplyColumnFormatting(const AWorksheet: OleVariant;
  const AFields: TArray<TFieldContext>; ADataRowCount: Integer);
var
  I: Integer;
  LColIndex: Integer;
  LFirstDataRow: Integer;
  LLastDataRow: Integer;
  LRange: OleVariant;
  LFC: TFieldContext;
begin
  if ADataRowCount <= 0 then
    Exit;

  LFirstDataRow := ExcelLayoutFirstDataRow;
  LLastDataRow := ExcelLayoutFirstDataRow + ADataRowCount - 1;

  for I := 0 to High(AFields) do
  begin
    LFC := AFields[I];
    LColIndex := ExcelLayoutFirstCol + I;

    LRange := AWorksheet.Range[
      AWorksheet.Cells[LFirstDataRow, LColIndex],
      AWorksheet.Cells[LLastDataRow, LColIndex]
    ];

    if LFC.StoreAsText then
      LRange.NumberFormat := '@'
    else if LFC.EffectiveNumberFormat <> EmptyStr then
      LRange.NumberFormat := LFC.EffectiveNumberFormat;

    if LFC.EffectiveAlignment <> xhaDefault then
      LRange.HorizontalAlignment := ExcelAlignValue(LFC.EffectiveAlignment);

    if LFC.EffectiveWrapText then
      LRange.WrapText := True;
  end;
end;

procedure TExcelExportCom.ApplyAutoFit(const AWorksheet: OleVariant;
  const AFields: TArray<TFieldContext>);
var
  I: Integer;
  LCol: Integer;
  LFC: TFieldContext;
begin
  LCol := ExcelLayoutFirstCol;

  for I := 0 to High(AFields) do
  begin
    LFC := AFields[I];

    if LFC.EffectiveAutoFit then
      AWorksheet.Columns[LCol].AutoFit;

    if LFC.HasExplicitWidth then
      AWorksheet.Columns[LCol].ColumnWidth := LFC.Style.Width;

    Inc(LCol);
  end;

  AWorksheet.Rows.AutoFit;
end;

function CountDataSetRows(ADataSet: TDataSet): Integer;
begin
  if Assigned(ADataSet) and ADataSet.IsSequenced then
  begin
    Result := ADataSet.RecordCount;
    if Result >= 0 then
      Exit;
  end;

  Result := 0;
  ADataSet.First;
  while not ADataSet.Eof do
  begin
    Inc(Result);
    ADataSet.Next;
  end;
end;

{ =========================== }
{ == Rendering a datasheet == }
{ =========================== }

(*
  Renders a single data sheet by counting rows, allocating a 2D VarArray
  containing both the header and the data, and committing it to Excel
  with a single Range.Value assignment.

  Strategy
  - Disable controls on the dataset and capture the current bookmark so
    the caller's cursor position can be restored at the end.
  - Count rows using RecordCount when the dataset is sequenced and reports
    a usable count; otherwise walk the dataset as fallback so the VarArray
    can be sized exactly.
  - Walk the dataset again, filling the VarArray cell by
    cell, throttling progress notifications.
  - Pre-format StoreAsText columns as text BEFORE the bulk assignment,
    otherwise Excel auto-conversion would corrupt long numeric strings.
  - Commit the VarArray with a single Range.Value, then apply header
    style, column formatting, auto-fit and borders.

  Outcomes
  - Success: the worksheet contains the title (when set), the header
    row, and one row per dataset record. The dataset cursor is restored
    to its original position.
  - Empty or unassigned dataset: an exception is raised before any
    write happens.

  Invariants
  - DisableControls/EnableControls are always paired.
  - The bookmark, when captured, is always freed in the finally block.
*)
procedure TExcelExportCom.RenderDataSheet(const AContext: TSheetRenderContext;
  const AWorksheet: OleVariant);
var
  LData: Variant;
  LRange: OleVariant;
  LRowCount: Integer;
  LColCount: Integer;
  LRowIndex: Integer;
  LTotalRows: Integer;
  LLastNotify: Integer;
  LBookmark: TBookmark;
  LHasBookmark: Boolean;
  LDataSet: TDataSet;
  I: Integer;
begin
  LDataSet := AContext.DataSet;

  if not Assigned(LDataSet) then
    raise Exception.Create('DataSet not assigned.');
  if LDataSet.IsEmpty then
    raise Exception.Create('There is no record to export.');

  LColCount := Length(AContext.Fields);
  if LColCount = 0 then
    raise Exception.Create('No exportable fields.');

  LBookmark := nil;

  LDataSet.DisableControls;
  try
    // The core has already validated the data-mode dataset contract.
    // Capture a bookmark so the caller's current position can be restored
    // after the counting and rendering scans.
    LHasBookmark := not LDataSet.IsEmpty;
    if LHasBookmark then
      LBookmark := LDataSet.GetBookmark;
    try
      // Title.
      if AContext.Title <> EmptyStr then
      begin
        AWorksheet.Cells[ExcelLayoutTitleRow, ExcelLayoutFirstCol] := AContext.Title;
        AWorksheet.Cells[ExcelLayoutTitleRow, ExcelLayoutFirstCol].Font.Bold := True;
        AWorksheet.Cells[ExcelLayoutTitleRow, ExcelLayoutFirstCol].HorizontalAlignment :=
          ExcelAlignValue(xhaCenter);
      end;

      // Count rows (used to size the VarArray and for progress callbacks).
      // For sequenced datasets, RecordCount avoids a full counting pass.
      // Other datasets fall back to a manual scan.
      LTotalRows := CountDataSetRows(LDataSet);

      // 2D VarArray: row 0 = header; rows 1..N = data.
      LRowCount := LTotalRows + 1;
      LData := VarArrayCreate([0, LRowCount - 1, 0, LColCount - 1], varVariant);

      // Header.
      for I := 0 to Pred(LColCount) do
        LData[0, I] := AContext.Fields[I].Field.DisplayLabel;

      // Data.
      LRowIndex := 1;
      LLastNotify := 0;
      LDataSet.First;
      while not LDataSet.Eof do
      begin
        for I := 0 to Pred(LColCount) do
          LData[LRowIndex, I] :=
            FieldValueForCell(AContext.Fields[I].Field, AContext.Fields[I]);

        if Assigned(FProgress) and
           ((LRowIndex - LLastNotify >= ExcelProgressNotifyStep) or (LRowIndex = LTotalRows)) then
        begin
          ReportProgress(LRowIndex, LTotalRows);
          LLastNotify := LRowIndex;
        end;

        Inc(LRowIndex);
        LDataSet.Next;
      end;

      // Block write: a single COM call for both header and data.
      LRange := AWorksheet.Range[
        AWorksheet.Cells[ExcelLayoutHeaderRow, ExcelLayoutFirstCol],
        AWorksheet.Cells[ExcelLayoutHeaderRow + LRowCount - 1,
                         ExcelLayoutFirstCol + LColCount - 1]
      ];

      ApplyPreWriteTextFormatting(AWorksheet, AContext.Fields, LRowCount - 1);
      LRange.Value := LData;

      // Styles.
      ApplyHeaderStyle(AWorksheet, LColCount);
      ApplyColumnFormatting(AWorksheet, AContext.Fields, LRowCount - 1);
      ApplyAutoFit(AWorksheet, AContext.Fields);
      ApplyBorders(AWorksheet, ExcelLayoutHeaderRow + LRowCount - 1,
        ExcelLayoutFirstCol + LColCount - 1);
    finally
      if LHasBookmark then
      begin
        if LDataSet.BookmarkValid(LBookmark) then
          LDataSet.GotoBookmark(LBookmark);
        LDataSet.FreeBookmark(LBookmark);
      end;
    end;
  finally
    LDataSet.EnableControls;
  end;
end;

{ ================================================================= }
{ == Rendering the "fields" mode (field names or basic metadata) == }
{ ================================================================= }

procedure TExcelExportCom.RenderFieldsSheet(const AContext: TSheetRenderContext;
  const AWorksheet: OleVariant);
var
  LData: Variant;
  LRange: OleVariant;
  LColCount: Integer;
  LRowCount: Integer;
  I: Integer;
  LField: TField;
  LLastCol: Integer;
begin
  if not Assigned(AContext.DataSet) then
    raise Exception.Create('DataSet not assigned.');

  if AContext.Title <> EmptyStr then
  begin
    AWorksheet.Cells[ExcelLayoutTitleRow, ExcelLayoutFirstCol] := AContext.Title;
    AWorksheet.Cells[ExcelLayoutTitleRow, ExcelLayoutFirstCol].Font.Bold := True;
    AWorksheet.Cells[ExcelLayoutTitleRow, ExcelLayoutFirstCol].HorizontalAlignment :=
      ExcelAlignValue(xhaCenter);
  end;

  if AContext.IncludeBasicFieldMetadata then
    // The historical flag name suggests "all metadata", but the current
    // built-in export is intentionally compact: FieldName, FieldType,
    // FieldSize and DisplayName.
    LColCount := 4
  else
    LColCount := 1;

  LRowCount := Length(AContext.Fields) + 1;
  LLastCol := ExcelLayoutFirstCol + LColCount - 1;

  LData := VarArrayCreate([0, LRowCount - 1, 0, LColCount - 1], varVariant);

  // Header.
  LData[0, 0] := 'FieldName';
  if AContext.IncludeBasicFieldMetadata then
  begin
    LData[0, 1] := 'FieldType';
    LData[0, 2] := 'FieldSize';
    LData[0, 3] := 'DisplayName';
  end;

  for I := 0 to High(AContext.Fields) do
  begin
    LField := AContext.Fields[I].Field;
    LData[I + 1, 0] := LField.FieldName;

    if AContext.IncludeBasicFieldMetadata then
    begin
      LData[I + 1, 1] := GetEnumName(TypeInfo(TFieldType), Ord(LField.DataType));
      LData[I + 1, 2] := LField.Size;
      LData[I + 1, 3] := LField.DisplayLabel;
    end;
  end;

  LRange := AWorksheet.Range[
    AWorksheet.Cells[ExcelLayoutHeaderRow, ExcelLayoutFirstCol],
    AWorksheet.Cells[ExcelLayoutHeaderRow + LRowCount - 1, LLastCol]
  ];
  LRange.Value := LData;

  ApplyHeaderStyle(AWorksheet, LColCount);

  if FGlobalAutoFit then
    for I := ExcelLayoutFirstCol to LLastCol do
      AWorksheet.Columns[I].AutoFit;

  ApplyBorders(AWorksheet, ExcelLayoutHeaderRow + LRowCount - 1, LLastCol);
end;

{ ===================================== }
{ == Sheet acquisition and ordering  == }
{ ===================================== }

function TExcelExportCom.AcquireSheet(
  const AContext: TSheetRenderContext): OleVariant;
var
  LNewSheet: OleVariant;
  LLastSheet: OleVariant;
begin
  if AContext.SheetIndex = 0 then
    Result := FWorkbook.Sheets[1]
  else
  begin
    LNewSheet := FWorkbook.Sheets.Add;
    try
      if LNewSheet.Index < FWorkbook.Sheets.Count then
      begin
        LLastSheet := FWorkbook.Sheets[FWorkbook.Sheets.Count];
        LNewSheet.Move(EmptyParam, LLastSheet);
      end;
    except
      // Moving the new sheet to the end is a nice-to-have, not a
      // correctness requirement. If Move fails for some Excel version or
      // workbook configuration, we keep the sheet at whatever position
      // Sheets.Add placed it and carry on.
    end;
    Result := LNewSheet;
  end;

  try
    Result.Name := AContext.SheetName;
  except
    // The sheet name already passed through the core sanitizer and
    // uniqueness resolver. If Excel still rejects it for any reason,
    // keep the default generated name instead of failing the export.
  end;
end;

{ ============================================== }
{ == Backend lifecycle: begin, render and end == }
{ ============================================== }

(*
  Initializes the COM backend by creating an Excel.Application instance,
  preparing a single-sheet workbook and disabling everything that slows
  bulk writes down.

  Strategy
  - Create the Excel.Application via CreateOleObject. A descriptive
    error is raised if Excel is not installed.
  - Apply Visible/DisplayAlerts based on the configured options.
  - Disable ScreenUpdating, EnableEvents and switch Calculation to
    manual to maximize bulk-write throughput.
  - Save and override SheetsInNewWorkbook so the new workbook starts
    with exactly one sheet (defensive against installs configured with
    three default sheets).
  - Sweep any extra sheets the install may still create, stopping if
    Excel refuses to delete one (avoids an infinite loop).

  Outcomes
  - Success: FExcelApp and FWorkbook are valid, the workbook has a
    single empty sheet, and Excel is in fast-write mode.
  - Failure: any partially created Excel state is shut down via
    ShutdownExcel and the original exception is re-raised.

  Invariants
  - On exception, no Excel process is left running.
  - FHasSavedSetting is True only when SheetsInNewWorkbook was
    successfully read; DoEndExport will only restore it in that case.
*)
procedure TExcelExportCom.DoBeginExport;
begin
  FExcelApp := Unassigned;
  FWorkbook := Unassigned;
  FHasSavedSetting := False;
  FSavedSheetsInNewWorkbook := 1;

  try
    try
      FExcelApp := CreateOleObject('Excel.Application');
    except
      on E: Exception do
        raise Exception.CreateFmt(
          'Microsoft Excel could not be started. The COM backend requires ' +
          'Windows and Microsoft Excel installed. Original error: %s',
          [E.Message]);
    end;

    FExcelApp.Visible := FStartVisible and (FSaveAsFileName = EmptyStr);
    FExcelApp.DisplayAlerts := FDisplayAlerts;

    // Disable everything that can be disabled during writing.
    FExcelApp.ScreenUpdating := False;
    FExcelApp.EnableEvents := False;
    try
      FExcelApp.Calculation := xlCalculationManual;
    except
      // Calculation is only settable when a workbook is open. Some Excel
      // versions raise here when no workbook exists yet. Not critical - if
      // the setting does not stick we just lose a bit of speed.
    end;

    // Start with a workbook that has a single sheet (defensive against
    // environments configured with 3 default sheets).
    try
      FSavedSheetsInNewWorkbook := FExcelApp.SheetsInNewWorkbook;
      FHasSavedSetting := True;
      FExcelApp.SheetsInNewWorkbook := 1;
    except
      // Reading or writing SheetsInNewWorkbook is harmless if it fails - we
      // just fall back to whatever default the Excel install uses. The sweep
      // below will still delete extra sheets so the workbook ends up with a
      // single sheet either way.
    end;

    FWorkbook := FExcelApp.Workbooks.Add;

    // Extra sweep in case more than one sheet came in anyway.
    while FWorkbook.Sheets.Count > 1 do
    begin
      try
        FWorkbook.Sheets[FWorkbook.Sheets.Count].Delete;
      except
        // If Excel refuses to delete the last extra sheet (protected, locked,
        // etc.) stop trying - an infinite loop here would hang the export.
        Break;
      end;
    end;
  except
    // DoBeginExport is outside the core cleanup contract until it returns
    // successfully. If Excel was partially created, clean it here before
    // re-raising the original error.
    ShutdownExcel(FExcelApp, FWorkbook);
    raise;
  end;
end;

procedure TExcelExportCom.DoRenderSheet(const AContext: TSheetRenderContext);
var
  LWorksheet: OleVariant;
begin
  LWorksheet := AcquireSheet(AContext);
  try
    if AContext.IsFieldsMode then
      RenderFieldsSheet(AContext, LWorksheet)
    else
      RenderDataSheet(AContext, LWorksheet);
  finally
    SafeVarClear(LWorksheet);
  end;
end;

(*
  Finalizes the COM export: restores Excel's runtime configuration to
  sane values, persists the workbook (or hands it back to the user)
  and releases COM references.

  Strategy
  - Always restore SheetsInNewWorkbook (when previously captured),
    Calculation, EnableEvents and ScreenUpdating, regardless of
    success - the user's Excel install must be left in the same state
    we found it.
  - On success: activate the first sheet for a friendly UX, run SaveAs
    when a file name was provided, and either hand Excel back to the
    user (DetachExcelToUser) or shut it down (ShutdownExcel).
  - On failure: skip SaveAs and always shut Excel down to avoid
    leaking processes.

  Outcomes
  - LBackToUser is True only when ASucceeded, ShowAfterExport is on,
    ForceQuitAtEnd is off and no SaveAs was requested. Only in that
    case is Excel handed back to the user.
  - In every other case Excel is shut down via ShutdownExcel.

  Invariants
  - The COM references are always released by the time this method
    returns, either through DetachExcelToUser or ShutdownExcel.
  - Each restore call is wrapped in its own try/except so a failure
    in one step does not skip the next.
*)
procedure TExcelExportCom.DoEndExport(ASucceeded: Boolean);
var
  LDetachedToUser: Boolean;
  LBackToUser: Boolean;
begin
  if VarIsEmpty(FExcelApp) or VarIsNull(FExcelApp) then
  begin
    SafeVarClear(FWorkbook);
    SafeVarClear(FExcelApp);
    Exit;
  end;

  LDetachedToUser := False;
  LBackToUser := ASucceeded and FShowAfterExport and (not FForceQuitAtEnd)
                 and (FSaveAsFileName = EmptyStr);

  try
    // Restore the original application configuration first so Excel is left
    // in a sane state regardless of success or failure.
    if FHasSavedSetting then
    begin
      try
        FExcelApp.SheetsInNewWorkbook := FSavedSheetsInNewWorkbook;
      except
        // Best-effort restore of the user's Excel preference. Safe to
        // ignore if Excel rejects the write at this point.
      end;
    end;

    try
      FExcelApp.Calculation := xlCalculationAutomatic;
    except
      // Best-effort restore.
    end;
    try
      FExcelApp.EnableEvents := True;
    except
      // Best-effort restore.
    end;
    try
      FExcelApp.ScreenUpdating := True;
    except
      // Best-effort restore.
    end;

    if ASucceeded then
    begin
      // Activate the first sheet.
      if FSheets.Count > 0 then
      begin
        try
          FWorkbook.Sheets[1].Activate;
        except
          // Cosmetic - we want the user to land on the first sheet
          // when the workbook opens. If Activate fails we keep whatever
          // sheet Excel selects by default.
        end;
      end;

      // SaveAs when requested.
      if FSaveAsFileName <> EmptyStr then
        FWorkbook.SaveAs(FSaveAsFileName, xlOpenXMLWorkbook);

      if LBackToUser then
      begin
        DetachExcelToUser(FExcelApp, FWorkbook);
        LDetachedToUser := True;
      end;
    end;
  finally
    if not LDetachedToUser then
      ShutdownExcel(FExcelApp, FWorkbook);
  end;
end;

end.

