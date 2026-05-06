// SPDX-License-Identifier: MIT
// Copyright (c) 2026 Eduardo P. Araujo
// https://github.com/eduardoparaujo/ExcelExport4D

{*
  Unit   : ExcelExport4D.BasicDemo.Main
  Purpose: FMX demo form and manual validation surface for ExcelExport4D.
           Demonstrates the public API through practical scenarios:
           COM export, OpenXML export, SaveAs, multi-sheet workbooks,
           fields-mode export, basic metadata export, rule-based formatting,
           exclusion rules, storage semantics and progress callbacks.

  Part of the ExcelExport4D demo application; not part of the runtime
  library.

  Author        : Eduardo P. Araujo
  Created       : 2026-05-03
  Last modified : 2026-05-03
  Version       : 1.0.0

  Sections:
    1 - UI construction and sample data loading
    2 - Button handlers
    3 - COM export scenarios
    4 - OpenXML export scenarios
    5 - Fields-mode export scenarios
    6 - Shared formatting rules
    7 - Progress and UI state
    8 - Preview grid helpers

  Notes:
    - COM scenarios require Windows and Microsoft Excel installed. The demo
      checks Excel availability before running COM exports and guides the
      user to OpenXML when Excel is unavailable.

    - OpenXML scenarios remain available without Microsoft Excel installed.

    - The demo intentionally includes storage-semantics examples:
      StoreAsText preserves long numeric-looking strings and leading zeros;
      StoreAsNumber converts numeric text into real Excel numbers.

    - The preview grid follows the same exclusion policy used by the export
      examples so displayed fields match exported fields.

    - Currency/amount examples intentionally avoid locale-specific currency
      symbols such as yen signs. The demo uses neutral numeric formats to
      reduce locale and font ambiguity across machines.

  History:
    1.0.0 — 2026-05-03 — Initial public demo release.
      • Added side-by-side COM and OpenXML export scenarios.
      • Added SaveAs and visible Excel handoff examples.
      • Added multi-sheet examples for both backends.
      • Added fields-mode export with optional basic field metadata.
      • Added shared rule configuration covering alignment, number format,
        wrap text, auto-fit, width, boolean text and borders.
      • Added StoreAsText and StoreAsNumber demonstration fields.
      • Added export exclusion examples by Tag, field name and field type.
      • Added progress callback and UI state handling.
      • Added cross-platform behavior: COM buttons are disabled outside
        Windows while OpenXML remains available.
*}

unit ExcelExport4D.BasicDemo.Main;

interface

uses
  System.Classes,
  System.Math,
  System.SysUtils,
  System.Types,
  System.UITypes,
  System.Variants,
  Data.DB,
  FireDAC.Comp.Client,
  FMX.Controls,
  FMX.Controls.Presentation,
  FMX.Dialogs,
  FMX.Forms,
  FMX.Graphics,
  FMX.Grid,
  FMX.Grid.Style,
  FMX.Layouts,
  FMX.StdCtrls,
  FMX.Types,
  ExcelExport4D,
  ExcelExport4D.Xlsx;

type
  TFormMain = class(TForm)
  private
    // UI components.
    FTopBar: TToolBar;
    FBottomBar: TToolBar;

    FBtnReload: TButton;
    FBtnLoadBulkData: TButton;
    FBtnExportData: TButton;
    FBtnExportSaveAs: TButton;
    FBtnExportSaveAsOpenXml: TButton;
    FBtnExportMultiSheet: TButton;
    FBtnExportMultiSheetOpenXml: TButton;
    FBtnExportFields: TButton;
    FBtnExportFieldsOpenXml: TButton;
    FBtnClose: TButton;

    FChkBasicMetadata: TCheckBox;

    FLblInfo: TLabel;
    FLblProgress: TLabel;
    FProgressBar: TProgressBar;

    FSaveDialog: TSaveDialog;

    FGrid: TStringGrid;

    // Data.
    FDataSource: TDataSource;
    FMemTable: TFDMemTable;

    // UI construction and data preparation.
    procedure BuildLayout;
    procedure BuildData;
    procedure ReloadData;
    procedure LoadBulkData(ARecordCount: Integer);
    procedure LoadGrid;
    procedure UpdateInfo(const ALastAction: string = '');

    // Button handlers.
    procedure BtnReloadClick(Sender: TObject);
    procedure BtnLoadBulkDataClick(Sender: TObject);
    procedure BtnExportDataClick(Sender: TObject);
    procedure BtnExportSaveAsClick(Sender: TObject);
    procedure BtnExportSaveAsOpenXmlClick(Sender: TObject);
    procedure BtnExportMultiSheetClick(Sender: TObject);
    procedure BtnExportMultiSheetOpenXmlClick(Sender: TObject);
    procedure BtnExportFieldsClick(Sender: TObject);
    procedure BtnExportFieldsOpenXmlClick(Sender: TObject);
    procedure BtnCloseClick(Sender: TObject);

    // Export actions.
    function CanUseComBackend(out AMessage: string): Boolean;
    procedure ShowComBackendUnavailable(const AMessage: string);
    procedure ExportData;
    procedure ExportDataToFile;
    procedure ExportDataToOpenXmlFile;
    procedure ExportMultiSheet;
    procedure ExportMultiSheetOpenXml;
    procedure ExportFields(AIncludeBasicMetadata: Boolean);
    procedure ExportFieldsOpenXml(AIncludeBasicMetadata: Boolean);

    // Applies all the rules and settings shared by every data export in the
    // demo. Centralising them here avoids duplication across the visible,
    // SaveAs and multi-sheet scenarios.
    procedure ApplyCommonFormatting(AExport: IExcelExport);

    // Progress and UI state.
    procedure HandleExportProgress(ACurrent, ATotal: Integer);
    procedure SetButtonsEnabled(AValue: Boolean);

    // Preview grid helpers.
    function ShouldShowField(AField: TField): Boolean;
    function VisibleFieldCount: Integer;
    function FieldToText(AField: TField): string;
    function SuggestedColumnWidth(AField: TField): Single;
  public
    constructor Create(AOwner: TComponent); override;
    destructor Destroy; override;
  end;

var
  FormMain: TFormMain;

implementation

uses
  ExcelExport4D.BasicDemo.Data
  {$IFDEF MSWINDOWS}
  , ComObj
  {$ENDIF}
  ;

{$R *.fmx}

const
  BulkDemoRecordCount = 1000;

constructor TFormMain.Create(AOwner: TComponent);
begin
  inherited Create(AOwner);

  Caption := 'ExcelExport4D - FMX Demo';
  Width := 1420;
  Height := 760;
  Position := TFormPosition.ScreenCenter;

  BuildLayout;
  BuildData;
  ReloadData;
end;

destructor TFormMain.Destroy;
begin
  if Assigned(FDataSource) then
    FDataSource.DataSet := nil;
  inherited;
end;

{ ========================================== }
{ == UI construction and data preparation == }
{ ========================================== }

procedure TFormMain.BuildLayout;
begin
  FTopBar := TToolBar.Create(Self);
  FTopBar.Parent := Self;
  FTopBar.Align := TAlignLayout.Top;
  FTopBar.Height := 56;

  FBtnReload := TButton.Create(Self);
  FBtnReload.Parent := FTopBar;
  FBtnReload.SetBounds(12, 10, 105, 34);
  FBtnReload.Text := 'Reload Data';
  FBtnReload.OnClick := BtnReloadClick;

  FBtnLoadBulkData := TButton.Create(Self);
  FBtnLoadBulkData.Parent := FTopBar;
  FBtnLoadBulkData.SetBounds(124, 10, 135, 34);
  FBtnLoadBulkData.Text := 'Load 1,000 Rows';
  FBtnLoadBulkData.OnClick := BtnLoadBulkDataClick;

  // Data.
  FBtnExportData := TButton.Create(Self);
  FBtnExportData.Parent := FTopBar;
  FBtnExportData.SetBounds(269, 10, 110, 34);
  FBtnExportData.Text := 'Export Data';
  FBtnExportData.OnClick := BtnExportDataClick;
  {$IFNDEF MSWINDOWS}
  FBtnExportData.Enabled := False;
  {$ENDIF}

  FBtnExportSaveAs := TButton.Create(Self);
  FBtnExportSaveAs.Parent := FTopBar;
  FBtnExportSaveAs.SetBounds(389, 10, 125, 34);
  FBtnExportSaveAs.Text := 'Save As (COM)';
  FBtnExportSaveAs.OnClick := BtnExportSaveAsClick;
  {$IFNDEF MSWINDOWS}
  FBtnExportSaveAs.Enabled := False;
  {$ENDIF}

  FBtnExportSaveAsOpenXml := TButton.Create(Self);
  FBtnExportSaveAsOpenXml.Parent := FTopBar;
  FBtnExportSaveAsOpenXml.SetBounds(524, 10, 145, 34);
  FBtnExportSaveAsOpenXml.Text := 'Save As (OpenXML)';
  FBtnExportSaveAsOpenXml.OnClick := BtnExportSaveAsOpenXmlClick;

  // Multi-sheet.
  FBtnExportMultiSheet := TButton.Create(Self);
  FBtnExportMultiSheet.Parent := FTopBar;
  FBtnExportMultiSheet.SetBounds(679, 10, 140, 34);
  FBtnExportMultiSheet.Text := 'Multi-Sheet (COM)';
  FBtnExportMultiSheet.OnClick := BtnExportMultiSheetClick;
  {$IFNDEF MSWINDOWS}
  FBtnExportMultiSheet.Enabled := False;
  {$ENDIF}

  FBtnExportMultiSheetOpenXml := TButton.Create(Self);
  FBtnExportMultiSheetOpenXml.Parent := FTopBar;
  FBtnExportMultiSheetOpenXml.SetBounds(829, 10, 165, 34);
  FBtnExportMultiSheetOpenXml.Text := 'Multi-Sheet (OpenXML)';
  FBtnExportMultiSheetOpenXml.OnClick := BtnExportMultiSheetOpenXmlClick;

  // Structure (fields).
  FBtnExportFields := TButton.Create(Self);
  FBtnExportFields.Parent := FTopBar;
  FBtnExportFields.SetBounds(1004, 10, 120, 34);
  FBtnExportFields.Text := 'Fields (COM)';
  FBtnExportFields.OnClick := BtnExportFieldsClick;
  {$IFNDEF MSWINDOWS}
  FBtnExportFields.Enabled := False;
  {$ENDIF}

  FBtnExportFieldsOpenXml := TButton.Create(Self);
  FBtnExportFieldsOpenXml.Parent := FTopBar;
  FBtnExportFieldsOpenXml.SetBounds(1134, 10, 150, 34);
  FBtnExportFieldsOpenXml.Text := 'Fields (OpenXML)';
  FBtnExportFieldsOpenXml.OnClick := BtnExportFieldsOpenXmlClick;

  FBtnClose := TButton.Create(Self);
  FBtnClose.Parent := FTopBar;
  FBtnClose.SetBounds(1294, 10, 80, 34);
  FBtnClose.Text := 'Close';
  FBtnClose.OnClick := BtnCloseClick;

  FBottomBar := TToolBar.Create(Self);
  FBottomBar.Parent := Self;
  FBottomBar.Align := TAlignLayout.Bottom;
  FBottomBar.Height := 34;

  FLblInfo := TLabel.Create(Self);
  FLblInfo.Parent := FBottomBar;
  FLblInfo.Align := TAlignLayout.Left;
  FLblInfo.Width := 560;
  FLblInfo.TextSettings.HorzAlign := TTextAlign.Leading;
  FLblInfo.Margins.Left := 12;
  FLblInfo.Text := '';

  FChkBasicMetadata := TCheckBox.Create(Self);
  FChkBasicMetadata.Parent := FBottomBar;
  FChkBasicMetadata.Align := TAlignLayout.Left;
  FChkBasicMetadata.Width := 150;
  FChkBasicMetadata.Margins.Left := 8;
  FChkBasicMetadata.Text := 'Basic metadata';
  FChkBasicMetadata.IsChecked := False;

  FProgressBar := TProgressBar.Create(Self);
  FProgressBar.Parent := FBottomBar;
  FProgressBar.Align := TAlignLayout.Right;
  FProgressBar.Width := 240;
  FProgressBar.Margins.Right := 12;
  FProgressBar.Margins.Top := 10;
  FProgressBar.Margins.Bottom := 10;
  FProgressBar.Min := 0;
  FProgressBar.Max := 100;
  FProgressBar.Value := 0;

  FLblProgress := TLabel.Create(Self);
  FLblProgress.Parent := FBottomBar;
  FLblProgress.Align := TAlignLayout.Right;
  FLblProgress.Width := 160;
  FLblProgress.TextSettings.HorzAlign := TTextAlign.Trailing;
  FLblProgress.Margins.Right := 8;
  FLblProgress.Text := 'Idle';

  FGrid := TStringGrid.Create(Self);
  FGrid.Parent := Self;
  FGrid.Align := TAlignLayout.Client;
  FGrid.ReadOnly := True;
  FGrid.Stored := False;
  FGrid.RowCount := 0;
  FGrid.Options := FGrid.Options + [TGridOption.RowSelect];

  FSaveDialog := TSaveDialog.Create(Self);
  FSaveDialog.DefaultExt := 'xlsx';
  FSaveDialog.Filter := 'Excel Workbook (*.xlsx)|*.xlsx';
  FSaveDialog.FileName := 'ExcelExport4D-Demo.xlsx';
end;

procedure TFormMain.BuildData;
begin
  FDataSource := TDataSource.Create(Self);
  FMemTable := TExcelExport4DDemoData.BuildSampleDataSet(Self);
  FDataSource.DataSet := FMemTable;
end;

procedure TFormMain.ReloadData;
begin
  TExcelExport4DDemoData.PrepareSampleData(FMemTable);
  TExcelExport4DDemoData.PopulateSampleData(FMemTable);
  LoadGrid;
  UpdateInfo('Data reloaded');
end;

procedure TFormMain.LoadBulkData(ARecordCount: Integer);
var
  LPreviousDataSet: TDataSet;
begin
  SetButtonsEnabled(False);
  FLblProgress.Text := Format('Loading %d rows...', [ARecordCount]);
  FProgressBar.Value := 0;

  try
    LPreviousDataSet := FDataSource.DataSet;
    FDataSource.DataSet := nil;
    try
      TExcelExport4DDemoData.PrepareSampleData(FMemTable);
      TExcelExport4DDemoData.PopulateBulkData(FMemTable, ARecordCount);
    finally
      FDataSource.DataSet := LPreviousDataSet;
    end;

    LoadGrid;
    UpdateInfo(Format('Bulk data loaded: %d rows', [ARecordCount]));
    FLblProgress.Text := 'Bulk data ready';
  finally
    SetButtonsEnabled(True);
  end;
end;

procedure TFormMain.LoadGrid;
var
  LFieldIndex: Integer;
  LRow: Integer;
  LCol: Integer;
  LField: TField;
  LColumn: TStringColumn;
  LBookmark: TBookmark;
  LHasBookmark: Boolean;
begin
  FGrid.BeginUpdate;
  try
    while FGrid.ColumnCount > 0 do
      FGrid.Columns[0].Free;

    for LFieldIndex := 0 to Pred(FMemTable.FieldCount) do
    begin
      LField := FMemTable.Fields[LFieldIndex];
      if ShouldShowField(LField) then
      begin
        LColumn := TStringColumn.Create(FGrid);
        LColumn.Parent := FGrid;
        LColumn.Header := LField.DisplayLabel;
        LColumn.Width := SuggestedColumnWidth(LField);
        LColumn.ReadOnly := True;
      end;
    end;

    FGrid.RowCount := FMemTable.RecordCount;

    LHasBookmark := not FMemTable.IsEmpty;
    if LHasBookmark then
      LBookmark := FMemTable.GetBookmark;
    try
      LRow := 0;
      FMemTable.First;
      while not FMemTable.Eof do
      begin
        LCol := 0;
        for LFieldIndex := 0 to Pred(FMemTable.FieldCount) do
        begin
          LField := FMemTable.Fields[LFieldIndex];
          if ShouldShowField(LField) then
          begin
            FGrid.Cells[LCol, LRow] := FieldToText(LField);
            Inc(LCol);
          end;
        end;

        Inc(LRow);
        FMemTable.Next;
      end;
    finally
      if LHasBookmark then
      begin
        if FMemTable.BookmarkValid(LBookmark) then
          FMemTable.GotoBookmark(LBookmark);
        FMemTable.FreeBookmark(LBookmark);
      end;
    end;
  finally
    FGrid.EndUpdate;
  end;
end;

procedure TFormMain.UpdateInfo(const ALastAction: string);
var
  LBase: string;
  LVisibleFields: Integer;
begin
  LVisibleFields := VisibleFieldCount;

  LBase := Format(
    'Rows: %d   |   Export Fields: %d   |   Excluded Fields: %d',
    [FMemTable.RecordCount, LVisibleFields,
     FMemTable.FieldCount - LVisibleFields]
  );

  if ALastAction <> EmptyStr then
    FLblInfo.Text := LBase + '   |   ' + ALastAction
  else
    FLblInfo.Text := LBase;
end;

{ ===================== }
{ == Button handlers == }
{ ===================== }

procedure TFormMain.BtnReloadClick(Sender: TObject);
begin
  ReloadData;
end;

procedure TFormMain.BtnLoadBulkDataClick(Sender: TObject);
begin
  LoadBulkData(BulkDemoRecordCount);
end;

procedure TFormMain.BtnExportDataClick(Sender: TObject);
begin
  ExportData;
end;

procedure TFormMain.BtnExportSaveAsClick(Sender: TObject);
begin
  ExportDataToFile;
end;

procedure TFormMain.BtnExportSaveAsOpenXmlClick(Sender: TObject);
begin
  ExportDataToOpenXmlFile;
end;

procedure TFormMain.BtnExportMultiSheetClick(Sender: TObject);
begin
  ExportMultiSheet;
end;

procedure TFormMain.BtnExportMultiSheetOpenXmlClick(Sender: TObject);
begin
  ExportMultiSheetOpenXml;
end;

procedure TFormMain.BtnExportFieldsClick(Sender: TObject);
begin
  ExportFields(FChkBasicMetadata.IsChecked);
end;

procedure TFormMain.BtnExportFieldsOpenXmlClick(Sender: TObject);
begin
  ExportFieldsOpenXml(FChkBasicMetadata.IsChecked);
end;

procedure TFormMain.BtnCloseClick(Sender: TObject);
begin
  Close;
end;

{ ==================== }
{ == Export actions == }
{ ==================== }


function TFormMain.CanUseComBackend(out AMessage: string): Boolean;
{$IFDEF MSWINDOWS}
var
  LExcelApp: OleVariant;
begin
  Result := False;
  AMessage := EmptyStr;
  LExcelApp := Unassigned;

  try
    // Best-effort availability check. It intentionally creates and closes
    // a hidden Excel automation instance before the actual export starts.
    LExcelApp := CreateOleObject('Excel.Application');
    try
      LExcelApp.Visible := False;
      LExcelApp.DisplayAlerts := False;
      Result := True;
    finally
      try
        if not VarIsEmpty(LExcelApp) then
          LExcelApp.Quit;
      except
        // Ignore cleanup failures in the availability probe. The real COM
        // backend has its own hardened shutdown path during export.
      end;
      LExcelApp := Unassigned;
    end;
  except
    on E: Exception do
    begin
      AMessage :=
        'The COM backend requires Microsoft Excel installed on Windows.' +
        sLineBreak + sLineBreak +
        'Use one of the OpenXML buttons to generate an .xlsx file without Excel.' +
        sLineBreak + sLineBreak +
        'Details: ' + E.Message;
    end;
  end;
end;
{$ELSE}
begin
  Result := False;
  AMessage :=
    'The COM backend is available only on Windows with Microsoft Excel installed.' +
    sLineBreak + sLineBreak +
    'Use one of the OpenXML buttons to generate an .xlsx file on this platform.';
end;
{$ENDIF}

procedure TFormMain.ShowComBackendUnavailable(const AMessage: string);
begin
  FLblProgress.Text := 'COM unavailable';
  ShowMessage(AMessage);
end;

// Export using the COM backend - Excel stays hidden while writing and is
// shown to the user at the end.
procedure TFormMain.ExportData;
var
  LExport: IExcelExport;
  LMessage: string;
begin
  if not CanUseComBackend(LMessage) then
  begin
    ShowComBackendUnavailable(LMessage);
    Exit;
  end;

  SetButtonsEnabled(False);
  FProgressBar.Value := 0;
  FLblProgress.Text := 'Starting...';

  try
    try
      {$IFDEF MSWINDOWS}
      LExport := TExcelExport.New;
      {$ENDIF}

      LExport.FromDataSet(FMemTable);
      LExport.WithTitle('ExcelExport4D - FMX Demo Data');
      LExport.StartVisible(False);
      LExport.ShowAfterExport(True);

      LExport.OnProgress(HandleExportProgress);

      ApplyCommonFormatting(LExport);

      LExport.Execute;

      UpdateInfo('Exported to Excel (visible)');
      FLblProgress.Text := 'Done';
    except
      on E: Exception do
      begin
        FLblProgress.Text := 'Error';
        ShowMessage('Export error:' + sLineBreak + E.Message);
      end;
    end;
  finally
    LExport := nil;
    SetButtonsEnabled(True);
  end;
end;

// Export using the COM backend straight to a file, without opening Excel.
procedure TFormMain.ExportDataToFile;
var
  LExport: IExcelExport;
  LFileName: string;
  LMessage: string;
begin
  if not CanUseComBackend(LMessage) then
  begin
    ShowComBackendUnavailable(LMessage);
    Exit;
  end;

  FSaveDialog.FileName := 'ExcelExport4D-Demo-COM.xlsx';

  if not FSaveDialog.Execute then
    Exit;

  LFileName := FSaveDialog.FileName;

  SetButtonsEnabled(False);
  FProgressBar.Value := 0;
  FLblProgress.Text := 'Saving...';

  try
    try
      {$IFDEF MSWINDOWS}
      LExport := TExcelExport.New;
      {$ENDIF}

      LExport.FromDataSet(FMemTable);
      LExport.WithTitle('ExcelExport4D - FMX Demo Data');

      // File mode: Excel stays invisible and is closed at the end.
      LExport.StartVisible(False);
      LExport.ShowAfterExport(False);
      LExport.ForceQuitAtEnd(True);
      LExport.SaveAs(LFileName);

      LExport.OnProgress(HandleExportProgress);

      ApplyCommonFormatting(LExport);

      LExport.Execute;

      UpdateInfo('Saved: ' + LFileName);
      FLblProgress.Text := 'Saved';
    except
      on E: Exception do
      begin
        FLblProgress.Text := 'Error';
        ShowMessage('Export error:' + sLineBreak + E.Message);
      end;
    end;
  finally
    LExport := nil;
    SetButtonsEnabled(True);
  end;
end;

// Export using the OpenXML backend. Writes a native .xlsx file directly,
// without requiring Excel to be installed on the machine.
procedure TFormMain.ExportDataToOpenXmlFile;
var
  LExport: IExcelExport;
  LFileName: string;
begin
  // Default to a different filename so we don't overwrite the file produced
  // by the COM backend.
  FSaveDialog.FileName := 'ExcelExport4D-Demo-OpenXML.xlsx';

  if not FSaveDialog.Execute then
    Exit;

  LFileName := FSaveDialog.FileName;

  SetButtonsEnabled(False);
  FProgressBar.Value := 0;
  FLblProgress.Text := 'Saving (OpenXML)...';

  try
    try
      // Same IExcelExport, different implementation. The fluent API is
      // identical - only the class we instantiate changes.
      LExport := TExcelExportXlsx.New;

      LExport.FromDataSet(FMemTable);
      LExport.WithTitle('ExcelExport4D - FMX Demo Data');

      // The OpenXML backend always requires SaveAs - there is no Excel
      // window to fall back to.
      LExport.SaveAs(LFileName);

      LExport.OnProgress(HandleExportProgress);

      ApplyCommonFormatting(LExport);

      LExport.Execute;

      UpdateInfo('Saved (OpenXML): ' + LFileName);
      FLblProgress.Text := 'Saved';
    except
      on E: Exception do
      begin
        FLblProgress.Text := 'Error';
        ShowMessage('Export error:' + sLineBreak + E.Message);
      end;
    end;
  finally
    LExport := nil;
    SetButtonsEnabled(True);
  end;
end;

// Multi-sheet export using the COM backend: one workbook, three sheets.
procedure TFormMain.ExportMultiSheet;
var
  LExport: IExcelExport;
  LMessage: string;
begin
  if not CanUseComBackend(LMessage) then
  begin
    ShowComBackendUnavailable(LMessage);
    Exit;
  end;

  SetButtonsEnabled(False);
  FProgressBar.Value := 0;
  FLblProgress.Text := 'Preparing...';

  try
    try
      {$IFDEF MSWINDOWS}
      LExport := TExcelExport.New;
      {$ENDIF}

      // Sheet 1 (main): the full dataset.
      LExport.FromDataSet(FMemTable);
      LExport.WithTitle('ExcelExport4D - Multi Sheet');

      // Sheets 2 and 3: reuse the same dataset with different titles just
      // to exercise the multi-sheet feature. In a real scenario each
      // AddSheet would receive a distinct dataset (query, table or view).
      LExport.AddSheet('View A', FMemTable);
      LExport.AddSheet('View B', FMemTable);

      LExport.StartVisible(False);
      LExport.ShowAfterExport(True);

      LExport.OnProgress(HandleExportProgress);

      ApplyCommonFormatting(LExport);

      LExport.Execute;

      UpdateInfo('Multi-sheet exported: 3 sheets');
      FLblProgress.Text := 'Done';
    except
      on E: Exception do
      begin
        FLblProgress.Text := 'Error';
        ShowMessage('Export error:' + sLineBreak + E.Message);
      end;
    end;
  finally
    LExport := nil;
    SetButtonsEnabled(True);
  end;
end;

// Multi-sheet export using the OpenXML backend. Writes to a file, no Excel.
procedure TFormMain.ExportMultiSheetOpenXml;
var
  LExport: IExcelExport;
  LFileName: string;
begin
  FSaveDialog.FileName := 'ExcelExport4D-MultiSheet-OpenXML.xlsx';

  if not FSaveDialog.Execute then
    Exit;

  LFileName := FSaveDialog.FileName;

  SetButtonsEnabled(False);
  FProgressBar.Value := 0;
  FLblProgress.Text := 'Saving (OpenXML)...';

  try
    try
      LExport := TExcelExportXlsx.New;

      LExport.FromDataSet(FMemTable);
      LExport.WithTitle('ExcelExport4D - Multi Sheet');

      LExport.AddSheet('View A', FMemTable);
      LExport.AddSheet('View B', FMemTable);

      LExport.SaveAs(LFileName);
      LExport.OnProgress(HandleExportProgress);

      ApplyCommonFormatting(LExport);

      LExport.Execute;

      UpdateInfo('Multi-sheet (OpenXML) saved: ' + LFileName);
      FLblProgress.Text := 'Saved';
    except
      on E: Exception do
      begin
        FLblProgress.Text := 'Error';
        ShowMessage('Export error:' + sLineBreak + E.Message);
      end;
    end;
  finally
    LExport := nil;
    SetButtonsEnabled(True);
  end;
end;

// Field-name export using the COM backend, optionally including the
// built-in basic structural metadata columns.
procedure TFormMain.ExportFields(AIncludeBasicMetadata: Boolean);
var
  LExport: IExcelExport;
  LMessage: string;
begin
  if not CanUseComBackend(LMessage) then
  begin
    ShowComBackendUnavailable(LMessage);
    Exit;
  end;

  SetButtonsEnabled(False);
  FProgressBar.Value := 0;
  FLblProgress.Text := 'Exporting fields...';

  try
    try
      {$IFDEF MSWINDOWS}
      LExport := TExcelExport.New;
      {$ENDIF}

      LExport.FromDataSet(FMemTable);
      LExport.WithTitle('ExcelExport4D - Dataset Fields');
      LExport.StartVisible(False);
      LExport.ShowAfterExport(True);

      // Exclusions also apply to the structure export.
      LExport.SkipTagged(-2);
      LExport.ExcludeFieldNames(['DebugInfo', 'RowVersion']);
      LExport.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream]);

      LExport.HeaderBold(True);
      LExport.HeaderAlignment(xhaCenter);
      LExport.BorderBlock(True);
      LExport.GlobalAutoFit(True);

      if AIncludeBasicMetadata then
        LExport.ModeFields(True)
      else
        LExport.ModeFields(False);

      LExport.Execute;

      if AIncludeBasicMetadata then
        UpdateInfo('Exported fields + basic metadata')
      else
        UpdateInfo('Exported field names');
      FLblProgress.Text := 'Done';
    except
      on E: Exception do
      begin
        FLblProgress.Text := 'Error';
        ShowMessage('Export error:' + sLineBreak + E.Message);
      end;
    end;
  finally
    LExport := nil;
    SetButtonsEnabled(True);
  end;
end;

// Field-name export using the OpenXML backend, optionally including the
// built-in basic structural metadata columns.
procedure TFormMain.ExportFieldsOpenXml(AIncludeBasicMetadata: Boolean);
var
  LExport: IExcelExport;
  LFileName: string;
begin
  FSaveDialog.FileName := 'ExcelExport4D-Fields-OpenXML.xlsx';

  if not FSaveDialog.Execute then
    Exit;

  LFileName := FSaveDialog.FileName;

  SetButtonsEnabled(False);
  FProgressBar.Value := 0;
  FLblProgress.Text := 'Saving fields (OpenXML)...';

  try
    try
      LExport := TExcelExportXlsx.New;

      LExport.FromDataSet(FMemTable);
      LExport.WithTitle('ExcelExport4D - Dataset Fields');

      LExport.SkipTagged(-2);
      LExport.ExcludeFieldNames(['DebugInfo', 'RowVersion']);
      LExport.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream]);

      LExport.HeaderBold(True);
      LExport.HeaderAlignment(xhaCenter);
      LExport.BorderBlock(True);
      LExport.GlobalAutoFit(True);

      if AIncludeBasicMetadata then
        LExport.ModeFields(True)
      else
        LExport.ModeFields(False);

      LExport.SaveAs(LFileName);

      LExport.Execute;

      if AIncludeBasicMetadata then
        UpdateInfo('Saved fields + basic metadata (OpenXML): ' + LFileName)
      else
        UpdateInfo('Saved field names (OpenXML): ' + LFileName);
      FLblProgress.Text := 'Saved';
    except
      on E: Exception do
      begin
        FLblProgress.Text := 'Error';
        ShowMessage('Export error:' + sLineBreak + E.Message);
      end;
    end;
  finally
    LExport := nil;
    SetButtonsEnabled(True);
  end;
end;

procedure TFormMain.ApplyCommonFormatting(AExport: IExcelExport);
begin
  // Exclusions.
  AExport.SkipTagged(-2);
  AExport.ExcludeFieldNames(['DebugInfo', 'RowVersion']);
  AExport.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream]);

  // Boolean text and header styling.
  AExport.BooleanText('Yes', 'No');
  AExport.HeaderBold(True);
  AExport.HeaderAlignment(xhaCenter);
  AExport.BorderBlock(True);
  AExport.GlobalAutoFit(True);

  // Rules by field type.
  AExport.RuleByFieldType(ftString)
    .Alignment(xhaLeft).AutoFit(True).Done;

  AExport.RuleByFieldType(ftWideString)
    .Alignment(xhaLeft).AutoFit(True).Done;

  AExport.RuleByFieldType(ftMemo)
    .Alignment(xhaLeft).WrapText(True).Width(45).Done;

  AExport.RuleByFieldType(ftWideMemo)
    .Alignment(xhaLeft).WrapText(True).Width(45).Done;

  AExport.RuleByFieldType(ftInteger)
    .Alignment(xhaRight).AutoFit(True).Done;

  AExport.RuleByFieldType(ftSmallint)
    .Alignment(xhaRight).AutoFit(True).Done;

  AExport.RuleByFieldType(ftWord)
    .Alignment(xhaRight).AutoFit(True).Done;

  AExport.RuleByFieldType(ftFloat)
    .Alignment(xhaRight).NumberFormat('0.00').AutoFit(True).Done;

  AExport.RuleByFieldType(ftCurrency)
    .Alignment(xhaRight).NumberFormat('#,##0.00').AutoFit(True).Done;

  AExport.RuleByFieldType(ftBCD)
    .Alignment(xhaRight).NumberFormat('#,##0.00').AutoFit(True).Done;

  AExport.RuleByFieldType(ftFMTBcd)
    .Alignment(xhaRight).NumberFormat('#,##0.00').AutoFit(True).Done;

  // Rules by field name.

  // Storage semantics examples:
  // CustomerCode looks numeric, but must stay text to preserve leading zeroes.
  AExport.RuleByFieldName('CustomerCode')
    .Alignment(xhaCenter).StoreAsText(True).AutoFit(True).Done;

  // Text Amount To Number is stored as text in the dataset, but should
  // behave as a numeric value inside Excel for sorting, formulas and
  // charting. The display label is intentionally explicit because the
  // exported cell is numeric, not textual.
  AExport.RuleByFieldName('AmountAsText')
    .Alignment(xhaRight).NumberFormat('#,##0.00').StoreAsNumber(True).AutoFit(True).Done;

  // Dates go to Excel as native serial values, so the NumberFormat entries
  // below apply directly to genuine date cells.
  AExport.RuleByFieldName('ServiceDate')
    .Alignment(xhaCenter).NumberFormat('yyyy-mm-dd').AutoFit(True).Done;

  AExport.RuleByFieldName('CreatedAt')
    .Alignment(xhaCenter).NumberFormat('yyyy-mm-dd hh:mm:ss').AutoFit(True).Done;

  AExport.RuleByFieldName('UpdatedAt')
    .Alignment(xhaCenter).NumberFormat('yyyy-mm-dd hh:mm:ss').AutoFit(True).Done;


  // Free-text fields that contain dates/times as strings must remain text.
  AExport.RuleByFieldName('ServiceDateText')
    .Alignment(xhaCenter).StoreAsText(True).AutoFit(True).Done;

  AExport.RuleByFieldName('CreatedAtText')
    .Alignment(xhaCenter).StoreAsText(True).AutoFit(True).Done;

  AExport.RuleByFieldName('UpdatedAtText')
    .Alignment(xhaCenter).StoreAsText(True).AutoFit(True).Done;

  AExport.RuleByFieldName('RegDateTime')
    .Alignment(xhaCenter).StoreAsText(True).AutoFit(True).Done;

  AExport.RuleByFieldName('OnlyTimeText')
    .Alignment(xhaCenter).StoreAsText(True).AutoFit(True).Done;

  AExport.RuleByFieldName('OnlyDateTimeCompact')
    .Alignment(xhaCenter).StoreAsText(True).AutoFit(True).Done;

  AExport.RuleByFieldName('JapaneseDateText')
    .Alignment(xhaCenter).StoreAsText(True).AutoFit(True).Done;

  AExport.RuleByFieldName('Status')
    .Alignment(xhaCenter).AutoFit(True).Done;

  AExport.RuleByFieldName('IsActive')
    .Alignment(xhaCenter).AutoFit(True).Done;
end;

{ =========================== }
{ == Progress and UI state == }
{ =========================== }

procedure TFormMain.HandleExportProgress(ACurrent, ATotal: Integer);
begin
  if ATotal <= 0 then
    Exit;

  if FProgressBar.Max <> ATotal then
    FProgressBar.Max := ATotal;

  FProgressBar.Value := ACurrent;
  FLblProgress.Text := Format('Exporting %d / %d', [ACurrent, ATotal]);
end;

procedure TFormMain.SetButtonsEnabled(AValue: Boolean);
begin
  FBtnReload.Enabled := AValue;
  FBtnLoadBulkData.Enabled := AValue;

  {$IFDEF MSWINDOWS}
  FBtnExportData.Enabled := AValue;
  FBtnExportSaveAs.Enabled := AValue;
  FBtnExportMultiSheet.Enabled := AValue;
  FBtnExportFields.Enabled := AValue;
  {$ELSE}
  FBtnExportData.Enabled := False;
  FBtnExportSaveAs.Enabled := False;
  FBtnExportMultiSheet.Enabled := False;
  FBtnExportFields.Enabled := False;
  {$ENDIF}

  FBtnExportSaveAsOpenXml.Enabled := AValue;
  FBtnExportMultiSheetOpenXml.Enabled := AValue;
  FBtnExportFieldsOpenXml.Enabled := AValue;
  FBtnClose.Enabled := AValue;
  FChkBasicMetadata.Enabled := AValue;
end;

{ ========================== }
{ == Preview grid helpers == }
{ ========================== }

function TFormMain.ShouldShowField(AField: TField): Boolean;
begin
  Result :=
    Assigned(AField)
    and (AField.Tag <> -2)
    and not SameText(AField.FieldName, 'InternalCode')
    and not SameText(AField.FieldName, 'DebugInfo')
    and not SameText(AField.FieldName, 'RowVersion')
    and not (AField.DataType in [ftBlob, ftGraphic, ftStream]);
end;

function TFormMain.VisibleFieldCount: Integer;
var
  I: Integer;
begin
  Result := 0;
  for I := 0 to Pred(FMemTable.FieldCount) do
    if ShouldShowField(FMemTable.Fields[I]) then
      Inc(Result);
end;

function TFormMain.FieldToText(AField: TField): string;
begin
  Result := EmptyStr;

  if not Assigned(AField) or AField.IsNull then
    Exit;

  case AField.DataType of
    ftBoolean:
      if AField.AsBoolean then
        Result := 'Yes'
      else
        Result := 'No';

    ftDate:
      Result := FormatDateTime('yyyy/mm/dd', AField.AsDateTime);

    ftDateTime, ftTimeStamp:
      Result := FormatDateTime('yyyy/mm/dd hh:nn:ss', AField.AsDateTime);

    ftMemo, ftWideMemo:
      Result := AField.AsString;
  else
    Result := AField.DisplayText;
  end;
end;

function TFormMain.SuggestedColumnWidth(AField: TField): Single;
begin
  case AField.DataType of
    ftBoolean:
      Result := 90;

    ftDate:
      Result := 120;

    ftDateTime, ftTimeStamp:
      Result := 180;

    ftInteger, ftSmallint, ftWord, ftLongWord, ftAutoInc:
      Result := 90;

    ftCurrency, ftFloat, ftBCD, ftFMTBcd:
      Result := 110;

    ftMemo, ftWideMemo:
      Result := 320;
  else
    if SameText(AField.FieldName, 'CustomerCode') then
      Result := 130
    else if SameText(AField.FieldName, 'AmountAsText') then
      Result := 140
    else if SameText(AField.FieldName, 'ServiceDateText') then
      Result := 130
    else if SameText(AField.FieldName, 'CreatedAtText') or
            SameText(AField.FieldName, 'UpdatedAtText') or
            SameText(AField.FieldName, 'RegDateTime') then
      Result := 180
    else if SameText(AField.FieldName, 'OnlyTimeText') then
      Result := 100
    else if SameText(AField.FieldName, 'OnlyDateTimeCompact') then
      Result := 150
    else if SameText(AField.FieldName, 'JapaneseDateText') then
      Result := 210
    else if AField.Size > 0 then
      Result := EnsureRange(AField.Size * 7, 100, 260)
    else
      Result := 140;
  end;
end;

end.


