// SPDX-License-Identifier: MIT
// Copyright (c) 2026 Eduardo P. Araujo
// https://github.com/eduardoparaujo/ExcelExport4D

{*
  Unit   : ExcelExport4D.Tests
  Purpose: DUnitX automated test suite for ExcelExport4D. Validates the
           deterministic core, demo dataset structure, export lifecycle
           contracts and basic OpenXML package/content generation without
           requiring Microsoft Excel for the always-on test path.

  Part of the ExcelExport4D test suite; not part of the runtime library.

  Author        : Eduardo P. Araujo
  Created       : 2026-05-03
  Last modified : 2026-05-03
  Version       : 1.0.0

  Sections:
    1 - Probe backend classes
    2 - Shared test helpers
    3 - Demo dataset and bulk sample tests
    4 - Core behavior tests
    5 - Smoke and lifecycle tests
    6 - OpenXML package/content tests
    7 - Optional COM integration tests

  Notes:
    - The default test suite does not require Microsoft Excel. COM tests are
      guarded by RUN_EXCEL_INTEGRATION_TESTS.

    - Core tests use a probe backend to validate protected behavior such as
      field filtering, style resolution, sheet-context construction,
      validation and lifecycle orchestration.

    - OpenXML tests inspect the generated .xlsx package as a ZIP file and
      validate required parts, expected worksheet content, exclusions and
      multi-sheet workbook entries.

    - The suite intentionally avoids asserting visual Excel rendering details
      that depend on the local Excel installation, fonts, UI language or
      platform environment.

  History:
    1.0.0 — 2026-05-03 — Initial public test suite release.
      • Added demo dataset structure, bulk sample and data integrity tests.
      • Added deterministic core tests for filtering, rule merging, style
        resolution, sheet-name normalization and validation.
      • Added export lifecycle tests for success, render failure and begin
        failure.
      • Added StoreAsText and StoreAsNumber behavior tests.
      • Added OpenXML package structure tests.
      • Added OpenXML worksheet content and exclusion tests.
      • Added OpenXML multi-sheet workbook tests.
      • Added SaveAs extension validation test.
      • Added optional COM integration smoke tests guarded by compiler define.
      • Added coverage for column-width validation and demo bulk data
        generation.
*}

unit ExcelExport4D.Tests;

interface

uses
  System.Classes,
  System.Generics.Collections,
  System.SysUtils,
  Data.DB,
  DUnitX.TestFramework,
  FireDAC.Comp.Client,
  ExcelExport4D.Core;

type
  TExcelExportProbe = class(TExcelExportBase)
  strict private
    FRenderedContexts: TArray<TSheetRenderContext>;
    FBeginCalled: Boolean;
    FEndCalled: Boolean;
    FSucceeded: Boolean;
  protected
    procedure DoBeginExport; override;
    procedure DoRenderSheet(const AContext: TSheetRenderContext); override;
    procedure DoEndExport(ASucceeded: Boolean); override;
  public
    function ExposedShouldExportField(AField: TField): Boolean;
    function ExposedCollectFieldNames(ADataSet: TDataSet): TArray<string>;
    function ExposedResolveStyle(AField: TField): TResolvedStyle;
    function ExposedBuildSheetContext(ASheetIndex: Integer;
      const ASheet: TSheetRequest): TSheetRenderContext;
    function ExposedNormalizeSheetName(const AValue: string; AIndex: Integer;
      AUsedNames: TStrings): string;
    procedure ExposedValidateBeforeExecute;
    procedure ResetUsedSheetNames;

    property RenderedContexts: TArray<TSheetRenderContext> read FRenderedContexts;
    property BeginCalled: Boolean read FBeginCalled;
    property EndCalled: Boolean read FEndCalled;
    property Succeeded: Boolean read FSucceeded;
  end;

  TExcelExportFailingBeginProbe = class(TExcelExportProbe)
  protected
    procedure DoBeginExport; override;
  end;

  TExcelExportFailingRenderProbe = class(TExcelExportProbe)
  protected
    procedure DoRenderSheet(const AContext: TSheetRenderContext); override;
  end;

  { =============================================== }
  { == Demo dataset structure and data integrity == }
  { =============================================== }

  [TestFixture]
  TExcelExport4DDemoDataTests = class
  private
    FTable: TFDMemTable;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure BuildSampleDataSet_CreatesExpectedStructure;

    [Test]
    procedure BuildSampleDataSet_CreatesExpectedRecordCount;

    [Test]
    procedure BuildSampleDataSet_CreatesStorageSemanticsDemoFields;

    [Test]
    procedure PopulateBulkData_CreatesRequestedRecordCount;

    [Test]
    procedure JapaneseDateText_IsWideString_AndPreservesUnicode;

    [Test]
    procedure InternalCode_HasSkipTagMinus2;

    [Test]
    procedure RegDateTime_HasExpectedLengthAndSeparators;

    [Test]
    procedure OnlyDateTimeCompact_IsFourteenDigits;

    [Test]
    procedure OnlyTimeText_HasExpectedFormat;
  end;

  { =============================================================== }
  { == Deterministic core behavior exposed through a probe class == }
  { =============================================================== }

  [TestFixture]
  TExcelExport4DCoreTests = class
  private
    FTable: TFDMemTable;
    FProbe: TExcelExportProbe;
    FProbeRef: IExcelExport;

    function BuildFilterTable: TFDMemTable;
    function MakeSheet(const AName: string; ADataSet: TDataSet): TSheetRequest;
    function FindFieldContext(const AContext: TSheetRenderContext;
      const AFieldName: string): TFieldContext;
    procedure AssertFieldNameArrayEquals(const AExpected,
      AActual: TArray<string>);
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure ShouldExportField_IncludesFieldWithoutMatchingExclusions;

    [Test]
    procedure ShouldExportField_ExcludesFieldWithMatchingSkipTag;

    [Test]
    procedure ShouldExportField_ExcludesFieldByNameCaseInsensitive;

    [Test]
    procedure ShouldExportField_ExcludesFieldByType;

    [Test]
    procedure CollectExportFields_CombinedExclusions_ReturnsExactFieldSetInOriginalOrder;

    [Test]
    procedure ResolveStyle_NoRule_ReturnsEmptyStyle;

    [Test]
    procedure ResolveStyle_FieldTypeRule_ResolvesAllExplicitAttributes;

    [Test]
    procedure ResolveStyle_FieldNameRule_OverridesOnlyExplicitAttributesFromFieldTypeRule;

    [Test]
    procedure ResolveStyle_FieldNameLookup_IsCaseInsensitive;

    [Test]
    procedure RuleBuilder_Width_RejectsNonPositiveValues;

    [Test]
    procedure BuildSheetContext_AssignsDefaultDateAndDateTimeFormats;

    [Test]
    procedure BuildSheetContext_NonMemoFieldInheritsGlobalAutoFit;

    [Test]
    procedure BuildSheetContext_MemoDefaultsToWrapTrueAndAutoFitFalse;

    [Test]
    procedure BuildSheetContext_ExplicitWidthAndStoreAsNumber_AreReflected;

    [Test]
    procedure BuildSheetContext_StoreAsText_OverridesStoreAsNumber_AndDefaultsToTextNumberFormat;

    [Test]
    procedure BuildSheetContext_UsesTitleAsFallbackFirstSheetName;

    [Test]
    procedure BuildSheetContext_DefaultUnnamedSheet_UsesGeneratedName;

    [Test]
    procedure BuildSheetContext_NormalizesAndDeduplicatesSheetNames;

    [Test]
    procedure BuildSheetContext_TruncatesLongSheetNamesToThirtyOneCharacters;

    [Test]
    procedure BuildSheetContext_ModeFields_FlagsAreSet;

    [Test]
    procedure ValidateBeforeExecute_RejectsMissingDataset;

    [Test]
    procedure ValidateBeforeExecute_RejectsInactiveDataset;

    [Test]
    procedure ValidateBeforeExecute_RejectsNonXlsxSaveAsFileName;

    [Test]
    procedure ValidateBeforeExecute_AcceptsFieldsModeOnActiveDataset;
  end;

  { ============================================================= }
  { == Smoke tests — fluent API and optional Excel integration == }
  { ============================================================= }

  [TestFixture]
  TExcelExport4DSmokeTests = class
  private
    FTable: TFDMemTable;
    FProbe: TExcelExportProbe;
    FProbeRef: IExcelExport;
  public
    [Setup]
    procedure Setup;

    [TearDown]
    procedure TearDown;

    [Test]
    procedure FluentConfiguration_CanBeBuiltWithoutException;

    [Test]
    procedure Execute_Probe_DataMode_DoesNotRaise_AndCapturesContexts;

    [Test]
    procedure Execute_Probe_FieldsMode_DoesNotRaise_AndMarksFieldsMode;

    [Test]
    procedure Execute_Probe_RenderFailure_CallsDoEndWithFalse;

    [Test]
    procedure Execute_Probe_BeginFailure_DoesNotCallDoEnd;

    [Test]
    procedure Execute_OpenXml_DataMode_CreatesValidXlsxPackage;

    [Test]
    procedure Execute_OpenXml_DataMode_WritesExpectedContentAndExcludesFields;

    [Test]
    procedure Execute_OpenXml_MultiSheet_CreatesExpectedSheetsAndWorkbookEntries;

    [Test]
    procedure Execute_OpenXml_StoreAsText_WritesNumericFieldAsInlineString;

    [Test]
    procedure Execute_OpenXml_StoreAsText_AppliesTextNumberFormat;

    [Test]
    procedure Execute_OpenXml_StoreAsNumber_WritesTextFieldAsNumericValue;

{$IFDEF RUN_EXCEL_INTEGRATION_TESTS}
    [Test]
    procedure Execute_Com_DataMode_DoesNotRaise;

    [Test]
    procedure Execute_Com_FieldsMode_DoesNotRaise;
{$ENDIF}
  end;

implementation

uses
  System.Zip,
  ExcelExport4D,
  ExcelExport4D.Xlsx,
  ExcelExport4D.BasicDemo.Data;

const
  CDemoSampleRecordCount = 6;
  CDemoBulkRecordCount = 1000;

  CRegDateTimeLength = 19;          // yyyy/mm/dd hh:nn:ss
  COnlyDateTimeCompactLength = 14;  // yyyymmddhhnnss
  COnlyTimeTextLength = 8;          // hh:nn:ss

{ ======================= }
{ == Test file helpers == }
{ ======================= }

function BuildTempXlsxFileName: string;
var
  LDir: string;
  LGuid: TGUID;
  LGuidText: string;
begin
  LDir := GetEnvironmentVariable('TEMP');
  if LDir = EmptyStr then
    LDir := GetEnvironmentVariable('TMP');
  if LDir = EmptyStr then
    LDir := ExtractFilePath(ParamStr(0));

  LDir := IncludeTrailingPathDelimiter(LDir);

  CreateGUID(LGuid);
  LGuidText := GUIDToString(LGuid);
  LGuidText := StringReplace(LGuidText, '{', '', [rfReplaceAll]);
  LGuidText := StringReplace(LGuidText, '}', '', [rfReplaceAll]);

  Result := LDir + 'ExcelExport4D_Test_' + LGuidText + '.xlsx';
end;

function NormalizeZipPartName(const AValue: string): string;
begin
  Result := StringReplace(AValue, '\', '/', [rfReplaceAll]);
end;

function ZipContainsPart(const AZipFileName, APartName: string): Boolean;
var
  LZip: TZipFile;
  I: Integer;
  LFileName: string;
begin
  Result := False;

  LZip := TZipFile.Create;
  try
    LZip.Open(AZipFileName, zmRead);
    try
      for I := 0 to LZip.FileCount - 1 do
      begin
        LFileName := NormalizeZipPartName(LZip.FileNames[I]);

        if SameText(LFileName, APartName) then
          Exit(True);
      end;
    finally
      LZip.Close;
    end;
  finally
    LZip.Free;
  end;
end;

function ReadZipPartText(const AZipFileName, APartName: string): string;
var
  LZip: TZipFile;
  I: Integer;
  LFileName: string;
  LBytes: TBytes;
begin
  LZip := TZipFile.Create;
  try
    LZip.Open(AZipFileName, zmRead);
    try
      for I := 0 to LZip.FileCount - 1 do
      begin
        LFileName := NormalizeZipPartName(LZip.FileNames[I]);

        if SameText(LFileName, APartName) then
        begin
          LZip.Read(I, LBytes);
          Exit(TEncoding.UTF8.GetString(LBytes));
        end;
      end;
    finally
      LZip.Close;
    end;
  finally
    LZip.Free;
  end;

  raise Exception.CreateFmt('Zip part not found: %s', [APartName]);
end;

function ExtractXmlAttribute(const AXml, AAttributeName: string): string;
var
  LNeedle: string;
  LStart: Integer;
  LValueStart: Integer;
  LValueEnd: Integer;
begin
  Result := EmptyStr;
  LNeedle := AAttributeName + '="';
  LStart := Pos(LNeedle, AXml);
  if LStart <= 0 then
    Exit;

  LValueStart := LStart + Length(LNeedle);
  LValueEnd := LValueStart;
  while (LValueEnd <= Length(AXml)) and (AXml[LValueEnd] <> '"') do
    Inc(LValueEnd);

  Result := Copy(AXml, LValueStart, LValueEnd - LValueStart);
end;

function ExtractCellXml(const ASheetXml, ACellRef: string): string;
var
  LStartPos: Integer;
  LEndPos: Integer;
begin
  LStartPos := Pos(Format('<c r="%s"', [ACellRef]), ASheetXml);
  if LStartPos <= 0 then
    raise Exception.CreateFmt('Cell %s was not found in worksheet XML.', [ACellRef]);

  LEndPos := Pos('</c>', Copy(ASheetXml, LStartPos, MaxInt));
  if LEndPos <= 0 then
    raise Exception.CreateFmt('Cell %s does not have a closing tag.', [ACellRef]);

  Result := Copy(ASheetXml, LStartPos, LEndPos + Length('</c>') - 1);
end;

function ExtractCellXfXml(const AStylesXml: string; AStyleIndex: Integer): string;
var
  LCellXfsPos: Integer;
  LStartPos: Integer;
  LEndPos: Integer;
  I: Integer;
begin
  if AStyleIndex < 0 then
    raise Exception.Create('Style index must not be negative.');

  LCellXfsPos := Pos('<cellXfs', AStylesXml);
  if LCellXfsPos <= 0 then
    raise Exception.Create('styles.xml does not contain a cellXfs block.');

  LStartPos := LCellXfsPos;
  for I := 0 to AStyleIndex do
  begin
    LStartPos := Pos('<xf ', Copy(AStylesXml, LStartPos + 1, MaxInt)) + LStartPos;
    if LStartPos <= LCellXfsPos then
      raise Exception.CreateFmt('cellXfs entry %d was not found.', [AStyleIndex]);
  end;

  LEndPos := Pos('/>', Copy(AStylesXml, LStartPos, MaxInt));
  if LEndPos > 0 then
    Exit(Copy(AStylesXml, LStartPos, LEndPos + Length('/>') - 1));

  LEndPos := Pos('</xf>', Copy(AStylesXml, LStartPos, MaxInt));
  if LEndPos <= 0 then
    raise Exception.CreateFmt('cellXfs entry %d does not have a closing tag.', [AStyleIndex]);

  Result := Copy(AStylesXml, LStartPos, LEndPos + Length('</xf>') - 1);
end;

{ ======================= }
{ == TExcelExportProbe == }
{ ======================= }

procedure TExcelExportProbe.DoBeginExport;
begin
  FBeginCalled := True;
  FEndCalled := False;
  FSucceeded := False;
  SetLength(FRenderedContexts, 0);
end;

procedure TExcelExportProbe.DoRenderSheet(const AContext: TSheetRenderContext);
var
  LLen: Integer;
begin
  LLen := Length(FRenderedContexts);
  SetLength(FRenderedContexts, LLen + 1);
  FRenderedContexts[LLen] := AContext;
end;

procedure TExcelExportProbe.DoEndExport(ASucceeded: Boolean);
begin
  FEndCalled := True;
  FSucceeded := ASucceeded;
end;

{ ==================================== }
{ == Execute contract probe classes == }
{ ==================================== }

procedure TExcelExportFailingBeginProbe.DoBeginExport;
begin
  inherited;
  raise Exception.Create('Forced begin failure.');
end;

procedure TExcelExportFailingRenderProbe.DoRenderSheet(
  const AContext: TSheetRenderContext);
begin
  inherited;
  raise Exception.Create('Forced render failure.');
end;

function TExcelExportProbe.ExposedShouldExportField(AField: TField): Boolean;
begin
  Result := ShouldExportField(AField);
end;

function TExcelExportProbe.ExposedCollectFieldNames(
  ADataSet: TDataSet): TArray<string>;
var
  LFields: TList<TField>;
  I: Integer;
begin
  LFields := TList<TField>.Create;
  try
    CollectExportFields(ADataSet, LFields);
    SetLength(Result, LFields.Count);
    for I := 0 to Pred(LFields.Count) do
      Result[I] := LFields[I].FieldName;
  finally
    LFields.Free;
  end;
end;

function TExcelExportProbe.ExposedResolveStyle(AField: TField): TResolvedStyle;
begin
  Result := ResolveStyle(AField);
end;

function TExcelExportProbe.ExposedBuildSheetContext(ASheetIndex: Integer;
  const ASheet: TSheetRequest): TSheetRenderContext;
begin
  Result := BuildSheetContext(ASheetIndex, ASheet);
end;

function TExcelExportProbe.ExposedNormalizeSheetName(const AValue: string;
  AIndex: Integer; AUsedNames: TStrings): string;
begin
  Result := NormalizeSheetName(AValue, AIndex, AUsedNames);
end;

procedure TExcelExportProbe.ExposedValidateBeforeExecute;
begin
  ValidateBeforeExecute;
end;

procedure TExcelExportProbe.ResetUsedSheetNames;
begin
  FUsedSheetNames.Clear;
end;

{ ================================= }
{ == TExcelExport4DDemoDataTests == }
{ ================================= }

procedure TExcelExport4DDemoDataTests.Setup;
begin
  FTable := TExcelExport4DDemoData.BuildSampleDataSet(nil);
end;

procedure TExcelExport4DDemoDataTests.TearDown;
begin
  FTable.Free;
end;

procedure TExcelExport4DDemoDataTests.BuildSampleDataSet_CreatesExpectedStructure;
begin
  Assert.IsNotNull(FTable, 'FTable must not be nil after BuildSampleDataSet.');
  Assert.IsTrue(FTable.Active, 'Dataset must be active after BuildSampleDataSet.');

  Assert.IsNotNull(FTable.FindField('ID'), 'Field ID is missing.');
  Assert.IsNotNull(FTable.FindField('CustomerCode'), 'Field CustomerCode is missing.');
  Assert.IsNotNull(FTable.FindField('CustomerName'), 'Field CustomerName is missing.');
  Assert.IsNotNull(FTable.FindField('BuildingName'), 'Field BuildingName is missing.');
  Assert.IsNotNull(FTable.FindField('Status'), 'Field Status is missing.');
  Assert.IsNotNull(FTable.FindField('Quantity'), 'Field Quantity is missing.');
  Assert.IsNotNull(FTable.FindField('UnitPrice'), 'Field UnitPrice is missing.');
  Assert.IsNotNull(FTable.FindField('TotalAmount'), 'Field TotalAmount is missing.');
  Assert.IsNotNull(FTable.FindField('AmountAsText'), 'Field AmountAsText is missing.');
  Assert.IsNotNull(FTable.FindField('IsActive'), 'Field IsActive is missing.');
  Assert.IsNotNull(FTable.FindField('ServiceDate'), 'Field ServiceDate is missing.');
  Assert.IsNotNull(FTable.FindField('CreatedAt'), 'Field CreatedAt is missing.');
  Assert.IsNotNull(FTable.FindField('UpdatedAt'), 'Field UpdatedAt is missing.');
  Assert.IsNotNull(FTable.FindField('ServiceDateText'), 'Field ServiceDateText is missing.');
  Assert.IsNotNull(FTable.FindField('CreatedAtText'), 'Field CreatedAtText is missing.');
  Assert.IsNotNull(FTable.FindField('UpdatedAtText'), 'Field UpdatedAtText is missing.');
  Assert.IsNotNull(FTable.FindField('RegDateTime'), 'Field RegDateTime is missing.');
  Assert.IsNotNull(FTable.FindField('OnlyTimeText'), 'Field OnlyTimeText is missing.');
  Assert.IsNotNull(FTable.FindField('OnlyDateTimeCompact'), 'Field OnlyDateTimeCompact is missing.');
  Assert.IsNotNull(FTable.FindField('JapaneseDateText'), 'Field JapaneseDateText is missing.');
  Assert.IsNotNull(FTable.FindField('Notes'), 'Field Notes is missing.');
  Assert.IsNotNull(FTable.FindField('InternalCode'), 'Field InternalCode is missing.');
  Assert.IsNotNull(FTable.FindField('DebugInfo'), 'Field DebugInfo is missing.');
  Assert.IsNotNull(FTable.FindField('RowVersion'), 'Field RowVersion is missing.');
  Assert.IsNotNull(FTable.FindField('PayloadBlob'), 'Field PayloadBlob is missing.');
end;

procedure TExcelExport4DDemoDataTests.BuildSampleDataSet_CreatesExpectedRecordCount;
begin
  Assert.AreEqual(CDemoSampleRecordCount, FTable.RecordCount,
    Format('Expected 6 records, got %d.', [FTable.RecordCount]));
end;

procedure TExcelExport4DDemoDataTests.BuildSampleDataSet_CreatesStorageSemanticsDemoFields;
begin
  FTable.First;

  Assert.AreEqual(Integer(ftWideString), Integer(FTable.FieldByName('CustomerCode').DataType),
    'CustomerCode must be ftWideString so StoreAsText can demonstrate leading-zero preservation.');
  Assert.AreEqual('000001', FTable.FieldByName('CustomerCode').AsString,
    'CustomerCode first sample value must preserve leading zeroes.');

  Assert.AreEqual(Integer(ftWideString), Integer(FTable.FieldByName('AmountAsText').DataType),
    'AmountAsText must be ftWideString so StoreAsNumber can demonstrate text-to-number export.');
  Assert.AreEqual('3751.50', FTable.FieldByName('AmountAsText').AsString,
    'AmountAsText first sample value must be textual numeric data.');
end;

procedure TExcelExport4DDemoDataTests.PopulateBulkData_CreatesRequestedRecordCount;
var
  LTable: TFDMemTable;
begin
  LTable := TFDMemTable.Create(nil);
  try
    TExcelExport4DDemoData.PrepareSampleData(LTable);
    TExcelExport4DDemoData.PopulateBulkData(LTable, CDemoBulkRecordCount);

    Assert.IsTrue(LTable.Active,
      'Bulk demo dataset must remain active after PopulateBulkData.');
    Assert.AreEqual(CDemoBulkRecordCount, LTable.RecordCount,
      Format('Expected 1000 bulk records, got %d.', [LTable.RecordCount]));
    Assert.AreEqual(-2, LTable.FieldByName('InternalCode').Tag,
      'Bulk data must preserve the InternalCode Tag=-2 exclusion contract.');

    LTable.First;
    Assert.AreEqual('000001', LTable.FieldByName('CustomerCode').AsString,
      'First bulk CustomerCode must preserve leading zeroes.');
  finally
    LTable.Free;
  end;
end;

procedure TExcelExport4DDemoDataTests.JapaneseDateText_IsWideString_AndPreservesUnicode;
var
  LField: TField;
  LValue: string;
begin
  LField := FTable.FieldByName('JapaneseDateText');

  Assert.AreEqual(Integer(ftWideString), Integer(LField.DataType),
    Format('JapaneseDateText must be ftWideString at runtime, found %d.',
      [Ord(LField.DataType)]));

  FTable.First;
  LValue := LField.AsString;

  Assert.IsTrue(LValue.Contains(string(#$5E74)),
    'Expected Japanese year marker 年 (U+5E74) in JapaneseDateText.');
  Assert.IsTrue(LValue.Contains(string(#$6708)),
    'Expected Japanese month marker 月 (U+6708) in JapaneseDateText.');
  Assert.IsTrue(LValue.Contains(string(#$65E5)),
    'Expected Japanese day marker 日 (U+65E5) in JapaneseDateText.');
  Assert.IsFalse(LValue.Contains('?'),
    'JapaneseDateText contains question marks — Unicode text was degraded.');
end;

procedure TExcelExport4DDemoDataTests.InternalCode_HasSkipTagMinus2;
begin
  Assert.AreEqual(-2, FTable.FieldByName('InternalCode').Tag,
    'InternalCode.Tag must be -2 for Tag-based exclusion to work.');
end;

procedure TExcelExport4DDemoDataTests.RegDateTime_HasExpectedLengthAndSeparators;
var
  LValue: string;
begin
  FTable.First;
  LValue := FTable.FieldByName('RegDateTime').AsString;

  Assert.AreEqual(CRegDateTimeLength, Length(LValue),
    Format('RegDateTime must be 19 characters (yyyy/mm/dd hh:nn:ss), got %d: [%s].',
      [Length(LValue), LValue]));
  Assert.AreEqual('/', LValue[5],
    Format('RegDateTime position 5 must be "/", got "%s": [%s].',
      [LValue[5], LValue]));
  Assert.AreEqual('/', LValue[8],
    Format('RegDateTime position 8 must be "/", got "%s": [%s].',
      [LValue[8], LValue]));
  Assert.AreEqual(' ', LValue[11],
    Format('RegDateTime position 11 must be a space, got "%s": [%s].',
      [LValue[11], LValue]));
  Assert.AreEqual(':', LValue[14],
    Format('RegDateTime position 14 must be ":", got "%s": [%s].',
      [LValue[14], LValue]));
  Assert.AreEqual(':', LValue[17],
    Format('RegDateTime position 17 must be ":", got "%s": [%s].',
      [LValue[17], LValue]));
end;

procedure TExcelExport4DDemoDataTests.OnlyDateTimeCompact_IsFourteenDigits;
var
  LValue: string;
  I: Integer;
begin
  FTable.First;
  LValue := FTable.FieldByName('OnlyDateTimeCompact').AsString;

  Assert.AreEqual(COnlyDateTimeCompactLength, Length(LValue),
    Format('OnlyDateTimeCompact must be 14 characters (yyyymmddhhnnss), got %d: [%s].',
      [Length(LValue), LValue]));

  for I := 1 to Length(LValue) do
    Assert.IsTrue(CharInSet(LValue[I], ['0'..'9']),
      Format('OnlyDateTimeCompact must contain digits only. Position %d is "%s": [%s].',
        [I, LValue[I], LValue]));
end;

procedure TExcelExport4DDemoDataTests.OnlyTimeText_HasExpectedFormat;
var
  LValue: string;
begin
  FTable.First;
  LValue := FTable.FieldByName('OnlyTimeText').AsString;

  Assert.AreEqual(COnlyTimeTextLength, Length(LValue),
    Format('OnlyTimeText must be 8 characters (hh:nn:ss), got %d: [%s].',
      [Length(LValue), LValue]));
  Assert.AreEqual(':', LValue[3],
    Format('OnlyTimeText position 3 must be ":", got "%s": [%s].',
      [LValue[3], LValue]));
  Assert.AreEqual(':', LValue[6],
    Format('OnlyTimeText position 6 must be ":", got "%s": [%s].',
      [LValue[6], LValue]));
end;

{ ============================= }
{ == TExcelExport4DCoreTests == }
{ ============================= }

function TExcelExport4DCoreTests.BuildFilterTable: TFDMemTable;
var
  LTable: TFDMemTable;
begin
  LTable := TFDMemTable.Create(nil);
  LTable.FieldDefs.Add('VisibleText',   ftWideString, 40);
  LTable.FieldDefs.Add('TaggedField',   ftWideString, 40);
  LTable.FieldDefs.Add('NamedExcluded', ftWideString, 40);
  LTable.FieldDefs.Add('BlobField',     ftBlob);
  LTable.FieldDefs.Add('CurrencyField', ftCurrency);
  LTable.CreateDataSet;

  LTable.FieldByName('TaggedField').Tag := -2;

  LTable.Append;
  LTable.FieldByName('VisibleText').AsString := 'visible';
  LTable.FieldByName('TaggedField').AsString := 'tagged';
  LTable.FieldByName('NamedExcluded').AsString := 'excluded-by-name';
  LTable.FieldByName('CurrencyField').AsCurrency := 100.00;
  LTable.Post;

  Result := LTable;
end;

function TExcelExport4DCoreTests.MakeSheet(const AName: string;
  ADataSet: TDataSet): TSheetRequest;
begin
  Result.Name := AName;
  Result.DataSet := ADataSet;
end;

function TExcelExport4DCoreTests.FindFieldContext(
  const AContext: TSheetRenderContext; const AFieldName: string): TFieldContext;
var
  I: Integer;
begin
  for I := 0 to High(AContext.Fields) do
    if SameText(AContext.Fields[I].Field.FieldName, AFieldName) then
      Exit(AContext.Fields[I]);

  raise Exception.CreateFmt('Field context "%s" was not found.', [AFieldName]);
end;

procedure TExcelExport4DCoreTests.AssertFieldNameArrayEquals(const AExpected,
  AActual: TArray<string>);
var
  I: Integer;
begin
  Assert.AreEqual(Length(AExpected), Length(AActual),
    Format('Expected %d field names, got %d.',
      [Length(AExpected), Length(AActual)]));

  for I := 0 to High(AExpected) do
    Assert.AreEqual(AExpected[I], AActual[I],
      Format('Field name mismatch at index %d. Expected "%s", got "%s".',
        [I, AExpected[I], AActual[I]]));
end;

procedure TExcelExport4DCoreTests.Setup;
begin
  FTable := BuildFilterTable;
  FProbe := TExcelExportProbe.Create;
  FProbeRef := FProbe as IExcelExport;
end;

procedure TExcelExport4DCoreTests.TearDown;
begin
  FProbeRef := nil;
  FProbe := nil;
  FTable.Free;
end;

procedure TExcelExport4DCoreTests.ShouldExportField_IncludesFieldWithoutMatchingExclusions;
begin
  Assert.IsTrue(FProbe.ExposedShouldExportField(FTable.FieldByName('VisibleText')),
    'VisibleText should be exportable before any matching exclusion is configured.');
end;

procedure TExcelExport4DCoreTests.ShouldExportField_ExcludesFieldWithMatchingSkipTag;
begin
  FProbe.SkipTagged(-2);

  Assert.IsFalse(FProbe.ExposedShouldExportField(FTable.FieldByName('TaggedField')),
    'TaggedField must be excluded when SkipTagged(-2) is active.');
end;

procedure TExcelExport4DCoreTests.ShouldExportField_ExcludesFieldByNameCaseInsensitive;
begin
  FProbe.ExcludeFieldName('namedexcluded');

  Assert.IsFalse(FProbe.ExposedShouldExportField(FTable.FieldByName('NamedExcluded')),
    'NamedExcluded must be excluded case-insensitively by field name.');
end;

procedure TExcelExport4DCoreTests.ShouldExportField_ExcludesFieldByType;
begin
  FProbe.ExcludeFieldType(ftBlob);

  Assert.IsFalse(FProbe.ExposedShouldExportField(FTable.FieldByName('BlobField')),
    'BlobField must be excluded when ftBlob is in the excluded type list.');
end;

procedure TExcelExport4DCoreTests.CollectExportFields_CombinedExclusions_ReturnsExactFieldSetInOriginalOrder;
var
  LActual: TArray<string>;
begin
  FProbe.SkipTagged(-2);
  FProbe.ExcludeFieldName('NamedExcluded');
  FProbe.ExcludeFieldType(ftBlob);

  LActual := FProbe.ExposedCollectFieldNames(FTable);

  AssertFieldNameArrayEquals(['VisibleText', 'CurrencyField'], LActual);
end;

procedure TExcelExport4DCoreTests.ResolveStyle_NoRule_ReturnsEmptyStyle;
var
  LStyle: TResolvedStyle;
begin
  LStyle := FProbe.ExposedResolveStyle(FTable.FieldByName('VisibleText'));

  Assert.IsFalse(LStyle.HasAlignment, 'No-rule style must not define alignment.');
  Assert.IsFalse(LStyle.HasNumberFormat, 'No-rule style must not define number format.');
  Assert.IsFalse(LStyle.HasWrapText, 'No-rule style must not define wrap text.');
  Assert.IsFalse(LStyle.HasAutoFit, 'No-rule style must not define auto-fit.');
  Assert.IsFalse(LStyle.HasWidth, 'No-rule style must not define width.');
  Assert.IsFalse(LStyle.HasStoreAsNumber, 'No-rule style must not define StoreAsNumber.');
  Assert.IsFalse(LStyle.HasStoreAsText, 'No-rule style must not define StoreAsText.');
end;

procedure TExcelExport4DCoreTests.ResolveStyle_FieldTypeRule_ResolvesAllExplicitAttributes;
var
  LStyle: TResolvedStyle;
begin
  FProbe.RuleByFieldType(ftCurrency)
    .Alignment(xhaRight)
    .NumberFormat('#,##0.00')
    .WrapText(True)
    .AutoFit(True)
    .Width(22)
    .StoreAsNumber(True)
    .StoreAsText(True)
    .Done;

  LStyle := FProbe.ExposedResolveStyle(FTable.FieldByName('CurrencyField'));

  Assert.IsTrue(LStyle.HasAlignment, 'Field-type rule must define alignment.');
  Assert.AreEqual(Integer(xhaRight), Integer(LStyle.Alignment),
    'Field-type rule alignment mismatch.');
  Assert.IsTrue(LStyle.HasNumberFormat, 'Field-type rule must define number format.');
  Assert.AreEqual('#,##0.00', LStyle.NumberFormat, 'Field-type rule number format mismatch.');
  Assert.IsTrue(LStyle.HasWrapText, 'Field-type rule must define wrap text.');
  Assert.IsTrue(LStyle.WrapText, 'Field-type rule wrap text mismatch.');
  Assert.IsTrue(LStyle.HasAutoFit, 'Field-type rule must define auto-fit.');
  Assert.IsTrue(LStyle.AutoFit, 'Field-type rule auto-fit mismatch.');
  Assert.IsTrue(LStyle.HasWidth, 'Field-type rule must define width.');
  Assert.AreEqual(22.0, LStyle.Width, 0.0001, 'Field-type rule width mismatch.');
  Assert.IsTrue(LStyle.HasStoreAsNumber, 'Field-type rule must define StoreAsNumber.');
  Assert.IsTrue(LStyle.StoreAsNumber, 'Field-type rule StoreAsNumber mismatch.');
  Assert.IsTrue(LStyle.HasStoreAsText, 'Field-type rule must define StoreAsText.');
  Assert.IsTrue(LStyle.StoreAsText, 'Field-type rule StoreAsText mismatch.');
end;

procedure TExcelExport4DCoreTests.ResolveStyle_FieldNameRule_OverridesOnlyExplicitAttributesFromFieldTypeRule;
var
  LStyle: TResolvedStyle;
begin
  FProbe.RuleByFieldType(ftWideString)
    .Alignment(xhaLeft)
    .NumberFormat('@')
    .Width(25)
    .StoreAsNumber(False)
    .Done;

  FProbe.RuleByFieldName('VisibleText')
    .Alignment(xhaCenter)
    .WrapText(True)
    .Done;

  LStyle := FProbe.ExposedResolveStyle(FTable.FieldByName('VisibleText'));

  Assert.IsTrue(LStyle.HasAlignment, 'Merged style must define alignment.');
  Assert.AreEqual(Integer(xhaCenter), Integer(LStyle.Alignment),
    'Field-name rule must override field-type alignment.');

  Assert.IsTrue(LStyle.HasNumberFormat, 'Number format from field-type rule must remain.');
  Assert.AreEqual('@', LStyle.NumberFormat,
    'Field-name rule must not clear number format set by field-type rule.');

  Assert.IsTrue(LStyle.HasWidth, 'Width from field-type rule must remain.');
  Assert.AreEqual(25.0, LStyle.Width, 0.0001,
    'Field-name rule must not clear width set by field-type rule.');

  Assert.IsTrue(LStyle.HasWrapText, 'Field-name rule must define wrap text.');
  Assert.IsTrue(LStyle.WrapText, 'Field-name wrap-text override mismatch.');

  Assert.IsTrue(LStyle.HasStoreAsNumber,
    'StoreAsNumber from field-type rule must remain present in the merged style.');
  Assert.IsFalse(LStyle.StoreAsNumber,
    'Field-name rule must not change StoreAsNumber when it does not set it.');
end;

procedure TExcelExport4DCoreTests.ResolveStyle_FieldNameLookup_IsCaseInsensitive;
var
  LStyle: TResolvedStyle;
begin
  FProbe.RuleByFieldName('visibletext')
    .Alignment(xhaRight)
    .Done;

  LStyle := FProbe.ExposedResolveStyle(FTable.FieldByName('VisibleText'));

  Assert.IsTrue(LStyle.HasAlignment,
    'Field-name lookup must match case-insensitively.');
  Assert.AreEqual(Integer(xhaRight), Integer(LStyle.Alignment),
    'Case-insensitive field-name rule lookup mismatch.');
end;

procedure TExcelExport4DCoreTests.RuleBuilder_Width_RejectsNonPositiveValues;
begin
  Assert.WillRaise(
    procedure
    begin
      FProbe.RuleByFieldName('VisibleText')
        .Width(0);
    end,
    Exception,
    'Rule builder must reject zero column width.');

  Assert.WillRaise(
    procedure
    begin
      FProbe.RuleByFieldName('VisibleText')
        .Width(-1);
    end,
    Exception,
    'Rule builder must reject negative column width.');
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_AssignsDefaultDateAndDateTimeFormats;
var
  LDemo: TFDMemTable;
  LContext: TSheetRenderContext;
begin
  LDemo := TExcelExport4DDemoData.BuildSampleDataSet(nil);
  try
    FProbe.FromDataSet(LDemo);
    FProbe.ResetUsedSheetNames;

    LContext := FProbe.ExposedBuildSheetContext(0, MakeSheet('', LDemo));

    Assert.AreEqual('yyyy-mm-dd',
      FindFieldContext(LContext, 'ServiceDate').EffectiveNumberFormat,
      'ServiceDate must receive the default date number format.');

    Assert.AreEqual('yyyy-mm-dd hh:mm:ss',
      FindFieldContext(LContext, 'CreatedAt').EffectiveNumberFormat,
      'CreatedAt must receive the default date-time number format.');

    Assert.AreEqual('yyyy-mm-dd hh:mm:ss',
      FindFieldContext(LContext, 'UpdatedAt').EffectiveNumberFormat,
      'UpdatedAt must receive the default timestamp number format.');
  finally
    LDemo.Free;
  end;
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_NonMemoFieldInheritsGlobalAutoFit;
var
  LDemo: TFDMemTable;
  LContext: TSheetRenderContext;
  LFieldCtx: TFieldContext;
begin
  LDemo := TExcelExport4DDemoData.BuildSampleDataSet(nil);
  try
    FProbe.FromDataSet(LDemo);
    FProbe.GlobalAutoFit(True);
    FProbe.ResetUsedSheetNames;

    LContext := FProbe.ExposedBuildSheetContext(0, MakeSheet('', LDemo));
    LFieldCtx := FindFieldContext(LContext, 'CustomerName');

    Assert.IsTrue(LFieldCtx.EffectiveAutoFit,
      'Non-memo fields must inherit GlobalAutoFit(True) when no rule overrides it.');
    Assert.IsTrue(LFieldCtx.EffectiveWidth > 0,
      'Non-memo fields with auto-fit enabled must receive a heuristic width in the resolved context.');
  finally
    LDemo.Free;
  end;
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_MemoDefaultsToWrapTrueAndAutoFitFalse;
var
  LDemo: TFDMemTable;
  LContext: TSheetRenderContext;
  LFieldCtx: TFieldContext;
begin
  LDemo := TExcelExport4DDemoData.BuildSampleDataSet(nil);
  try
    FProbe.FromDataSet(LDemo);
    FProbe.GlobalAutoFit(True);
    FProbe.ResetUsedSheetNames;

    LContext := FProbe.ExposedBuildSheetContext(0, MakeSheet('', LDemo));
    LFieldCtx := FindFieldContext(LContext, 'Notes');

    Assert.IsTrue(LFieldCtx.EffectiveWrapText,
      'Memo fields must default to WrapText=True.');
    Assert.IsFalse(LFieldCtx.EffectiveAutoFit,
      'Memo fields must default to AutoFit=False even when GlobalAutoFit(True) is enabled.');
    Assert.AreEqual(0.0, LFieldCtx.EffectiveWidth, 0.0001,
      'Memo fields without explicit width must keep EffectiveWidth=0 when auto-fit is disabled.');
  finally
    LDemo.Free;
  end;
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_ExplicitWidthAndStoreAsNumber_AreReflected;
var
  LDemo: TFDMemTable;
  LContext: TSheetRenderContext;
  LFieldCtx: TFieldContext;
begin
  LDemo := TExcelExport4DDemoData.BuildSampleDataSet(nil);
  try
    FProbe.FromDataSet(LDemo);
    FProbe.RuleByFieldName('OnlyDateTimeCompact')
      .Alignment(xhaCenter)
      .NumberFormat('0')
      .StoreAsNumber(True)
      .Width(18)
      .Done;
    FProbe.ResetUsedSheetNames;

    LContext := FProbe.ExposedBuildSheetContext(0, MakeSheet('', LDemo));
    LFieldCtx := FindFieldContext(LContext, 'OnlyDateTimeCompact');

    Assert.AreEqual(Integer(xhaCenter), Integer(LFieldCtx.EffectiveAlignment),
      'Effective alignment mismatch.');
    Assert.AreEqual('0', LFieldCtx.EffectiveNumberFormat,
      'Effective number format mismatch.');
    Assert.IsTrue(LFieldCtx.StoreAsNumber,
      'StoreAsNumber must be reflected in the field context.');
    Assert.IsFalse(LFieldCtx.StoreAsText,
      'StoreAsText must remain False when only StoreAsNumber is requested.');
    Assert.IsTrue(LFieldCtx.HasExplicitWidth,
      'HasExplicitWidth must be True when Width is set explicitly by rule.');
    Assert.AreEqual(18.0, LFieldCtx.EffectiveWidth, 0.0001,
      'Explicit width must be reflected in EffectiveWidth.');
  finally
    LDemo.Free;
  end;
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_StoreAsText_OverridesStoreAsNumber_AndDefaultsToTextNumberFormat;
var
  LDemo: TFDMemTable;
  LContext: TSheetRenderContext;
  LFieldCtx: TFieldContext;
begin
  LDemo := TExcelExport4DDemoData.BuildSampleDataSet(nil);
  try
    FProbe.FromDataSet(LDemo);
    FProbe.RuleByFieldName('ID')
      .StoreAsNumber(True)
      .StoreAsText(True)
      .Done;
    FProbe.ResetUsedSheetNames;

    LContext := FProbe.ExposedBuildSheetContext(0, MakeSheet('', LDemo));
    LFieldCtx := FindFieldContext(LContext, 'ID');

    Assert.IsTrue(LFieldCtx.StoreAsText,
      'StoreAsText must be reflected in the field context.');
    Assert.IsFalse(LFieldCtx.StoreAsNumber,
      'StoreAsText must win over StoreAsNumber when both are configured.');
    Assert.AreEqual('@', LFieldCtx.EffectiveNumberFormat,
      'StoreAsText must default the number format to text when no explicit NumberFormat is set.');
  finally
    LDemo.Free;
  end;
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_UsesTitleAsFallbackFirstSheetName;
var
  LContext: TSheetRenderContext;
begin
  FProbe.FromDataSet(FTable);
  FProbe.WithTitle('Main Report');
  FProbe.ResetUsedSheetNames;

  LContext := FProbe.ExposedBuildSheetContext(0, MakeSheet('', FTable));

  Assert.AreEqual('Main Report', LContext.SheetName,
    'The first unnamed sheet must fall back to the export title.');
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_DefaultUnnamedSheet_UsesGeneratedName;
var
  LContext: TSheetRenderContext;
begin
  FProbe.FromDataSet(FTable);
  FProbe.WithTitle('');
  FProbe.ResetUsedSheetNames;

  LContext := FProbe.ExposedBuildSheetContext(1, MakeSheet('', FTable));

  Assert.AreEqual('Sheet2', LContext.SheetName,
    'An unnamed second sheet without title fallback must use the generated Excel-style name.');
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_NormalizesAndDeduplicatesSheetNames;
var
  LFirst: TSheetRenderContext;
  LSecond: TSheetRenderContext;
begin
  FProbe.FromDataSet(FTable);
  FProbe.ResetUsedSheetNames;

  LFirst := FProbe.ExposedBuildSheetContext(0, MakeSheet('View/A', FTable));
  LSecond := FProbe.ExposedBuildSheetContext(1, MakeSheet('View/A', FTable));

  Assert.AreEqual('View_A', LFirst.SheetName,
    'Forbidden characters must be normalized to underscores.');
  Assert.AreEqual('View_A (2)', LSecond.SheetName,
    'Duplicated normalized sheet names must be deduplicated with a numeric suffix.');
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_TruncatesLongSheetNamesToThirtyOneCharacters;
var
  LContext: TSheetRenderContext;
  LLongName: string;
begin
  FProbe.FromDataSet(FTable);
  FProbe.ResetUsedSheetNames;
  LLongName := '1234567890123456789012345678901234567890';

  LContext := FProbe.ExposedBuildSheetContext(0, MakeSheet(LLongName, FTable));

  Assert.IsTrue(Length(LContext.SheetName) <= 31,
    Format('Excel sheet names must not exceed 31 characters. Got %d: [%s].',
      [Length(LContext.SheetName), LContext.SheetName]));
end;

procedure TExcelExport4DCoreTests.BuildSheetContext_ModeFields_FlagsAreSet;
var
  LContext: TSheetRenderContext;
begin
  FProbe.FromDataSet(FTable);
  FProbe.ModeFields(False);
  FProbe.ResetUsedSheetNames;

  LContext := FProbe.ExposedBuildSheetContext(0, MakeSheet('', FTable));

  Assert.IsTrue(LContext.IsFieldsMode,
    'BuildSheetContext must mark the context as fields mode after ModeFields(False).');
  Assert.IsFalse(LContext.IncludeBasicFieldMetadata,
    'The current fields-mode test contract uses field names only, not basic metadata expansion.');
end;

procedure TExcelExport4DCoreTests.ValidateBeforeExecute_RejectsMissingDataset;
begin
  Assert.WillRaise(
    procedure
    begin
      FProbe.ExposedValidateBeforeExecute;
    end,
    Exception,
    'ValidateBeforeExecute must reject a missing dataset configuration.');
end;

procedure TExcelExport4DCoreTests.ValidateBeforeExecute_RejectsInactiveDataset;
var
  LInactive: TFDMemTable;
begin
  LInactive := TFDMemTable.Create(nil);
  try
    LInactive.FieldDefs.Add('ID', ftInteger);
    LInactive.CreateDataSet;
    LInactive.Close;

    FProbe.FromDataSet(LInactive);

    Assert.WillRaise(
      procedure
      begin
        FProbe.ExposedValidateBeforeExecute;
      end,
      Exception,
      'ValidateBeforeExecute must reject inactive datasets.');
  finally
    LInactive.Free;
  end;
end;

procedure TExcelExport4DCoreTests.ValidateBeforeExecute_RejectsNonXlsxSaveAsFileName;
begin
  FProbe.FromDataSet(FTable);
  FProbe.SaveAs('invalid-extension.xls');

  Assert.WillRaise(
    procedure
    begin
      FProbe.ExposedValidateBeforeExecute;
    end,
    Exception,
    'ValidateBeforeExecute must reject SaveAs file names that do not use .xlsx.');
end;

procedure TExcelExport4DCoreTests.ValidateBeforeExecute_AcceptsFieldsModeOnActiveDataset;
begin
  FProbe.FromDataSet(FTable);
  FProbe.ModeFields(False);

  Assert.WillNotRaise(
    procedure
    begin
      FProbe.ExposedValidateBeforeExecute;
    end);
end;

{ ============================== }
{ == TExcelExport4DSmokeTests == }
{ ============================== }

procedure TExcelExport4DSmokeTests.Setup;
begin
  FTable := TExcelExport4DDemoData.BuildSampleDataSet(nil);
  FProbe := TExcelExportProbe.Create;
  FProbeRef := FProbe as IExcelExport;
end;

procedure TExcelExport4DSmokeTests.TearDown;
begin
  FProbeRef := nil;
  FProbe := nil;
  FTable.Free;
end;

procedure TExcelExport4DSmokeTests.FluentConfiguration_CanBeBuiltWithoutException;
begin
  Assert.WillNotRaise(
    procedure
    begin
      FProbe.FromDataSet(FTable);
      FProbe.WithTitle('ExcelExport4D Test');
      FProbe.StartVisible(False);
      FProbe.ShowAfterExport(False);
      FProbe.ForceQuitAtEnd(True);
      FProbe.SkipTagged(-2);
      FProbe.ExcludeFieldNames(['DebugInfo', 'RowVersion']);
      FProbe.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream]);
      FProbe.BooleanText('Yes', 'No');
      FProbe.HeaderBold(True);
      FProbe.HeaderAlignment(xhaCenter);
      FProbe.BorderBlock(True);
      FProbe.GlobalAutoFit(True);

      FProbe.RuleByFieldType(ftWideString)
        .Alignment(xhaLeft)
        .AutoFit(True)
        .Done;

      FProbe.RuleByFieldType(ftCurrency)
        .Alignment(xhaRight)
        .NumberFormat('#,##0.00')
        .AutoFit(True)
        .Done;

      FProbe.RuleByFieldName('CreatedAt')
        .Alignment(xhaCenter)
        .NumberFormat('yyyy-mm-dd hh:mm:ss')
        .AutoFit(True)
        .Done;

      FProbe.RuleByFieldName('OnlyDateTimeCompact')
        .Alignment(xhaCenter)
        .StoreAsText(True)
        .AutoFit(True)
        .Done;

      FProbe.RuleByFieldName('JapaneseDateText')
        .Alignment(xhaCenter)
        .StoreAsText(True)
        .AutoFit(True)
        .Done;
    end);
end;

procedure TExcelExport4DSmokeTests.Execute_Probe_DataMode_DoesNotRaise_AndCapturesContexts;
begin
  Assert.WillNotRaise(
    procedure
    begin
      FProbe.FromDataSet(FTable);
      FProbe.WithTitle('Main Title');
      FProbe.AddSheet('Main Title', FTable);
      FProbe.AddSheet('View/A', FTable);
      FProbe.Execute;
    end);

  Assert.IsTrue(FProbe.BeginCalled,
    'Probe backend must record DoBeginExport during Execute.');
  Assert.IsTrue(FProbe.EndCalled,
    'Probe backend must record DoEndExport during Execute.');
  Assert.IsTrue(FProbe.Succeeded,
    'Probe backend must observe a successful Execute flow.');
  Assert.AreEqual(3, Length(FProbe.RenderedContexts),
    'Probe execution must capture one rendered context per configured sheet.');

  Assert.AreEqual('Main Title', FProbe.RenderedContexts[0].SheetName,
    'First rendered sheet name mismatch.');
  Assert.AreEqual('Main Title (2)', FProbe.RenderedContexts[1].SheetName,
    'Second rendered sheet name mismatch after deduplication.');
  Assert.AreEqual('View_A', FProbe.RenderedContexts[2].SheetName,
    'Third rendered sheet name mismatch after normalization.');
  Assert.IsFalse(FProbe.RenderedContexts[0].IsFieldsMode,
    'Data-mode execution must not mark the rendered context as fields mode.');
end;

procedure TExcelExport4DSmokeTests.Execute_Probe_FieldsMode_DoesNotRaise_AndMarksFieldsMode;
begin
  Assert.WillNotRaise(
    procedure
    begin
      FProbe.FromDataSet(FTable);
      FProbe.WithTitle('Field List');
      FProbe.ModeFields(False);
      FProbe.Execute;
    end);

  Assert.AreEqual(1, Length(FProbe.RenderedContexts),
    'Fields-mode probe execution must render exactly one sheet in this scenario.');
  Assert.IsTrue(FProbe.RenderedContexts[0].IsFieldsMode,
    'Fields-mode execution must mark the rendered context as fields mode.');
  Assert.IsFalse(FProbe.RenderedContexts[0].IncludeBasicFieldMetadata,
    'The current fields-mode contract uses field-name export only.');
end;


procedure TExcelExport4DSmokeTests.Execute_Probe_RenderFailure_CallsDoEndWithFalse;
var
  LProbe: TExcelExportFailingRenderProbe;
  LRef: IExcelExport;
begin
  LProbe := TExcelExportFailingRenderProbe.Create;
  LRef := LProbe as IExcelExport;
  try
    LProbe.FromDataSet(FTable);

    Assert.WillRaise(
      procedure
      begin
        LProbe.Execute;
      end,
      Exception,
      'Execute must propagate render failures.');

    Assert.IsTrue(LProbe.BeginCalled,
      'DoBeginExport must be called before rendering.');
    Assert.IsTrue(LProbe.EndCalled,
      'DoEndExport must be called when rendering fails after backend startup.');
    Assert.IsFalse(LProbe.Succeeded,
      'DoEndExport must receive False when rendering fails.');
    Assert.AreEqual(1, Length(LProbe.RenderedContexts),
      'Render failure probe must capture the context attempted before the forced failure.');
  finally
    LRef := nil;
  end;
end;

procedure TExcelExport4DSmokeTests.Execute_Probe_BeginFailure_DoesNotCallDoEnd;
var
  LProbe: TExcelExportFailingBeginProbe;
  LRef: IExcelExport;
begin
  LProbe := TExcelExportFailingBeginProbe.Create;
  LRef := LProbe as IExcelExport;
  try
    LProbe.FromDataSet(FTable);

    Assert.WillRaise(
      procedure
      begin
        LProbe.Execute;
      end,
      Exception,
      'Execute must propagate begin failures.');

    Assert.IsTrue(LProbe.BeginCalled,
      'DoBeginExport must have been entered.');
    Assert.IsFalse(LProbe.EndCalled,
      'DoEndExport must not be called by the core if DoBeginExport fails.');
    Assert.IsFalse(LProbe.Succeeded,
      'A begin failure must not be reported as a successful export.');
    Assert.AreEqual(0, Length(LProbe.RenderedContexts),
      'No sheet context should be rendered if DoBeginExport fails.');
  finally
    LRef := nil;
  end;
end;

procedure TExcelExport4DSmokeTests.Execute_OpenXml_DataMode_CreatesValidXlsxPackage;

var
  LFileName: string;
  LExport: IExcelExport;
begin
  LFileName := BuildTempXlsxFileName;

  if FileExists(LFileName) then
    DeleteFile(LFileName);

  try
    LExport := TExcelExportXlsx.New;

    LExport
      .FromDataSet(FTable)
      .WithTitle('OpenXML Package Test')
      .SaveAs(LFileName)
      .SkipTagged(-2)
      .ExcludeFieldNames(['DebugInfo', 'RowVersion'])
      .ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
      .Execute;

    Assert.IsTrue(FileExists(LFileName),
      'OpenXML export must create the target .xlsx file.');

    Assert.IsTrue(ZipContainsPart(LFileName, '[Content_Types].xml'),
      'The .xlsx package must contain [Content_Types].xml.');

    Assert.IsTrue(ZipContainsPart(LFileName, '_rels/.rels'),
      'The .xlsx package must contain the root relationships file.');

    Assert.IsTrue(ZipContainsPart(LFileName, 'xl/workbook.xml'),
      'The .xlsx package must contain xl/workbook.xml.');

    Assert.IsTrue(ZipContainsPart(LFileName, 'xl/_rels/workbook.xml.rels'),
      'The .xlsx package must contain workbook relationships.');

    Assert.IsTrue(ZipContainsPart(LFileName, 'xl/styles.xml'),
      'The .xlsx package must contain xl/styles.xml.');

    Assert.IsTrue(ZipContainsPart(LFileName, 'xl/worksheets/sheet1.xml'),
      'The .xlsx package must contain the first worksheet XML.');
  finally
    LExport := nil;

    if FileExists(LFileName) then
      DeleteFile(LFileName);
  end;
end;

procedure TExcelExport4DSmokeTests.Execute_OpenXml_DataMode_WritesExpectedContentAndExcludesFields;
var
  LFileName: string;
  LSheetXml: string;
  LExport: IExcelExport;
begin
  LFileName := BuildTempXlsxFileName;

  if FileExists(LFileName) then
    DeleteFile(LFileName);

  try
    LExport := TExcelExportXlsx.New;

    LExport
      .FromDataSet(FTable)
      .WithTitle('OpenXML Content Test')
      .SaveAs(LFileName)
      .SkipTagged(-2)
      .ExcludeFieldNames(['DebugInfo', 'RowVersion'])
      .ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
      .Execute;

    Assert.IsTrue(FileExists(LFileName),
      'OpenXML export must create the target .xlsx file.');

    LSheetXml := ReadZipPartText(LFileName, 'xl/worksheets/sheet1.xml');

    Assert.IsTrue(LSheetXml.Contains('Customer'),
      'The worksheet XML must contain the Customer header.');

    Assert.IsTrue(LSheetXml.Contains('Building'),
      'The worksheet XML must contain the Building header.');

    Assert.IsTrue(LSheetXml.Contains('Status'),
      'The worksheet XML must contain the Status header.');

    Assert.IsTrue(LSheetXml.Contains('Japanese Date Text'),
      'The worksheet XML must contain the Japanese Date Text header.');

    Assert.IsTrue(
      LSheetXml.Contains(string(#$5E74)) or
      LSheetXml.Contains(string(#$6708)) or
      LSheetXml.Contains(string(#$65E5)),
      'The worksheet XML must preserve Japanese date markers.');

    Assert.IsFalse(LSheetXml.Contains('Debug Info'),
      'DebugInfo must be excluded by field name and must not appear in the worksheet XML.');

    Assert.IsFalse(LSheetXml.Contains('Row Version'),
      'RowVersion must be excluded by field name and must not appear in the worksheet XML.');

    Assert.IsFalse(LSheetXml.Contains('Payload Blob'),
      'PayloadBlob must be excluded by field type and must not appear in the worksheet XML.');

    Assert.IsFalse(LSheetXml.Contains('Internal Code'),
      'InternalCode must be excluded by Tag and must not appear in the worksheet XML.');
  finally
    LExport := nil;

    if FileExists(LFileName) then
      DeleteFile(LFileName);
  end;
end;

procedure TExcelExport4DSmokeTests.Execute_OpenXml_MultiSheet_CreatesExpectedSheetsAndWorkbookEntries;
var
  LFileName: string;
  LWorkbookXml: string;
  LExport: IExcelExport;
begin
  LFileName := BuildTempXlsxFileName;

  if FileExists(LFileName) then
    DeleteFile(LFileName);

  try
    LExport := TExcelExportXlsx.New;

    LExport
      .FromDataSet(FTable)
      .WithTitle('Main Title')
      .AddSheet('Main Title', FTable)
      .AddSheet('View/A', FTable)
      .SaveAs(LFileName)
      .SkipTagged(-2)
      .ExcludeFieldNames(['DebugInfo', 'RowVersion'])
      .ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
      .Execute;

    Assert.IsTrue(FileExists(LFileName),
      'OpenXML multi-sheet export must create the target .xlsx file.');

    Assert.IsTrue(ZipContainsPart(LFileName, 'xl/worksheets/sheet1.xml'),
      'The .xlsx package must contain sheet1.xml.');

    Assert.IsTrue(ZipContainsPart(LFileName, 'xl/worksheets/sheet2.xml'),
      'The .xlsx package must contain sheet2.xml.');

    Assert.IsTrue(ZipContainsPart(LFileName, 'xl/worksheets/sheet3.xml'),
      'The .xlsx package must contain sheet3.xml.');

    LWorkbookXml := ReadZipPartText(LFileName, 'xl/workbook.xml');

    Assert.IsTrue(LWorkbookXml.Contains('Main Title'),
      'The workbook XML must contain the first sheet name based on the export title.');

    Assert.IsTrue(LWorkbookXml.Contains('Main Title (2)'),
      'The workbook XML must contain the deduplicated second sheet name.');

    Assert.IsTrue(LWorkbookXml.Contains('View_A'),
      'The workbook XML must contain the normalized third sheet name.');
  finally
    LExport := nil;

    if FileExists(LFileName) then
      DeleteFile(LFileName);
  end;
end;

procedure TExcelExport4DSmokeTests.Execute_OpenXml_StoreAsText_WritesNumericFieldAsInlineString;
var
  LFileName: string;
  LSheetXml: string;
  LCellXml: string;
  LExpectedText: string;
  LExport: IExcelExport;
begin
  LFileName := BuildTempXlsxFileName;

  if FileExists(LFileName) then
    DeleteFile(LFileName);

  FTable.First;
  LExpectedText := FTable.FieldByName('ID').AsString;

  try
    LExport := TExcelExportXlsx.New;

    LExport
      .FromDataSet(FTable)
      .WithTitle('OpenXML StoreAsText Test')
      .SaveAs(LFileName)
      .RuleByFieldName('ID')
        .StoreAsText(True)
        .Done
      .Execute;

    LSheetXml := ReadZipPartText(LFileName, 'xl/worksheets/sheet1.xml');
    LCellXml := ExtractCellXml(LSheetXml, 'B3');

    Assert.IsTrue(LCellXml.Contains('t="inlineStr"'),
      'StoreAsText must write the numeric ID field as an inline string.');

    Assert.IsTrue(LCellXml.Contains(Format('>%s</t>', [LExpectedText])),
      Format('The B3 inline string cell must contain the first ID value (%s) as text.',
        [LExpectedText]));

    Assert.IsFalse(LCellXml.Contains('<v>'),
      'StoreAsText must not write the B3 cell as a numeric value element.');
  finally
    LExport := nil;

    if FileExists(LFileName) then
      DeleteFile(LFileName);
  end;
end;


procedure TExcelExport4DSmokeTests.Execute_OpenXml_StoreAsText_AppliesTextNumberFormat;
var
  LFileName: string;
  LSheetXml: string;
  LStylesXml: string;
  LCellXml: string;
  LXfXml: string;
  LStyleIndexText: string;
  LStyleIndex: Integer;
  LExport: IExcelExport;
begin
  LFileName := BuildTempXlsxFileName;

  if FileExists(LFileName) then
    DeleteFile(LFileName);

  try
    LExport := TExcelExportXlsx.New;

    LExport
      .FromDataSet(FTable)
      .WithTitle('OpenXML StoreAsText Style Test')
      .SaveAs(LFileName)
      .RuleByFieldName('ID')
        .StoreAsText(True)
        .Done
      .Execute;

    LSheetXml := ReadZipPartText(LFileName, 'xl/worksheets/sheet1.xml');
    LStylesXml := ReadZipPartText(LFileName, 'xl/styles.xml');
    LCellXml := ExtractCellXml(LSheetXml, 'B3');

    LStyleIndexText := ExtractXmlAttribute(LCellXml, 's');
    Assert.IsTrue(LStyleIndexText <> EmptyStr,
      'StoreAsText cell B3 must declare an explicit style index.');

    LStyleIndex := StrToInt(LStyleIndexText);
    LXfXml := ExtractCellXfXml(LStylesXml, LStyleIndex);

    Assert.IsTrue(LXfXml.Contains('numFmtId="49"'),
      'StoreAsText style must use OpenXML built-in numFmtId 49 (Text).');
  finally
    LExport := nil;

    if FileExists(LFileName) then
      DeleteFile(LFileName);
  end;
end;


procedure TExcelExport4DSmokeTests.Execute_OpenXml_StoreAsNumber_WritesTextFieldAsNumericValue;
var
  LFileName: string;
  LSheetXml: string;
  LCellXml: string;
  LExpectedXmlValue: string;
  LExport: IExcelExport;
begin
  LFileName := BuildTempXlsxFileName;

  if FileExists(LFileName) then
    DeleteFile(LFileName);

  FTable.First;
  LExpectedXmlValue := FloatToStr(
    StrToFloat(FTable.FieldByName('AmountAsText').AsString,
      TFormatSettings.Invariant),
    TFormatSettings.Invariant
  );

  try
    LExport := TExcelExportXlsx.New;

    LExport
      .FromDataSet(FTable)
      .WithTitle('OpenXML StoreAsNumber Test')
      .SaveAs(LFileName)
      .ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
      .RuleByFieldName('AmountAsText')
        .NumberFormat('#,##0.00')
        .StoreAsNumber(True)
        .Done
      .Execute;

    LSheetXml := ReadZipPartText(LFileName, 'xl/worksheets/sheet1.xml');
    LCellXml := ExtractCellXml(LSheetXml, 'J3');

    Assert.IsTrue(LCellXml.Contains('<v>'),
      'StoreAsNumber must write AmountAsText as a numeric value element.');

    Assert.IsTrue(LCellXml.Contains(Format('<v>%s</v>', [LExpectedXmlValue])),
      Format('The J3 numeric cell must contain the converted first AmountAsText value (%s).',
        [LExpectedXmlValue]));

    Assert.IsFalse(LCellXml.Contains('t="inlineStr"'),
      'StoreAsNumber must not write the J3 cell as an inline string when conversion succeeds.');
  finally
    LExport := nil;

    if FileExists(LFileName) then
      DeleteFile(LFileName);
  end;
end;

{$IFDEF RUN_EXCEL_INTEGRATION_TESTS}
procedure TExcelExport4DSmokeTests.Execute_Com_DataMode_DoesNotRaise;
begin
  Assert.WillNotRaise(
    procedure
    var
      LExport: IExcelExport;
    begin
      LExport := TExcelExport.New;
      LExport.FromDataSet(FTable);
      LExport.WithTitle('ExcelExport4D Test Data');
      LExport.StartVisible(False);
      LExport.ShowAfterExport(False);
      LExport.ForceQuitAtEnd(True);
      LExport.SkipTagged(-2);
      LExport.ExcludeFieldNames(['DebugInfo', 'RowVersion']);
      LExport.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream]);
      LExport.BooleanText('Yes', 'No');
      LExport.HeaderBold(True);
      LExport.HeaderAlignment(xhaCenter);
      LExport.BorderBlock(True);
      LExport.GlobalAutoFit(True);

      LExport.RuleByFieldType(ftWideString)
        .Alignment(xhaLeft)
        .AutoFit(True)
        .Done;

      LExport.RuleByFieldType(ftCurrency)
        .Alignment(xhaRight)
        .NumberFormat('#,##0.00')
        .AutoFit(True)
        .Done;

      LExport.RuleByFieldName('OnlyDateTimeCompact')
        .Alignment(xhaCenter)
        .StoreAsText(True)
        .AutoFit(True)
        .Done;

      LExport.RuleByFieldName('JapaneseDateText')
        .Alignment(xhaCenter)
        .StoreAsText(True)
        .AutoFit(True)
        .Done;

      LExport.Execute;
    end);
end;

procedure TExcelExport4DSmokeTests.Execute_Com_FieldsMode_DoesNotRaise;
begin
  Assert.WillNotRaise(
    procedure
    var
      LExport: IExcelExport;
    begin
      LExport := TExcelExport.New;
      LExport.FromDataSet(FTable);
      LExport.WithTitle('ExcelExport4D Test Fields');
      LExport.StartVisible(False);
      LExport.ShowAfterExport(False);
      LExport.ForceQuitAtEnd(True);
      LExport.SkipTagged(-2);
      LExport.ExcludeFieldNames(['DebugInfo', 'RowVersion']);
      LExport.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream]);
      LExport.ModeFields(False);
      LExport.Execute;
    end);
end;
{$ENDIF}

initialization
  TDUnitX.RegisterTestFixture(TExcelExport4DDemoDataTests);
  TDUnitX.RegisterTestFixture(TExcelExport4DCoreTests);
  TDUnitX.RegisterTestFixture(TExcelExport4DSmokeTests);

end.

