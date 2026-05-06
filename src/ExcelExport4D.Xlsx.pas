// SPDX-License-Identifier: MIT
// Copyright (c) 2026 Eduardo P. Araujo
// https://github.com/eduardoparaujo/ExcelExport4D

{*
  Unit   : ExcelExport4D.Xlsx
  Purpose: Native OpenXML backend for ExcelExport4D. Generates .xlsx files
           directly without Microsoft Excel installed and without external
           dependencies, using System.Zip and generated XML parts.

  Part of the ExcelExport4D runtime library.

  Author        : Eduardo P. Araujo
  Created       : 2026-05-03
  Last modified : 2026-05-03
  Version       : 1.0.0

  Sections:
    1 - XML and worksheet utility helpers
    2 - Style cache
    3 - Backend factory and lifecycle
    4 - Value conversion and storage semantics
    5 - OpenXML package part generation
    6 - Data-sheet XML generation
    7 - Fields-mode XML generation
    8 - ZIP package writing and final file replacement

  Notes:
    - This backend always requires SaveAs(filename); there is no visible
      Excel instance and no interactive workbook handoff.

    - Workbook parts are generated in memory before being written to the
      final .xlsx package. This is appropriate for practical tabular exports,
      but it is not a streaming writer for extremely large datasets.

    - StoreAsText emits values as inline strings, even when the source field
      is numeric or date/time.

    - StoreAsNumber tries Int64 first, then invariant numeric parsing, then
      the current locale for legacy/localized textual numeric values.

    - On Windows, the final temporary .xlsx package is moved into place with
      an overwrite-capable system move to reduce the risk of losing the
      existing target file during replacement.

    - XML output sanitizes invalid control characters that would make the
      workbook unreadable by Excel.

  History:
    1.0.0 — 2026-05-03 — Initial public release candidate.
      • Added native OpenXML .xlsx generation using System.Zip.
      • Added workbook, relationship, content-type, style and worksheet XML
        generation.
      • Added data-sheet and fields-mode rendering.
      • Added multi-sheet generation.
      • Added number format and style cache support.
      • Added StoreAsText and StoreAsNumber handling.
      • Added invariant-first numeric conversion for StoreAsNumber.
      • Added safer temporary-file workflow for final package generation.
      • Added XML escaping and control-character sanitization.
      • Added safer bookmark initialization and sequenced dataset row counting.
*}

unit ExcelExport4D.Xlsx;

interface

uses
  System.Classes,
  System.Generics.Collections,
  System.Generics.Defaults,
  System.SysUtils,
  System.Zip,
  Data.DB,
  ExcelExport4D.Core;

type
  /// <summary>
  ///   OpenXML-based backend that produces native .xlsx files without
  ///   Excel installed. Cross-platform (depends only on System.Zip and
  ///   the RTL).
  /// </summary>
  /// <remarks>
  ///   Always requires SaveAs(filename) - there is no Excel window to
  ///   show and no in-process workbook to hand back to the user.
  /// </remarks>
  TExcelExportXlsx = class(TExcelExportBase)
  strict private type
    TCellKind = (ckEmpty, ckNumber, ckString, ckDate);

    TStyleKey = record
      FontId: Integer;
      NumFmtId: Integer;
      Alignment: TExcelHAlign;
      WrapText: Boolean;
      Border: Boolean;
    end;

    TStyleCache = class
    strict private
      FMap: TDictionary<string, Integer>;
      FKeys: TList<TStyleKey>;
      class function HashKey(const AKey: TStyleKey): string; static;
    public
      constructor Create;
      destructor Destroy; override;
      function GetOrAdd(const AKey: TStyleKey): Integer;
      function Count: Integer;
      function Keys(AIndex: Integer): TStyleKey;
    end;

  strict private
    FZip: TZipFile;
    FStyleCache: TStyleCache;
    FNumFmtMap: TDictionary<string, Integer>;
    FNextNumFmtId: Integer;

    FSheetContents: TList<string>;
    FSheetNames: TList<string>;

    procedure FieldToCell(AField: TField; const AFC: TFieldContext;
      out AKind: TCellKind; out AValue: string);

    function TryConvertToNumericXml(const AValue: string;
      out ANumericXml: string): Boolean;
    function GetOrRegisterNumFmt(const AFormat: string): Integer;

    function BuildContentTypes(ASheetCount: Integer): string;
    function BuildRootRels: string;
    function BuildWorkbook: string;
    function BuildWorkbookRels(ASheetCount: Integer): string;
    function BuildStyles: string;
    function BuildSheet(const AContext: TSheetRenderContext): string;
    function BuildFieldsSheet(const AContext: TSheetRenderContext): string;

    procedure WritePart(const APartName, AContent: string);

  protected
    procedure ValidateBeforeExecute; override;
    procedure DoBeginExport; override;
    procedure DoRenderSheet(const AContext: TSheetRenderContext); override;
    procedure DoEndExport(ASucceeded: Boolean); override;

  public
    constructor Create; override;
    destructor Destroy; override;

    /// <summary>
    ///   Factory method. Returns a new IExcelExport bound to the OpenXML
    ///   backend.
    /// </summary>
    class function New: IExcelExport;
  end;

implementation

uses
  System.Math,
  System.TypInfo
  {$IFDEF MSWINDOWS}
  , Winapi.Windows
  {$ENDIF}
  ;

const
  XmlDecl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + sLineBreak;

  NsMain    = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  NsRelsPkg = 'http://schemas.openxmlformats.org/package/2006/relationships';
  NsRelsDoc = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  NsContent = 'http://schemas.openxmlformats.org/package/2006/content-types';

  NumFmtIdDefault     = 0;
  NumFmtIdText        = 49;  // OpenXML built-in: "@" / Text.
  FirstCustomNumFmtId = 164;

  DefaultFontName = 'Calibri';
  DefaultFontSize = 11;

  FontIdDefault = 0;
  FontIdBold    = 1;

  BorderIdNone = 0;
  BorderIdThin = 1;

function XmlEscape(const AValue: string): string;
var
  I: Integer;
  LChar: Char;
  LSB: TStringBuilder;
begin
  if AValue = EmptyStr then
    Exit(EmptyStr);

  LSB := TStringBuilder.Create(Length(AValue));
  try
    for I := 1 to Length(AValue) do
    begin
      LChar := AValue[I];
      case LChar of
        '&':  LSB.Append('&amp;');
        '<':  LSB.Append('&lt;');
        '>':  LSB.Append('&gt;');
        '"':  LSB.Append('&quot;');
        '''': LSB.Append('&apos;');
      else
        if (Ord(LChar) < 32)
           and (LChar <> #9) and (LChar <> #10) and (LChar <> #13) then
          LSB.Append('?')
        else if (Ord(LChar) >= $80) and (Ord(LChar) <= $9F) then
          LSB.Append('?')
        else
          LSB.Append(LChar);
      end;
    end;
    Result := LSB.ToString;
  finally
    LSB.Free;
  end;
end;

function ColIndexToLetter(AIndex: Integer): string;
begin
  Result := EmptyStr;
  while AIndex > 0 do
  begin
    Dec(AIndex);
    Result := Char(Ord('A') + (AIndex mod 26)) + Result;
    AIndex := AIndex div 26;
  end;
end;

function CellRef(ACol, ARow: Integer): string;
begin
  Result := ColIndexToLetter(ACol) + IntToStr(ARow);
end;

function DateTimeToExcelSerial(const AValue: TDateTime): Double;
begin
  Result := AValue - EncodeDate(1899, 12, 30);
end;

function FloatToXml(const AValue: Double): string;
begin
  Result := FloatToStr(AValue, TFormatSettings.Invariant);
end;

function HAlignToXml(AValue: TExcelHAlign): string;
begin
  case AValue of
    xhaLeft:   Result := 'left';
    xhaCenter: Result := 'center';
    xhaRight:  Result := 'right';
  else
    Result := EmptyStr;
  end;
end;

{ ================== }
{ == TStyleCache  == }
{ ================== }

class function TExcelExportXlsx.TStyleCache.HashKey(
  const AKey: TStyleKey): string;
begin
  Result := Format('%d|%d|%d|%d|%d',
    [AKey.FontId, AKey.NumFmtId, Ord(AKey.Alignment),
     Ord(AKey.WrapText), Ord(AKey.Border)]);
end;

constructor TExcelExportXlsx.TStyleCache.Create;
var
  LDefault: TStyleKey;
begin
  inherited Create;
  FMap := TDictionary<string, Integer>.Create;
  FKeys := TList<TStyleKey>.Create;

  LDefault := Default(TStyleKey);
  FKeys.Add(LDefault);
  FMap.Add(HashKey(LDefault), 0);
end;

destructor TExcelExportXlsx.TStyleCache.Destroy;
begin
  FMap.Free;
  FKeys.Free;
  inherited;
end;

function TExcelExportXlsx.TStyleCache.GetOrAdd(const AKey: TStyleKey): Integer;
var
  LHash: string;
begin
  LHash := HashKey(AKey);
  if FMap.TryGetValue(LHash, Result) then
    Exit;

  Result := FKeys.Count;
  FKeys.Add(AKey);
  FMap.Add(LHash, Result);
end;

function TExcelExportXlsx.TStyleCache.Count: Integer;
begin
  Result := FKeys.Count;
end;

function TExcelExportXlsx.TStyleCache.Keys(AIndex: Integer): TStyleKey;
begin
  Result := FKeys[AIndex];
end;

{ ====================== }
{ == TExcelExportXlsx == }
{ ====================== }

class function TExcelExportXlsx.New: IExcelExport;
begin
  Result := TExcelExportXlsx.Create;
end;

constructor TExcelExportXlsx.Create;
begin
  inherited Create;
  FSheetContents := TList<string>.Create;
  FSheetNames    := TList<string>.Create;
end;

destructor TExcelExportXlsx.Destroy;
begin
  FStyleCache.Free;
  FNumFmtMap.Free;
  FSheetContents.Free;
  FSheetNames.Free;
  inherited;
end;

procedure TExcelExportXlsx.ValidateBeforeExecute;
begin
  inherited;
  if FSaveAsFileName = EmptyStr then
    raise Exception.Create(
      'OpenXML backend requires SaveAs(filename) - there is no Excel window to show.');
end;

function TExcelExportXlsx.TryConvertToNumericXml(const AValue: string;
  out ANumericXml: string): Boolean;
var
  LText: string;
  LInt64: Int64;
  LFloat: Double;
begin
  Result := False;
  ANumericXml := EmptyStr;
  LText := Trim(AValue);

  if LText = EmptyStr then
    Exit;

  if TryStrToInt64(LText, LInt64) then
  begin
    ANumericXml := IntToStr(LInt64);
    Exit(True);
  end;

  // Prefer invariant parsing first so StoreAsNumber behaves
  // consistently across machines. Locale parsing remains as a fallback
  // for legacy datasets that store numbers in the user's local format.
  if TryStrToFloat(LText, LFloat, TFormatSettings.Invariant) then
  begin
    ANumericXml := FloatToXml(LFloat);
    Exit(True);
  end;

  if TryStrToFloat(LText, LFloat) then
  begin
    ANumericXml := FloatToXml(LFloat);
    Exit(True);
  end;
end;

function TExcelExportXlsx.GetOrRegisterNumFmt(const AFormat: string): Integer;
begin
  if AFormat = EmptyStr then
    Exit(NumFmtIdDefault);

  if FNumFmtMap.TryGetValue(AFormat, Result) then
    Exit;

  Result := FNextNumFmtId;
  FNumFmtMap.Add(AFormat, Result);
  Inc(FNextNumFmtId);
end;

procedure TExcelExportXlsx.FieldToCell(AField: TField;
  const AFC: TFieldContext; out AKind: TCellKind; out AValue: string);
var
  LDateTime: TDateTime;
  LSerial: Double;
begin
  AKind := ckEmpty;
  AValue := EmptyStr;

  if not Assigned(AField) or AField.IsNull then
    Exit;

  if AField.DataType = ftBoolean then
  begin
    AKind := ckString;
    if AField.AsBoolean then
      AValue := FTrueText
    else
      AValue := FFalseText;
    Exit;
  end;

  // Storage semantics override native type handling when requested.
  // The value is deliberately emitted as inlineStr even if the dataset field
  // is numeric, date/time or otherwise normally exportable as a native value.
  if AFC.StoreAsText then
  begin
    AKind := ckString;
    AValue := AField.AsString;
    Exit;
  end;

  if AField.DataType in [ftDate, ftTime, ftDateTime, ftTimeStamp] then
  begin
    LDateTime := AField.AsDateTime;
    if SameValue(LDateTime, EncodeDate(1899, 12, 30)) then
      Exit;

    LSerial := DateTimeToExcelSerial(LDateTime);
    AKind := ckDate;
    AValue := FloatToXml(LSerial);
    Exit;
  end;

  if AField.DataType in [ftSmallint, ftInteger, ftWord, ftLargeint, ftAutoInc,
                         ftByte, ftShortint, ftLongWord] then
  begin
    AKind := ckNumber;
    AValue := AField.AsString;
    Exit;
  end;

  if AField.DataType in [ftFloat, ftBCD, ftFMTBcd] then
  begin
    AKind := ckNumber;
    AValue := FloatToXml(AField.AsFloat);
    Exit;
  end;

  if AField.DataType = ftCurrency then
  begin
    AKind := ckNumber;
    AValue := FloatToXml(AField.AsCurrency);
    Exit;
  end;

  if AFC.StoreAsNumber and TryConvertToNumericXml(AField.AsString, AValue) then
  begin
    AKind := ckNumber;
    Exit;
  end;

  AKind := ckString;
  AValue := AField.AsString;
end;

{ ========================== }
{ == XML part generation  == }
{ ========================== }

function TExcelExportXlsx.BuildContentTypes(ASheetCount: Integer): string;
var
  LSB: TStringBuilder;
  I: Integer;
begin
  LSB := TStringBuilder.Create;
  try
    LSB.Append(XmlDecl);
    LSB.Append('<Types xmlns="').Append(NsContent).Append('">');
    LSB.Append('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>');
    LSB.Append('<Default Extension="xml" ContentType="application/xml"/>');
    LSB.Append('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>');
    LSB.Append('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>');
    for I := 1 to ASheetCount do
      LSB.Append(Format(
        '<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
        [I]));
    LSB.Append('</Types>');
    Result := LSB.ToString;
  finally
    LSB.Free;
  end;
end;

function TExcelExportXlsx.BuildRootRels: string;
var
  LSB: TStringBuilder;
begin
  LSB := TStringBuilder.Create;
  try
    LSB.Append(XmlDecl);
    LSB.Append('<Relationships xmlns="').Append(NsRelsPkg).Append('">');
    LSB.Append('<Relationship Id="rId1" Type="').Append(NsRelsDoc).Append('/officeDocument" Target="xl/workbook.xml"/>');
    LSB.Append('</Relationships>');
    Result := LSB.ToString;
  finally
    LSB.Free;
  end;
end;

function TExcelExportXlsx.BuildWorkbook: string;
var
  LSB: TStringBuilder;
  I: Integer;
begin
  LSB := TStringBuilder.Create;
  try
    LSB.Append(XmlDecl);
    LSB.Append('<workbook xmlns="').Append(NsMain)
      .Append('" xmlns:r="').Append(NsRelsDoc).Append('">');
    LSB.Append('<sheets>');
    for I := 0 to Pred(FSheetNames.Count) do
      LSB.Append(Format(
        '<sheet name="%s" sheetId="%d" r:id="rId%d"/>',
        [XmlEscape(FSheetNames[I]), I + 1, I + 1]));
    LSB.Append('</sheets>');
    LSB.Append('</workbook>');
    Result := LSB.ToString;
  finally
    LSB.Free;
  end;
end;

function TExcelExportXlsx.BuildWorkbookRels(ASheetCount: Integer): string;
var
  LSB: TStringBuilder;
  I: Integer;
begin
  LSB := TStringBuilder.Create;
  try
    LSB.Append(XmlDecl);
    LSB.Append('<Relationships xmlns="').Append(NsRelsPkg).Append('">');

    for I := 1 to ASheetCount do
      LSB.Append(Format(
        '<Relationship Id="rId%d" Type="%s/worksheet" Target="worksheets/sheet%d.xml"/>',
        [I, NsRelsDoc, I]));

    LSB.Append(Format(
      '<Relationship Id="rId%d" Type="%s/styles" Target="styles.xml"/>',
      [ASheetCount + 1, NsRelsDoc]));

    LSB.Append('</Relationships>');
    Result := LSB.ToString;
  finally
    LSB.Free;
  end;
end;

function TExcelExportXlsx.BuildStyles: string;
var
  LSB: TStringBuilder;
  I: Integer;
  LKey: TStyleKey;
  LPair: TPair<string, Integer>;
  LNeedsAlignment: Boolean;
  LAlignmentAttrs: string;
  LNumFmts: TList<TPair<string, Integer>>;
begin
  LSB := TStringBuilder.Create;
  try
    LSB.Append(XmlDecl);
    LSB.Append('<styleSheet xmlns="').Append(NsMain).Append('">');

    if FNumFmtMap.Count > 0 then
    begin
      LNumFmts := TList<TPair<string, Integer>>.Create;
      try
        for LPair in FNumFmtMap do
          LNumFmts.Add(LPair);

        LNumFmts.Sort(TComparer<TPair<string, Integer>>.Construct(
          function(const A, B: TPair<string, Integer>): Integer
          begin
            Result := A.Value - B.Value;
          end));

        LSB.Append(Format('<numFmts count="%d">', [LNumFmts.Count]));
        for I := 0 to Pred(LNumFmts.Count) do
          LSB.Append(Format('<numFmt numFmtId="%d" formatCode="%s"/>',
            [LNumFmts[I].Value, XmlEscape(LNumFmts[I].Key)]));
        LSB.Append('</numFmts>');
      finally
        LNumFmts.Free;
      end;
    end;

    LSB.Append('<fonts count="2">');
    LSB.Append(Format('<font><sz val="%d"/><name val="%s"/></font>',
      [DefaultFontSize, XmlEscape(DefaultFontName)]));
    LSB.Append(Format('<font><b/><sz val="%d"/><name val="%s"/></font>',
      [DefaultFontSize, XmlEscape(DefaultFontName)]));
    LSB.Append('</fonts>');

    LSB.Append('<fills count="2">');
    LSB.Append('<fill><patternFill patternType="none"/></fill>');
    LSB.Append('<fill><patternFill patternType="gray125"/></fill>');
    LSB.Append('</fills>');

    LSB.Append('<borders count="2">');
    LSB.Append('<border><left/><right/><top/><bottom/><diagonal/></border>');
    LSB.Append('<border>');
    LSB.Append('<left style="thin"><color indexed="64"/></left>');
    LSB.Append('<right style="thin"><color indexed="64"/></right>');
    LSB.Append('<top style="thin"><color indexed="64"/></top>');
    LSB.Append('<bottom style="thin"><color indexed="64"/></bottom>');
    LSB.Append('<diagonal/>');
    LSB.Append('</border>');
    LSB.Append('</borders>');

    LSB.Append('<cellStyleXfs count="1">');
    LSB.Append('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>');
    LSB.Append('</cellStyleXfs>');

    LSB.Append(Format('<cellXfs count="%d">', [FStyleCache.Count]));
    for I := 0 to Pred(FStyleCache.Count) do
    begin
      LKey := FStyleCache.Keys(I);

      LNeedsAlignment := (LKey.Alignment <> xhaDefault) or LKey.WrapText;
      LAlignmentAttrs := EmptyStr;
      if LNeedsAlignment then
      begin
        if LKey.Alignment <> xhaDefault then
          LAlignmentAttrs := LAlignmentAttrs +
            Format(' horizontal="%s"', [HAlignToXml(LKey.Alignment)]);
        if LKey.WrapText then
          LAlignmentAttrs := LAlignmentAttrs + ' wrapText="1"';
      end;

      LSB.Append(Format(
        '<xf numFmtId="%d" fontId="%d" fillId="0" borderId="%d" xfId="0"',
        [LKey.NumFmtId, LKey.FontId,
         IfThen(LKey.Border, BorderIdThin, BorderIdNone)]));

      if LKey.FontId <> 0 then
        LSB.Append(' applyFont="1"');

      if LKey.NumFmtId <> 0 then
        LSB.Append(' applyNumberFormat="1"');

      if LKey.Border then
        LSB.Append(' applyBorder="1"');

      if LNeedsAlignment then
        LSB.Append(' applyAlignment="1"');

      if LNeedsAlignment then
      begin
        LSB.Append('>');
        LSB.Append('<alignment').Append(LAlignmentAttrs).Append('/>');
        LSB.Append('</xf>');
      end
      else
        LSB.Append('/>');
    end;
    LSB.Append('</cellXfs>');

    LSB.Append('<cellStyles count="1">');
    LSB.Append('<cellStyle name="Normal" xfId="0" builtinId="0"/>');
    LSB.Append('</cellStyles>');

    LSB.Append('</styleSheet>');
    Result := LSB.ToString;
  finally
    LSB.Free;
  end;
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

(*
  Builds the XML body of a single data worksheet (sheetN.xml) and
  returns it as a string for later packaging.

  Strategy
  - Register one cellXf entry per column (data style + header style)
    plus one entry for the title cell. The cache de-duplicates
    repeated style combinations across sheets.
  - Emit the <cols> block with explicit widths when the resolved
    context provides them.
  - Emit the title row (when set), then the header row using the
    field DisplayLabels.
  - Count rows using RecordCount when possible, or scan manually as
    fallback, so progress callbacks receive a total.
  - Emit one <row> per record. Bookmarks save and restore the caller's
    cursor.
  - Cell emission delegates value formatting to FieldToCell, which
    classifies the value as empty, number, date or string and renders
    the matching OpenXML cell shape.

  Outcomes
  - Success: returns a complete <worksheet> XML string ready to be
    written into the .xlsx package by DoEndExport.
  - Empty or unassigned dataset: an exception is raised before any
    XML is emitted.

  Invariants
  - DisableControls/EnableControls are always paired.
  - The bookmark, when captured, is always freed in the finally block.
  - Style indices reused inside the row loop are always present in
    FStyleCache before the loop starts.
*)
function TExcelExportXlsx.BuildSheet(
  const AContext: TSheetRenderContext): string;
var
  LSB: TStringBuilder;
  LColStyleIdx: TArray<Integer>;
  LHeaderStyleIdx: TArray<Integer>;
  I: Integer;
  LColIndex: Integer;
  LRowNum: Integer;
  LFC: TFieldContext;
  LField: TField;
  LKind: TCellKind;
  LValue: string;
  LRef: string;
  LRowCount: Integer;
  LLastNotify: Integer;
  LBookmark: TBookmark;
  LHasBookmark: Boolean;
  LNumFmtId: Integer;
  LNumFmt: string;
  LStyleKey: TStyleKey;
  LHeaderKey: TStyleKey;
  LTitleKey: TStyleKey;
  LTitleStyleIdx: Integer;
  LDataSet: TDataSet;
  LColCount: Integer;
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

  SetLength(LColStyleIdx, LColCount);
  SetLength(LHeaderStyleIdx, LColCount);

  for I := 0 to Pred(LColCount) do
  begin
    LFC := AContext.Fields[I];
    LNumFmt := LFC.EffectiveNumberFormat;

    if SameText(LNumFmt, '@') then
      LNumFmtId := NumFmtIdText
    else
      LNumFmtId := GetOrRegisterNumFmt(LNumFmt);

    LStyleKey := Default(TStyleKey);
    LStyleKey.FontId := FontIdDefault;
    LStyleKey.NumFmtId := LNumFmtId;
    LStyleKey.Alignment := LFC.EffectiveAlignment;
    LStyleKey.WrapText := LFC.EffectiveWrapText;
    LStyleKey.Border := AContext.BorderBlock;

    LColStyleIdx[I] := FStyleCache.GetOrAdd(LStyleKey);

    LHeaderKey := Default(TStyleKey);
    if AContext.HeaderBold then
      LHeaderKey.FontId := FontIdBold
    else
      LHeaderKey.FontId := FontIdDefault;
    LHeaderKey.NumFmtId := NumFmtIdDefault;
    LHeaderKey.Alignment := AContext.HeaderAlignment;
    LHeaderKey.WrapText := False;
    LHeaderKey.Border := AContext.BorderBlock;

    LHeaderStyleIdx[I] := FStyleCache.GetOrAdd(LHeaderKey);
  end;

  LTitleKey := Default(TStyleKey);
  LTitleKey.FontId := FontIdBold;
  LTitleKey.NumFmtId := NumFmtIdDefault;
  LTitleKey.Alignment := xhaCenter;
  LTitleKey.WrapText := False;
  LTitleKey.Border := False;
  LTitleStyleIdx := FStyleCache.GetOrAdd(LTitleKey);

  LSB := TStringBuilder.Create;
  try
    LSB.Append(XmlDecl);
    LSB.Append('<worksheet xmlns="').Append(NsMain).Append('">');

    LSB.Append('<cols>');
    for I := 0 to Pred(LColCount) do
    begin
      LColIndex := ExcelLayoutFirstCol + I;
      if AContext.Fields[I].EffectiveWidth > 0 then
        LSB.Append(Format(
          '<col min="%d" max="%d" width="%s" customWidth="1"/>',
          [LColIndex, LColIndex,
           FloatToXml(AContext.Fields[I].EffectiveWidth)]));
    end;
    LSB.Append('</cols>');

    LSB.Append('<sheetData>');

    if AContext.Title <> EmptyStr then
    begin
      LRef := CellRef(ExcelLayoutFirstCol, ExcelLayoutTitleRow);
      LSB.Append(Format('<row r="%d">', [ExcelLayoutTitleRow]));
      LSB.Append(Format(
        '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>',
        [LRef, LTitleStyleIdx, XmlEscape(AContext.Title)]));
      LSB.Append('</row>');
    end;

    LSB.Append(Format('<row r="%d">', [ExcelLayoutHeaderRow]));
    for I := 0 to Pred(LColCount) do
    begin
      LColIndex := ExcelLayoutFirstCol + I;
      LRef := CellRef(LColIndex, ExcelLayoutHeaderRow);
      LSB.Append(Format(
        '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>',
        [LRef, LHeaderStyleIdx[I],
         XmlEscape(AContext.Fields[I].Field.DisplayLabel)]));
    end;
    LSB.Append('</row>');

    LDataSet.DisableControls;
    try
      // BookmarkAvailable is a protected TDataSet member in some Delphi
      // versions. At this point the core has already validated the dataset
      // contract for data-mode exports, so a non-empty navigable dataset can
      // be treated as bookmark-capable for the purpose of restoring the
      // caller's current position after the export scan.
      LHasBookmark := not LDataSet.IsEmpty;
      if LHasBookmark then
        LBookmark := LDataSet.GetBookmark;
      try
        // Count rows for progress callbacks. Sequenced datasets can use
        // RecordCount; other datasets fall back to a manual scan.
        LRowCount := CountDataSetRows(LDataSet);

        LRowNum := ExcelLayoutHeaderRow;
        LLastNotify := 0;
        LDataSet.First;
        while not LDataSet.Eof do
        begin
          Inc(LRowNum);
          LSB.Append(Format('<row r="%d">', [LRowNum]));

          for I := 0 to Pred(LColCount) do
          begin
            LFC := AContext.Fields[I];
            LField := LFC.Field;
            LColIndex := ExcelLayoutFirstCol + I;
            LRef := CellRef(LColIndex, LRowNum);

            FieldToCell(LField, LFC, LKind, LValue);

            case LKind of
              ckEmpty:
                LSB.Append(Format('<c r="%s" s="%d"/>',
                  [LRef, LColStyleIdx[I]]));

              ckNumber:
                LSB.Append(Format('<c r="%s" s="%d"><v>%s</v></c>',
                  [LRef, LColStyleIdx[I], LValue]));

              ckDate:
                LSB.Append(Format('<c r="%s" s="%d"><v>%s</v></c>',
                  [LRef, LColStyleIdx[I], LValue]));

              ckString:
                LSB.Append(Format(
                  '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>',
                  [LRef, LColStyleIdx[I], XmlEscape(LValue)]));
            end;
          end;

          LSB.Append('</row>');

          if Assigned(FProgress) and
             ((LRowNum - ExcelLayoutHeaderRow - LLastNotify >= ExcelProgressNotifyStep)
              or (LRowNum - ExcelLayoutHeaderRow = LRowCount)) then
          begin
            ReportProgress(LRowNum - ExcelLayoutHeaderRow, LRowCount);
            LLastNotify := LRowNum - ExcelLayoutHeaderRow;
          end;

          LDataSet.Next;
        end;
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

    LSB.Append('</sheetData>');
    LSB.Append('</worksheet>');
    Result := LSB.ToString;
  finally
    LSB.Free;
  end;
end;

// Renders a sheet in the "fields" mode:
//   - IncludeBasicFieldMetadata = False -> one column: FieldName
//   - IncludeBasicFieldMetadata = True  -> a compact set of basic structural
//     metadata columns:
//       FieldName | FieldType | FieldSize | DisplayName
// The output is intentionally limited to these core attributes.
function TExcelExportXlsx.BuildFieldsSheet(
  const AContext: TSheetRenderContext): string;
var
  LSB: TStringBuilder;
  I: Integer;
  LColCount: Integer;
  LRow: Integer;
  LField: TField;
  LHeaderStyleIdx: Integer;
  LDataStyleIdx: Integer;
  LTitleStyleIdx: Integer;
  LHeaderKey: TStyleKey;
  LDataKey: TStyleKey;
  LTitleKey: TStyleKey;

  procedure EmitTextCell(ARow, ACol: Integer; AStyleIdx: Integer;
    const AText: string);
  var
    LCellRef: string;
  begin
    LCellRef := CellRef(ACol, ARow);
    LSB.Append(Format(
      '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>',
      [LCellRef, AStyleIdx, XmlEscape(AText)]));
  end;

  procedure EmitNumberCell(ARow, ACol: Integer; AStyleIdx: Integer;
    AValue: Integer);
  var
    LCellRef: string;
  begin
    LCellRef := CellRef(ACol, ARow);
    LSB.Append(Format('<c r="%s" s="%d"><v>%d</v></c>',
      [LCellRef, AStyleIdx, AValue]));
  end;

begin
  if not Assigned(AContext.DataSet) then
    raise Exception.Create('DataSet not assigned.');

  if AContext.IncludeBasicFieldMetadata then
    LColCount := 4
  else
    LColCount := 1;

  // Title style.
  LTitleKey := Default(TStyleKey);
  LTitleKey.FontId := FontIdBold;
  LTitleKey.NumFmtId := NumFmtIdDefault;
  LTitleKey.Alignment := xhaCenter;
  LTitleKey.WrapText := False;
  LTitleKey.Border := False;
  LTitleStyleIdx := FStyleCache.GetOrAdd(LTitleKey);

  // Header style (bold + alignment + border).
  LHeaderKey := Default(TStyleKey);
  if AContext.HeaderBold then
    LHeaderKey.FontId := FontIdBold
  else
    LHeaderKey.FontId := FontIdDefault;
  LHeaderKey.NumFmtId := NumFmtIdDefault;
  LHeaderKey.Alignment := AContext.HeaderAlignment;
  LHeaderKey.WrapText := False;
  LHeaderKey.Border := AContext.BorderBlock;
  LHeaderStyleIdx := FStyleCache.GetOrAdd(LHeaderKey);

  // Data cell style (border only).
  LDataKey := Default(TStyleKey);
  LDataKey.FontId := FontIdDefault;
  LDataKey.NumFmtId := NumFmtIdDefault;
  LDataKey.Alignment := xhaLeft;
  LDataKey.WrapText := False;
  LDataKey.Border := AContext.BorderBlock;
  LDataStyleIdx := FStyleCache.GetOrAdd(LDataKey);

  LSB := TStringBuilder.Create;
  try
    LSB.Append(XmlDecl);
    LSB.Append('<worksheet xmlns="').Append(NsMain).Append('">');

    // Suggested column widths for the fields / basic-metadata sheet.
    LSB.Append('<cols>');
    LSB.Append(Format('<col min="%d" max="%d" width="28" customWidth="1"/>',
      [ExcelLayoutFirstCol, ExcelLayoutFirstCol]));
    if AContext.IncludeBasicFieldMetadata then
    begin
      LSB.Append(Format('<col min="%d" max="%d" width="18" customWidth="1"/>',
        [ExcelLayoutFirstCol + 1, ExcelLayoutFirstCol + 1]));
      LSB.Append(Format('<col min="%d" max="%d" width="12" customWidth="1"/>',
        [ExcelLayoutFirstCol + 2, ExcelLayoutFirstCol + 2]));
      LSB.Append(Format('<col min="%d" max="%d" width="28" customWidth="1"/>',
        [ExcelLayoutFirstCol + 3, ExcelLayoutFirstCol + 3]));
    end;
    LSB.Append('</cols>');

    LSB.Append('<sheetData>');

    if AContext.Title <> EmptyStr then
    begin
      LSB.Append(Format('<row r="%d">', [ExcelLayoutTitleRow]));
      EmitTextCell(ExcelLayoutTitleRow, ExcelLayoutFirstCol, LTitleStyleIdx, AContext.Title);
      LSB.Append('</row>');
    end;

    // Header row.
    LSB.Append(Format('<row r="%d">', [ExcelLayoutHeaderRow]));
    EmitTextCell(ExcelLayoutHeaderRow, ExcelLayoutFirstCol, LHeaderStyleIdx, 'FieldName');
    if AContext.IncludeBasicFieldMetadata then
    begin
      EmitTextCell(ExcelLayoutHeaderRow, ExcelLayoutFirstCol + 1, LHeaderStyleIdx, 'FieldType');
      EmitTextCell(ExcelLayoutHeaderRow, ExcelLayoutFirstCol + 2, LHeaderStyleIdx, 'FieldSize');
      EmitTextCell(ExcelLayoutHeaderRow, ExcelLayoutFirstCol + 3, LHeaderStyleIdx, 'DisplayName');
    end;
    LSB.Append('</row>');

    // Data rows: one field per row.
    // NOTE: we iterate over AContext.Fields, which is the filtered set the
    // core already built applying exclusions and rules. The Fields mode shows
    // the dataset structure even when the dataset is empty, so we deliberately
    // rely on the resolved context instead of scanning the raw DataSet.Fields.
    for I := 0 to High(AContext.Fields) do
    begin
      LField := AContext.Fields[I].Field;
      LRow := ExcelLayoutFirstDataRow + I;

      LSB.Append(Format('<row r="%d">', [LRow]));

      EmitTextCell(LRow, ExcelLayoutFirstCol, LDataStyleIdx, LField.FieldName);

      if AContext.IncludeBasicFieldMetadata then
      begin
        EmitTextCell(LRow, ExcelLayoutFirstCol + 1, LDataStyleIdx,
          GetEnumName(TypeInfo(TFieldType), Ord(LField.DataType)));

        EmitNumberCell(LRow, ExcelLayoutFirstCol + 2, LDataStyleIdx, LField.Size);

        EmitTextCell(LRow, ExcelLayoutFirstCol + 3, LDataStyleIdx,
          LField.DisplayLabel);
      end;

      LSB.Append('</row>');
    end;

    LSB.Append('</sheetData>');
    LSB.Append('</worksheet>');
    Result := LSB.ToString;
  finally
    LSB.Free;
  end;
end;

{ ==================================================== }
{ == ZIP package writing and final file replacement == }
{ ==================================================== }

procedure TExcelExportXlsx.WritePart(const APartName, AContent: string);
var
  LBytes: TBytes;
  LStream: TBytesStream;
begin
  LBytes := TEncoding.UTF8.GetBytes(AContent);
  LStream := TBytesStream.Create(LBytes);
  try
    FZip.Add(LStream, APartName, zcDeflate);
  finally
    LStream.Free;
  end;
end;

{ ============================================== }
{ == Backend lifecycle: begin, render and end == }
{ ============================================== }

(*
  Initializes the OpenXML backend by resetting the per-export caches.

  Strategy
  - Free and recreate the style cache and the number-format map so a
    second Execute on the same instance starts from a clean slate.
  - Reset the next custom number-format id to the OpenXML-reserved
    boundary (164).
  - Clear the lists that accumulate sheet bodies and sheet names; they
    are filled by DoRenderSheet calls and consumed by DoEndExport.

  Outcomes
  - The backend is ready to receive a sequence of DoRenderSheet calls.

  Invariants
  - On exit, FStyleCache and FNumFmtMap are non-nil and empty (except
    for the default style that TStyleCache.Create seeds at index 0).
*)
procedure TExcelExportXlsx.DoBeginExport;
begin
  FreeAndNil(FStyleCache);
  FreeAndNil(FNumFmtMap);
  FStyleCache := TStyleCache.Create;
  FNumFmtMap := TDictionary<string, Integer>.Create;
  FNextNumFmtId := FirstCustomNumFmtId;

  FSheetContents.Clear;
  FSheetNames.Clear;
end;

procedure TExcelExportXlsx.DoRenderSheet(const AContext: TSheetRenderContext);
begin
  FSheetNames.Add(AContext.SheetName);

  if AContext.IsFieldsMode then
    FSheetContents.Add(BuildFieldsSheet(AContext))
  else
    FSheetContents.Add(BuildSheet(AContext));
end;

(*
  Finalizes the OpenXML export.

  Strategy
  - On failure, skip writing entirely and let the finally block clean
    up any leftover temporary file.
  - On success, open a TZipFile in write mode pointing at
    "FSaveAsFileName + .tmp" and stream every package part:
    [Content_Types].xml, the rels, the workbook, the styles, and one
    worksheet per accumulated sheet body.
  - Close the zip, then move the temporary file into the final destination.
    On Windows, MoveFileEx with MOVEFILE_REPLACE_EXISTING is used. On other
    platforms, the RTL fallback deletes the destination before renaming the
    temporary file.
  - Always clear FSheetContents and FSheetNames at the end so the instance
    is ready for another Execute.

  Outcomes
  - Success: target file is replaced with a complete .xlsx package.
  - Failure during zip write: target is untouched when possible; the temporary
    file is removed in the finally block.
  - Failure during final replacement: the temporary file is removed when
    possible. On non-Windows fallback paths, the destination may already have
    been removed before RenameFile is attempted.

  Invariants
  - On exit, the temporary file never survives if the method still owns it.
  - FZip is always closed and freed.
  - Accumulated sheet XML and sheet names are always cleared.
*)
procedure TExcelExportXlsx.DoEndExport(ASucceeded: Boolean);
var
  I: Integer;
  LTempFileName: string;
begin
  LTempFileName := FSaveAsFileName + '.tmp';

  try
    if not ASucceeded then
      Exit;

    if FileExists(LTempFileName) and not System.SysUtils.DeleteFile(LTempFileName) then
      raise Exception.CreateFmt('Could not remove temporary file: %s',
        [LTempFileName]);

    FZip := TZipFile.Create;
    try
      FZip.Open(LTempFileName, zmWrite);
      try
        WritePart('[Content_Types].xml', BuildContentTypes(FSheetContents.Count));
        WritePart('_rels/.rels', BuildRootRels);
        WritePart('xl/workbook.xml', BuildWorkbook);
        WritePart('xl/_rels/workbook.xml.rels',
          BuildWorkbookRels(FSheetContents.Count));
        WritePart('xl/styles.xml', BuildStyles);

        for I := 0 to Pred(FSheetContents.Count) do
          WritePart(Format('xl/worksheets/sheet%d.xml', [I + 1]),
            FSheetContents[I]);
      finally
        FZip.Close;
      end;
    finally
      FreeAndNil(FZip);
    end;

    {$IFDEF MSWINDOWS}
    if not MoveFileEx(PChar(LTempFileName), PChar(FSaveAsFileName),
      MOVEFILE_REPLACE_EXISTING) then
      RaiseLastOSError;
    {$ELSE}
    // The RTL RenameFile fallback keeps the backend portable. On Windows we
    // use MoveFileEx above to replace the destination atomically.
    if FileExists(FSaveAsFileName) and not System.SysUtils.DeleteFile(FSaveAsFileName) then
      raise Exception.CreateFmt('Could not replace existing file: %s',
        [FSaveAsFileName]);

    if not RenameFile(LTempFileName, FSaveAsFileName) then
      raise Exception.CreateFmt('Could not move temporary file to: %s',
        [FSaveAsFileName]);
    {$ENDIF}
  finally
    if FileExists(LTempFileName) then
      System.SysUtils.DeleteFile(LTempFileName);

    FSheetContents.Clear;
    FSheetNames.Clear;
  end;
end;

end.

