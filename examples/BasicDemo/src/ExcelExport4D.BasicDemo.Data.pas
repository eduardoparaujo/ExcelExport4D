// SPDX-License-Identifier: MIT
// Copyright (c) 2026 Eduardo P. Araujo
// https://github.com/eduardoparaujo/ExcelExport4D

{*
  Unit   : ExcelExport4D.BasicDemo.Data
  Purpose: Runtime sample dataset builder for the ExcelExport4D FMX demo.
           Creates and populates a TFDMemTable with representative business
           fields, date/time values, textual date/time values, Unicode
           Japanese text, memo content, storage-semantics examples and
           fields used to demonstrate export exclusion.

  Part of the ExcelExport4D demo application; not part of the runtime
  library.

  Author        : Eduardo P. Araujo
  Created       : 2026-05-03
  Last modified : 2026-05-03
  Version       : 1.0.0

  Sections:
    1 - Japanese date text helper
    2 - Field-type validation for Unicode demo fields
    3 - Dataset structure creation
    4 - Shared row insertion helper
    5 - Sample data population
    6 - Bulk sample data population

  Notes:
    - The dataset is created entirely at runtime so the demo has no external
      database dependency.

    - CustomerCode demonstrates StoreAsText by preserving leading zeros.

    - AmountAsText demonstrates StoreAsNumber by storing a numeric value as
      text in the dataset and exporting it as a real Excel number.

    - OnlyDateTimeCompact demonstrates StoreAsText for long numeric-looking
      text that must not be converted to scientific notation.

    - JapaneseDateText validates Unicode/wide-string handling and preserves
      Japanese 年/月/日 markers.

    - DebugInfo and RowVersion demonstrate exclusion by field name.

    - PayloadBlob demonstrates exclusion by field type.

    - InternalCode demonstrates exclusion by Tag = -2.

    - PopulateBulkData generates a larger deterministic in-memory dataset for
      manual bulk export validation. It is not a formal benchmark.

  History:
    1.0.0 — 2026-05-03 — Initial public demo data release.
      • Added runtime TFDMemTable sample dataset.
      • Added visible business fields, date/time fields and textual date/time
        fields.
      • Added Unicode/Japanese text examples.
      • Added memo field for wrap-text demonstration.
      • Added StoreAsText and StoreAsNumber demonstration fields.
      • Added fields used by the demo to validate exclusion by Tag, field name
        and field type.
*}

unit ExcelExport4D.BasicDemo.Data;

interface

uses
  System.Classes,
  System.DateUtils,
  System.Math,
  System.SysUtils,
  System.TypInfo,
  Data.DB,
  FireDAC.Comp.Client;

type
  TExcelExport4DDemoData = class
  private
    class function BuildJapaneseDateText(const ADateTime: TDateTime): string; static;
    class procedure ValidateJapaneseFieldType(ATable: TFDMemTable); static;

    class procedure AddRow(
      ATable: TFDMemTable;
      const AID: Integer;
      const ACustomerName: string;
      const ABuildingName: string;
      const AStatus: string;
      const AQuantity: Integer;
      const AUnitPrice: Currency;
      const AIsActive: Boolean;
      const AServiceDate: TDateTime;
      const ACreatedAt: TDateTime;
      const AUpdatedAt: TDateTime;
      const ANotes: string;
      const AInternalCode: string;
      const ADebugInfo: string;
      const ARowVersion: string); static;
  public
    class function BuildSampleDataSet(AOwner: TComponent): TFDMemTable;
    class procedure PrepareSampleData(ATable: TFDMemTable);
    class procedure PopulateSampleData(ATable: TFDMemTable);
    class procedure PopulateBulkData(ATable: TFDMemTable;
      ARecordCount: Integer = 1000);
  end;

implementation

{ TExcelExport4DDemoData }

class function TExcelExport4DDemoData.BuildJapaneseDateText(
  const ADateTime: TDateTime): string;
begin
  Result :=
    FormatFloat('0000', YearOf(ADateTime)) + string(#$5E74) + // 年
    FormatFloat('00', MonthOf(ADateTime)) + string(#$6708) +  // 月
    FormatFloat('00', DayOf(ADateTime)) + string(#$65E5) +    // 日
    ' ' +
    FormatFloat('00', HourOf(ADateTime)) + ':' +
    FormatFloat('00', MinuteOf(ADateTime)) + ':' +
    FormatFloat('00', SecondOf(ADateTime));
end;

class procedure TExcelExport4DDemoData.ValidateJapaneseFieldType(
  ATable: TFDMemTable);
var
  LField: TField;
  LTypeName: string;
begin
  LField := ATable.FieldByName('JapaneseDateText');
  LTypeName := GetEnumName(TypeInfo(TFieldType), Ord(LField.DataType));

  if LField.DataType <> ftWideString then
    raise Exception.CreateFmt(
      'JapaneseDateText is showing as %s at runtime. The expected value is ftWideString.',
      [LTypeName]
    );
end;

class function TExcelExport4DDemoData.BuildSampleDataSet(
  AOwner: TComponent): TFDMemTable;
begin
  Result := TFDMemTable.Create(AOwner);
  PrepareSampleData(Result);
  PopulateSampleData(Result);
end;

class procedure TExcelExport4DDemoData.PrepareSampleData(ATable: TFDMemTable);
begin
  if not Assigned(ATable) then
    raise Exception.Create('ATable not assigned.');

  ATable.Close;
  ATable.FieldDefs.Clear;
  ATable.Fields.Clear;

  // Visible business/demo fields.
  ATable.FieldDefs.Add('ID', ftInteger);
  ATable.FieldDefs.Add('CustomerCode', ftWideString, 12);
  ATable.FieldDefs.Add('CustomerName', ftWideString, 60);
  ATable.FieldDefs.Add('BuildingName', ftWideString, 50);
  ATable.FieldDefs.Add('Status', ftWideString, 20);
  ATable.FieldDefs.Add('Quantity', ftInteger);
  ATable.FieldDefs.Add('UnitPrice', ftCurrency);
  ATable.FieldDefs.Add('TotalAmount', ftCurrency);
  ATable.FieldDefs.Add('AmountAsText', ftWideString, 20);
  ATable.FieldDefs.Add('IsActive', ftBoolean);

  ATable.FieldDefs.Add('ServiceDate', ftDate);
  ATable.FieldDefs.Add('CreatedAt', ftDateTime);
  ATable.FieldDefs.Add('UpdatedAt', ftTimeStamp);

  ATable.FieldDefs.Add('ServiceDateText', ftWideString, 10);
  ATable.FieldDefs.Add('CreatedAtText', ftWideString, 19);
  ATable.FieldDefs.Add('UpdatedAtText', ftWideString, 19);
  ATable.FieldDefs.Add('RegDateTime', ftWideString, 19);

  ATable.FieldDefs.Add('OnlyTimeText', ftWideString, 8);
  ATable.FieldDefs.Add('OnlyDateTimeCompact', ftWideString, 14);
  ATable.FieldDefs.Add('JapaneseDateText', ftWideString, 32);

  ATable.FieldDefs.Add('Notes', ftMemo);

  // Fields intended to demonstrate exclusion mechanisms.
  ATable.FieldDefs.Add('DebugInfo', ftWideString, 80);    // exclude by field name
  ATable.FieldDefs.Add('RowVersion', ftWideString, 20);   // exclude by field name
  ATable.FieldDefs.Add('PayloadBlob', ftBlob);            // exclude by field type
  ATable.FieldDefs.Add('InternalCode', ftWideString, 20); // exclude by Tag

  ATable.CreateDataSet;

  ATable.FieldByName('ID').DisplayLabel := 'ID';
  ATable.FieldByName('CustomerCode').DisplayLabel := 'Customer Code';
  ATable.FieldByName('CustomerName').DisplayLabel := 'Customer';
  ATable.FieldByName('BuildingName').DisplayLabel := 'Building';
  ATable.FieldByName('Status').DisplayLabel := 'Status';
  ATable.FieldByName('Quantity').DisplayLabel := 'Qty';
  ATable.FieldByName('UnitPrice').DisplayLabel := 'Unit Price';
  ATable.FieldByName('TotalAmount').DisplayLabel := 'Total';
  ATable.FieldByName('AmountAsText').DisplayLabel := 'Text Amount as Number';
  ATable.FieldByName('IsActive').DisplayLabel := 'Active';

  ATable.FieldByName('ServiceDate').DisplayLabel := 'Service Date';
  ATable.FieldByName('CreatedAt').DisplayLabel := 'Created At';
  ATable.FieldByName('UpdatedAt').DisplayLabel := 'Updated At';

  ATable.FieldByName('ServiceDateText').DisplayLabel := 'Service Date Text';
  ATable.FieldByName('CreatedAtText').DisplayLabel := 'Created At Text';
  ATable.FieldByName('UpdatedAtText').DisplayLabel := 'Updated At Text';
  ATable.FieldByName('RegDateTime').DisplayLabel := 'RegDateTime';

  ATable.FieldByName('OnlyTimeText').DisplayLabel := 'Only Time Text';
  ATable.FieldByName('OnlyDateTimeCompact').DisplayLabel := 'Compact DateTime';
  ATable.FieldByName('JapaneseDateText').DisplayLabel := 'Japanese Date Text';

  ATable.FieldByName('Notes').DisplayLabel := 'Notes';

  ATable.FieldByName('DebugInfo').DisplayLabel := 'Debug Info';
  ATable.FieldByName('RowVersion').DisplayLabel := 'Row Version';
  ATable.FieldByName('PayloadBlob').DisplayLabel := 'Payload Blob';
  ATable.FieldByName('InternalCode').DisplayLabel := 'Internal Code';

  // Tag-based exclusion: kept as the Delphi-friendly default approach.
  ATable.FieldByName('InternalCode').Tag := -2;

  ATable.LogChanges := False;

  ValidateJapaneseFieldType(ATable);
end;

class procedure TExcelExport4DDemoData.AddRow(
  ATable: TFDMemTable;
  const AID: Integer;
  const ACustomerName: string;
  const ABuildingName: string;
  const AStatus: string;
  const AQuantity: Integer;
  const AUnitPrice: Currency;
  const AIsActive: Boolean;
  const AServiceDate: TDateTime;
  const ACreatedAt: TDateTime;
  const AUpdatedAt: TDateTime;
  const ANotes: string;
  const AInternalCode: string;
  const ADebugInfo: string;
  const ARowVersion: string);
var
  LJap: string;
  LBlobText: string;
begin
  if not Assigned(ATable) then
    raise Exception.Create('ATable not assigned.');

  LJap := BuildJapaneseDateText(ACreatedAt);
  LBlobText := Format(
    'payload:id=%d;customer=%s;created=%s',
    [AID, ACustomerName, FormatDateTime('yyyymmddhhnnss', ACreatedAt)]
  );

  ATable.Append;
  ATable.FieldByName('ID').AsInteger := AID;

  // Storage semantics demo:
  // this value looks numeric and must keep its leading zeroes in Excel.
  ATable.FieldByName('CustomerCode').AsString := FormatFloat('000000', AID);

  ATable.FieldByName('CustomerName').AsString := ACustomerName;
  ATable.FieldByName('BuildingName').AsString := ABuildingName;
  ATable.FieldByName('Status').AsString := AStatus;
  ATable.FieldByName('Quantity').AsInteger := AQuantity;
  ATable.FieldByName('UnitPrice').AsCurrency := AUnitPrice;
  ATable.FieldByName('TotalAmount').AsCurrency := AQuantity * AUnitPrice;

  // Storage semantics demo:
  // the dataset stores this as text, but the export rule will store it
  // as a numeric Excel value via StoreAsNumber(True).
  ATable.FieldByName('AmountAsText').AsString :=
    FormatFloat('0.00', AQuantity * AUnitPrice, TFormatSettings.Invariant);

  ATable.FieldByName('IsActive').AsBoolean := AIsActive;

  ATable.FieldByName('ServiceDate').AsDateTime := AServiceDate;
  ATable.FieldByName('CreatedAt').AsDateTime := ACreatedAt;
  ATable.FieldByName('UpdatedAt').AsDateTime := AUpdatedAt;

  ATable.FieldByName('ServiceDateText').AsString :=
    FormatDateTime('yyyy/mm/dd', AServiceDate);

  ATable.FieldByName('CreatedAtText').AsString :=
    FormatDateTime('yyyy/mm/dd hh:nn:ss', ACreatedAt);

  ATable.FieldByName('UpdatedAtText').AsString :=
    FormatDateTime('yyyy/mm/dd hh:nn:ss', AUpdatedAt);

  ATable.FieldByName('RegDateTime').AsString :=
    FormatDateTime('yyyy/mm/dd hh:nn:ss', ACreatedAt);

  ATable.FieldByName('OnlyTimeText').AsString :=
    FormatDateTime('hh:nn:ss', AUpdatedAt);

  ATable.FieldByName('OnlyDateTimeCompact').AsString :=
    FormatDateTime('yyyymmddhhnnss', ACreatedAt);

  TWideStringField(ATable.FieldByName('JapaneseDateText')).AsWideString := LJap;

  ATable.FieldByName('Notes').AsString := ANotes;

  // Explicit field-name exclusion examples.
  ATable.FieldByName('DebugInfo').AsString := ADebugInfo;
  ATable.FieldByName('RowVersion').AsString := ARowVersion;

  // Explicit field-type exclusion example.
  TBlobField(ATable.FieldByName('PayloadBlob')).AsBytes :=
    TEncoding.UTF8.GetBytes(LBlobText);

  // Tag-based exclusion example.
  ATable.FieldByName('InternalCode').AsString := AInternalCode;

  ATable.Post;
end;

class procedure TExcelExport4DDemoData.PopulateSampleData(ATable: TFDMemTable);
var
  LNow: TDateTime;
begin
  if not Assigned(ATable) then
    raise Exception.Create('ATable not assigned.');

  if not ATable.Active then
    PrepareSampleData(ATable)
  else
    ATable.EmptyDataSet;

  LNow := Now;

  AddRow(
    ATable,
    1,
    'Alpha Residence',
    'Sunflower Tower',
    'Open',
    3,
    1250.50,
    True,
    EncodeDate(2026, 4, 10),
    EncodeDateTime(2026, 4, 10, 8, 15, 12, 0),
    EncodeDateTime(2026, 4, 10, 9, 2, 41, 0),
    'First demo record. Long memo field to validate WrapText.',
    'INT-0001',
    'debug-build=true;source=device-a',
    'RV-000001'
  );

  AddRow(
    ATable,
    2,
    'Sakura Heights',
    'Midori Plaza',
    'Closed',
    1,
    9800.00,
    False,
    EncodeDate(2026, 4, 11),
    EncodeDateTime(2026, 4, 11, 13, 45, 5, 0),
    EncodeDateTime(2026, 4, 11, 16, 20, 55, 0),
    'Record with full date/time.',
    'INT-0002',
    'debug-build=false;source=device-b',
    'RV-000002'
  );

  AddRow(
    ATable,
    3,
    'Urban Care',
    'Green Park',
    'Pending',
    12,
    320.75,
    True,
    EncodeDate(2026, 4, 12),
    EncodeDateTime(2026, 4, 12, 7, 3, 9, 0),
    EncodeDateTime(2026, 4, 12, 18, 47, 31, 0),
    'Record with a larger quantity.',
    'INT-0003',
    'debug-mode=qa;sync=delayed',
    'RV-000003'
  );

  AddRow(
    ATable,
    4,
    'Maple Court',
    'Blue Sky Mansion',
    'In Progress',
    5,
    2500.00,
    True,
    EncodeDate(2026, 4, 13),
    EncodeDateTime(2026, 4, 13, 10, 11, 0, 0),
    EncodeDateTime(2026, 4, 13, 10, 59, 48, 0),
    'Short text.',
    'INT-0004',
    'runtime-flag=1;node=tokyo',
    'RV-000004'
  );

  AddRow(
    ATable,
    5,
    'Prime Support',
    'Central Plaza',
    'Open',
    2,
    15000.99,
    True,
    EncodeDate(2026, 4, 14),
    EncodeDateTime(2026, 4, 14, 21, 47, 32, 0),
    EncodeDateTime(2026, 4, 14, 22, 5, 12, 0),
    'This record uses clearly visible seconds.',
    'INT-0005',
    'trace-id=abc123;step=export',
    'RV-000005'
  );

  AddRow(
    ATable,
    6,
    'Harmony Residence',
    'Runtime Tower',
    'Generated',
    7,
    777.77,
    True,
    Date,
    LNow - EncodeTime(1, 12, 25, 0),
    LNow,
    'Record generated based on the machine''s current time.',
    'INT-0006',
    'live-demo=true;generated=runtime',
    'RV-000006'
  );

  ATable.First;
end;

class procedure TExcelExport4DDemoData.PopulateBulkData(
  ATable: TFDMemTable; ARecordCount: Integer);
const
  CustomerNames: array[0..5] of string = (
    'Alpha Residence',
    'Sakura Heights',
    'Urban Care',
    'Maple Court',
    'Prime Support',
    'Harmony Residence'
  );
  BuildingNames: array[0..5] of string = (
    'Sunflower Tower',
    'Midori Plaza',
    'Green Park',
    'Blue Sky Mansion',
    'Central Plaza',
    'Runtime Tower'
  );
  StatusNames: array[0..5] of string = (
    'Open',
    'Closed',
    'Pending',
    'In Progress',
    'Generated',
    'Review'
  );
var
  I: Integer;
  LServiceDate: TDateTime;
  LCreatedAt: TDateTime;
  LUpdatedAt: TDateTime;
  LQuantity: Integer;
  LUnitPrice: Currency;
begin
  if not Assigned(ATable) then
    raise Exception.Create('ATable not assigned.');

  if ARecordCount < 0 then
    ARecordCount := 0;

  if not ATable.Active then
    PrepareSampleData(ATable);

  ATable.DisableControls;
  try
    ATable.EmptyDataSet;

    for I := 1 to ARecordCount do
    begin
      LServiceDate := EncodeDate(2026, 4, 1) + (I mod 120);
      LCreatedAt := LServiceDate + EncodeTime(8 + (I mod 10),
        I mod 60, (I * 7) mod 60, 0);
      LUpdatedAt := LCreatedAt + EncodeTime(0, 5 + (I mod 45),
        (I * 3) mod 60, 0);

      LQuantity := 1 + (I mod 15);
      LUnitPrice := 100 + (I mod 900) * 3.17;

      AddRow(
        ATable,
        I,
        Format('%s %s', [CustomerNames[(I - 1) mod Length(CustomerNames)], FormatFloat('0000', I)]),
        BuildingNames[(I - 1) mod Length(BuildingNames)],
        StatusNames[(I - 1) mod Length(StatusNames)],
        LQuantity,
        LUnitPrice,
        (I mod 3) <> 0,
        LServiceDate,
        LCreatedAt,
        LUpdatedAt,
        Format('Bulk sample row %.4d. Generated for manual export validation.', [I]),
        Format('INT-%s', [FormatFloat('000000', I)]),
        Format('bulk-debug=true;row=%d', [I]),
        Format('RV-%s', [FormatFloat('000000', I)])
      );
    end;

    if not ATable.IsEmpty then
      ATable.First;
  finally
    ATable.EnableControls;
  end;
end;

end.

