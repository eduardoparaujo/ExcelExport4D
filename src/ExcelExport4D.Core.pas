// SPDX-License-Identifier: MIT
// Copyright (c) 2026 Eduardo P. Araujo
// https://github.com/eduardoparaujo/ExcelExport4D

{*
  Unit   : ExcelExport4D.Core
  Purpose: Shared core for every ExcelExport4D backend. Holds the fluent
           API, rule engine, field exclusion, progress callback, style
           resolution, sheet-name normalization and the abstract export
           lifecycle used by concrete backends.

  Part of the ExcelExport4D runtime library.

  Author        : Eduardo P. Araujo
  Created       : 2026-05-03
  Last modified : 2026-05-03
  Version       : 1.0.0

  Sections:
    1 - Public API contracts and shared structures
    2 - TExcelExportBase abstract backend foundation
    3 - Rule builder implementation
    4 - Fluent API implementation
    5 - Shared helpers: filtering, rules, sheet names and context
    6 - Validation and export lifecycle

  Notes:
    - TExcelExportBase implements the shared IExcelExport contract and
      delegates backend-specific work to DoBeginExport, DoRenderSheet and
      DoEndExport.

    - A configured export instance may be executed more than once
      sequentially. Instances are not designed for concurrent Execute calls.

    - Data mode requires an active, navigable dataset. The exporter may
      count rows and rewind the cursor, so unidirectional datasets are not
      supported in data mode.

    - Fields mode still requires an active dataset because the exported
      structure is derived from the current field set.

    - Rule precedence is explicit: rules by FieldType are merged first,
      then rules by FieldName override only the attributes they set.

    - Storage semantics are explicit: StoreAsText wins over StoreAsNumber
      and forces textual storage even for numeric or date/time fields.

    - SaveAs requires the .xlsx extension to avoid producing OpenXML files
      with legacy extensions inconsistent with their content.

  History:
    1.0.0 — 2026-05-03 — Initial public release candidate.
      • Added shared fluent API and abstract backend lifecycle.
      • Added rule system by field type and field name.
      • Added cumulative field exclusion by Tag, field name and field type.
      • Added style resolution for alignment, number format, wrap text,
        auto-fit, explicit width and storage semantics.
      • Added StoreAsNumber and StoreAsText for explicit storage behavior.
      • Added sheet-name sanitization, deduplication and safety guard.
      • Added shared workbook layout constants and progress notification
        throttle constant.
      • Added SaveAs .xlsx validation.
      • Added deterministic execution flow with guaranteed DoEndExport after
        successful backend startup.
*}

unit ExcelExport4D.Core;

interface

uses
  System.Classes,
  System.Generics.Collections,
  System.SysUtils,
  Data.DB;

type
  /// <summary>
  ///   Horizontal alignment for header and data cells.
  /// </summary>
  /// <remarks>
  ///   xhaDefault means "no explicit alignment" - the backend leaves the
  ///   cell with whatever Excel decides based on the value type
  ///   (numbers right, text left, etc.).
  /// </remarks>
  TExcelHAlign = (xhaDefault, xhaLeft, xhaCenter, xhaRight);

  /// <summary>
  ///   Export mode: full data export (records as rows) or fields export
  ///   (each row describes a field of the dataset).
  /// </summary>
  TExcelExportMode = (xemData, xemFields);

  /// <summary>
  ///   Identifies whether a rule targets a column by field name or by
  ///   field type.
  /// </summary>
  /// <remarks>
  ///   Rules by FieldType are merged first (weaker), then rules by
  ///   FieldName (stronger). Each rule overrides only the attributes it
  ///   explicitly sets.
  /// </remarks>
  TExcelRuleKind = (xrkFieldName, xrkFieldType);

const
  /// <summary>
  ///   Row index of the title cell (1-based, Excel style).
  /// </summary>
  ExcelLayoutTitleRow     = 1;

  /// <summary>
  ///   Row index of the header row that holds field display labels.
  /// </summary>
  ExcelLayoutHeaderRow    = 2;

  /// <summary>
  ///   Row index of the first data row (immediately below the header).
  /// </summary>
  ExcelLayoutFirstDataRow = 3;

  /// <summary>
  ///   Column index of the first exported column. Column 1 (A) is left
  ///   intentionally empty so the workbook has a small left margin.
  /// </summary>
  ExcelLayoutFirstCol     = 2;

  /// <summary>
  ///   Number of records between consecutive progress callback
  ///   notifications. Backends throttle progress callbacks at this rate
  ///   while still forcing the final notification.
  /// </summary>
  ExcelProgressNotifyStep = 500;

type
  /// <summary>
  ///   Progress callback signature. Receives the number of records already
  ///   processed (ACurrent) and the total number of records to process
  ///   (ATotal). Both values are 1-based and ACurrent &lt;= ATotal.
  /// </summary>
  TExcelExportProgress = reference to procedure(ACurrent, ATotal: Integer);

  IExcelExport = interface;

  /// <summary>
  ///   Builder used to configure a single rule (by field name or by field
  ///   type). Returned by IExcelExport.RuleByFieldName and
  ///   IExcelExport.RuleByFieldType. Call Done to return to the parent
  ///   IExcelExport and continue the fluent chain.
  /// </summary>
  /// <remarks>
  ///   Each method records that the corresponding attribute should be
  ///   applied; attributes that are not set explicitly are left untouched
  ///   when the rule is merged into the resolved style.
  /// </remarks>
  IExcelExportRuleBuilder = interface
    ['{5CCB7D98-4D7A-49B8-8B1B-4E1D6C4C4E2A}']

    /// <summary>
    ///   Sets the horizontal alignment for the matched columns.
    /// </summary>
    function Alignment(AValue: TExcelHAlign): IExcelExportRuleBuilder;

    /// <summary>
    ///   Sets the Excel number format string (e.g. '0.00', 'yyyy-mm-dd',
    ///   '#,##0.00') for the matched columns.
    /// </summary>
    function NumberFormat(const AValue: string): IExcelExportRuleBuilder;

    /// <summary>
    ///   Enables or disables word-wrap for the matched columns.
    /// </summary>
    function WrapText(AValue: Boolean = True): IExcelExportRuleBuilder;

    /// <summary>
    ///   Enables or disables column auto-fit for the matched columns.
    ///   Overrides the global auto-fit setting for these columns only.
    /// </summary>
    function AutoFit(AValue: Boolean = True): IExcelExportRuleBuilder;

    /// <summary>
    ///   Sets an explicit column width (in Excel character units) for the
    ///   matched columns. An explicit width takes precedence over auto-fit.
    ///   AValue must be greater than zero.
    /// </summary>
    function Width(AValue: Double): IExcelExportRuleBuilder;

    /// <summary>
    ///   When True, attempts to convert string values to numeric before
    ///   writing them. Useful for memo or text fields that actually store
    ///   numeric data. Ignored if StoreAsText is also set (StoreAsText wins).
    /// </summary>
    function StoreAsNumber(AValue: Boolean = True): IExcelExportRuleBuilder;

    /// <summary>
    ///   Forces values to be written as text, even for numeric or
    ///   date/time fields. Prevents Excel auto-conversion (e.g. long
    ///   numeric IDs being shown in scientific notation).
    /// </summary>
    /// <remarks>
    ///   Wins over StoreAsNumber when both are set on the same rule chain.
    ///   When set without an explicit NumberFormat, the column number
    ///   format is forced to '@' (Text).
    /// </remarks>
    function StoreAsText(AValue: Boolean = True): IExcelExportRuleBuilder;

    /// <summary>
    ///   Closes the rule builder and returns the parent IExcelExport so
    ///   the fluent chain can continue.
    /// </summary>
    function Done: IExcelExport;
  end;

  /// <summary>
  ///   Public fluent API for configuring and running an Excel export.
  /// </summary>
  /// <remarks>
  ///   A single IExcelExport instance can target one dataset (FromDataSet)
  ///   or multiple datasets, one per sheet (AddSheet). The rule engine,
  ///   exclusion list and progress callback are shared across every sheet
  ///   in the same export.
  /// </remarks>
  IExcelExport = interface
    ['{CC1AA69A-3C0E-4A32-95EF-5B88E7700BB6}']

    /// <summary>
    ///   Sets the dataset for the first (default) sheet.
    /// </summary>
    function FromDataSet(ADataSet: TDataSet): IExcelExport;

    /// <summary>
    ///   Adds an additional sheet driven by a different dataset.
    /// </summary>
    /// <param name="ASheetName">
    ///   Display name of the sheet. The name will be sanitized to fit
    ///   Excel's rules (max 31 chars, no forbidden characters) and made
    ///   unique within the workbook.
    /// </param>
    function AddSheet(const ASheetName: string; ADataSet: TDataSet): IExcelExport;

    /// <summary>
    ///   Sets a title that the backend renders in the title row above the
    ///   header row.
    /// </summary>
    function WithTitle(const AValue: string): IExcelExport;

    /// <summary>
    ///   When True, makes Excel visible while the export is running.
    ///   Backend-specific: meaningful for the COM backend; ignored by
    ///   non-interactive backends such as OpenXML.
    /// </summary>
    function StartVisible(AValue: Boolean = False): IExcelExport;

    /// <summary>
    ///   When True, hands the workbook back to the user after a successful
    ///   export instead of closing Excel. Backend-specific.
    /// </summary>
    function ShowAfterExport(AValue: Boolean = True): IExcelExport;

    /// <summary>
    ///   When True, forces Excel to close at the end of the export even if
    ///   ShowAfterExport is True. Useful for unattended batch processing
    ///   on the COM backend.
    /// </summary>
    function ForceQuitAtEnd(AValue: Boolean = True): IExcelExport;

    /// <summary>
    ///   Convenience helper that sets both StartVisible and ShowAfterExport
    ///   to the same value.
    /// </summary>
    /// <remarks>
    ///   Order of fluent calls matters. Visible(False) is equivalent to
    ///   StartVisible(False).ShowAfterExport(False). A later call to
    ///   ShowAfterExport(True) can re-enable the post-export display.
    ///   Set Visible last when using it to suppress both startup and
    ///   post-export UI.
    /// </remarks>
    function Visible(AValue: Boolean = True): IExcelExport;

    /// <summary>
    ///   Controls whether Excel may show alert dialogs (overwrite prompts,
    ///   etc.) during the export. Backend-specific (COM only).
    /// </summary>
    function DisplayAlerts(AValue: Boolean = False): IExcelExport;

    /// <summary>
    ///   Sets the file name to save the workbook to. When set, the COM
    ///   backend runs hidden and saves silently; the OpenXML backend
    ///   always requires a file name (it has no Excel window).
    /// </summary>
    function SaveAs(const AFileName: string): IExcelExport;

    /// <summary>
    ///   Registers a progress callback invoked while writing data rows.
    /// </summary>
    function OnProgress(ACallback: TExcelExportProgress): IExcelExport;

    /// <summary>
    ///   Excludes from the export every field whose Tag property matches
    ///   the given value. Useful for marking fields directly on the form
    ///   designer or in code.
    /// </summary>
    function SkipTagged(ATag: Integer): IExcelExport;

    /// <summary>
    ///   Excludes a field by name (case-insensitive).
    /// </summary>
    function ExcludeFieldName(const AFieldName: string): IExcelExport;

    /// <summary>
    ///   Excludes a list of fields by name (case-insensitive).
    /// </summary>
    function ExcludeFieldNames(const AFieldNames: array of string): IExcelExport;

    /// <summary>
    ///   Excludes every field of the given TFieldType.
    /// </summary>
    function ExcludeFieldType(AFieldType: TFieldType): IExcelExport;

    /// <summary>
    ///   Excludes every field whose TFieldType matches one of the given
    ///   types.
    /// </summary>
    function ExcludeFieldTypes(const AFieldTypes: array of TFieldType): IExcelExport;

    /// <summary>
    ///   Sets the strings used to represent True and False values for
    ///   boolean fields. Defaults are 'Yes' and 'No'.
    /// </summary>
    function BooleanText(const ATrueText, AFalseText: string): IExcelExport;

    /// <summary>
    ///   Enables or disables bold font for the header row.
    /// </summary>
    function HeaderBold(AValue: Boolean = True): IExcelExport;

    /// <summary>
    ///   Sets the horizontal alignment for the header row.
    /// </summary>
    function HeaderAlignment(AValue: TExcelHAlign): IExcelExport;

    /// <summary>
    ///   Enables or disables thin black borders around the data block
    ///   (header + data rows).
    /// </summary>
    function BorderBlock(AValue: Boolean = True): IExcelExport;

    /// <summary>
    ///   Enables or disables global column auto-fit. Individual columns
    ///   may still override this via RuleByFieldName/RuleByFieldType.
    /// </summary>
    function GlobalAutoFit(AValue: Boolean = True): IExcelExport;

    /// <summary>
    ///   Switches the exporter into data mode (records as rows). This is
    ///   the default mode.
    /// </summary>
    function ModeData: IExcelExport;

    /// <summary>
    ///   Switches the exporter into fields mode: each row of the resulting
    ///   sheet describes a field of the dataset rather than a record.
    /// </summary>
    /// <param name="AIncludeBasicMetadata">
    ///   When False (default), only FieldName is exported. When True, a
    ///   compact set of structural metadata (FieldType, FieldSize,
    ///   DisplayName) is included. This is intentionally not a full
    ///   TField metadata dump.
    /// </param>
    function ModeFields(AIncludeBasicMetadata: Boolean = False): IExcelExport;

    /// <summary>
    ///   Starts a rule that matches a single field by name. Returns a
    ///   builder; call Done to come back to the IExcelExport chain.
    /// </summary>
    function RuleByFieldName(const AFieldName: string): IExcelExportRuleBuilder;

    /// <summary>
    ///   Starts a rule that matches every field of the given TFieldType.
    /// </summary>
    function RuleByFieldType(AFieldType: TFieldType): IExcelExportRuleBuilder;

    /// <summary>
    ///   Runs the export. Validation errors and backend-specific failures
    ///   are raised as exceptions; on success, the workbook is saved or
    ///   handed back to the user according to the configured options.
    /// </summary>
    procedure Execute;
  end;

  { ============================================================= }
  { == Rules and resolved styles (shared across every backend) == }
  { ============================================================= }

  /// <summary>
  ///   A single user-defined rule. Each "Has*" flag indicates whether the
  ///   corresponding attribute was explicitly set; only the set attributes
  ///   are merged into the column's resolved style.
  /// </summary>
  TExcelRule = class
  public
    /// <summary>
    ///   Whether the rule matches by FieldName or by FieldType.
    /// </summary>
    Kind: TExcelRuleKind;

    /// <summary>
    ///   Field name targeted when Kind = xrkFieldName (case-insensitive).
    /// </summary>
    FieldName: string;

    /// <summary>
    ///   Field type targeted when Kind = xrkFieldType.
    /// </summary>
    FieldType: TFieldType;

    HasAlignment: Boolean;
    Alignment: TExcelHAlign;

    HasNumberFormat: Boolean;
    NumberFormat: string;

    HasWrapText: Boolean;
    WrapText: Boolean;

    HasAutoFit: Boolean;
    AutoFit: Boolean;

    HasWidth: Boolean;
    Width: Double;

    HasStoreAsNumber: Boolean;
    StoreAsNumber: Boolean;

    HasStoreAsText: Boolean;
    StoreAsText: Boolean;
  end;

  /// <summary>
  ///   Result of merging every rule that matches a given field, in
  ///   precedence order (type rules first, name rules last).
  /// </summary>
  TResolvedStyle = record
    HasAlignment: Boolean;
    Alignment: TExcelHAlign;

    HasNumberFormat: Boolean;
    NumberFormat: string;

    HasWrapText: Boolean;
    WrapText: Boolean;

    HasAutoFit: Boolean;
    AutoFit: Boolean;

    HasWidth: Boolean;
    Width: Double;

    HasStoreAsNumber: Boolean;
    StoreAsNumber: Boolean;

    HasStoreAsText: Boolean;
    StoreAsText: Boolean;
  end;

  /// <summary>
  ///   A request to render a single sheet from a dataset. The sheet name
  ///   is the user-supplied value; backends sanitize and uniquify it
  ///   before rendering.
  /// </summary>
  TSheetRequest = record
    Name: string;
    DataSet: TDataSet;
  end;

  /// <summary>
  ///   Resolved data for a single column, ready for the backend to render.
  /// </summary>
  /// <remarks>
  ///   The Effective* fields carry the final values used by the backend,
  ///   already taking rules, defaults and storage semantics into account.
  /// </remarks>
  TFieldContext = record
    /// <summary>
    ///   The dataset field that drives the column.
    /// </summary>
    Field: TField;

    /// <summary>
    ///   The merged style produced by the rule engine.
    /// </summary>
    Style: TResolvedStyle;

    /// <summary>
    ///   Effective number format. Rule wins over the default-by-type;
    ///   empty string means "no explicit format".
    /// </summary>
    EffectiveNumberFormat: string;

    /// <summary>
    ///   Effective horizontal alignment. xhaDefault means "no explicit
    ///   alignment".
    /// </summary>
    EffectiveAlignment: TExcelHAlign;

    /// <summary>
    ///   Effective wrap-text flag.
    /// </summary>
    EffectiveWrapText: Boolean;

    /// <summary>
    ///   Effective column width (Excel character units). 0 means "no
    ///   explicit width".
    /// </summary>
    EffectiveWidth: Double;

    /// <summary>
    ///   True when the column should be auto-fit (either by GlobalAutoFit
    ///   or by an explicit rule).
    /// </summary>
    EffectiveAutoFit: Boolean;

    /// <summary>
    ///   True when the width came from a rule (as opposed to the
    ///   heuristic default).
    /// </summary>
    HasExplicitWidth: Boolean;

    /// <summary>
    ///   True when the column should attempt string-to-number conversion
    ///   for textual fields.
    /// </summary>
    StoreAsNumber: Boolean;

    /// <summary>
    ///   True when the column should be written as text regardless of the
    ///   field's native type.
    /// </summary>
    StoreAsText: Boolean;
  end;

  /// <summary>
  ///   Context of a sheet handed to the backend for rendering. Carries
  ///   the resolved field set, the sanitized sheet name and the global
  ///   options that affect the sheet (title, header style, borders,
  ///   boolean text, mode).
  /// </summary>
  TSheetRenderContext = record
    /// <summary>
    ///   Sheet index, 0-based.
    /// </summary>
    SheetIndex: Integer;

    /// <summary>
    ///   Final, sanitized and unique Excel sheet name.
    /// </summary>
    SheetName: string;

    DataSet: TDataSet;
    Fields: TArray<TFieldContext>;
    Title: string;
    HeaderBold: Boolean;
    HeaderAlignment: TExcelHAlign;
    BorderBlock: Boolean;
    TrueText: string;
    FalseText: string;

    /// <summary>
    ///   True when the sheet is rendered in fields mode rather than data
    ///   mode.
    /// </summary>
    IsFieldsMode: Boolean;

    /// <summary>
    ///   When True, the fields sheet includes a compact set of basic
    ///   structural metadata, not every possible TField attribute.
    /// </summary>
    IncludeBasicFieldMetadata: Boolean;
  end;

  { ==================================== }
  { == Abstract base for all backends == }
  { ==================================== }

  /// <summary>
  ///   Abstract base implementing IExcelExport. Holds the shared state -
  ///   sheet list, rules, exclusions, progress callback, header/border
  ///   options - and orchestrates the export lifecycle through three
  ///   abstract template methods that each backend implements.
  /// </summary>
  TExcelExportBase = class(TInterfacedObject, IExcelExport)
  strict private type
    TExcelRuleBuilder = class(TInterfacedObject, IExcelExportRuleBuilder)
    strict private
      FOwner: IExcelExport;
      FRule: TExcelRule;
    public
      constructor Create(const AOwner: IExcelExport; ARule: TExcelRule);
      function Alignment(AValue: TExcelHAlign): IExcelExportRuleBuilder;
      function NumberFormat(const AValue: string): IExcelExportRuleBuilder;
      function WrapText(AValue: Boolean = True): IExcelExportRuleBuilder;
      function AutoFit(AValue: Boolean = True): IExcelExportRuleBuilder;
      function Width(AValue: Double): IExcelExportRuleBuilder;
      function StoreAsNumber(AValue: Boolean = True): IExcelExportRuleBuilder;
      function StoreAsText(AValue: Boolean = True): IExcelExportRuleBuilder;
      function Done: IExcelExport;
    end;

  protected
    FSheets: TList<TSheetRequest>;
    FTitle: string;

    FStartVisible: Boolean;
    FShowAfterExport: Boolean;
    FForceQuitAtEnd: Boolean;
    FDisplayAlerts: Boolean;

    FSaveAsFileName: string;
    FProgress: TExcelExportProgress;

    FSkipTagEnabled: Boolean;
    FSkipTag: Integer;

    FExcludedFieldNames: TStringList;
    FExcludedFieldTypes: TList<TFieldType>;
    FUsedSheetNames: TStringList;

    FTrueText: string;
    FFalseText: string;

    FHeaderBold: Boolean;
    FHeaderAlignment: TExcelHAlign;
    FBorderBlock: Boolean;
    FGlobalAutoFit: Boolean;

    FMode: TExcelExportMode;
    FIncludeBasicFieldMetadata: Boolean;

    FRules: TObjectList<TExcelRule>;

    /// <summary>
    ///   Returns True when the field should be exported. Applies the
    ///   exclusion lists (by name, by type) and the SkipTagged filter.
    /// </summary>
    function ShouldExportField(AField: TField): Boolean; virtual;

    /// <summary>
    ///   Fills AFields with the exportable fields of ADataSet, in the
    ///   dataset's natural field order.
    /// </summary>
    procedure CollectExportFields(ADataSet: TDataSet; AFields: TList<TField>);

    /// <summary>
    ///   Resolves the merged style for a field. Rule precedence:
    ///   1) rules by FieldType (merged first)
    ///   2) rules by FieldName (merged last, override the ones by type).
    ///   Each rule only overrides the attributes it explicitly sets.
    /// </summary>
    function ResolveStyle(AField: TField): TResolvedStyle;

    /// <summary>
    ///   Returns the default Excel number format for the given field
    ///   type, or an empty string when there is no sensible default.
    /// </summary>
    function DefaultNumberFormatFor(AField: TField): string; virtual;

    /// <summary>
    ///   Invokes the user-registered progress callback, if any.
    /// </summary>
    procedure ReportProgress(ACurrent, ATotal: Integer);

    /// <summary>
    ///   Normalizes a sheet name to Excel's rules (max 31 chars, no
    ///   forbidden characters) and guarantees uniqueness within the
    ///   current workbook by appending a numeric suffix if needed.
    /// </summary>
    function NormalizeSheetName(const AValue: string; AIndex: Integer;
      AUsedNames: TStrings): string; virtual;

    /// <summary>
    ///   Builds the sheet context that is handed to DoRenderSheet,
    ///   resolving rules, widths and effective styles for every column.
    /// </summary>
    function BuildSheetContext(ASheetIndex: Integer;
      const ASheet: TSheetRequest): TSheetRenderContext; virtual;

    /// <summary>
    ///   Default column-width heuristic in Excel character units. Used
    ///   when the backend has no way to auto-fit the actual content
    ///   (e.g. the native OpenXML backend). Backends may override or
    ///   ignore it.
    /// </summary>
    function HeuristicColumnWidth(AField: TField;
      const AStyle: TResolvedStyle): Double; virtual;

    /// <summary>
    ///   Template method: backends create their backing resources here
    ///   (Excel COM application, OpenXML buffers, etc.).
    /// </summary>
    procedure DoBeginExport; virtual; abstract;

    /// <summary>
    ///   Template method: backends render a single sheet from the
    ///   resolved AContext.
    /// </summary>
    procedure DoRenderSheet(const AContext: TSheetRenderContext); virtual; abstract;

    /// <summary>
    ///   Template method: backends finalize the export, save the result
    ///   and release backing resources. ASucceeded is False when an
    ///   exception was raised during rendering.
    /// </summary>
    procedure DoEndExport(ASucceeded: Boolean); virtual; abstract;

    /// <summary>
    ///   Pre-execution validation. Backends may override to add their
    ///   own checks (e.g. the OpenXML backend requires SaveAs).
    /// </summary>
    procedure ValidateBeforeExecute; virtual;

  public
    constructor Create; virtual;
    destructor Destroy; override;

    // IExcelExport.
    function FromDataSet(ADataSet: TDataSet): IExcelExport;
    function AddSheet(const ASheetName: string; ADataSet: TDataSet): IExcelExport;
    function WithTitle(const AValue: string): IExcelExport;

    function StartVisible(AValue: Boolean = False): IExcelExport; virtual;
    function ShowAfterExport(AValue: Boolean = True): IExcelExport; virtual;
    function ForceQuitAtEnd(AValue: Boolean = True): IExcelExport; virtual;
    function Visible(AValue: Boolean = True): IExcelExport; virtual;
    function DisplayAlerts(AValue: Boolean = False): IExcelExport; virtual;

    function SaveAs(const AFileName: string): IExcelExport;
    function OnProgress(ACallback: TExcelExportProgress): IExcelExport;

    function SkipTagged(ATag: Integer): IExcelExport;
    function ExcludeFieldName(const AFieldName: string): IExcelExport;
    function ExcludeFieldNames(const AFieldNames: array of string): IExcelExport;
    function ExcludeFieldType(AFieldType: TFieldType): IExcelExport;
    function ExcludeFieldTypes(const AFieldTypes: array of TFieldType): IExcelExport;

    function BooleanText(const ATrueText, AFalseText: string): IExcelExport;
    function HeaderBold(AValue: Boolean = True): IExcelExport;
    function HeaderAlignment(AValue: TExcelHAlign): IExcelExport;
    function BorderBlock(AValue: Boolean = True): IExcelExport;
    function GlobalAutoFit(AValue: Boolean = True): IExcelExport;

    function ModeData: IExcelExport;
    function ModeFields(AIncludeBasicMetadata: Boolean = False): IExcelExport; virtual;

    function RuleByFieldName(const AFieldName: string): IExcelExportRuleBuilder;
    function RuleByFieldType(AFieldType: TFieldType): IExcelExportRuleBuilder;

    /// <summary>
    ///   Template method that coordinates the whole export flow:
    ///   validation, DoBeginExport, one DoRenderSheet per sheet,
    ///   DoEndExport. Not virtual on purpose - backends customize
    ///   behavior by overriding the three Do* methods.
    /// </summary>
    procedure Execute;
  end;

implementation

uses
  System.Math;

{ ======================================== }
{ == TExcelExportBase.TExcelRuleBuilder == }
{ ======================================== }

constructor TExcelExportBase.TExcelRuleBuilder.Create(const AOwner: IExcelExport;
  ARule: TExcelRule);
begin
  inherited Create;
  FOwner := AOwner;
  FRule := ARule;
end;

function TExcelExportBase.TExcelRuleBuilder.Alignment(
  AValue: TExcelHAlign): IExcelExportRuleBuilder;
begin
  FRule.HasAlignment := True;
  FRule.Alignment := AValue;
  Result := Self;
end;

function TExcelExportBase.TExcelRuleBuilder.NumberFormat(
  const AValue: string): IExcelExportRuleBuilder;
begin
  FRule.HasNumberFormat := True;
  FRule.NumberFormat := AValue;
  Result := Self;
end;

function TExcelExportBase.TExcelRuleBuilder.WrapText(
  AValue: Boolean): IExcelExportRuleBuilder;
begin
  FRule.HasWrapText := True;
  FRule.WrapText := AValue;
  Result := Self;
end;

function TExcelExportBase.TExcelRuleBuilder.AutoFit(
  AValue: Boolean): IExcelExportRuleBuilder;
begin
  FRule.HasAutoFit := True;
  FRule.AutoFit := AValue;
  Result := Self;
end;

function TExcelExportBase.TExcelRuleBuilder.Width(
  AValue: Double): IExcelExportRuleBuilder;
begin
  if AValue <= 0 then
    raise Exception.Create('Column width must be greater than zero.');

  FRule.HasWidth := True;
  FRule.Width := AValue;
  Result := Self;
end;

function TExcelExportBase.TExcelRuleBuilder.StoreAsNumber(
  AValue: Boolean): IExcelExportRuleBuilder;
begin
  FRule.HasStoreAsNumber := True;
  FRule.StoreAsNumber := AValue;
  Result := Self;
end;

function TExcelExportBase.TExcelRuleBuilder.StoreAsText(
  AValue: Boolean): IExcelExportRuleBuilder;
begin
  FRule.HasStoreAsText := True;
  FRule.StoreAsText := AValue;
  Result := Self;
end;

function TExcelExportBase.TExcelRuleBuilder.Done: IExcelExport;
begin
  Result := FOwner;
end;

{ ====================== }
{ == TExcelExportBase == }
{ ====================== }

constructor TExcelExportBase.Create;
begin
  inherited Create;

  FSheets := TList<TSheetRequest>.Create;
  FRules  := TObjectList<TExcelRule>.Create(True);

  FExcludedFieldNames := TStringList.Create;
  FExcludedFieldNames.CaseSensitive := False;
  // Sorted + CaseSensitive=False keeps IndexOf case-insensitive.
  FExcludedFieldNames.Sorted := True;
  FExcludedFieldNames.Duplicates := dupIgnore;

  FExcludedFieldTypes := TList<TFieldType>.Create;

  FUsedSheetNames := TStringList.Create;
  FUsedSheetNames.CaseSensitive := False;
  FUsedSheetNames.Duplicates := dupIgnore;

  FStartVisible    := False;
  FShowAfterExport := True;
  FForceQuitAtEnd  := False;
  FDisplayAlerts   := False;

  FSaveAsFileName := EmptyStr;
  FProgress := nil;

  FSkipTagEnabled := False;
  FSkipTag := 0; // arbitrary while FSkipTagEnabled is False

  FTrueText  := 'Yes';
  FFalseText := 'No';

  FHeaderBold      := True;
  FHeaderAlignment := xhaCenter;
  FBorderBlock     := True;
  FGlobalAutoFit   := True;

  FMode := xemData;
  FIncludeBasicFieldMetadata := False;
end;

destructor TExcelExportBase.Destroy;
begin
  FSheets.Free;
  FRules.Free;
  FExcludedFieldNames.Free;
  FExcludedFieldTypes.Free;
  FUsedSheetNames.Free;
  inherited;
end;

{ ================ }
{ == Fluent API == }
{ ================ }

function TExcelExportBase.FromDataSet(ADataSet: TDataSet): IExcelExport;
var
  LSheet: TSheetRequest;
begin
  if FSheets.Count = 0 then
  begin
    LSheet.Name := EmptyStr;
    LSheet.DataSet := ADataSet;
    FSheets.Add(LSheet);
  end
  else
  begin
    LSheet := FSheets[0];
    LSheet.DataSet := ADataSet;
    FSheets[0] := LSheet;
  end;
  Result := Self;
end;

function TExcelExportBase.AddSheet(const ASheetName: string;
  ADataSet: TDataSet): IExcelExport;
var
  LSheet: TSheetRequest;
begin
  LSheet.Name := ASheetName;
  LSheet.DataSet := ADataSet;
  FSheets.Add(LSheet);
  Result := Self;
end;

function TExcelExportBase.WithTitle(const AValue: string): IExcelExport;
begin
  FTitle := AValue;
  Result := Self;
end;

function TExcelExportBase.StartVisible(AValue: Boolean): IExcelExport;
begin
  FStartVisible := AValue;
  Result := Self;
end;

function TExcelExportBase.ShowAfterExport(AValue: Boolean): IExcelExport;
begin
  FShowAfterExport := AValue;
  Result := Self;
end;

function TExcelExportBase.ForceQuitAtEnd(AValue: Boolean): IExcelExport;
begin
  FForceQuitAtEnd := AValue;
  Result := Self;
end;

function TExcelExportBase.Visible(AValue: Boolean): IExcelExport;
begin
  FStartVisible := AValue;
  FShowAfterExport := AValue;
  Result := Self;
end;

function TExcelExportBase.DisplayAlerts(AValue: Boolean): IExcelExport;
begin
  FDisplayAlerts := AValue;
  Result := Self;
end;

function TExcelExportBase.SaveAs(const AFileName: string): IExcelExport;
begin
  FSaveAsFileName := AFileName;
  Result := Self;
end;

function TExcelExportBase.OnProgress(
  ACallback: TExcelExportProgress): IExcelExport;
begin
  FProgress := ACallback;
  Result := Self;
end;

function TExcelExportBase.SkipTagged(ATag: Integer): IExcelExport;
begin
  FSkipTagEnabled := True;
  FSkipTag := ATag;
  Result := Self;
end;

function TExcelExportBase.ExcludeFieldName(
  const AFieldName: string): IExcelExport;
begin
  Result := ExcludeFieldNames([AFieldName]);
end;

function TExcelExportBase.ExcludeFieldNames(
  const AFieldNames: array of string): IExcelExport;
var
  I: Integer;
  LName: string;
begin
  for I := Low(AFieldNames) to High(AFieldNames) do
  begin
    LName := Trim(AFieldNames[I]);
    if LName <> EmptyStr then
      FExcludedFieldNames.Add(LName);
  end;
  Result := Self;
end;

function TExcelExportBase.ExcludeFieldType(
  AFieldType: TFieldType): IExcelExport;
begin
  Result := ExcludeFieldTypes([AFieldType]);
end;

function TExcelExportBase.ExcludeFieldTypes(
  const AFieldTypes: array of TFieldType): IExcelExport;
var
  I: Integer;
begin
  for I := Low(AFieldTypes) to High(AFieldTypes) do
    if FExcludedFieldTypes.IndexOf(AFieldTypes[I]) < 0 then
      FExcludedFieldTypes.Add(AFieldTypes[I]);
  Result := Self;
end;

function TExcelExportBase.BooleanText(const ATrueText,
  AFalseText: string): IExcelExport;
begin
  FTrueText := ATrueText;
  FFalseText := AFalseText;
  Result := Self;
end;

function TExcelExportBase.HeaderBold(AValue: Boolean): IExcelExport;
begin
  FHeaderBold := AValue;
  Result := Self;
end;

function TExcelExportBase.HeaderAlignment(AValue: TExcelHAlign): IExcelExport;
begin
  FHeaderAlignment := AValue;
  Result := Self;
end;

function TExcelExportBase.BorderBlock(AValue: Boolean): IExcelExport;
begin
  FBorderBlock := AValue;
  Result := Self;
end;

function TExcelExportBase.GlobalAutoFit(AValue: Boolean): IExcelExport;
begin
  FGlobalAutoFit := AValue;
  Result := Self;
end;

function TExcelExportBase.ModeData: IExcelExport;
begin
  FMode := xemData;
  Result := Self;
end;

function TExcelExportBase.ModeFields(
  AIncludeBasicMetadata: Boolean): IExcelExport;
begin
  FMode := xemFields;
  FIncludeBasicFieldMetadata := AIncludeBasicMetadata;
  Result := Self;
end;

function TExcelExportBase.RuleByFieldName(
  const AFieldName: string): IExcelExportRuleBuilder;
var
  LRule: TExcelRule;
begin
  LRule := TExcelRule.Create;
  LRule.Kind := xrkFieldName;
  LRule.FieldName := AFieldName;
  FRules.Add(LRule);
  Result := TExcelRuleBuilder.Create(Self as IExcelExport, LRule);
end;

function TExcelExportBase.RuleByFieldType(
  AFieldType: TFieldType): IExcelExportRuleBuilder;
var
  LRule: TExcelRule;
begin
  LRule := TExcelRule.Create;
  LRule.Kind := xrkFieldType;
  LRule.FieldType := AFieldType;
  FRules.Add(LRule);
  Result := TExcelRuleBuilder.Create(Self as IExcelExport, LRule);
end;

{ ==================== }
{ == Shared helpers == }
{ ==================== }

function TExcelExportBase.ShouldExportField(AField: TField): Boolean;
begin
  Result := Assigned(AField);
  if not Result then
    Exit;

  if FExcludedFieldNames.IndexOf(AField.FieldName) >= 0 then
    Exit(False);

  if FExcludedFieldTypes.IndexOf(AField.DataType) >= 0 then
    Exit(False);

  if FSkipTagEnabled and (AField.Tag = FSkipTag) then
    Exit(False);

  Result := True;
end;

procedure TExcelExportBase.CollectExportFields(ADataSet: TDataSet;
  AFields: TList<TField>);
var
  I: Integer;
begin
  AFields.Clear;
  for I := 0 to Pred(ADataSet.FieldCount) do
    if ShouldExportField(ADataSet.Fields[I]) then
      AFields.Add(ADataSet.Fields[I]);
end;

function TExcelExportBase.ResolveStyle(AField: TField): TResolvedStyle;

  procedure MergeRule(ARule: TExcelRule);
  begin
    if ARule.HasAlignment then
    begin
      Result.HasAlignment := True;
      Result.Alignment := ARule.Alignment;
    end;

    if ARule.HasNumberFormat then
    begin
      Result.HasNumberFormat := True;
      Result.NumberFormat := ARule.NumberFormat;
    end;

    if ARule.HasWrapText then
    begin
      Result.HasWrapText := True;
      Result.WrapText := ARule.WrapText;
    end;

    if ARule.HasAutoFit then
    begin
      Result.HasAutoFit := True;
      Result.AutoFit := ARule.AutoFit;
    end;

    if ARule.HasWidth then
    begin
      Result.HasWidth := True;
      Result.Width := ARule.Width;
    end;

    if ARule.HasStoreAsNumber then
    begin
      Result.HasStoreAsNumber := True;
      Result.StoreAsNumber := ARule.StoreAsNumber;
    end;

    if ARule.HasStoreAsText then
    begin
      Result.HasStoreAsText := True;
      Result.StoreAsText := ARule.StoreAsText;
    end;
  end;

var
  LRule: TExcelRule;
begin
  Result := Default(TResolvedStyle);

  // Rules by type first (weaker), then by name (stronger).
  for LRule in FRules do
    if (LRule.Kind = xrkFieldType) and (LRule.FieldType = AField.DataType) then
      MergeRule(LRule);

  for LRule in FRules do
    if (LRule.Kind = xrkFieldName)
       and SameText(LRule.FieldName, AField.FieldName) then
      MergeRule(LRule);
end;

function TExcelExportBase.DefaultNumberFormatFor(AField: TField): string;
begin
  case AField.DataType of
    ftDate:      Result := 'yyyy-mm-dd';
    ftTime:      Result := 'hh:mm:ss';
    ftDateTime,
    ftTimeStamp: Result := 'yyyy-mm-dd hh:mm:ss';
  else
    Result := EmptyStr;
  end;
end;

procedure TExcelExportBase.ReportProgress(ACurrent, ATotal: Integer);
begin
  if Assigned(FProgress) then
    FProgress(ACurrent, ATotal);
end;

function TExcelExportBase.NormalizeSheetName(const AValue: string; AIndex: Integer;
  AUsedNames: TStrings): string;
const
  CForbidden: array[0..6] of Char = (':', '\', '/', '?', '*', '[', ']');
  CMaxSheetNameLength = 31;
  CMaxRenameAttempts = 1000;
var
  LBaseName: string;
  LCandidate: string;
  LSuffix: string;
  I: Integer;
  J: Integer;
  LBad: Boolean;
  LNextSuffix: Integer;
  LAttempts: Integer;
begin
  LBaseName := Trim(AValue);
  if LBaseName = EmptyStr then
    LBaseName := Format('Sheet%d', [AIndex]);

  for I := 1 to Length(LBaseName) do
  begin
    LBad := False;
    for J := Low(CForbidden) to High(CForbidden) do
      if LBaseName[I] = CForbidden[J] then
      begin
        LBad := True;
        Break;
      end;

    if LBad then
      LBaseName[I] := '_';
  end;

  if Length(LBaseName) > CMaxSheetNameLength then
    SetLength(LBaseName, CMaxSheetNameLength);

  if LBaseName = EmptyStr then
    LBaseName := Format('Sheet%d', [AIndex]);

  if not Assigned(AUsedNames) then
    Exit(LBaseName);

  LCandidate := LBaseName;
  LNextSuffix := 2;
  LAttempts := 0;

  while AUsedNames.IndexOf(LCandidate) >= 0 do
  begin
    Inc(LAttempts);
    if LAttempts > CMaxRenameAttempts then
      raise Exception.CreateFmt(
        'Could not generate a unique Excel sheet name for "%s" after %d attempts.',
        [LBaseName, CMaxRenameAttempts]);

    LSuffix := Format(' (%d)', [LNextSuffix]);
    if Length(LSuffix) >= CMaxSheetNameLength then
      LCandidate := Copy(Format('Sheet%d_%d', [AIndex, LAttempts]), 1,
        CMaxSheetNameLength)
    else
      LCandidate := Copy(LBaseName, 1, CMaxSheetNameLength - Length(LSuffix)) +
        LSuffix;

    Inc(LNextSuffix);
  end;

  AUsedNames.Add(LCandidate);
  Result := LCandidate;
end;

function TExcelExportBase.HeuristicColumnWidth(AField: TField;
  const AStyle: TResolvedStyle): Double;
const
  CWidthBoolean      = 12;
  CWidthDate         = 12;
  CWidthTime         = 10;
  CWidthDateTime     = 20;
  CWidthSmallInteger = 10;
  CWidthLargeInteger = 14;
  CWidthFloat        = 14;
  CWidthMemo         = 45;
  CWidthDefault      = 18;
  CSizeMultiplier    = 1.1;
  CSizeMin           = 10;
  CSizeMax           = 40;
  CLabelPaddingChars = 2;
begin
  if AStyle.HasWidth then
    Exit(AStyle.Width);

  case AField.DataType of
    ftBoolean:
      Result := CWidthBoolean;
    ftDate:
      Result := CWidthDate;
    ftTime:
      Result := CWidthTime;
    ftDateTime, ftTimeStamp:
      Result := CWidthDateTime;
    ftInteger, ftSmallint, ftWord, ftLongWord, ftAutoInc, ftByte, ftShortint:
      Result := CWidthSmallInteger;
    ftLargeint:
      Result := CWidthLargeInteger;
    ftCurrency, ftFloat, ftBCD, ftFMTBcd:
      Result := CWidthFloat;
    ftMemo, ftWideMemo:
      Result := CWidthMemo;
  else
    if AField.Size > 0 then
      Result := EnsureRange(AField.Size * CSizeMultiplier, CSizeMin, CSizeMax)
    else
      Result := CWidthDefault;
  end;

  if Length(AField.DisplayLabel) + CLabelPaddingChars > Result then
    Result := Length(AField.DisplayLabel) + CLabelPaddingChars;
end;

function TExcelExportBase.BuildSheetContext(ASheetIndex: Integer;
  const ASheet: TSheetRequest): TSheetRenderContext;
var
  LFields: TList<TField>;
  I: Integer;
  LFC: TFieldContext;
  LStyle: TResolvedStyle;
  LField: TField;
  LNumFmt: string;
  LAlignment: TExcelHAlign;
  LWrap: Boolean;
  LDoAutoFit: Boolean;
  LWidth: Double;
  LStoreAsText: Boolean;
  LRequestedSheetName: string;
begin
  Result := Default(TSheetRenderContext);
  Result.SheetIndex := ASheetIndex;
  Result.DataSet := ASheet.DataSet;
  Result.Title := FTitle;
  Result.HeaderBold := FHeaderBold;
  Result.HeaderAlignment := FHeaderAlignment;
  Result.BorderBlock := FBorderBlock;
  Result.TrueText := FTrueText;
  Result.FalseText := FFalseText;
  Result.IsFieldsMode := FMode = xemFields;
  Result.IncludeBasicFieldMetadata := FIncludeBasicFieldMetadata;

  LRequestedSheetName := Trim(ASheet.Name);
  if (LRequestedSheetName = EmptyStr)
     and (ASheetIndex = 0)
     and (Trim(FTitle) <> EmptyStr) then
    LRequestedSheetName := FTitle;

  Result.SheetName := NormalizeSheetName(LRequestedSheetName,
    ASheetIndex + 1, FUsedSheetNames);

  if not Assigned(ASheet.DataSet) then
    Exit;

  LFields := TList<TField>.Create;
  try
    CollectExportFields(ASheet.DataSet, LFields);
    SetLength(Result.Fields, LFields.Count);

    for I := 0 to Pred(LFields.Count) do
    begin
      LField := LFields[I];
      LStyle := ResolveStyle(LField);

      // Effective number format.
      if LStyle.HasNumberFormat then
        LNumFmt := LStyle.NumberFormat
      else
        LNumFmt := DefaultNumberFormatFor(LField);

      // Storage semantics are deliberately separated from visual formatting.
      // StoreAsText forces textual storage and wins over StoreAsNumber.
      LStoreAsText := LStyle.HasStoreAsText and LStyle.StoreAsText;
      if LStoreAsText and not LStyle.HasNumberFormat then
        LNumFmt := '@';

      // Effective alignment (xhaDefault = no explicit alignment).
      if LStyle.HasAlignment then
        LAlignment := LStyle.Alignment
      else
        LAlignment := xhaDefault;

      // Effective wrap text (default: True for memo fields).
      if LStyle.HasWrapText then
        LWrap := LStyle.WrapText
      else
        LWrap := LField.DataType in [ftMemo, ftWideMemo];

      // Effective auto-fit.
      if LStyle.HasAutoFit then
        LDoAutoFit := LStyle.AutoFit
      else if LField.DataType in [ftMemo, ftWideMemo] then
        LDoAutoFit := False
      else
        LDoAutoFit := FGlobalAutoFit;

      // Effective width: explicit > heuristic > 0 (none).
      if LStyle.HasWidth then
        LWidth := LStyle.Width
      else if LDoAutoFit then
        LWidth := HeuristicColumnWidth(LField, LStyle)
      else
        LWidth := 0;

      LFC := Default(TFieldContext);
      LFC.Field := LField;
      LFC.Style := LStyle;
      LFC.EffectiveNumberFormat := LNumFmt;
      LFC.EffectiveAlignment := LAlignment;
      LFC.EffectiveWrapText := LWrap;
      LFC.EffectiveWidth := LWidth;
      LFC.EffectiveAutoFit := LDoAutoFit;
      LFC.HasExplicitWidth := LStyle.HasWidth;
      LFC.StoreAsText := LStoreAsText;
      LFC.StoreAsNumber := (not LStoreAsText)
        and LStyle.HasStoreAsNumber and LStyle.StoreAsNumber;

      Result.Fields[I] := LFC;
    end;
  finally
    LFields.Free;
  end;
end;

procedure TExcelExportBase.ValidateBeforeExecute;
var
  I: Integer;
  LSheet: TSheetRequest;
begin
  if FSheets.Count = 0 then
    raise Exception.Create('DataSet not assigned.');

  if (FSaveAsFileName <> EmptyStr)
     and not SameText(ExtractFileExt(FSaveAsFileName), '.xlsx') then
    raise Exception.CreateFmt(
      'SaveAs file name must use the .xlsx extension. Got: %s',
      [FSaveAsFileName]);

  for I := 0 to Pred(FSheets.Count) do
  begin
    LSheet := FSheets[I];

    if not Assigned(LSheet.DataSet) then
      raise Exception.CreateFmt('DataSet not assigned for sheet %d.', [I + 1]);

    if not LSheet.DataSet.Active then
      raise Exception.CreateFmt('DataSet for sheet %d is not active.', [I + 1]);

    if (FMode = xemData) and LSheet.DataSet.IsUniDirectional then
      raise Exception.CreateFmt(
        'DataSet for sheet %d is unidirectional. Data mode requires an '  +
        'active, navigable dataset because the exporter counts rows and ' +
        'rewinds the cursor.',
        [I + 1]);
  end;
end;

{ =========================================== }
{ == Template method: coordinates the flow == }
{ =========================================== }

(*
  Strategy:
  - Validate first: pre-execute checks must run before the backend
    allocates anything, so configuration errors fail fast and cheaply.
  - Reset the per-run state (FUsedSheetNames) so the same exporter
    instance can be executed more than once sequentially.
  - Track LStarted independently of LSucceeded so DoEndExport runs
    only when DoBeginExport returned without raising. If startup itself
    fails, the backend is responsible for its own partial cleanup.
  - Track LSucceeded so DoEndExport receives accurate success state.

  Outcomes:
  - All sheets rendered: DoEndExport(True).
  - Render exception after successful start: DoEndExport(False), then
    the original exception is re-raised by the finally block.
  - Validation or DoBeginExport exception: no DoEndExport call.

  Invariants:
  - DoEndExport is called at most once per Execute.
  - DoEndExport is called if and only if DoBeginExport returned normally.
  - The original render-time exception is preserved. Cleanup-only
    failures inside DoEndExport are the backend's responsibility.
*)
procedure TExcelExportBase.Execute;
var
  I: Integer;
  LSheet: TSheetRequest;
  LContext: TSheetRenderContext;
  LSucceeded: Boolean;
  LStarted: Boolean;
begin
  ValidateBeforeExecute;

  FUsedSheetNames.Clear;
  LSucceeded := False;
  LStarted := False;

  try
    DoBeginExport;
    LStarted := True;

    for I := 0 to Pred(FSheets.Count) do
    begin
      LSheet := FSheets[I];
      LContext := BuildSheetContext(I, LSheet);
      DoRenderSheet(LContext);
    end;

    LSucceeded := True;
  finally
    if LStarted then
      DoEndExport(LSucceeded);
  end;
end;

end.

