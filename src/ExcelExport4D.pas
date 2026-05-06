// SPDX-License-Identifier: MIT
// Copyright (c) 2026 Eduardo P. Araujo
// https://github.com/eduardoparaujo/ExcelExport4D

{*
  Unit   : ExcelExport4D
  Purpose: Public facade and main entry point for ExcelExport4D. Re-exports
           the shared public API so application code can import a single
           unit for the default Windows desktop scenario.

  Part of the ExcelExport4D runtime library.

  Author        : Eduardo P. Araujo
  Created       : 2026-05-03
  Last modified : 2026-05-03
  Version       : 1.0.0

  Notes:
    - On Windows, this facade exposes the COM backend as TExcelExport for
      the classic interactive Excel workflow.

    - On non-Windows platforms, the facade still exposes the core public
      types and interfaces without pulling COM/OLE units.

    - For native .xlsx generation without Microsoft Excel installed, import
      ExcelExport4D.Xlsx and use TExcelExportXlsx.New.

    - For custom backend development, import ExcelExport4D.Core directly.

  History:
    1.0.0 — 2026-05-03 — Initial public release candidate.
      • Exposed core types, interfaces and enum values through a single
        facade unit.
      • Exposed the COM backend alias TExcelExport only on MSWINDOWS.
      • Kept the public entry point small and platform-safe.
*}

unit ExcelExport4D;

interface

uses
  ExcelExport4D.Core
  {$IFDEF MSWINDOWS}
  , ExcelExport4D.Com
  {$ENDIF}
  ;

type
  // Core types re-exported.
  TExcelHAlign            = ExcelExport4D.Core.TExcelHAlign;
  TExcelExportMode        = ExcelExport4D.Core.TExcelExportMode;
  TExcelRuleKind          = ExcelExport4D.Core.TExcelRuleKind;
  TExcelExportProgress    = ExcelExport4D.Core.TExcelExportProgress;

  // Core interfaces re-exported.
  IExcelExport            = ExcelExport4D.Core.IExcelExport;
  IExcelExportRuleBuilder = ExcelExport4D.Core.IExcelExportRuleBuilder;

  {$IFDEF MSWINDOWS}
  TExcelExport            = ExcelExport4D.Com.TExcelExportCom;
  {$ENDIF}

const
  // TExcelHAlign members.
  xhaDefault = ExcelExport4D.Core.xhaDefault;
  xhaLeft    = ExcelExport4D.Core.xhaLeft;
  xhaCenter  = ExcelExport4D.Core.xhaCenter;
  xhaRight   = ExcelExport4D.Core.xhaRight;

  // TExcelExportMode members.
  xemData   = ExcelExport4D.Core.xemData;
  xemFields = ExcelExport4D.Core.xemFields;

  // TExcelRuleKind members.
  xrkFieldName = ExcelExport4D.Core.xrkFieldName;
  xrkFieldType = ExcelExport4D.Core.xrkFieldType;

implementation

end.

