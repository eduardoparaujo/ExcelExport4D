// SPDX-License-Identifier: MIT
// Copyright (c) 2026 Eduardo P. Araujo
// https://github.com/eduardoparaujo/ExcelExport4D

{*
  Program: ExcelExport4D.Test
  Purpose: Console test runner for the ExcelExport4D automated test suite.

           This project is the entry point for all DUnitX-based tests in the
           ExcelExport4D test set. It registers the available test unit,
           configures console and NUnit XML loggers, executes the suite, and
           returns a process exit code suitable for local runs and CI
           environments.

           Exit code policy:
             - 0 = all tests passed
             - 1 = one or more tests failed, errored, or an unhandled exception
                   occurred during test execution

  Part of the ExcelExport4D automated test suite.

  Author        : Eduardo P. Araujo
  Created       : 2026-05-03
  Last modified : 2026-05-03
  Version       : 1.0.0

  Notes:
    - Uses RTTI-based test discovery via DUnitX.
    - Console logger is enabled for interactive local execution.
    - NUnit XML logger is enabled for CI/reporting integration.
    - The default test suite does not require Microsoft Excel installed.
    - Optional COM integration tests can be enabled through the
      RUN_EXCEL_INTEGRATION_TESTS compiler define.
    - Keeps the console window open at the end of execution for convenience
      in manual runs.

  History:
    1.0.0 — 2026-05-04 — Initial automated test runner release.
      • Added the DUnitX console runner for the ExcelExport4D automated test
        suite.
      • Enabled RTTI-based test discovery.
      • Enabled console and NUnit XML loggers.
      • Added process exit code handling for local runs and CI environments.
      • Registered ExcelExport4D.Tests as the automated regression test unit.
*}

program ExcelExport4D.Test;

{$APPTYPE CONSOLE}

{$R *.res}

uses
  System.SysUtils,
  DUnitX.TestFramework,
  DUnitX.Loggers.Console,
  DUnitX.Loggers.XML.NUnit,
  ExcelExport4D.Tests in '..\src\ExcelExport4D.Tests.pas';

procedure PauseAtEnd;
begin
  Writeln;
  Writeln('Press Enter to close...');
  Readln;
end;

var
  Runner: ITestRunner;
  Results: IRunResults;
  Logger: ITestLogger;
  NUnitLogger: ITestLogger;
begin
  try
    TDUnitX.CheckCommandLine;

    Runner := TDUnitX.CreateRunner;
    Runner.UseRTTI := True;

    Logger := TDUnitXConsoleLogger.Create(True);
    Runner.AddLogger(Logger);

    NUnitLogger := TDUnitXXMLNUnitFileLogger.Create;
    Runner.AddLogger(NUnitLogger);

    Results := Runner.Execute;

    if not Results.AllPassed then
      ExitCode := 1
    else
      ExitCode := 0;

  except
    on E: Exception do
    begin
      Writeln(E.ClassName, ': ', E.Message);
      ExitCode := 1;
    end;
  end;

  PauseAtEnd;
end.
