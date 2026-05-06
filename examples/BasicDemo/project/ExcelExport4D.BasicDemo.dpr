program ExcelExport4D.BasicDemo;

uses
  System.StartUpCopy,
  FMX.Forms,
  ExcelExport4D.BasicDemo.Main in '..\src\ExcelExport4D.BasicDemo.Main.pas' {FormMain},
  ExcelExport4D.BasicDemo.Data in '..\src\ExcelExport4D.BasicDemo.Data.pas';

{$R *.res}

begin
  ReportMemoryLeaksOnShutdown := True;
  Application.Initialize;
  Application.CreateForm(TFormMain, FormMain);
  Application.Run;
end.
