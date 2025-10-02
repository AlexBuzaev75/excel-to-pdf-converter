program ExcelToPDFConverter;

{*******************************************************************************
  Excel to PDF Converter
  
  Author: Alexander Buzaev
  Description: Example program demonstrating Excel to PDF conversion
               using TotalExcelConverterX
  Requirements: 
    - Delphi 10.4+
    - TotalExcelConverterX from https://www.coolutils.com/TotalExcelConverterX
*******************************************************************************}

uses
  Vcl.Forms,
  Dialogs,
  SysUtils,
  uExcelConverter in 'uExcelConverter.pas';

{$R *.res}

procedure ConvertExcelExample;
var
  Converter: TExcelConverter;
  SourceFile, DestFile, LogFile: string;
begin
  // Set file paths
  SourceFile := 'c:\test\source.xlsx';
  DestFile := 'c:\test\dest.pdf';
  LogFile := 'c:\test\conversion.log';
  
  // Create converter instance
  Converter := TExcelConverter.Create;
  try
    // Perform conversion
    if Converter.ConvertExcelToPDF(SourceFile, DestFile, LogFile) then
    begin
      ShowMessage('Conversion completed successfully!' + sLineBreak +
                  'PDF file: ' + DestFile);
    end
    else
    begin
      ShowMessage('Conversion failed!' + sLineBreak +
                  'Error: ' + Converter.LastError + sLineBreak +
                  'Check log file: ' + LogFile);
    end;
  finally
    Converter.Free;
  end;
end;

procedure ConvertCSVExample;
var
  Converter: TExcelConverter;
  SourceFile, DestFile: string;
begin
  // Example: Converting CSV file
  SourceFile := 'c:\test\data.csv';
  DestFile := 'c:\test\data.pdf';
  
  Converter := TExcelConverter.Create;
  try
    if Converter.ConvertToPDF(SourceFile, DestFile) then
      ShowMessage('CSV converted to PDF successfully!');
  finally
    Converter.Free;
  end;
end;

procedure SimpleConvertExample;
var
  c: OleVariant;
begin
  // Simple conversion example (original code style)
  try
    c := CreateOleObject('ExcelConverter.ExcelConverterX');
    c.Convert('c:\test\source.xlsx', 'c:\test\dest.pdf', 
              '-cPDF -log c:\test\Excel.log');
    
    if c.ErrorMessage <> '' then
      ShowMessage('Error: ' + c.ErrorMessage)
    else
      ShowMessage('Conversion completed successfully!');
  except
    on E: Exception do
      ShowMessage('Error: ' + E.Message);
  end;
end;

begin
  Application.Initialize;
  Application.MainFormOnTaskbar := True;
  
  try
    // Use one of the examples:
    
    // Method 1: Converting XLSX file (recommended)
    ConvertExcelExample;
    
    // Method 2: Converting CSV file
    // ConvertCSVExample;
    
    // Method 3: Simple direct conversion
    // SimpleConvertExample;
    
  except
    on E: Exception do
      ShowMessage('Application error: ' + E.Message);
  end;
end.