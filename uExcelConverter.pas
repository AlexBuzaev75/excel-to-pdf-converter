unit uExcelConverter;

{*******************************************************************************
  Excel to PDF Converter Unit
  
  Author: Alexander Buzaev
  Description: Wrapper for TotalExcelConverterX COM component
  Requirements: TotalExcelConverterX from https://www.coolutils.com/TotalExcelConverterX
  
  Usage:
    var
      Converter: TExcelConverter;
    begin
      Converter := TExcelConverter.Create;
      try
        if Converter.ConvertExcelToPDF('spreadsheet.xlsx', 'output.pdf', 'log.txt') then
          ShowMessage('Success!');
      finally
        Converter.Free;
      end;
    end;
*******************************************************************************}

interface

uses
  System.SysUtils, System.Variants, Dialogs, Vcl.OleAuto;

type
  TExcelConverter = class
  private
    FConverter: OleVariant;
    FLastError: string;
    FLogFile: string;
  public
    constructor Create;
    destructor Destroy; override;
    
    /// <summary>
    /// Converts Excel file to PDF format
    /// </summary>
    /// <param name="ASourceFile">Full path to source Excel file</param>
    /// <param name="ADestFile">Full path to destination PDF file</param>
    /// <param name="ALogFile">Full path to log file (optional)</param>
    /// <returns>True if conversion successful, False otherwise</returns>
    function ConvertExcelToPDF(const ASourceFile, ADestFile: string; 
      const ALogFile: string = ''): Boolean;
    
    /// <summary>
    /// Converts spreadsheet file to PDF (alias for ConvertExcelToPDF)
    /// </summary>
    function ConvertToPDF(const ASourceFile, ADestFile: string; 
      const ALogFile: string = ''): Boolean;
    
    /// <summary>
    /// Returns last error message if conversion failed
    /// </summary>
    property LastError: string read FLastError;
    
    /// <summary>
    /// Path to log file
    /// </summary>
    property LogFile: string read FLogFile write FLogFile;
  end;

implementation

{ TExcelConverter }

constructor TExcelConverter.Create;
begin
  inherited;
  FLastError := '';
  FLogFile := '';
  
  try
    FConverter := CreateOleObject('ExcelConverter.ExcelConverterX');
  except
    on E: Exception do
    begin
      FLastError := 'Failed to create TotalExcelConverterX object. ' +
                    'Please make sure TotalExcelConverterX is installed. ' +
                    'Download from: https://www.coolutils.com/TotalExcelConverterX. ' +
                    'Error details: ' + E.Message;
      raise Exception.Create(FLastError);
    end;
  end;
end;

destructor TExcelConverter.Destroy;
begin
  FConverter := Unassigned;
  inherited;
end;

function TExcelConverter.ConvertExcelToPDF(const ASourceFile, ADestFile: string;
  const ALogFile: string = ''): Boolean;
var
  ConvertParams: string;
  LogPath: string;
  FileExt: string;
begin
  Result := False;
  FLastError := '';
  
  try
    // Check if source file exists
    if not FileExists(ASourceFile) then
    begin
      FLastError := 'Source file not found: ' + ASourceFile;
      ShowMessage('Error: ' + FLastError);
      Exit;
    end;
    
    // Check file extension
    FileExt := LowerCase(ExtractFileExt(ASourceFile));
    if not ((FileExt = '.xls') or (FileExt = '.xlsx') or (FileExt = '.xlsm') or 
            (FileExt = '.xlsb') or (FileExt = '.csv')) then
    begin
      FLastError := 'Unsupported file format: ' + FileExt + '. ' +
                    'Supported formats: .xls, .xlsx, .xlsm, .xlsb, .csv';
      ShowMessage('Error: ' + FLastError);
      Exit;
    end;
    
    // Determine log file path
    if ALogFile <> '' then
      LogPath := ALogFile
    else if FLogFile <> '' then
      LogPath := FLogFile
    else
      LogPath := ChangeFileExt(ADestFile, '.log');
    
    // Prepare conversion parameters
    // -cPDF: output format is PDF (note: no space after -c)
    // -log: path to log file
    ConvertParams := Format('-cPDF -log "%s"', [LogPath]);
    
    // Perform conversion
    FConverter.Convert(ASourceFile, ADestFile, ConvertParams);
    
    // Check for errors
    if VarToStr(FConverter.ErrorMessage) <> '' then
    begin
      FLastError := VarToStr(FConverter.ErrorMessage);
      ShowMessage('Conversion error: ' + FLastError);
      Exit;
    end;
    
    // Verify output file was created
    if not FileExists(ADestFile) then
    begin
      FLastError := 'Conversion completed but output file was not created: ' + ADestFile;
      ShowMessage('Warning: ' + FLastError);
      Exit;
    end;
    
    Result := True;
    
  except
    on E: Exception do
    begin
      FLastError := 'Exception during conversion: ' + E.Message;
      ShowMessage('Error: ' + FLastError);
    end;
  end;
end;

function TExcelConverter.ConvertToPDF(const ASourceFile, ADestFile: string;
  const ALogFile: string = ''): Boolean;
begin
  // Alias method for better readability
  Result := ConvertExcelToPDF(ASourceFile, ADestFile, ALogFile);
end;

end.