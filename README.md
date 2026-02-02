# DocxTextExtractor

Extract text from local `.docx` files using OpenXML with parallel processing.

## Build

```powershell
dotnet build c:/GitClone/codex/DocxTextExtractor.sln
```

## Run from CLI

```powershell
dotnet run --project c:/GitClone/codex/DocxTextExtractor.Sample/DocxTextExtractor.Sample.csproj -- C:\out C:\docs\a.docx C:\docs\b.docx
```

## Options

```text
--include-headers-footers   Include header/footer text in extraction
--no-paragraph-breaks       Join paragraphs with spaces instead of newlines
--no-tables                 Exclude tables from extraction
```

## Example with options

```powershell
dotnet run --project c:/GitClone/codex/DocxTextExtractor.Sample/DocxTextExtractor.Sample.csproj -- C:\out C:\docs\a.docx --include-headers-footers --no-tables
```
