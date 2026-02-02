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
--extract-headings          Also write headings JSON per document
--headings-only             Only write headings JSON (skip text extraction)
--extract-toc               Also write table of contents JSON per document
--toc-only                  Only write table of contents JSON (skip text extraction)
```

## Example with options

```powershell
dotnet run --project c:/GitClone/codex/DocxTextExtractor.Sample/DocxTextExtractor.Sample.csproj -- C:\out C:\docs\a.docx --include-headers-footers --no-tables
```

## Example: headings JSON

```powershell
dotnet run --project c:/GitClone/codex/DocxTextExtractor.Sample/DocxTextExtractor.Sample.csproj -- C:\out C:\docs\a.docx --extract-headings
```

## Example: headings only

```powershell
dotnet run --project c:/GitClone/codex/DocxTextExtractor.Sample/DocxTextExtractor.Sample.csproj -- C:\out C:\docs\a.docx --headings-only
```

## Example: headings + table of contents

```powershell
dotnet run --project c:/GitClone/codex/DocxTextExtractor.Sample/DocxTextExtractor.Sample.csproj -- C:\out C:\docs\a.docx --extract-headings --extract-toc
```

## Example: table of contents only

```powershell
dotnet run --project c:/GitClone/codex/DocxTextExtractor.Sample/DocxTextExtractor.Sample.csproj -- C:\out C:\docs\a.docx --toc-only
```
