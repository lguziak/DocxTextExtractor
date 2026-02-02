using DocxTextExtractor;

if (args.Length < 2)
{
    Console.WriteLine("Usage: DocxTextExtractor.Sample <outputDirectory> <file1.docx> [file2.docx] ...");
    Console.WriteLine("Options: --include-headers-footers --no-paragraph-breaks --no-tables");
    return;
}

var outputDirectory = args[0];
var files = new List<string>();
var includeHeadersAndFooters = false;
var preserveParagraphBreaks = true;
var includeTables = true;

foreach (var arg in args.Skip(1))
{
    if (string.Equals(arg, "--include-headers-footers", StringComparison.OrdinalIgnoreCase))
    {
        includeHeadersAndFooters = true;
        continue;
    }

    if (string.Equals(arg, "--no-paragraph-breaks", StringComparison.OrdinalIgnoreCase))
    {
        preserveParagraphBreaks = false;
        continue;
    }

    if (string.Equals(arg, "--no-tables", StringComparison.OrdinalIgnoreCase))
    {
        includeTables = false;
        continue;
    }

    files.Add(arg);
}

if (files.Count == 0)
{
    Console.WriteLine("At least one .docx file must be provided.");
    return;
}

var service = new DocxTextExtractionService();
var options = new ExtractionOptions
{
    IncludeHeadersAndFooters = includeHeadersAndFooters,
    PreserveParagraphBreaks = preserveParagraphBreaks,
    IncludeTables = includeTables
};

await service.ExtractTextAsync(files, outputDirectory, options);

Console.WriteLine($"Processed {files.Count} file(s).");
