using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocxTextExtractor;

public sealed class DocxTextExtractionService
{
    public Task ExtractTextAsync(
        IEnumerable<string> files,
        string outputDirectory,
        int? maxDegreeOfParallelism = null,
        CancellationToken cancellationToken = default)
        => ExtractTextAsync(files, outputDirectory, options: null, maxDegreeOfParallelism, cancellationToken);

    public Task ExtractTextAsync(
        IEnumerable<string> files,
        string outputDirectory,
        ExtractionOptions? options,
        int? maxDegreeOfParallelism = null,
        CancellationToken cancellationToken = default)
    {
        if (files is null) throw new ArgumentNullException(nameof(files));
        if (string.IsNullOrWhiteSpace(outputDirectory))
            throw new ArgumentException("Output directory must be provided.", nameof(outputDirectory));

        var extractionOptions = options ?? ExtractionOptions.Default;
        Directory.CreateDirectory(outputDirectory);

        var parallelOptions = new ParallelOptions
        {
            CancellationToken = cancellationToken,
            MaxDegreeOfParallelism = maxDegreeOfParallelism ?? Environment.ProcessorCount
        };

        return Parallel.ForEachAsync(files, parallelOptions, async (filePath, ct) =>
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("File path must be provided.", nameof(files));

            if (!File.Exists(filePath))
                throw new FileNotFoundException("Input file not found.", filePath);

            var text = ExtractTextFromDocx(filePath, extractionOptions);
            var outputPath = Path.Combine(
                outputDirectory,
                Path.ChangeExtension(Path.GetFileName(filePath), ".txt"));

            await File.WriteAllTextAsync(outputPath, text, Encoding.UTF8, ct).ConfigureAwait(false);
        });
    }

    private static string ExtractTextFromDocx(string filePath, ExtractionOptions options)
    {
        using var document = WordprocessingDocument.Open(filePath, false);
        var mainPart = document.MainDocumentPart;
        var body = mainPart?.Document.Body;
        if (body is null)
            return string.Empty;

        var builder = new StringBuilder();
        if (options.IncludeHeadersAndFooters && mainPart is not null)
        {
            AppendHeaderFooterText(builder, mainPart, options);
        }

        AppendParagraphText(builder, body, options);

        return builder.ToString();
    }

    private static void AppendHeaderFooterText(
        StringBuilder builder,
        MainDocumentPart mainPart,
        ExtractionOptions options)
    {
        foreach (var headerPart in mainPart.HeaderParts)
            AppendParagraphText(builder, headerPart.Header, options);

        foreach (var footerPart in mainPart.FooterParts)
            AppendParagraphText(builder, footerPart.Footer, options);
    }

    private static void AppendParagraphText(
        StringBuilder builder,
        OpenXmlElement? container,
        ExtractionOptions options)
    {
        if (container is null)
            return;

        foreach (var paragraph in container.Descendants<Paragraph>())
        {
            if (paragraph.Ancestors<Table>().Any())
                continue;

            var paragraphText = paragraph.InnerText;
            if (paragraphText.Length == 0)
                continue;

            if (builder.Length > 0)
            {
                builder.Append(options.PreserveParagraphBreaks ? Environment.NewLine : " ");
            }

            builder.Append(paragraphText);
        }

        if (options.IncludeTables)
        {
            foreach (var table in container.Descendants<Table>())
            {
                AppendTableText(builder, table, options);
            }
        }
    }

    private static void AppendTableText(
        StringBuilder builder,
        Table table,
        ExtractionOptions options)
    {
        foreach (var row in table.Descendants<TableRow>())
        {
            var cellTexts = row.Descendants<TableCell>()
                .Select(cell => cell.InnerText)
                .Where(text => text.Length > 0)
                .ToArray();

            if (cellTexts.Length == 0)
                continue;

            if (builder.Length > 0)
                builder.Append(options.PreserveParagraphBreaks ? Environment.NewLine : " ");

            builder.Append(string.Join("\t", cellTexts));
        }
    }
}
