using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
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

    public Task ExtractHeadingsAsync(
        IEnumerable<string> files,
        string outputDirectory,
        ExtractionOptions? options = null,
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

            var headings = ExtractHeadingsFromDocx(filePath, extractionOptions);
            var outputPath = Path.Combine(
                outputDirectory,
                $"Headings_{Path.GetFileNameWithoutExtension(filePath)}.json");

            var json = JsonSerializer.Serialize(
                headings,
                new JsonSerializerOptions { WriteIndented = true });

            await File.WriteAllTextAsync(outputPath, json, Encoding.UTF8, ct).ConfigureAwait(false);
        });
    }

    public Task ExtractTableOfContentsAsync(
        IEnumerable<string> files,
        string outputDirectory,
        ExtractionOptions? options = null,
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

            var toc = ExtractTableOfContentsFromDocx(filePath, extractionOptions);
            var outputPath = Path.Combine(
                outputDirectory,
                $"TableContent_{Path.GetFileNameWithoutExtension(filePath)}.json");

            var json = JsonSerializer.Serialize(
                toc,
                new JsonSerializerOptions { WriteIndented = true });

            await File.WriteAllTextAsync(outputPath, json, Encoding.UTF8, ct).ConfigureAwait(false);
        });
    }

    private static string ExtractTextFromDocx(string filePath, ExtractionOptions options)
    {
        using var document = WordprocessingDocument.Open(filePath, false);
        var mainPart = document.MainDocumentPart;
        var body = mainPart?.Document?.Body;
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

    private static List<HeadingEntry> ExtractHeadingsFromDocx(string filePath, ExtractionOptions options)
    {
        using var document = WordprocessingDocument.Open(filePath, false);
        var mainPart = document.MainDocumentPart;
        var body = mainPart?.Document?.Body;
        if (body is null || mainPart is null)
            return new List<HeadingEntry>();

        var results = new List<HeadingEntry>();
        HeadingEntry? current = null;
        var contentBuilder = new StringBuilder();

        foreach (var element in body.Elements<OpenXmlElement>())
        {
            if (element is Paragraph paragraph)
            {
                if (IsHeadingParagraph(paragraph, mainPart))
                {
                    if (current is not null)
                    {
                        current = current.Value with
                        {
                            HeadingContent = contentBuilder.ToString().Trim()
                        };
                        results.Add(current.Value);
                        contentBuilder.Clear();
                    }

                    var title = paragraph.InnerText.Trim();
                    if (title.Length == 0)
                        continue;

                    current = new HeadingEntry(title, string.Empty);

                    continue;
                }

                if (current is not null)
                {
                    AppendParagraphText(contentBuilder, paragraph, options);
                }
            }
            else if (element is Table table && current is not null && options.IncludeTables)
            {
                AppendTableText(contentBuilder, table, options);
            }
        }

        if (current is not null)
        {
            current = current.Value with { HeadingContent = contentBuilder.ToString().Trim() };
            results.Add(current.Value);
        }

        return results;
    }

    private static List<TableOfContentsEntry> ExtractTableOfContentsFromDocx(string filePath, ExtractionOptions options)
    {
        using var document = WordprocessingDocument.Open(filePath, false);
        var mainPart = document.MainDocumentPart;
        var body = mainPart?.Document?.Body;
        if (body is null)
            return new List<TableOfContentsEntry>();

        var results = new List<TableOfContentsEntry>();

        foreach (var paragraph in body.Descendants<Paragraph>())
        {
            if (!IsTableOfContentsParagraph(paragraph, mainPart))
                continue;

            var text = paragraph.InnerText.Trim();
            if (text.Length == 0)
                continue;

            var (section, description) = SplitTocText(text);
            results.Add(new TableOfContentsEntry(section, description));
        }

        return results;




        
    }

    private static bool IsTableOfContentsParagraph(Paragraph paragraph, MainDocumentPart? mainPart)
    {
        var styleId = paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        if (!string.IsNullOrWhiteSpace(styleId) &&
            styleId.StartsWith("TOC", StringComparison.OrdinalIgnoreCase))
            return true;

        if (string.IsNullOrWhiteSpace(styleId) || mainPart is null)
            return false;

        var styles = mainPart.StyleDefinitionsPart?.Styles;
        if (styles is null)
            return false;

        var style = styles.Elements<Style>()
            .FirstOrDefault(s => string.Equals(s.StyleId?.Value, styleId, StringComparison.OrdinalIgnoreCase));

        var styleName = style?.StyleName?.Val?.Value;
        return !string.IsNullOrWhiteSpace(styleName) &&
               styleName.StartsWith("TOC", StringComparison.OrdinalIgnoreCase);
    }

    private static (string Section, string Description) SplitTocText(string text)
    {
        var trimmed = text.Trim();
        var separatorIndex = trimmed.IndexOfAny(new[] { '\t', '·', '•' });
        if (separatorIndex >= 0)
        {
            var section = trimmed.Substring(0, separatorIndex).Trim();
            var description = trimmed[(separatorIndex + 1)..].Trim();
            return (section, description);
        }

        var firstSpace = trimmed.IndexOf(' ');
        if (firstSpace > 0)
        {
            var section = trimmed.Substring(0, firstSpace).Trim();
            var description = trimmed[(firstSpace + 1)..].Trim();
            return (section, description);
        }

        return (trimmed, string.Empty);
    }

    private static bool IsHeadingParagraph(Paragraph paragraph, MainDocumentPart mainPart)
    {
        var styleId = paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        if (!string.IsNullOrWhiteSpace(styleId) &&
            styleId.StartsWith("Heading", StringComparison.OrdinalIgnoreCase))
            return true;

        if (string.IsNullOrWhiteSpace(styleId))
            return false;

        var styles = mainPart.StyleDefinitionsPart?.Styles;
        if (styles is null)
            return false;

        var style = styles.Elements<Style>()
            .FirstOrDefault(s => string.Equals(s.StyleId?.Value, styleId, StringComparison.OrdinalIgnoreCase));

        var styleName = style?.StyleName?.Val?.Value;
        return !string.IsNullOrWhiteSpace(styleName) &&
               styleName.StartsWith("Heading", StringComparison.OrdinalIgnoreCase);
    }

    private readonly record struct HeadingEntry(
        [property: JsonPropertyName("headingTitle")] string HeadingTitle,
        [property: JsonPropertyName("HeadingContent")] string HeadingContent);

    private readonly record struct TableOfContentsEntry(
        [property: JsonPropertyName("section")] string Section,
        [property: JsonPropertyName("description")] string Description);
}
