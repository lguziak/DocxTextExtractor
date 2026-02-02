using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace DocxTextExtractor.Tests;

public class DocxTextExtractionServiceTests
{
    [Fact]
    public async Task ExtractTextAsync_WritesTextFilesForEachDocx()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var fileA = Path.Combine(inputDir, "a.docx");
            var fileB = Path.Combine(inputDir, "b.docx");

            CreateDocx(fileA, "Hello A");
            CreateDocx(fileB, "Hello B");

            var service = new DocxTextExtractor.DocxTextExtractionService();
            await service.ExtractTextAsync(new[] { fileA, fileB }, outputDir, maxDegreeOfParallelism: 2);

            var outA = Path.Combine(outputDir, "a.txt");
            var outB = Path.Combine(outputDir, "b.txt");

            Assert.True(File.Exists(outA));
            Assert.True(File.Exists(outB));

            var textA = await File.ReadAllTextAsync(outA);
            var textB = await File.ReadAllTextAsync(outB);

            Assert.Contains("Hello A", textA);
            Assert.Contains("Hello B", textB);
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    [Fact]
    public async Task ExtractTextAsync_IncludesHeadersAndFootersWhenEnabled()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "header-footer.docx");
            CreateDocxWithHeaderFooter(file, "Body Text", "Header Text", "Footer Text");

            var service = new DocxTextExtractor.DocxTextExtractionService();
            var options = new DocxTextExtractor.ExtractionOptions
            {
                IncludeHeadersAndFooters = true
            };

            await service.ExtractTextAsync(new[] { file }, outputDir, options);

            var outputPath = Path.Combine(outputDir, "header-footer.txt");
            var text = await File.ReadAllTextAsync(outputPath);

            Assert.Contains("Body Text", text);
            Assert.Contains("Header Text", text);
            Assert.Contains("Footer Text", text);
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    [Fact]
    public async Task ExtractTextAsync_ExcludesTablesWhenDisabled()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "table.docx");
            CreateDocxWithTable(file, "Body Text", "Cell A", "Cell B");

            var service = new DocxTextExtractor.DocxTextExtractionService();
            var options = new DocxTextExtractor.ExtractionOptions
            {
                IncludeTables = false
            };

            await service.ExtractTextAsync(new[] { file }, outputDir, options);

            var outputPath = Path.Combine(outputDir, "table.txt");
            var text = await File.ReadAllTextAsync(outputPath);

            Assert.Contains("Body Text", text);
            Assert.DoesNotContain("Cell A", text);
            Assert.DoesNotContain("Cell B", text);
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    [Fact]
    public async Task ExtractTextAsync_IncludesTablesWhenEnabled()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "table-include.docx");
            CreateDocxWithTable(file, "Body Text", "Cell A", "Cell B");

            var service = new DocxTextExtractor.DocxTextExtractionService();
            var options = new DocxTextExtractor.ExtractionOptions
            {
                IncludeTables = true
            };

            await service.ExtractTextAsync(new[] { file }, outputDir, options);

            var outputPath = Path.Combine(outputDir, "table-include.txt");
            var text = await File.ReadAllTextAsync(outputPath);

            Assert.Contains("Body Text", text);
            Assert.Contains("Cell A", text);
            Assert.Contains("Cell B", text);
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    private static void CreateDocx(string path, string text)
    {
        using var document = WordprocessingDocument.Create(
            path,
            DocumentFormat.OpenXml.WordprocessingDocumentType.Document);

        var mainPart = document.AddMainDocumentPart();
        mainPart.Document = new Document(new Body(
            new Paragraph(new Run(new Text(text)))));

        mainPart.Document.Save();
    }

    private static void CreateDocxWithHeaderFooter(
        string path,
        string bodyText,
        string headerText,
        string footerText)
    {
        using var document = WordprocessingDocument.Create(
            path,
            DocumentFormat.OpenXml.WordprocessingDocumentType.Document);

        var mainPart = document.AddMainDocumentPart();
        var body = new Body();

        body.Append(new Paragraph(new Run(new Text(bodyText))));

        var headerPart = mainPart.AddNewPart<HeaderPart>();
        headerPart.Header = new Header(new Paragraph(new Run(new Text(headerText))));

        var footerPart = mainPart.AddNewPart<FooterPart>();
        footerPart.Footer = new Footer(new Paragraph(new Run(new Text(footerText))));

        var headerId = mainPart.GetIdOfPart(headerPart);
        var footerId = mainPart.GetIdOfPart(footerPart);

        body.Append(new SectionProperties(
            new HeaderReference { Type = HeaderFooterValues.Default, Id = headerId },
            new FooterReference { Type = HeaderFooterValues.Default, Id = footerId }));

        mainPart.Document = new Document(body);
        mainPart.Document.Save();
    }

    private static void CreateDocxWithTable(
        string path,
        string bodyText,
        string cellA,
        string cellB)
    {
        using var document = WordprocessingDocument.Create(
            path,
            DocumentFormat.OpenXml.WordprocessingDocumentType.Document);

        var mainPart = document.AddMainDocumentPart();
        var body = new Body();

        body.Append(new Paragraph(new Run(new Text(bodyText))));

        var table = new Table(
            new TableRow(
                new TableCell(new Paragraph(new Run(new Text(cellA)))),
                new TableCell(new Paragraph(new Run(new Text(cellB))))));

        body.Append(table);

        mainPart.Document = new Document(body);
        mainPart.Document.Save();
    }
}
