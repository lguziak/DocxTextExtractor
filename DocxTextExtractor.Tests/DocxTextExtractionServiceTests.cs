using System.Diagnostics;
using System.Text.Json;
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

    [Fact]
    public async Task ExtractHeadingsAsync_WritesHeadingJsonPerDocument()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "headings.docx");
            CreateDocxWithHeadings(file);

            var service = new DocxTextExtractor.DocxTextExtractionService();
            await service.ExtractHeadingsAsync(new[] { file }, outputDir);

            var outputPath = Path.Combine(outputDir, "Headings_headings.json");
            var json = await File.ReadAllTextAsync(outputPath);

            var headings = JsonSerializer.Deserialize<List<HeadingDto>>(json);
            Assert.NotNull(headings);
            Assert.Equal(2, headings!.Count);
            Assert.Equal("Heading One", headings[0].headingTitle);
            Assert.Contains("Content A", headings[0].HeadingContent);
            Assert.Equal("Heading Two", headings[1].headingTitle);
            Assert.Contains("Content B", headings[1].HeadingContent);
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    [Fact]
    public async Task ExtractTableOfContentsAsync_WritesTocJsonPerDocument()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "toc.docx");
            CreateDocxWithToc(file);

            var service = new DocxTextExtractor.DocxTextExtractionService();
            await service.ExtractTableOfContentsAsync(new[] { file }, outputDir);

            var outputPath = Path.Combine(outputDir, "TableContent_toc.json");
            var json = await File.ReadAllTextAsync(outputPath);

            var toc = JsonSerializer.Deserialize<List<TocDto>>(json);
            Assert.NotNull(toc);
            Assert.Equal(2, toc!.Count);
            Assert.Equal("1", toc[0].section);
            Assert.Equal("Introduction", toc[0].description);
            Assert.Equal("2", toc[1].section);
            Assert.Equal("Details", toc[1].description);
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    [Fact]
    public async Task Cli_HeadingsOnly_WritesJsonAndSkipsText()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "cli-headings.docx");
            CreateDocxWithHeadings(file);

            var repoRoot = FindRepoRoot();
            var sampleProject = Path.Combine(repoRoot, "DocxTextExtractor.Sample", "DocxTextExtractor.Sample.csproj");

            var result = await RunProcessAsync(
                "dotnet",
                $"run --project \"{sampleProject}\" -- \"{outputDir}\" \"{file}\" --headings-only",
                repoRoot,
                TimeSpan.FromSeconds(60));

            Assert.Equal(0, result.ExitCode);

            var jsonPath = Path.Combine(outputDir, "Headings_cli-headings.json");
            var textPath = Path.Combine(outputDir, "cli-headings.txt");

            Assert.True(File.Exists(jsonPath));
            Assert.False(File.Exists(textPath));
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    [Fact]
    public async Task Cli_ExtractHeadings_WritesJsonAndText()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "cli-headings-both.docx");
            CreateDocxWithHeadings(file);

            var repoRoot = FindRepoRoot();
            var sampleProject = Path.Combine(repoRoot, "DocxTextExtractor.Sample", "DocxTextExtractor.Sample.csproj");

            var result = await RunProcessAsync(
                "dotnet",
                $"run --project \"{sampleProject}\" -- \"{outputDir}\" \"{file}\" --extract-headings",
                repoRoot,
                TimeSpan.FromSeconds(60));

            Assert.Equal(0, result.ExitCode);

            var jsonPath = Path.Combine(outputDir, "Headings_cli-headings-both.json");
            var textPath = Path.Combine(outputDir, "cli-headings-both.txt");

            Assert.True(File.Exists(jsonPath));
            Assert.True(File.Exists(textPath));
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    [Fact]
    public async Task Cli_TocOnly_WritesTocJsonAndSkipsText()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "cli-toc.docx");
            CreateDocxWithToc(file);

            var repoRoot = FindRepoRoot();
            var sampleProject = Path.Combine(repoRoot, "DocxTextExtractor.Sample", "DocxTextExtractor.Sample.csproj");

            var result = await RunProcessAsync(
                "dotnet",
                $"run --project \"{sampleProject}\" -- \"{outputDir}\" \"{file}\" --toc-only",
                repoRoot,
                TimeSpan.FromSeconds(60));

            Assert.Equal(0, result.ExitCode);

            var jsonPath = Path.Combine(outputDir, "TableContent_cli-toc.json");
            var textPath = Path.Combine(outputDir, "cli-toc.txt");

            Assert.True(File.Exists(jsonPath));
            Assert.False(File.Exists(textPath));
        }
        finally
        {
            if (Directory.Exists(inputDir))
                Directory.Delete(inputDir, recursive: true);
        }
    }

    [Fact]
    public async Task Cli_ExtractToc_WritesTocJsonAndText()
    {
        var inputDir = Path.Combine(Path.GetTempPath(), "docx-tests", Guid.NewGuid().ToString("N"));
        var outputDir = Path.Combine(inputDir, "out");
        Directory.CreateDirectory(inputDir);

        try
        {
            var file = Path.Combine(inputDir, "cli-toc-both.docx");
            CreateDocxWithToc(file);

            var repoRoot = FindRepoRoot();
            var sampleProject = Path.Combine(repoRoot, "DocxTextExtractor.Sample", "DocxTextExtractor.Sample.csproj");

            var result = await RunProcessAsync(
                "dotnet",
                $"run --project \"{sampleProject}\" -- \"{outputDir}\" \"{file}\" --extract-toc",
                repoRoot,
                TimeSpan.FromSeconds(60));

            Assert.Equal(0, result.ExitCode);

            var jsonPath = Path.Combine(outputDir, "TableContent_cli-toc-both.json");
            var textPath = Path.Combine(outputDir, "cli-toc-both.txt");

            Assert.True(File.Exists(jsonPath));
            Assert.True(File.Exists(textPath));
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

    private static void CreateDocxWithHeadings(string path)
    {
        using var document = WordprocessingDocument.Create(
            path,
            DocumentFormat.OpenXml.WordprocessingDocumentType.Document);

        var mainPart = document.AddMainDocumentPart();
        var body = new Body();

        body.Append(CreateHeadingParagraph("Heading One"));
        body.Append(new Paragraph(new Run(new Text("Content A"))));
        body.Append(CreateHeadingParagraph("Heading Two"));
        body.Append(new Paragraph(new Run(new Text("Content B"))));

        mainPart.Document = new Document(body);
        mainPart.Document.Save();
    }

    private static Paragraph CreateHeadingParagraph(string text)
    {
        return new Paragraph(
            new ParagraphProperties(new ParagraphStyleId { Val = "Heading1" }),
            new Run(new Text(text)));
    }

    private static void CreateDocxWithToc(string path)
    {
        using var document = WordprocessingDocument.Create(
            path,
            DocumentFormat.OpenXml.WordprocessingDocumentType.Document);

        var mainPart = document.AddMainDocumentPart();
        var body = new Body();

        body.Append(CreateTocParagraph("1\tIntroduction"));
        body.Append(CreateTocParagraph("2\tDetails"));
        body.Append(new Paragraph(new Run(new Text("Body content"))));

        mainPart.Document = new Document(body);
        mainPart.Document.Save();
    }

    private static Paragraph CreateTocParagraph(string text)
    {
        return new Paragraph(
            new ParagraphProperties(new ParagraphStyleId { Val = "TOC1" }),
            new Run(new Text(text)));
    }

    private sealed class HeadingDto
    {
        public string headingTitle { get; set; } = string.Empty;
        public string HeadingContent { get; set; } = string.Empty;
    }

    private sealed class TocDto
    {
        public string section { get; set; } = string.Empty;
        public string description { get; set; } = string.Empty;
    }

    private static string FindRepoRoot()
    {
        var current = new DirectoryInfo(AppContext.BaseDirectory);
        while (current is not null)
        {
            var candidate = Path.Combine(current.FullName, "DocxTextExtractor.Sample", "DocxTextExtractor.Sample.csproj");
            if (File.Exists(candidate))
                return current.FullName;

            current = current.Parent;
        }

        throw new DirectoryNotFoundException("Repository root not found.");
    }

    private static async Task<(int ExitCode, string StdOut, string StdErr)> RunProcessAsync(
        string fileName,
        string arguments,
        string workingDirectory,
        TimeSpan timeout)
    {
        using var process = new Process();
        process.StartInfo = new ProcessStartInfo
        {
            FileName = fileName,
            Arguments = arguments,
            WorkingDirectory = workingDirectory,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true
        };

        process.Start();

        var stdOutTask = process.StandardOutput.ReadToEndAsync();
        var stdErrTask = process.StandardError.ReadToEndAsync();

        try
        {
            using var cts = new CancellationTokenSource(timeout);
            await process.WaitForExitAsync(cts.Token);
        }
        catch (TaskCanceledException)
        {
            try { process.Kill(true); } catch { }
        }

        var stdout = await stdOutTask;
        var stderr = await stdErrTask;

        return (process.ExitCode, stdout, stderr);
    }
}
