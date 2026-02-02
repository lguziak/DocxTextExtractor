namespace DocxTextExtractor;

public sealed class ExtractionOptions
{
    public static ExtractionOptions Default { get; } = new();

    public bool PreserveParagraphBreaks { get; init; } = true;

    public bool IncludeHeadersAndFooters { get; init; }

    public bool IncludeTables { get; init; } = true;
}
