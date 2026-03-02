namespace FileSplitApi.Models;

public class DocumentSplitRequest
{
    /// <summary>
    /// Comma-separated list of heading font sizes (in points)
    /// Example: "18, 16, 15, 14, 12, 11"
    /// </summary>
    public string HeadingSizes { get; set; } = "18, 16, 15, 14, 12, 11";

    /// <summary>
    /// Whether to return full document content or just structure
    /// </summary>
    public bool IncludeContent { get; set; } = true;
}
