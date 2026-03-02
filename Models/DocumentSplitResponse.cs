namespace FileSplitApi.Models;

/// <summary>
/// Response from document splitting operation
/// </summary>
public class DocumentSplitResponse
{
    /// <summary>
    /// Original filename
    /// </summary>
    public string FileName { get; set; } = string.Empty;

    /// <summary>
    /// Root node of the document tree
    /// </summary>
    public List<DocumentNode> DocumentTree { get; set; } = new List<DocumentNode>();

    /// <summary>
    /// Overall statistics
    /// </summary>
    public SplitStatistics Statistics { get; set; } = new SplitStatistics();

    /// <summary>
    /// Any warnings encountered during splitting
    /// </summary>
    public List<string> Warnings { get; set; } = new List<string>();

    /// <summary>
    /// Whether the operation was successful
    /// </summary>
    public bool Success { get; set; } = true;

    /// <summary>
    /// Error message if operation failed
    /// </summary>
    public string? ErrorMessage { get; set; }
}

public class SplitStatistics
{
    public int TotalNodes { get; set; }
    public int MaxDepth { get; set; }
    public int TotalParagraphs { get; set; }
    public int TotalTables { get; set; }
    public int TotalImages { get; set; }
    public DateTime ProcessedAt { get; set; } = DateTime.UtcNow;
    public double ProcessingTimeMs { get; set; }
}
