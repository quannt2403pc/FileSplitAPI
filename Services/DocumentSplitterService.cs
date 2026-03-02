using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FileSplitApi.Models;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using A = DocumentFormat.OpenXml.Drawing;

namespace FileSplitApi.Services;

public class DocumentSplitterService : IDocumentSplitterService
{
    public async Task<DocumentSplitResponse> SplitDocumentAsync(
        Stream fileStream,
        string fileName,
        DocumentSplitRequest request)
    {
        var stopwatch = Stopwatch.StartNew();
        var response = new DocumentSplitResponse
        {
            FileName = fileName
        };

        try
        {
            // Parse heading sizes
            var headingSizesStr = request.HeadingSizes.Split(',')
                .Select(s => s.Trim())
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();

            if (!headingSizesStr.Any())
            {
                throw new ArgumentException("No heading sizes provided");
            }

            var headingSizes = headingSizesStr.Select(double.Parse).ToList();

            // Create a copy of the stream since we need to read it
            using var memoryStream = new MemoryStream();
            await fileStream.CopyToAsync(memoryStream);
            memoryStream.Position = 0;

            using var document = WordprocessingDocument.Open(memoryStream, false);

            if (document.MainDocumentPart == null)
            {
                throw new InvalidOperationException("Document has no main part");
            }

            var body = document.MainDocumentPart.Document.Body;
            if (body == null)
            {
                throw new InvalidOperationException("Document body is null");
            }

            // Step 1: Detect actual heading levels used in the document
            var detectedHeadingLevels = DetectHeadingLevels(body, headingSizes);
            if (!detectedHeadingLevels.Any())
            {
                response.Warnings.Add("No headings detected in document");
            }

            // Step 2: Parse document into hierarchical structure
            var documentTree = ParseDocument(body, detectedHeadingLevels, request.IncludeContent);

            response.DocumentTree = documentTree;
            response.Statistics = CalculateStatistics(documentTree);
            response.Success = true;

            stopwatch.Stop();
            response.Statistics.ProcessingTimeMs = stopwatch.Elapsed.TotalMilliseconds;

            return response;
        }
        catch (Exception ex)
        {
            stopwatch.Stop();
            response.Success = false;
            response.ErrorMessage = $"{ex.Message}\n{ex.StackTrace}";
            response.Statistics.ProcessingTimeMs = stopwatch.Elapsed.TotalMilliseconds;
            return response;
        }
    }

    /// <summary>
    /// Detect which heading levels are actually used in the document
    /// </summary>
    private List<double> DetectHeadingLevels(Body body, List<double> configuredSizes)
    {
        var detectedSizes = new HashSet<double>();

        foreach (var paragraph in body.Descendants<Paragraph>())
        {
            var fontSize = GetFontSize(paragraph);
            if (fontSize.HasValue && configuredSizes.Contains(fontSize.Value))
            {
                detectedSizes.Add(fontSize.Value);
            }
        }

        // Return sorted descending (largest font = highest level)
        return detectedSizes.OrderByDescending(s => s).ToList();
    }

    /// <summary>
    /// Parse document body into hierarchical document tree
    /// Uses multi-level content stacks to correctly distribute content (matching WPF behavior)
    /// </summary>
    private List<DocumentNode> ParseDocument(Body body, List<double> headingLevels, bool includeContent)
    {
        int maxDepth = headingLevels.Count;
        var rootNodes = new List<DocumentNode>();

        // Track current heading at each level
        var currentNodes = new DocumentNode?[maxDepth];

        // Track content builders for each level
        var contentBuilders = new StringBuilder[maxDepth];
        for (int i = 0; i < maxDepth; i++)
        {
            contentBuilders[i] = new StringBuilder();
        }

        // Track parent references for building hierarchy
        var parentNodes = new DocumentNode?[maxDepth];

        var bodyElements = body.ChildElements.Where(e => e is Paragraph || e is Table).ToList();

        // Helper function to save content at a specific level
        void SaveContentAtLevel(int levelIdx)
        {
            if (currentNodes[levelIdx] != null && includeContent && contentBuilders[levelIdx].Length > 0)
            {
                var content = contentBuilders[levelIdx].ToString().Trim();
                currentNodes[levelIdx]!.ContentMarkdown = content;
                contentBuilders[levelIdx].Clear();
            }
        }

        foreach (var element in bodyElements)
        {
            if (element is Paragraph paragraph)
            {
                var text = GetParagraphText(paragraph);
                var fontSize = GetFontSize(paragraph);

                // Check if this paragraph is a heading
                if (fontSize.HasValue && headingLevels.Contains(fontSize.Value))
                {
                    var levelIdx = headingLevels.IndexOf(fontSize.Value);
                    var level = levelIdx + 1;
                    var isDeepestLevel = (levelIdx == maxDepth - 1);

                    // Special rule for deepest level: must start with number to be a heading
                    if (isDeepestLevel && maxDepth >= 2 && !StartsWithNumber(text))
                    {
                        // This is content, not a heading - add to deepest active level
                        for (int i = maxDepth - 1; i >= 0; i--)
                        {
                            if (currentNodes[i] != null)
                            {
                                currentNodes[i]!.Statistics.ParagraphCount++;

                                // Count images
                                var imageCount = paragraph.Descendants<A.Blip>().Count();
                                currentNodes[i]!.Statistics.ImageCount += imageCount;

                                if (includeContent)
                                {
                                    var formattedText = GetParagraphMarkdown(paragraph);
                                    if (!string.IsNullOrWhiteSpace(formattedText))
                                    {
                                        contentBuilders[i].AppendLine(formattedText);
                                        contentBuilders[i].AppendLine();
                                    }
                                }
                                break;
                            }
                        }
                        continue;
                    }

                    // This is a heading - save content for this level and all deeper levels
                    for (int i = levelIdx; i < maxDepth; i++)
                    {
                        SaveContentAtLevel(i);
                        if (i > levelIdx)
                        {
                            currentNodes[i] = null;
                        }
                    }

                    // Create new node for this heading
                    var newNode = new DocumentNode
                    {
                        Heading = text,
                        Level = level
                    };

                    // Handle hierarchy
                    if (levelIdx == 0)
                    {
                        // Top level - add to root
                        rootNodes.Add(newNode);
                        parentNodes[0] = null;
                    }
                    else
                    {
                        // Child level - add to parent
                        var parentNode = currentNodes[levelIdx - 1];
                        if (parentNode != null)
                        {
                            parentNode.Children.Add(newNode);
                            parentNodes[levelIdx] = parentNode;
                        }
                        else
                        {
                            // No parent found, add to root as orphan
                            rootNodes.Add(newNode);
                        }
                    }

                    currentNodes[levelIdx] = newNode;
                }
                else
                {
                    // This is content paragraph - add to deepest active level only
                    for (int i = maxDepth - 1; i >= 0; i--)
                    {
                        if (currentNodes[i] != null)
                        {
                            currentNodes[i]!.Statistics.ParagraphCount++;

                            // Count images in this paragraph
                            var imageCount = paragraph.Descendants<A.Blip>().Count();
                            currentNodes[i]!.Statistics.ImageCount += imageCount;

                            // Extract content with formatting if enabled
                            if (includeContent)
                            {
                                var formattedText = GetParagraphMarkdown(paragraph);
                                if (!string.IsNullOrWhiteSpace(formattedText))
                                {
                                    contentBuilders[i].AppendLine(formattedText);
                                    contentBuilders[i].AppendLine();
                                }
                            }
                            break; // Only add to deepest active level
                        }
                    }
                }
            }
            else if (element is Table table)
            {
                // Table - add to deepest active level only
                for (int i = maxDepth - 1; i >= 0; i--)
                {
                    if (currentNodes[i] != null)
                    {
                        currentNodes[i]!.Statistics.TableCount++;

                        // Count images in table cells
                        var imageCount = table.Descendants<A.Blip>().Count();
                        currentNodes[i]!.Statistics.ImageCount += imageCount;

                        // Extract table content if enabled
                        if (includeContent)
                        {
                            contentBuilders[i].AppendLine(ExtractTableContent(table));
                            contentBuilders[i].AppendLine();
                        }
                        break; // Only add to deepest active level
                    }
                }
            }
        }

        // Save remaining content for all levels
        for (int i = 0; i < maxDepth; i++)
        {
            SaveContentAtLevel(i);
        }

        return rootNodes;
    }

    /// <summary>
    /// Extract table content as markdown with formatting
    /// </summary>
    private string ExtractTableContent(Table table)
    {
        var tableBuilder = new StringBuilder();
        var rows = table.Elements<TableRow>().ToList();

        if (!rows.Any()) return string.Empty;

        // Process each row
        foreach (var row in rows)
        {
            var cells = row.Elements<TableCell>().ToList();
            var cellTexts = cells.Select(cell =>
            {
                // Extract formatted text from each cell
                var cellContent = new StringBuilder();
                var paragraphs = cell.Elements<Paragraph>().ToList();
                for (int i = 0; i < paragraphs.Count; i++)
                {
                    var formattedText = GetParagraphMarkdown(paragraphs[i]);
                    if (!string.IsNullOrWhiteSpace(formattedText))
                    {
                        cellContent.Append(formattedText);
                        // Add line breaks within table cells
                        // Use <br> HTML tag (works better in table context than Markdown syntax)
                        if (i < paragraphs.Count - 1)
                        {
                            cellContent.Append("<br>");
                        }
                    }
                }
                return cellContent.ToString().Trim();
            }).ToList();

            tableBuilder.AppendLine("| " + string.Join(" | ", cellTexts) + " |");

            // Add separator after first row (header)
            if (row == rows.First())
            {
                var separators = cellTexts.Select(_ => "---");
                tableBuilder.AppendLine("| " + string.Join(" | ", separators) + " |");
            }
        }

        return tableBuilder.ToString();
    }

    /// <summary>
    /// Calculate overall statistics from document tree
    /// </summary>
    private SplitStatistics CalculateStatistics(List<DocumentNode> tree)
    {
        var stats = new SplitStatistics();
        CalculateStatsRecursive(tree, stats, 1);
        return stats;
    }

    private void CalculateStatsRecursive(List<DocumentNode> nodes, SplitStatistics stats, int depth)
    {
        foreach (var node in nodes)
        {
            stats.TotalNodes++;
            stats.MaxDepth = Math.Max(stats.MaxDepth, depth);
            stats.TotalParagraphs += node.Statistics.ParagraphCount;
            stats.TotalTables += node.Statistics.TableCount;
            stats.TotalImages += node.Statistics.ImageCount;

            if (node.Children.Any())
            {
                CalculateStatsRecursive(node.Children, stats, depth + 1);
            }
        }
    }

    /// <summary>
    /// Get font size of a paragraph (in points)
    /// </summary>
    private double? GetFontSize(Paragraph paragraph)
    {
        var runProps = paragraph.Descendants<RunProperties>().FirstOrDefault();
        if (runProps != null)
        {
            var fontSize = runProps.FontSize;
            if (fontSize?.Val != null)
            {
                // OpenXML stores font size in half-points (e.g., 36 = 18pt)
                var halfPoints = double.Parse(fontSize.Val.Value);
                return halfPoints / 2.0;
            }
        }

        // Try paragraph properties (ParagraphMarkRunProperties doesn't have FontSize in all versions)
        // Skip this check as it's not reliable
        // var paraProps = paragraph.ParagraphProperties;
        // if (paraProps != null)
        // {
        //     var pRunProps = paraProps.ParagraphMarkRunProperties;
        //     if (pRunProps != null)
        //     {
        //         var fontSize = pRunProps.FontSize;
        //         if (fontSize?.Val != null)
        //         {
        //             var halfPoints = double.Parse(fontSize.Val.Value);
        //             return halfPoints / 2.0;
        //         }
        //     }
        // }

        return null;
    }

    /// <summary>
    /// Get plain text from paragraph (for heading detection)
    /// </summary>
    private string GetParagraphText(Paragraph paragraph)
    {
        var sb = new StringBuilder();
        foreach (var text in paragraph.Descendants<Text>())
        {
            sb.Append(text.Text);
        }
        return sb.ToString().Trim();
    }

    /// <summary>
    /// Get formatted text from paragraph with Markdown syntax
    /// </summary>
    private string GetParagraphMarkdown(Paragraph paragraph)
    {
        var sb = new StringBuilder();

        // Check if this is a list item
        var numProp = paragraph.ParagraphProperties?.NumberingProperties;
        if (numProp != null)
        {
            // This is a list item
            var ilvl = numProp.NumberingLevelReference?.Val?.Value ?? 0;
            var indent = new string(' ', ilvl * 2);
            sb.Append(indent);

            // Determine if bullet or numbered list
            var numId = numProp.NumberingId?.Val?.Value;
            if (numId.HasValue)
            {
                sb.Append("- "); // Default to bullet, could enhance to detect numbered
            }
        }

        foreach (var run in paragraph.Elements<Run>())
        {
            var runProps = run.RunProperties;

            // Process all child elements in order (text, breaks, images, etc.)
            foreach (var child in run.ChildElements)
            {
                if (child is Text textElement)
                {
                    var text = textElement.Text;
                    if (!string.IsNullOrEmpty(text))
                    {
                        // Apply formatting
                        bool isBold = runProps?.Bold?.Val?.Value ?? false;
                        bool isItalic = runProps?.Italic?.Val?.Value ?? false;
                        bool isUnderline = runProps?.Underline != null;

                        if (isBold && isItalic)
                        {
                            sb.Append($"***{text}***");
                        }
                        else if (isBold)
                        {
                            sb.Append($"**{text}**");
                        }
                        else if (isItalic)
                        {
                            sb.Append($"*{text}*");
                        }
                        else if (isUnderline)
                        {
                            // Use double underscore for underline (Outline supports this)
                            sb.Append($"__{text}__");
                        }
                        else
                        {
                            sb.Append(text);
                        }
                    }
                }
                else if (child is Break)
                {
                    // Handle line breaks within paragraph (Shift+Enter in Word)
                    sb.Append("<br>");
                }
                else if (child is DocumentFormat.OpenXml.Wordprocessing.Drawing)
                {
                    // Check for images
                    var drawing = run.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().FirstOrDefault();
                    if (drawing != null)
                    {
                        var imageData = ExtractImageFromDrawing(run);
                        if (!string.IsNullOrEmpty(imageData))
                        {
                            sb.Append(imageData);
                        }
                    }
                }
            }
        }

        return sb.ToString().Trim();
    }

    /// <summary>
    /// Extract image from drawing element
    /// </summary>
    private string ExtractImageFromDrawing(Run run)
    {
        try
        {
            var drawing = run.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().FirstOrDefault();
            if (drawing?.Embed?.Value == null)
                return string.Empty;

            var embedId = drawing.Embed.Value;
            var mainPart = run.Ancestors<Document>().FirstOrDefault()?.MainDocumentPart;
            if (mainPart == null)
                return string.Empty;

            var imagePart = mainPart.GetPartById(embedId);
            if (imagePart == null)
                return string.Empty;

            using (var stream = imagePart.GetStream())
            using (var memoryStream = new MemoryStream())
            {
                stream.CopyTo(memoryStream);
                var imageBytes = memoryStream.ToArray();
                var base64 = Convert.ToBase64String(imageBytes);

                // Determine image type
                var contentType = imagePart.ContentType;
                var mimeType = contentType switch
                {
                    "image/png" => "image/png",
                    "image/jpeg" => "image/jpeg",
                    "image/jpg" => "image/jpeg",
                    "image/gif" => "image/gif",
                    "image/bmp" => "image/bmp",
                    _ => "image/png"
                };

                return $"\n\n![Image](data:{mimeType};base64,{base64})\n\n";
            }
        }
        catch
        {
            return "[Image extraction failed]";
        }
    }

    /// <summary>
    /// Check if text starts with a number pattern (1., 2.1, 3.2.1, etc.)
    /// </summary>
    private bool StartsWithNumber(string text)
    {
        if (string.IsNullOrWhiteSpace(text))
            return false;

        // Match patterns like: "1.", "2.1", "3.2.1.", "1)", "2-1", etc.
        var pattern = @"^\s*\d+([.\-)\s]\d+)*[.\-)\s]";
        return Regex.IsMatch(text, pattern);
    }
}
