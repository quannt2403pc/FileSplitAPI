using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using FileSplitApi.Models;
using FileSplitApi.Services;
using System.ComponentModel.DataAnnotations;

namespace FileSplitApi.Controllers;

[ApiController]
[Route("api/[controller]")]
public class DocumentSplitController : ControllerBase
{
    private readonly IDocumentSplitterService _splitterService;
    private readonly ILogger<DocumentSplitController> _logger;

    // Allowed file extensions
    private static readonly string[] AllowedExtensions = { ".docx", ".doc" };
    private const long MaxFileSize = 52428800; // 50 MB

    public DocumentSplitController(
        IDocumentSplitterService splitterService,
        ILogger<DocumentSplitController> logger)
    {
        _splitterService = splitterService;
        _logger = logger;
    }

    /// <summary>
    /// Upload and split a DOCX document into hierarchical structure
    /// </summary>
    /// <param name="file">The DOCX file to split</param>
    /// <param name="headingSizes">Comma-separated heading sizes (e.g., "18, 16, 15, 14, 12, 11")</param>
    /// <param name="includeContent">Whether to include full content extraction (default: false for performance)</param>
    /// <returns>Document tree structure</returns>
    [HttpPost("split")]
    [ProducesResponseType(typeof(DocumentSplitResponse), StatusCodes.Status200OK)]
    [ProducesResponseType(StatusCodes.Status400BadRequest)]
    [ProducesResponseType(StatusCodes.Status500InternalServerError)]
    [RequestSizeLimit(MaxFileSize)]
    public async Task<ActionResult<DocumentSplitResponse>> SplitDocument(
        [Required] IFormFile file,
        [FromForm] string headingSizes = "18, 16, 15, 14, 12, 11",
        [FromForm] bool includeContent = false)
    {
        try
        {
            // Validate file
            if (file == null || file.Length == 0)
            {
                return BadRequest(new DocumentSplitResponse
                {
                    Success = false,
                    ErrorMessage = "No file uploaded"
                });
            }

            // Check file size
            if (file.Length > MaxFileSize)
            {
                return BadRequest(new DocumentSplitResponse
                {
                    Success = false,
                    ErrorMessage = $"File size exceeds maximum allowed size of {MaxFileSize / 1024 / 1024} MB"
                });
            }

            // Check file extension
            var fileExtension = Path.GetExtension(file.FileName).ToLowerInvariant();
            if (!AllowedExtensions.Contains(fileExtension))
            {
                return BadRequest(new DocumentSplitResponse
                {
                    Success = false,
                    ErrorMessage = $"File type not supported. Allowed types: {string.Join(", ", AllowedExtensions)}"
                });
            }

            _logger.LogInformation("Processing file: {FileName} ({FileSize} bytes)", file.FileName, file.Length);

            // Create request
            var request = new DocumentSplitRequest
            {
                HeadingSizes = headingSizes,
                IncludeContent = includeContent
            };

            // Process the file
            using var stream = file.OpenReadStream();
            var response = await _splitterService.SplitDocumentAsync(stream, file.FileName, request);

            if (!response.Success)
            {
                _logger.LogError("Failed to split document: {ErrorMessage}", response.ErrorMessage);
                return StatusCode(500, response);
            }

            _logger.LogInformation(
                "Successfully split document: {FileName} into {NodeCount} nodes in {ProcessingTime}ms",
                file.FileName,
                response.Statistics.TotalNodes,
                response.Statistics.ProcessingTimeMs);

            return Ok(response);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Unexpected error while splitting document");
            return StatusCode(500, new DocumentSplitResponse
            {
                Success = false,
                ErrorMessage = $"Internal server error: {ex.Message}"
            });
        }
    }

    /// <summary>
    /// Health check endpoint
    /// </summary>
    [HttpGet("health")]
    [ProducesResponseType(StatusCodes.Status200OK)]
    public ActionResult HealthCheck()
    {
        return Ok(new
        {
            status = "healthy",
            service = "Document Splitter API",
            version = "1.0.0",
            timestamp = DateTime.UtcNow
        });
    }

    /// <summary>
    /// Get API information
    /// </summary>
    [HttpGet("info")]
    [ProducesResponseType(StatusCodes.Status200OK)]
    public ActionResult GetInfo()
    {
        return Ok(new
        {
            service = "Document Splitter API",
            version = "1.0.0",
            description = "API for splitting DOCX documents into hierarchical structure based on heading font sizes",
            endpoints = new[]
            {
                new { method = "POST", path = "/api/DocumentSplit/split", description = "Upload and split a DOCX file" },
                new { method = "GET", path = "/api/DocumentSplit/health", description = "Health check" },
                new { method = "GET", path = "/api/DocumentSplit/info", description = "API information" }
            },
            supportedFileTypes = AllowedExtensions,
            maxFileSize = $"{MaxFileSize / 1024 / 1024} MB",
            defaultHeadingSizes = "18, 16, 15, 14, 12, 11"
        });
    }
}
