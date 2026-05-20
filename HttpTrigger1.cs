using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Logging;

namespace Company.Function;

public class HttpTrigger1
{
    private readonly ILogger<HttpTrigger1> _logger;

    public HttpTrigger1(ILogger<HttpTrigger1> logger)
    {
        _logger = logger;
    }

    [Function("HttpTrigger1")]
    public IActionResult Run([HttpTrigger(AuthorizationLevel.Anonymous, "get", "post")] HttpRequest req)
    {
        _logger.LogInformation("C# HTTP trigger function processed a request.");
        return new OkObjectResult("Welcome to Azure Functions!");
    }

    [Function("ReadWordTags")]
    public async Task<IActionResult> ReadWordTags(
        [HttpTrigger(AuthorizationLevel.Function, "post")] HttpRequest req)
    {
        var tempFile = Path.GetTempFileName();

        try
        {
            using (var stream = new FileStream(tempFile, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                await req.Body.CopyToAsync(stream);
            }

            var fileInfo = new FileInfo(tempFile);
            if (fileInfo.Length == 0)
            {
                return new BadRequestObjectResult("Request body is empty. POST a .docx file as raw binary body.");
            }

            var result = new List<object>();

            try
            {
                using (WordprocessingDocument doc =
                    WordprocessingDocument.Open(tempFile, false))
                {
                    if (doc.MainDocumentPart?.Document == null)
                    {
                        return new OkObjectResult(result);
                    }

                    var controls = doc.MainDocumentPart.Document
                        .Descendants<SdtProperties>();

                    foreach (var control in controls)
                    {
                        result.Add(new
                        {
                            id = control.GetFirstChild<SdtId>()?.Val?.Value.ToString(),
                            tag = control.GetFirstChild<Tag>()?.Val?.Value,
                            alias = control.GetFirstChild<SdtAlias>()?.Val?.Value
                        });
                    }

                    // Also scan header parts for content controls (tags in headers)
                    foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
                    {
                        var headerControls = headerPart.Header?.Descendants<SdtProperties>();
                        if (headerControls == null)
                            continue;

                        foreach (var control in headerControls)
                        {
                            result.Add(new
                            {
                                id = control.GetFirstChild<SdtId>()?.Val?.Value.ToString(),
                                tag = control.GetFirstChild<Tag>()?.Val?.Value,
                                alias = control.GetFirstChild<SdtAlias>()?.Val?.Value
                            });
                        }
                    }
                }
            }
            catch (OpenXmlPackageException)
            {
                return new BadRequestObjectResult("Unable to open the uploaded file as a .docx document. Ensure the request body is a valid .docx file.");
            }

            return new OkObjectResult(result);
        }
        finally
        {
            try
            {
                File.Delete(tempFile);
            }
            catch
            {
            }
        }
    }
}