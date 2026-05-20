# DocumentCheckTag Azure Function

## Overview

This Azure Functions project exposes an HTTP API that reads content control tags from a `.docx` document.

The `ReadWordTags` endpoint returns JSON objects for each content control in the document, including those in header sections.

## API Endpoint

- Method: `POST`
- URL: `http://localhost:7071/api/ReadWordTags`
- Content-Type: `application/vnd.openxmlformats-officedocument.wordprocessingml.document`
- Body: raw binary `.docx` file

## Request Example

### `curl`

```bash
curl -X POST "http://localhost:7071/api/ReadWordTags" \
  -H "Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document" \
  --data-binary @"Customer SOP-JP-JANEX-01 (EN).docx"
```

### C# example

```csharp
using var client = new HttpClient();
var fileBytes = await File.ReadAllBytesAsync("Customer SOP-JP-JANEX-01 (EN).docx");
using var content = new ByteArrayContent(fileBytes);
content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue(
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document");

var response = await client.PostAsync("http://localhost:7071/api/ReadWordTags", content);
var json = await response.Content.ReadAsStringAsync();
Console.WriteLine(json);
```

## Response Format

The API returns a JSON array of objects like:

```json
[
  {
    "id": "123456789",
    "tag": "DocumentTitle",
    "alias": "Title"
  },
  {
    "id": "987654321",
    "tag": "HeaderTag",
    "alias": "Header Alias"
  }
]
```

## Authorization

- The `ReadWordTags` function is configured with `Function` authorization.
- If your function app requires a key, append `?code=<function-key>` to the request URL.

## Local development

1. Install the Azure Functions Core Tools and .NET SDK.
2. From the project folder, run:

```bash
func host start
```

3. Send POST requests to `http://localhost:7071/api/ReadWordTags`.

## Notes

- The API expects the `.docx` file body directly, not multipart form data.
- Header content controls are included in the scan.
- To extend the API later, you can add similar scanning logic for footers, footnotes, and endnotes.
