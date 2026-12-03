using Azure.Identity;
using Azure.Storage.Blobs;
using ClosedXML.Excel;
using Microsoft.Azure.Functions.Worker;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using System.Text.Json;
namespace ATE.Functions;
public class ParseExcel {
[Function("ParseExcel")]
public async Task<IActionResult> Run([HttpTrigger(AuthorizationLevel.Function,"post")] HttpRequest req) {
try {
var input=await JsonSerializer.DeserializeAsync<JsonElement>(req.Body);
if(!input.TryGetProperty("blobName",out var name)) return new BadRequestObjectResult("blobName required");
string blobName=name.GetString()??"";
if(string.IsNullOrWhiteSpace(blobName)||blobName.Contains("/")||blobName.Contains("\\")||!blobName.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase)) return new BadRequestObjectResult("Invalid blobName");
var client=new BlobServiceClient(new Uri("https://stwenyh0602a492368108771.blob.core.windows.net"),new DefaultAzureCredential());
var blob=client.GetBlobContainerClient("inputs").GetBlobClient(blobName);
using var stream=new MemoryStream();
await blob.DownloadToAsync(stream);
stream.Position=0;
using var workbook=new XLWorkbook(stream);
var sheets=workbook.Worksheets.Select(ws=>new {name=ws.Name,rows=ws.LastRowUsed()?.RowNumber()??0,columns=ws.LastColumnUsed()?.ColumnNumber()??0}).ToArray();
return new OkObjectResult(new {status="success",blobName,sheets});
} catch(Exception ex) {return new ObjectResult(new {error="Excel processing failed",detail=ex.GetType().Name}) {StatusCode=500};}
}
}
