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
var sections=new List<object>();foreach(var ws in workbook.Worksheets){int maxRow=ws.LastRowUsed()?.RowNumber()??0;int maxCol=ws.LastColumnUsed()?.ColumnNumber()??0;for(int row=1;row<=maxRow;row++){var headers=Enumerable.Range(1,maxCol).Select(c=>ws.Cell(row,c).GetFormattedString().Trim()).ToArray();bool isTest=headers.Contains("测试编码")&&headers.Contains("测试项目");bool isSample=headers.Contains("序列号")&&headers.Contains("首轮状态");if(!isTest&&!isSample)continue;int keyCol=Array.IndexOf(headers,isTest?"测试编码":"序列号")+1;int endRow=row+1;while(endRow<=maxRow&&!string.IsNullOrWhiteSpace(ws.Cell(endRow,keyCol).GetFormattedString()))endRow++;var records=Enumerable.Range(row+1,endRow-row-1).Select(r=>new {row=r,values=Enumerable.Range(1,maxCol).Select(c=>ws.Cell(r,c).GetFormattedString()).ToArray()}).ToArray();sections.Add(new {sheet=ws.Name,type=isTest?"test_results":"samples",headerRow=row,headers,records});}}return new OkObjectResult(new {status="success",blobName,sheets,sections,requiresConfirmation=true});
} catch(Exception ex) {return new ObjectResult(new {error="Excel processing failed",detail=ex.GetType().Name}) {StatusCode=500};}
}
}
