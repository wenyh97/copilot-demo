using Azure.Storage.Sas;
using Azure.Identity;
using Azure.Storage.Blobs;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Azure.Functions.Worker;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using System.Text.Json;
namespace ATE.Functions;
public class GenerateDocx {
[Function("GenerateDocx")]
public async Task<IActionResult> Run([HttpTrigger(AuthorizationLevel.Function,"post")] HttpRequest req) {
try {
using var json=await JsonDocument.ParseAsync(req.Body);
var root=json.RootElement;
if(!root.TryGetProperty("confirmation",out var confirmation)||!confirmation.TryGetProperty("confirmed",out var confirmed)||confirmed.ValueKind!=JsonValueKind.True) return new BadRequestObjectResult("User confirmation required");
if(!root.TryGetProperty("test_results",out var results)||results.ValueKind!=JsonValueKind.Array) return new BadRequestObjectResult("test_results required");
var storage=new BlobServiceClient(new Uri("https://stwenyh0602a492368108771.blob.core.windows.net"),new DefaultAzureCredential());
var template=storage.GetBlobContainerClient("templates").GetBlobClient("AXR-5000D-REPORT-V1.docx");
using var stream=new MemoryStream();
await template.DownloadToAsync(stream);
stream.Position=0;
using(var doc=WordprocessingDocument.Open(stream,true)) {
var main=doc.MainDocumentPart!;
var tables=main.Document.Body!.Descendants<Table>().ToList();
if(tables.Count<21) return new BadRequestObjectResult("Invalid template");
var comments=main.WordprocessingCommentsPart??main.AddNewPart<WordprocessingCommentsPart>();
comments.Comments??=new Comments();
int id=comments.Comments.Elements<Comment>().Count();
foreach(var item in results.EnumerateArray()) {
string code=item.GetProperty("test_code").GetString()??"";
string value=item.TryGetProperty("measured_summary",out var m)?m.ToString():"待补充";
string result=item.TryGetProperty("overall_result",out var r)?r.ToString():"PENDING_REVIEW";
foreach(var row in tables[20].Elements<TableRow>()) {
var cells=row.Elements<TableCell>().ToList();
if(cells.Count<4||cells[0].InnerText.Trim()!=code) continue;
void Set(TableCell cell,string text) {
var para=cell.Elements<Paragraph>().FirstOrDefault()??new Paragraph();
cell.RemoveAllChildren<Paragraph>();
string cid=(id++).ToString();
para.RemoveAllChildren();
para.Append(new CommentRangeStart{Id=cid},new Run(new Text(text)),new CommentRangeEnd{Id=cid},new Run(new CommentReference{Id=cid}));
cell.Append(para);
comments.Comments.Append(new Comment(new Paragraph(new Run(new Text("系统自动填充，请人工复核。")))){Id=cid,Author="Midea-S37-ATE-Report",Initials="AI",Date=DateTime.UtcNow});
}
Set(cells[2],value); Set(cells[3],result); break;
}
}
comments.Comments.Save(); main.Document.Save();
}
stream.Position=0;
string fileName="ATE-Report-"+Guid.NewGuid().ToString("N")+".docx";
await storage.GetBlobContainerClient("reports").GetBlobClient(fileName).UploadAsync(stream);
var expiry=DateTimeOffset.UtcNow.AddMinutes(30); var delegation=await storage.GetUserDelegationKeyAsync(new Azure.Storage.Blobs.Models.BlobGetUserDelegationKeyOptions(expiry) { StartsOn = DateTimeOffset.UtcNow.AddMinutes(-5) }); var sas=new BlobSasBuilder {BlobContainerName="reports",BlobName=fileName,Resource="b",StartsOn=DateTimeOffset.UtcNow.AddMinutes(-5),ExpiresOn=expiry,Protocol=SasProtocol.Https}; sas.SetPermissions(BlobSasPermissions.Read); var blobUrl=storage.GetBlobContainerClient("reports").GetBlobClient(fileName).Uri; var downloadUrl=new UriBuilder(blobUrl){Query=sas.ToSasQueryParameters(delegation.Value,storage.AccountName).ToString()}.Uri.ToString(); return new OkObjectResult(new {status="success",fileName,container="reports",downloadUrl,expiresInMinutes=30});
} catch(Exception ex) {return new ObjectResult(new {error="Document generation failed",detail=ex.GetType().Name}){StatusCode=500};}
}
}
