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
var resultTable=tables.FirstOrDefault(t=>{var r=t.Elements<TableRow>().FirstOrDefault();var c=r?.Elements<TableCell>().Select(x=>x.InnerText.Trim()).ToArray();return c!=null&&c.Length>=4&&c[0]=="编码"&&c[1]=="测试项目"&&c[2]=="实测摘要";}); if(resultTable==null) return new BadRequestObjectResult("Test results table not found");
var comments=main.WordprocessingCommentsPart??main.AddNewPart<WordprocessingCommentsPart>();
comments.Comments??=new Comments();
int id=comments.Comments.Elements<Comment>().Count();
foreach(var item in results.EnumerateArray()) {
string code=item.GetProperty("test_code").GetString()??"";
string value=item.TryGetProperty("measured_summary",out var m)?m.ToString():"待补充";
string result=item.TryGetProperty("overall_result",out var r)?r.ToString():"PENDING_REVIEW";
foreach(var row in resultTable.Elements<TableRow>()) {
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
if(root.TryGetProperty("product",out var product)||root.TryGetProperty("batch",out var batch)){ var fields=new Dictionary<string,string>(); if(root.TryGetProperty("product",out product)){foreach(var kv in new[]{("产品名称","name"),("产品编码","code"),("型号/规格","model"),("硬件版本","hardware_version")}) fields[kv.Item1]=product.TryGetProperty(kv.Item2,out var v)?v.ToString():"待补充";} if(root.TryGetProperty("batch",out batch)){foreach(var kv in new[]{("测试日期","test_date"),("批次数量","batch_quantity")}) fields[kv.Item1]=batch.TryGetProperty(kv.Item2,out var v)?v.ToString():"待补充"; fields["工单 / 批次"]=(batch.TryGetProperty("work_order",out var w)?w.ToString():"待补充")+" / "+(batch.TryGetProperty("batch_number",out var b)?b.ToString():"待补充");} var infoTable=tables.FirstOrDefault(t=>t.Elements<TableRow>().Any(r=>r.Elements<TableCell>().FirstOrDefault()?.InnerText.Trim()=="产品名称")); if(infoTable!=null)foreach(var row in infoTable.Elements<TableRow>()){var cells=row.Elements<TableCell>().ToList();if(cells.Count<2)continue;var label=cells[0].InnerText.Trim();if(fields.TryGetValue(label,out var value)){var para=cells[1].Elements<Paragraph>().FirstOrDefault()??new Paragraph();cells[1].RemoveAllChildren<Paragraph>();para.RemoveAllChildren();string cid=(id++).ToString();para.Append(new CommentRangeStart{Id=cid},new Run(new Text(value)),new CommentRangeEnd{Id=cid},new Run(new CommentReference{Id=cid}));cells[1].Append(para);comments.Comments.Append(new Comment(new Paragraph(new Run(new Text("根据本次报告数据自动填充，请人工核对。")))){Id=cid,Author="Midea-S37-ATE-Report",Initials="AI",Date=DateTime.UtcNow});}}}
void FillCell(TableCell cell,string text,string note){var para=cell.Elements<Paragraph>().FirstOrDefault()??new Paragraph();cellsafe(cell);para.RemoveAllChildren();string cid=(id++).ToString();para.Append(new CommentRangeStart{Id=cid},new Run(new Text(text)),new CommentRangeEnd{Id=cid},new Run(new CommentReference{Id=cid}));cell.Append(para);comments.Comments.Append(new Comment(new Paragraph(new Run(new Text(note)))){Id=cid,Author="Midea-S37-ATE-Report",Initials="AI",Date=DateTime.UtcNow});} void cellsafe(TableCell cell){cell.RemoveAllChildren<Paragraph>();} Table? FindTable(string first,string second){return tables.FirstOrDefault(t=>{var r=t.Elements<TableRow>().FirstOrDefault();var c=r?.Elements<TableCell>().Select(x=>x.InnerText.Trim()).ToArray();return c!=null&&c.Length>=2&&c[0]==first&&c[1]==second;});} if(root.TryGetProperty("nonconformities",out var ncrs)&&ncrs.ValueKind==JsonValueKind.Array){var t=FindTable("异常编号","序列号");if(t!=null){foreach(var r in t.Elements<TableRow>().Skip(1).ToList())r.Remove();foreach(var n in ncrs.EnumerateArray()){string V(string k)=>n.TryGetProperty(k,out var x)?x.ToString():"待补充";var row=new TableRow();foreach(var x in new[]{V("ncr_number"),V("serial_number"),V("description"),V("corrective_action")+"；复测："+V("retest_result"),V("status")}){var c=new TableCell(new Paragraph());FillCell(c,x,"根据本次异常及复测记录自动填充，请人工核实。");row.Append(c);}t.Append(row);}}} if(root.TryGetProperty("batch_evaluation",out var ev)){var t=tables.FirstOrDefault(x=>x.InnerText.Contains("质量结论")&&!x.InnerText.Contains("指标"));if(t!=null){var c=t.Descendants<TableCell>().LastOrDefault();if(c!=null){string result=ev.TryGetProperty("ai_review_result",out var v)?v.ToString():"PENDING_REVIEW";FillCell(c,"AI 复核结论："+result+"。正式放行须依据授权审批记录。","AI 复核不代表质量部门批准。");}}}
var statsTable=FindTable("指标","结果");if(statsTable!=null){var stats=root.TryGetProperty("statistics",out var st)&&st.ValueKind==JsonValueKind.Object?st:default;var mapping=new Dictionary<string,string>{{"抽样数量","sample_count"},{"首轮通过数量","first_pass"},{"首轮失败数量","first_fail"},{"一次通过率","first_pass_rate"},{"复测通过数量","retest_pass"},{"未关闭异常","open_ncr_count"},{"最终合格数量","final_pass"}};foreach(var row in statsTable.Elements<TableRow>().Skip(1)){var cells=row.Elements<TableCell>().ToList();if(cells.Count<2)continue;string label=cells[0].InnerText.Trim();string value="待补充";if(mapping.TryGetValue(label,out var key)&&stats.ValueKind==JsonValueKind.Object&&stats.TryGetProperty(key,out var v))value=v.ToString();if(label=="批次结论")value=root.TryGetProperty("batch_evaluation",out var be)&&be.TryGetProperty("ai_review_result",out var br)?"AI复核："+br.ToString()+"（非正式放行批准）":"PENDING_REVIEW";FillCell(cells[1],value,"根据本次报告数据自动填充，请人工核对统计及结论。");}}
var approvalTable=FindTable("环节","姓名");if(approvalTable!=null){foreach(var row in approvalTable.Elements<TableRow>().Skip(1).ToList())row.Remove();if(root.TryGetProperty("approvals",out var approvals)&&approvals.ValueKind==JsonValueKind.Array&&approvals.GetArrayLength()>0){foreach(var a in approvals.EnumerateArray()){string V(string k)=>a.TryGetProperty(k,out var v)?v.ToString():"待审核";var row=new TableRow();foreach(var value in new[]{V("stage"),V("person"),V("date_time"),V("conclusion")}){var cell=new TableCell(new Paragraph());FillCell(cell,value,"此审批信息来自本次输入记录，系统未验证审批真实性，请人工核实。");row.Append(cell);}approvalTable.Append(row);}}else{var row=new TableRow();foreach(var value in new[]{"最终批准","待审核","待审核","尚无可验证的批准记录"}){var cell=new TableCell(new Paragraph());FillCell(cell,value,"未提供有效审批记录，不得视为正式批准。");row.Append(cell);}approvalTable.Append(row);}}
var evidenceTable=tables.FirstOrDefault(t=>{var r=t.Elements<TableRow>().FirstOrDefault();var c=r?.Elements<TableCell>().Select(x=>x.InnerText.Trim()).ToArray();return c!=null&&c.Length>=3&&c[0].Contains("证据编号")&&c[2].Contains("保存位置");});if(evidenceTable!=null){foreach(var row in evidenceTable.Elements<TableRow>().Skip(1).ToList())row.Remove();if(root.TryGetProperty("evidence_records",out var records)&&records.ValueKind==JsonValueKind.Array&&records.GetArrayLength()>0){foreach(var e in records.EnumerateArray()){string V(string k)=>e.TryGetProperty(k,out var v)?v.ToString():"待补充";var row=new TableRow();foreach(var value in new[]{V("evidence_id"),V("description"),V("storage_path")}){var cell=new TableCell(new Paragraph());FillCell(cell,value,"根据本次报告证据记录自动填充，请核实文件实际存在。");row.Append(cell);}evidenceTable.Append(row);}}else{var row=new TableRow();foreach(var value in new[]{"待补充","当前未提供证据索引","待补充"}){var cell=new TableCell(new Paragraph());FillCell(cell,value,"本批次尚未提供可验证的证据文件路径，不得沿用旧批次记录。");row.Append(cell);}evidenceTable.Append(row);}}
comments.Comments.Save(); main.Document.Save();
}
stream.Position=0;
string fileName="ATE-Report-"+Guid.NewGuid().ToString("N")+".docx";
await storage.GetBlobContainerClient("reports").GetBlobClient(fileName).UploadAsync(stream);
var expiry=DateTimeOffset.UtcNow.AddMinutes(30); var delegation=await storage.GetUserDelegationKeyAsync(new Azure.Storage.Blobs.Models.BlobGetUserDelegationKeyOptions(expiry) { StartsOn = DateTimeOffset.UtcNow.AddMinutes(-5) }); var sas=new BlobSasBuilder {BlobContainerName="reports",BlobName=fileName,Resource="b",StartsOn=DateTimeOffset.UtcNow.AddMinutes(-5),ExpiresOn=expiry,Protocol=SasProtocol.Https}; sas.SetPermissions(BlobSasPermissions.Read); var blobUrl=storage.GetBlobContainerClient("reports").GetBlobClient(fileName).Uri; var downloadUrl=new UriBuilder(blobUrl){Query=sas.ToSasQueryParameters(delegation.Value,storage.AccountName).ToString()}.Uri.ToString(); return new OkObjectResult(new {status="success",fileName,container="reports",downloadUrl,expiresInMinutes=30});
} catch(Exception ex) {return new ObjectResult(new {error="Document generation failed",detail=ex.GetType().Name}){StatusCode=500};}
}
}
