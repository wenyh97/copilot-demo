using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Logging;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;

namespace ATE.Functions;

public class ParseExcel
{
    private readonly ILogger<ParseExcel> _logger;

    public ParseExcel(ILogger<ParseExcel> logger)
    {
        _logger = logger;
    }

    [Function("ParseExcel")]
    public IActionResult Run([HttpTrigger(AuthorizationLevel.Function, "get", "post")] HttpRequest req)
    {
        _logger.LogInformation("C# HTTP trigger function processed a request.");
        return new OkObjectResult("Welcome to Azure Functions!");
    }
}
