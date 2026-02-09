using System.Net;
using System.Text.Json;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Extensions.Logging;

public class SayValue
{
    private readonly ILogger _logger;

    public SayValue(ILoggerFactory loggerFactory)
    {
        _logger = loggerFactory.CreateLogger<SayValue>();
    }

    private sealed class Payload
    {
        public string? Value { get; set; }
    }

    [Function("SayValue")]
    public async Task<HttpResponseData> Run(
        [HttpTrigger(AuthorizationLevel.Anonymous, "post", "options", Route = "say")] HttpRequestData req)
    {
        _logger.LogInformation("SayValue triggered.");

        if (req.Method.Equals("OPTIONS", StringComparison.OrdinalIgnoreCase))
        {
            var preflight = req.CreateResponse(HttpStatusCode.NoContent);
            AddCorsHeaders(req, preflight);
            return preflight;
        }

        Payload? body;
        try
        {
            body = await JsonSerializer.DeserializeAsync<Payload>(req.Body, new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            });
        }
        catch
        {
            var badJson = req.CreateResponse(HttpStatusCode.BadRequest);
            AddCorsHeaders(req, badJson);
            await badJson.WriteAsJsonAsync(new { error = "Invalid JSON body." });
            return badJson;
        }

        if (string.IsNullOrWhiteSpace(body?.Value))
        {
            var missing = req.CreateResponse(HttpStatusCode.BadRequest);
            AddCorsHeaders(req, missing);
            await missing.WriteAsJsonAsync(new { error = "Please provide { \"value\": \"...\" }" });
            return missing;
        }

        var ok = req.CreateResponse(HttpStatusCode.OK);
        AddCorsHeaders(req, ok);
        await ok.WriteAsJsonAsync(new { message = $"You sent: {body.Value}" });
        return ok;
    }

    private static void AddCorsHeaders(HttpRequestData req, HttpResponseData res)
    {
        if (req.Headers.TryGetValues("Origin", out var origins))
        {
            var origin = origins.FirstOrDefault();
            if (!string.IsNullOrWhiteSpace(origin))
            {
                res.Headers.Add("Access-Control-Allow-Origin", origin);
                res.Headers.Add("Vary", "Origin");
            }
        }
        else
        {
            res.Headers.Add("Access-Control-Allow-Origin", "*");
        }

        res.Headers.Add("Access-Control-Allow-Methods", "POST, OPTIONS");
        res.Headers.Add("Access-Control-Allow-Headers", "Content-Type");
    }
}
