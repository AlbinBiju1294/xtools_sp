using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.Logging;
using Microsoft.Azure.Functions.Worker.Http;
using System.Net;
using System.Text.Json;
using System.Security.Cryptography.X509Certificates;
using Microsoft.Identity.Client;
using xtools_dev_sharepointmiddleware.Models;
using System.Net.Http.Headers;

namespace spcall_azfn;

public class xtools_sharepointmiddleware
{
    private readonly ILogger<xtools_sharepointmiddleware> _logger;
    private static readonly HttpClient _httpClient = new HttpClient();

    public xtools_sharepointmiddleware(ILogger<xtools_sharepointmiddleware> logger)
    {
        _logger = logger;
    }

    [Function("xtools_sharepointmiddleware")]
    public async Task<HttpResponseData> Run(
            [HttpTrigger(AuthorizationLevel.Function, "post")] HttpRequestData req)
    {
        string requestBody = await new StreamReader(req.Body).ReadToEndAsync();
        if (string.IsNullOrWhiteSpace(requestBody))
            return await CreateJsonErrorResponse(req, HttpStatusCode.BadRequest, "Empty request body");
        IncomingRequest? data;
        try
        {
            data = JsonSerializer.Deserialize<IncomingRequest>(requestBody);
        }
        catch (Exception ex)
        {
            _logger.LogError($"Invalid JSON format: {ex.Message}");
            return await CreateJsonErrorResponse(req, HttpStatusCode.BadRequest, "Invalid JSON format");
        }
        if (data == null ||
        string.IsNullOrWhiteSpace(data.Method) ||
        string.IsNullOrWhiteSpace(data.SharepointTableName))
        {
            return await CreateJsonErrorResponse(req, HttpStatusCode.BadRequest,
                "Incorrect request payload");
        }
        string? accessToken = await GetAccessToken();
        if (accessToken is null)
        {
            return await CreateJsonErrorResponse(req, HttpStatusCode.InternalServerError, "Cannot generate access token");
        }

        switch (data.Method.ToLower())
        {
            case "get":
                return await HandleSharepointGetRequest(req, data, accessToken);
            default:
                return await CreateJsonErrorResponse(req, HttpStatusCode.BadRequest, "Incorrect method provided");
        }
    }

    private async Task<HttpResponseData> HandleSharepointGetRequest(HttpRequestData req, IncomingRequest data, string accessToken)
    {
        if (string.IsNullOrWhiteSpace(data.SharepointTableName))
            return await CreateJsonErrorResponse(req, HttpStatusCode.BadRequest, "SharepointTableName is required");

        string? sharepointSiteUrl = Environment.GetEnvironmentVariable("SHAREPOINT_SITE_URL");
        string sharepointApiUrl = $"{sharepointSiteUrl}/_api/web/lists/GetByTitle('{data.SharepointTableName}')/items";

        if (data.AdditionalOptions && !string.IsNullOrWhiteSpace(data.AdditionalUrl))
        {
            sharepointApiUrl += "?" + data.AdditionalUrl;
        }

        _httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
        _httpClient.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

        try
        {
            var sharepointGetResponse = await _httpClient.GetAsync(sharepointApiUrl);

            if (!sharepointGetResponse.IsSuccessStatusCode)
            {
                return await CreateJsonErrorResponse(req, sharepointGetResponse.StatusCode,
                    $"SharePoint returned error: {sharepointGetResponse.ReasonPhrase}");
            }

            string responseContent = await sharepointGetResponse.Content.ReadAsStringAsync();

            // Deserialize the SharePoint JSON
            using var doc = JsonDocument.Parse(responseContent);
            var value = doc.RootElement.GetProperty("value");

            // Create success JSON
            var successPayload = new
            {
                Status = "success",
                Value = value
            };

            var res = req.CreateResponse(HttpStatusCode.OK);
            await res.WriteAsJsonAsync(successPayload);
            return res;
        }
        catch (Exception ex)
        {
            return await CreateJsonErrorResponse(req, HttpStatusCode.InternalServerError,
                "Error calling SharePoint: " + ex.Message);
        }
    }


    private async Task<HttpResponseData> CreateJsonErrorResponse(HttpRequestData req, HttpStatusCode status, string message)
    {
        var response = req.CreateResponse(status);
        response.Headers.Add("Content-Type", "application/json; charset=utf-8");
        var json = JsonSerializer.Serialize(new { status = "erorr", message });
        await response.WriteStringAsync(json);
        return response;
    }

    private async Task<string?> GetAccessToken()
    {
        string? clientId = Environment.GetEnvironmentVariable("CLIENT_ID");
        string? tenantId = Environment.GetEnvironmentVariable("TENANT_ID");
        string? scope = Environment.GetEnvironmentVariable("SCOPE");
        string? certificatePassword = Environment.GetEnvironmentVariable("CERTIFICATE_PASSWORD");

        if (string.IsNullOrWhiteSpace(clientId) ||
            string.IsNullOrWhiteSpace(tenantId) ||
            string.IsNullOrWhiteSpace(scope) ||
            string.IsNullOrWhiteSpace(certificatePassword))
        {
            _logger.LogError("Missing required environment variables for authentication.");
            return null;
        }

        try
        {
            string certPath = Path.Combine(Environment.CurrentDirectory, "Assets", "xtoolsspconnection.pfx");

            if (!File.Exists(certPath))
            {
                _logger.LogError("Certificate file not found at path: {Path}", certPath);
                return null;
            }

            var cert = new X509Certificate2(certPath, certificatePassword);

            var cca = ConfidentialClientApplicationBuilder
                        .Create(clientId)
                        .WithCertificate(cert)
                        .WithTenantId(tenantId)
                        .Build();

            string[] scopes = new[] { scope };

            var authResult = await cca.AcquireTokenForClient(scopes).ExecuteAsync();

            _logger.LogInformation(
                "Auth successful. ExpiresOn: {ExpiresOn}, TenantId: {TenantId}",
                authResult.ExpiresOn,
                authResult.TenantId
            );

            return authResult.AccessToken;
        }
        catch (MsalException msalex)
        {
            _logger.LogError(msalex, "MSAL authentication failed.");
            return null;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Unexpected error occurred while acquiring access token.");
            return null;
        }
    }

}