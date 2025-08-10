using System.Net.Http.Headers;
using Microsoft.AspNetCore.Http;
using Microsoft.Graph;
using Microsoft.Graph.Drives.Item.Items.Item.CreateUploadSession;
using Microsoft.Identity.Client;

namespace MicrosoftServicesExample;

public class FileUploadToSharePointFolder
{
    public async Task<(bool, string)> UploadFile(IFormFile file, string clientId, string clientSecret, string tenantId, string siteId, string itemId)
    {
        var app = ConfidentialClientApplicationBuilder
            .Create(clientId)
            .WithClientSecret(clientSecret)
            .WithAuthority(new Uri($"https://login.microsoftonline.com/{tenantId}"))
            .Build();

        var scopes = new[] { "https://graph.microsoft.com/.default" };
        var authResult = await app.AcquireTokenForClient(scopes).ExecuteAsync();

        var httpClient = new HttpClient();
        httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", authResult.AccessToken);

        var graphClient = new GraphServiceClient(httpClient);

        var siteDrive = await graphClient.Sites[siteId].Drive.GetAsync();

        await using var fileStream = file.OpenReadStream();
        
        var uploadSessionRequestBody = new CreateUploadSessionPostRequestBody
        {
            Item = new Microsoft.Graph.Models.DriveItemUploadableProperties
            {
                AdditionalData = new Dictionary<string, object>
                {
                    { "@microsoft.graph.conflictBehavior", "rename" },
                },
            },
        };
        
        var uploadSession = await graphClient.Drives[siteDrive?.Id]
            .Items[itemId]
            .ItemWithPath(file.FileName)
            .CreateUploadSession
            .PostAsync(uploadSessionRequestBody);

        const int maxSliceSize = 3 * 1024 * 1024; // 3 MB
        var fileUploadTask = new LargeFileUploadTask<Microsoft.Graph.Models.DriveItem>(
            uploadSession, fileStream, maxSliceSize, graphClient.RequestAdapter);

        var uploadResult = await fileUploadTask.UploadAsync();

        return (uploadResult.UploadSucceeded, uploadResult.ItemResponse.WebUrl)!;
    }
}