using Azure.Identity;
using Azure.Security.KeyVault.Secrets;

namespace MicrosoftServicesExample;

public class AzureKeyVaultReader(
    string keyVaultUri,
    string clientId,
    string clientSecret,
    string tenantId)
{
    public string GetSecret(string secretName)
    {
        var credential = new ClientSecretCredential(tenantId, clientId, clientSecret);
        var client = new SecretClient(new Uri(keyVaultUri), credential);
        var secret = client.GetSecret(secretName);
        return secret.Value.Value;
    }
    
    public async Task<string> GetSecretAsync(string secretName)
    {
        var credential = new ClientSecretCredential(tenantId, clientId, clientSecret);
        var client = new SecretClient(new Uri(keyVaultUri), credential);
        var secret = await client.GetSecretAsync(secretName);
        return secret.Value.Value;
    }
}