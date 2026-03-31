using System.Security.Cryptography.X509Certificates;
using Microsoft.Identity.Client;
using SendAsAppDemo.Configuration;

namespace SendAsAppDemo.Auth;

internal sealed class TokenProvider
{
    private readonly AppOptions _options;

    public TokenProvider(AppOptions options)
    {
        _options = options;
    }

    public async Task<TokenAcquisitionResult> AcquireAsync(CancellationToken cancellationToken)
    {
        var certificate = LoadCertificate();

        var app = ConfidentialClientApplicationBuilder
            .Create(_options.ClientId)
            .WithTenantId(_options.TenantId)
            .WithCertificate(certificate.Certificate)
            .Build();

        AuthenticationResult result;
        try
        {
            result = await app
                .AcquireTokenForClient([_options.Scope])
                .ExecuteAsync(cancellationToken)
                .ConfigureAwait(false);
        }
        catch (MsalServiceException exception)
        {
            throw new InvalidOperationException($"Token acquisition failed: {exception.ErrorCode} - {exception.Message}", exception);
        }

        return new TokenAcquisitionResult(
            result.AccessToken,
            result.ExpiresOn,
            certificate.Source,
            certificate.Certificate.Thumbprint ?? string.Empty);
    }

    private LoadedCertificate LoadCertificate()
    {
        if (!string.IsNullOrWhiteSpace(_options.CertificatePath))
        {
            var path = Path.GetFullPath(_options.CertificatePath);
            if (!File.Exists(path))
            {
                throw new FileNotFoundException($"Certificate file not found: {path}", path);
            }

            var extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension is not (".pfx" or ".p12"))
            {
                throw new InvalidOperationException("Certificate files must be .pfx or .p12 so the private key is available for client credentials.");
            }

            var certificate = X509CertificateLoader.LoadPkcs12FromFile(
                path,
                _options.CertificatePassword,
                X509KeyStorageFlags.Exportable | X509KeyStorageFlags.MachineKeySet);

            if (!certificate.HasPrivateKey)
            {
                throw new InvalidOperationException($"The certificate at '{path}' does not contain a private key.");
            }

            return new LoadedCertificate(certificate, $"file:{path}");
        }

        if (!string.IsNullOrWhiteSpace(_options.CertificateThumbprint))
        {
            foreach (var location in new[] { StoreLocation.CurrentUser, StoreLocation.LocalMachine })
            {
                using var store = new X509Store(StoreName.My, location);
                store.Open(OpenFlags.ReadOnly);

                var matchingCertificates = store.Certificates
                    .Find(X509FindType.FindByThumbprint, _options.CertificateThumbprint, validOnly: false)
                    .Cast<X509Certificate2>()
                    .Where(static certificate => certificate.HasPrivateKey)
                    .ToArray();

                if (matchingCertificates.Length > 0)
                {
                    return new LoadedCertificate(matchingCertificates[0], $"store:{location}/My");
                }
            }

            throw new InvalidOperationException($"A private-key certificate matching thumbprint '{_options.CertificateThumbprint}' was not found in CurrentUser/My or LocalMachine/My.");
        }

        throw new InvalidOperationException("A certificate path or thumbprint is required.");
    }

    private sealed record LoadedCertificate(X509Certificate2 Certificate, string Source);
}

internal sealed record TokenAcquisitionResult(
    string AccessToken,
    DateTimeOffset ExpiresOn,
    string CertificateSource,
    string CertificateThumbprint);
