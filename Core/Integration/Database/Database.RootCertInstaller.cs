namespace SKSB_App.Core.Integration.Database;

using System.Security.Cryptography.X509Certificates;

// =========================================================================
// ROOT CA TRUST INSTALLER (Caddy internal CA, public cert only - no private key)
// =========================================================================
/// <summary>Installs the bundled Caddy root CA into the current user's Trusted Root store (Windows prompts once).</summary>
public static class RootCertInstaller
{
    private const string RootCaPem = @"-----BEGIN CERTIFICATE-----
MIIBpDCCAUqgAwIBAgIRALTtkKG7wT23tO6t1vpO1uAwCgYIKoZIzj0EAwIwMDEu
MCwGA1UEAxMlQ2FkZHkgTG9jYWwgQXV0aG9yaXR5IC0gMjAyNiBFQ0MgUm9vdDAe
Fw0yNjEyMjkwNjAyNDhaFw0zNjExMDYwNjAyNDhaMDAxLjAsBgNVBAMTJUNhZGR5
IExvY2FsIEF1dGhvcml0eSAtIDIwMjYgRUNDIFJvb3QwWTATBgcqhkjOPQIBBggq
hkjOPQMBBwNCAAS4t17JGUmBJkKihpZt//pJaBrXNPe+8lyG0+itBWWmqbL4NmIE
2ROmyZpXDCtm+ZpeLIlqxWL2n8BQQY+pf0SRo0UwQzAOBgNVHQ8BAf8EBAMCAQYw
EgYDVR0TAQH/BAgwBgEB/wIBATAdBgNVHQ4EFgQU0ZQSOo4Mf9kRAtgbkaOB5fRe
4UgwCgYIKoZIzj0EAwIDSAAwRQIgZp8btEpaUmMAbG6/q/44lR+NHypcGKEhjYBu
udecVUACIQD9hT2AYZHep2Ezh+sInV5yVVTX4NK3ZXtXV7KlDN52zg==
-----END CERTIFICATE-----";

    public static X509Certificate2 LoadBundledCertificate() => X509Certificate2.CreateFromPem(RootCaPem);

    public static bool IsTrustedOnThisPc()
    {
        try
        {
            using var bundled = LoadBundledCertificate();
            string thumbprint = bundled.Thumbprint;
            return InStore(StoreLocation.CurrentUser, thumbprint) || InStore(StoreLocation.LocalMachine, thumbprint);
        }
        catch
        {
            return false;
        }
    }

    private static bool InStore(StoreLocation location, string thumbprint)
    {
        try
        {
            using var store = new X509Store(StoreName.Root, location);
            store.Open(OpenFlags.ReadOnly);
            var found = store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, validOnly: false);
            try { return found.Count > 0; }
            finally { foreach (var c in found) c.Dispose(); }
        }
        catch
        {
            return false;
        }
    }

    public static bool TryInstallForCurrentUser(out string? error)
    {
        try
        {
            if (IsTrustedOnThisPc())
            {
                InternalEndpoints.ResetHttpsProbeCache();
                error = null;
                return true;
            }

            using (var cert = LoadBundledCertificate())
            using (var store = new X509Store(StoreName.Root, StoreLocation.CurrentUser))
            {
                store.Open(OpenFlags.ReadWrite);
                store.Add(cert);
            }

            InternalEndpoints.ResetHttpsProbeCache();
            bool ok = IsTrustedOnThisPc();
            error = ok ? null : "certificate was not found in the trusted store after install";
            return ok;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
    }
}
