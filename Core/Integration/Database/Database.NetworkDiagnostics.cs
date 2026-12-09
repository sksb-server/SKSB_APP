namespace SKSB_App.Core.Integration.Database;

using System.Net.NetworkInformation;
using System.Net.Sockets;
using SKSB_App.Core.Localization;

public enum OfflineCause { NoNetwork, WrongNetwork, WifiConflict, ServiceUnavailable, ServerUnreachable }

public sealed record NetworkDiagnosis(OfflineCause Cause, string? EthernetIp, string? OtherIp, bool IsOtherWifi, bool ServerPingable);

/// <summary>Lightweight IP-based diagnosis of why the SKSB server is unreachable.</summary>
public static class NetworkDiagnostics
{
    public const string ServerIp = "192.168.30.20";

    private static readonly string[] VirtualAdapterMarkers =
    [
        "vEthernet", "Hyper-V", "WSL", "Docker", "VMware", "VirtualBox",
        "Tailscale", "ZeroTier", "Loopback", "Bluetooth", "TAP-", "Wintun"
    ];

    private static bool IsVirtual(NetworkInterface nic)
    {
        foreach (var m in VirtualAdapterMarkers)
        {
            if (nic.Name.Contains(m, StringComparison.OrdinalIgnoreCase) ||
                nic.Description.Contains(m, StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    public static NetworkDiagnosis Diagnose()
    {
        try
        {
            string? ethernetIp = null, wifiIp = null, otherIp = null;

            foreach (var nic in NetworkInterface.GetAllNetworkInterfaces())
            {
                if (nic.OperationalStatus != OperationalStatus.Up) continue;
                if (nic.NetworkInterfaceType is NetworkInterfaceType.Loopback or NetworkInterfaceType.Tunnel) continue;
                if (IsVirtual(nic)) continue;

                foreach (var ua in nic.GetIPProperties().UnicastAddresses)
                {
                    if (ua.Address.AddressFamily != AddressFamily.InterNetwork) continue;
                    byte[] b = ua.Address.GetAddressBytes();
                    if (b[0] == 127) continue;
                    if (b[0] == 169 && b[1] == 254) continue;

                    string ipStr = ua.Address.ToString();
                    if (b[0] == 192 && b[1] == 168 && b[2] == 10)
                        ethernetIp ??= ipStr;
                    else if (nic.NetworkInterfaceType == NetworkInterfaceType.Wireless80211)
                        wifiIp ??= ipStr;
                    else
                        otherIp ??= ipStr;
                }
            }

            if (ethernetIp != null)
            {
                bool pingOk = false;
                try
                {
                    using var ping = new Ping();
                    pingOk = ping.Send(ServerIp, 400).Status == IPStatus.Success;
                }
                catch { }

                if (pingOk)
                    return new NetworkDiagnosis(OfflineCause.ServiceUnavailable, ethernetIp, null, false, true);
                if (wifiIp != null)
                    return new NetworkDiagnosis(OfflineCause.WifiConflict, ethernetIp, wifiIp, true, false);
                return new NetworkDiagnosis(OfflineCause.ServerUnreachable, ethernetIp, null, false, false);
            }

            if (wifiIp != null || otherIp != null)
                return new NetworkDiagnosis(OfflineCause.WrongNetwork, null, wifiIp ?? otherIp, wifiIp != null, false);

            return new NetworkDiagnosis(OfflineCause.NoNetwork, null, null, false, false);
        }
        catch
        {
            return new NetworkDiagnosis(OfflineCause.ServerUnreachable, null, null, false, false);
        }
    }

    public static (string Title, string Body) FormatLocalized(NetworkDiagnosis? diag = null)
    {
        var d = diag ?? Diagnose();
        return d.Cause switch
        {
            OfflineCause.NoNetwork => (Loc.T("netDiag.noNetwork.title"), Loc.T("netDiag.noNetwork.body")),
            OfflineCause.WrongNetwork => (Loc.T("netDiag.wrongNetwork.title"),
                Loc.T(d.IsOtherWifi ? "netDiag.wrongNetwork.wifiBody" : "netDiag.wrongNetwork.otherBody", d.OtherIp ?? "")),
            OfflineCause.WifiConflict => (Loc.T("netDiag.wifiConflict.title"),
                Loc.T("netDiag.wifiConflict.body", d.EthernetIp ?? "", d.OtherIp ?? "")),
            OfflineCause.ServiceUnavailable => (Loc.T("netDiag.serviceUnavailable.title"),
                Loc.T("netDiag.serviceUnavailable.body", d.EthernetIp ?? "")),
            _ => (Loc.T("netDiag.serverUnreachable.title"),
                Loc.T("netDiag.serverUnreachable.body", d.EthernetIp ?? "", ServerIp)),
        };
    }

    /// <summary>English-only variant with no Loc dependency (safe for the single-file Launcher).</summary>
    public static (string Title, string Body) FormatEnglish(NetworkDiagnosis? diag = null)
    {
        var d = diag ?? Diagnose();
        return d.Cause switch
        {
            OfflineCause.NoNetwork => ("No Network Connection",
                "No active network connection detected. Plug in your office Ethernet (LAN) cable firmly and try again."),
            OfflineCause.WrongNetwork when d.IsOtherWifi => ("Office Ethernet Required",
                $"Connected via Wi-Fi ({d.OtherIp}). SKSB requires the office wired Ethernet (LAN) cable — please plug in your LAN cable and try again."),
            OfflineCause.WrongNetwork => ("Office Ethernet Required",
                $"Connected to a non-office network ({d.OtherIp}). SKSB requires the office wired Ethernet (LAN) cable — please plug in your LAN cable and try again."),
            OfflineCause.WifiConflict => ("Network Conflict Detected",
                $"Ethernet is connected ({d.EthernetIp}), but Wi-Fi ({d.OtherIp}) is also on and may be blocking access to the office server. Turn off Wi-Fi and try again; if it still fails, contact IT."),
            OfflineCause.ServiceUnavailable => ("SKSB Service Unavailable",
                $"Ethernet is connected ({d.EthernetIp}) and the server is online, but the SKSB service is not responding. Wait a moment and try again, or contact IT."),
            _ => ("SKSB Server Offline",
                $"Ethernet is connected ({d.EthernetIp}), but the SKSB server ({ServerIp}) is not responding. The server may be offline or restarting — please contact IT."),
        };
    }
}
