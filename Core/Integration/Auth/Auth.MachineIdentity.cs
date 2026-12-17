namespace SKSB_App.Core.Integration.Auth;

using Microsoft.Win32;

public static class MachineIdentity
{
    private static readonly Lazy<string> _machineGuid = new(ReadMachineGuid);

    public static string GetMachineGuid() => _machineGuid.Value;

    public static string GetMachineName() => Environment.MachineName ?? string.Empty;

    private static readonly string[] _virtualMarkers =
    {
        "virtual", "hyper-v", "vethernet", "vmware", "vbox", "virtualbox", "docker", "wsl",
        "tailscale", "zerotier", "wireguard", "vpn", "tap-", "tun", "bluetooth", "npcap", "loopback"
    };

    /// <summary>Primary physical Ethernet MAC (AA:BB:CC:DD:EE:FF) for Wake-on-LAN; "" on failure. Never throws.</summary>
    public static string GetPrimaryMacAddress()
    {
        try
        {
            var best = System.Net.NetworkInformation.NetworkInterface.GetAllNetworkInterfaces()
                .Select(nic =>
                {
                    try
                    {
                        if (nic.NetworkInterfaceType is not (System.Net.NetworkInformation.NetworkInterfaceType.Ethernet
                            or System.Net.NetworkInformation.NetworkInterfaceType.GigabitEthernet
                            or System.Net.NetworkInformation.NetworkInterfaceType.FastEthernetT
                            or System.Net.NetworkInformation.NetworkInterfaceType.FastEthernetFx))
                            return (nic: (System.Net.NetworkInformation.NetworkInterface?)null, rank: 0, bytes: Array.Empty<byte>());

                        string text = ((nic.Description ?? "") + "|" + (nic.Name ?? "")).ToLowerInvariant();
                        if (_virtualMarkers.Any(text.Contains))
                            return (null, 0, Array.Empty<byte>());

                        var bytes = nic.GetPhysicalAddress().GetAddressBytes();
                        if (bytes.Length != 6 || bytes.All(b => b == 0))
                            return (null, 0, Array.Empty<byte>());

                        bool up = nic.OperationalStatus == System.Net.NetworkInformation.OperationalStatus.Up;
                        bool hasIp = up && nic.GetIPProperties().UnicastAddresses.Any(a =>
                            a.Address.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork
                            && !a.Address.ToString().StartsWith("169.254."));
                        int rank = up && hasIp ? 3 : up ? 2 : 1;
                        return (nic, rank, bytes);
                    }
                    catch { return (null, 0, Array.Empty<byte>()); }
                })
                .Where(x => x.nic != null)
                .OrderByDescending(x => x.rank)
                .ThenBy(x => x.nic!.Name, StringComparer.OrdinalIgnoreCase)
                .ThenBy(x => x.nic!.Id, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault();

            return best.nic == null ? string.Empty : string.Join(":", best.bytes.Select(b => b.ToString("X2")));
        }
        catch
        {
            return string.Empty;
        }
    }

    private static string ReadMachineGuid()
    {
        try
        {
            using var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64);
            using var key = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Cryptography");
            return (key?.GetValue("MachineGuid") as string ?? string.Empty).Trim().ToLowerInvariant();
        }
        catch
        {
            return string.Empty;
        }
    }
}
