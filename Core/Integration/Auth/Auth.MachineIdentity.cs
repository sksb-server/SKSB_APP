namespace SKSB_App.Core.Integration.Auth;

using Microsoft.Win32;

public static class MachineIdentity
{
    private static readonly Lazy<string> _machineGuid = new(ReadMachineGuid);

    public static string GetMachineGuid() => _machineGuid.Value;

    public static string GetMachineName() => Environment.MachineName ?? string.Empty;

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
