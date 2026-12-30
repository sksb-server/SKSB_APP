namespace SKSB_App.ReportGenerator;

using System;
using System.IO;
using System.Text.Json;
using SKSB_App.Core.Bootstrap.Storage;

/// <summary>Persists toggle states in Data\report_generator_settings.json (in-memory fallback on any IO failure).</summary>
public static class SettingsManager
{
    public sealed class Data
    {
        public bool IncludeTimestamp { get; set; } = true;
        public bool IncludeLocation { get; set; } = false;
        public bool AutoFitDroppedImages { get; set; } = true;
        public int ThumbnailSize { get; set; } = 84;
        public int PreviewHeight { get; set; } = 170;
    }

    private static readonly object _lock = new();
    private static readonly JsonSerializerOptions _json = new() { WriteIndented = true };
    private static Data? _data;

    private static string SettingsPath => Path.Combine(FolderRegistry.Data.EnsureExists(), "report_generator_settings.json");

    private static string LegacySettingsPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PhotoReportAddIn", "settings.json");

    private static Data Current
    {
        get
        {
            lock (_lock)
            {
                if (_data != null) return _data;
                try
                {
                    string path = SettingsPath;
                    bool migrate = false;
                    if (!File.Exists(path) && File.Exists(LegacySettingsPath))
                    {
                        path = LegacySettingsPath;
                        migrate = true;
                    }

                    if (File.Exists(path))
                    {
                        _data = JsonSerializer.Deserialize<Data>(File.ReadAllText(path));
                        if (migrate && _data != null) Save(_data);
                    }
                }
                catch (Exception ex) { Logger.LogException("SettingsManager.Load", ex); }
                return _data ??= new Data();
            }
        }
    }

    public static bool IncludeTimestamp { get => Current.IncludeTimestamp; set { Current.IncludeTimestamp = value; Save(Current); } }
    public static bool IncludeLocation { get => Current.IncludeLocation; set { Current.IncludeLocation = value; Save(Current); } }
    public static bool AutoFitDroppedImages { get => Current.AutoFitDroppedImages; set { Current.AutoFitDroppedImages = value; Save(Current); } }

    private static int ClampThumbSize(int v) => Math.Clamp(v, 48, 252);
    public static int ThumbnailSize { get => ClampThumbSize(Current.ThumbnailSize); set { Current.ThumbnailSize = ClampThumbSize(value); Save(Current); } }

    private static int ClampPreviewHeight(int v) => Math.Clamp(v, 80, 800);
    public static int PreviewHeight { get => ClampPreviewHeight(Current.PreviewHeight); set { Current.PreviewHeight = ClampPreviewHeight(value); Save(Current); } }

    private static void Save(Data data)
    {
        try
        {
            lock (_lock)
            {
                File.WriteAllText(SettingsPath, JsonSerializer.Serialize(data, _json));
            }
        }
        catch (Exception ex) { Logger.LogException("SettingsManager.Save", ex); }
    }
}
