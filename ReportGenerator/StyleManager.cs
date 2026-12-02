namespace SKSB_App.ReportGenerator;

using System;

// Style manager

public static class StyleManager
{
    public const string StylePhoto = "Photo";
    /// <summary>Legacy iJob style: a slot that holds up to two stacked photos.</summary>
    public const string StyleDetailPhoto = "DetailPhoto";

    public static void EnsurePhotoStyle(dynamic? wb) => EnsureStyle(wb, StylePhoto);

    public static void EnsureDetailPhotoStyle(dynamic? wb) => EnsureStyle(wb, StyleDetailPhoto);

    private static void EnsureStyle(dynamic? wb, string styleName)
    {
        if (wb == null) return;

        string wbName = "Unknown";
        try { wbName = (string)wb.Name; } catch { }

        try
        {
            dynamic styles = wb.Styles;
            dynamic? style = null;

            // 1. Check if style already exists (e.g. shipped by iJob_Report_Template.xltx)
            try { style = styles.Item(styleName); } catch { }

            // 2. Existing styles are left untouched so their borders/fonts/alignment survive.
            if (style != null) return;

            // 3. Brand-new style: behave like a no-op style that never overwrites cell formatting.
            style = styles.Add(styleName);
            try { style.IncludeNumber = false; } catch { }
            try { style.IncludeFont = false; } catch { }
            try { style.IncludeAlignment = false; } catch { }
            try { style.IncludeBorder = false; } catch { }
            try { style.IncludePatterns = false; } catch { }
            try { style.IncludeProtection = false; } catch { }
        }
        catch (Exception ex)
        {
            Logger.LogException($"EnsureStyle('{styleName}') failed for '{wbName}'", ex);
        }
    }
}
