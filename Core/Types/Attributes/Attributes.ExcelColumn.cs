namespace SKSB_App.Core.Types.Attributes;

[AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
public sealed class ExcelColumnAttribute : Attribute
{
    public string HeaderName { get; }
    public bool IsRequired { get; }

    /// <summary>Alternate header names accepted when binding (backward-compatible template renames).</summary>
    public string[] Aliases { get; }

    public ExcelColumnAttribute(string headerName, bool isRequired = false, string[]? aliases = null)
    {
        HeaderName = headerName;
        IsRequired = isRequired;
        Aliases = aliases ?? Array.Empty<string>();
    }
}
