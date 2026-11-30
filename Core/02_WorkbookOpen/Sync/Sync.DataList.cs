namespace SKSB_App.Core.WorkbookOpen.Sync;

using System.Collections;
using System.Globalization;
using System.Linq.Expressions;
using System.Reflection;
using SKSB_App.Core.Types.Attributes;
using SKSB_App.Core.WorkbookOpen.Sheet;
using SKSB_App.Core.WorkbookSave.Storage;

public static class DataList
{
    public const string TargetSheet = SheetOperations.DataSheetName;

    private class PropertyDescriptor
    {
        public string ListName { get; init; } = string.Empty;
        public Func<object, object?> Getter { get; init; } = null!;
    }

    /// <summary>
    /// Discovers and synchronizes all public entities decorated with [DataList] across all assemblies.
    /// Dedicated strictly for Template Edit Mode.
    /// </summary>
    public static int SyncAllTemplateData(bool headersOnly = false)
    {
        var targetAssemblies = AppDomain.CurrentDomain.GetAssemblies()
            .Where(a => !a.IsDynamic && (a.FullName?.StartsWith("SKSB_App", StringComparison.OrdinalIgnoreCase) ?? false))
            .Distinct()
            .ToList();

        var allClassTypes = new List<Type>();
        foreach (var asm in targetAssemblies)
        {
            try
            {
                var types = asm.GetTypes().Where(t => t.IsClass && t.IsPublic && !t.IsAbstract && !t.IsEnum);
                allClassTypes.AddRange(types);
            }
            catch (ReflectionTypeLoadException ex)
            {
                var loadable = ex.Types.Where(t => t != null && t.IsClass && t.IsPublic && !t.IsAbstract && !t.IsEnum);
                allClassTypes.AddRange(loadable!);
            }
            catch { }
        }

        return ExecuteEntityBlockSync(headersOnly, allClassTypes.ToArray());
    }

    private static int ExecuteEntityBlockSync(bool headersOnly, Type[] targetTypes)
    {
        var childDetailTypes = new HashSet<Type>();
        foreach (var type in targetTypes)
        {
            foreach (var prop in type.GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (prop.GetCustomAttribute<DataDetailAttribute>() != null ||
                    (prop.PropertyType.IsClass && prop.PropertyType != typeof(string) && !prop.PropertyType.IsArray && !typeof(IEnumerable).IsAssignableFrom(prop.PropertyType)))
                {
                    childDetailTypes.Add(prop.PropertyType);
                }
            }
        }

        var rootEntityTypes = targetTypes.Where(t => !childDetailTypes.Contains(t)).Distinct().ToList();

        var loadMethod = typeof(OfflineSnapshot).GetMethod(
            nameof(OfflineSnapshot.Load),
            BindingFlags.Public | BindingFlags.Static,
            Type.EmptyTypes
        );

        var entityBlocks = new List<EntityTableBlock>();
        var registeredListNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var type in rootEntityTypes)
        {
            var descriptors = DiscoverDecoratedProperties(type);
            descriptors = descriptors.Where(d => !registeredListNames.Contains(d.ListName)).ToList();
            if (descriptors.Count == 0) continue;

            IList? cachedRecords = null;
            if (!headersOnly && loadMethod != null)
            {
                try
                {
                    var genericLoad = loadMethod.MakeGenericMethod(typeof(List<>).MakeGenericType(type));
                    cachedRecords = genericLoad.Invoke(null, null) as IList;
                }
                catch { }
            }

            var block = BuildEntityBlock(type.Name, descriptors, cachedRecords, injectPlaceholderIfEmpty: SheetOperations.IsTemplateEditMode);
            if (block != null && block.ColumnNames.Count > 0)
            {
                entityBlocks.Add(block);
                foreach (var col in block.ColumnNames)
                {
                    registeredListNames.Add(col);
                }
            }
        }

        SyncHelper.SyncEntityBlocks(TargetSheet, entityBlocks);
        return entityBlocks.Sum(b => b.ColumnNames.Count);
    }

    public static bool SyncProperty<TEntity, TProp>(
        Expression<Func<TEntity, TProp>> propertyExpression,
        IEnumerable<TEntity>? entities = null,
        string? customListName = null) where TEntity : class
    {
        // Online Mode never reads the snapshot: callers pass server-sourced entities.
        var records = entities?.ToList()
            ?? (SKSB_App.Core.Integration.Database.ServerEnvironment.IsOffline ? OfflineSnapshot.Load<List<TEntity>>() : null);
        if (records == null || records.Count == 0) return false;

        string propName = (propertyExpression.Body as MemberExpression)?.Member.Name ?? "Item";
        string listName = customListName ?? $"{propName}List";

        var compiled = propertyExpression.Compile();
        var values = records
            .Select(r => compiled(r)?.ToString()?.Trim())
            .Where(v => !string.IsNullOrWhiteSpace(v))
            .ToList();

        SyncValues(listName, values!);
        return true;
    }

    public static void SyncValues(string listName, IEnumerable<string> values)
    {
        if (string.IsNullOrWhiteSpace(listName)) return;

        var dict = new Dictionary<string, IEnumerable<string>?>
        {
            { listName, values }
        };

        SyncHelper.SyncDictionary(
            TargetSheet,
            dict,
            WriteMode.SmartOrganize,
            injectPlaceholderIfEmpty: SheetOperations.IsTemplateEditMode
        );
    }

    /// <summary>
    /// Writes the index-aligned <c>VehiclePlateList</c> / <c>VehiclePlateTypeList</c> pair ("PLATE — Type" dropdown
    /// labels) shared by every Manager: plates are trimmed, upper-cased, de-duplicated and ordered.
    /// </summary>
    public static void SyncVehiclePlateLists(IEnumerable<(string Plate, string Type)> vehicles)
    {
        var clean = (vehicles ?? Enumerable.Empty<(string Plate, string Type)>())
            .Where(v => !string.IsNullOrWhiteSpace(v.Plate))
            .Select(v => (Plate: v.Plate.Trim().ToUpperInvariant(), Type: (v.Type ?? string.Empty).Trim()))
            .GroupBy(v => v.Plate, StringComparer.OrdinalIgnoreCase)
            .Select(g => g.First())
            .OrderBy(v => v.Plate, StringComparer.OrdinalIgnoreCase)
            .ToList();
        if (clean.Count == 0) return;

        SyncAlignedLists(new Dictionary<string, IEnumerable<string>>
        {
            ["VehiclePlateList"] = clean.Select(v => v.Plate).ToList(),
            ["VehiclePlateTypeList"] = clean.Select(v => v.Type).ToList(),
        });
    }

    /// <summary>
    /// Writes index-aligned lists (e.g. StaffIDList / StaffNameList for [ColumnSync]).
    /// Unlike <see cref="SyncValues"/>, items are only trimmed: no filtering, de-duplication or sorting,
    /// so position N in every list refers to the same record.
    /// </summary>
    public static void SyncAlignedLists(Dictionary<string, IEnumerable<string>> lists, bool synchronous = false)
    {
        if (lists == null || lists.Count == 0) return;

        var mappings = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        foreach (var (rawName, items) in lists)
        {
            if (string.IsNullOrWhiteSpace(rawName)) continue;

            string listName = rawName.EndsWith("List", StringComparison.OrdinalIgnoreCase)
                ? rawName
                : $"{rawName}List";

            var values = (items ?? Enumerable.Empty<string>())
                .Select(v => v?.Trim() ?? string.Empty)
                .ToArray();

            if (values.Length > 0)
            {
                mappings[listName] = values;
            }
            else if (SheetOperations.IsTemplateEditMode)
            {
                mappings[listName] = new[] { $"[{listName.Replace("List", "")} Placeholder]" };
            }
        }

        if (mappings.Count > 0)
        {
            SyncHelper.SyncNamedLists(TargetSheet, mappings, WriteMode.SmartOrganize, synchronous);
        }
    }

    private static EntityTableBlock? BuildEntityBlock(
        string entityName,
        List<PropertyDescriptor> descriptors,
        IList? cachedRecords,
        bool injectPlaceholderIfEmpty)
    {
        if (descriptors == null || descriptors.Count == 0) return null;

        var colNames = descriptors.Select(d => d.ListName.EndsWith("List", StringComparison.OrdinalIgnoreCase)
            ? d.ListName
            : $"{d.ListName}List").ToList();

        var validRecords = new List<object>();
        if (cachedRecords != null)
        {
            foreach (var rec in cachedRecords)
            {
                if (rec == null) continue;
                object? primaryVal = descriptors[0].Getter(rec);
                string primaryStr = primaryVal?.ToString()?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(primaryStr) && primaryStr != "0")
                {
                    validRecords.Add(rec);
                }
            }
        }

        // Numeric primary key sort (e.g., StaffID 10, 15, 100, 101)
        if (validRecords.Count > 1)
        {
            validRecords = validRecords.OrderBy(r =>
            {
                object? val = descriptors[0].Getter(r);
                if (val == null) return (object)0L;
                if (val is long l) return l;
                if (val is int i) return (long)i;
                if (long.TryParse(val.ToString(), out long parsedL)) return parsedL;
                return val.ToString()!;
            }).ToList();
        }

        int rowCount = validRecords.Count;
        int colCount = descriptors.Count;

        if (rowCount == 0)
        {
            if (!injectPlaceholderIfEmpty) return null;

            object[,] placeholderGrid = new object[1, colCount];
            for (int c = 0; c < colCount; c++)
            {
                placeholderGrid[0, c] = $"[{colNames[c].Replace("List", "")} Placeholder]";
            }

            return new EntityTableBlock
            {
                EntityName = entityName,
                ColumnNames = colNames,
                Grid = placeholderGrid
            };
        }

        object[,] dataGrid = new object[rowCount, colCount];
        for (int r = 0; r < rowCount; r++)
        {
            var record = validRecords[r];
            for (int c = 0; c < colCount; c++)
            {
                object? rawVal = descriptors[c].Getter(record);
                if (rawVal == null)
                {
                    dataGrid[r, c] = string.Empty;
                }
                else if (rawVal is long l)
                {
                    dataGrid[r, c] = (double)l;
                }
                else if (rawVal is int i)
                {
                    dataGrid[r, c] = (double)i;
                }
                else if (rawVal is double d)
                {
                    dataGrid[r, c] = d;
                }
                else
                {
                    string str = rawVal.ToString()?.Trim() ?? string.Empty;
                    if (double.TryParse(str, NumberStyles.Any, CultureInfo.InvariantCulture, out double parsedD) && str.Length < 10 && !str.StartsWith("0"))
                    {
                        dataGrid[r, c] = parsedD;
                    }
                    else
                    {
                        dataGrid[r, c] = str;
                    }
                }
            }
        }

        return new EntityTableBlock
        {
            EntityName = entityName,
            ColumnNames = colNames,
            Grid = dataGrid
        };
    }

    private static List<PropertyDescriptor> DiscoverDecoratedProperties(Type rootType)
    {
        var results = new List<PropertyDescriptor>();

        void Scan(Type targetType, Func<object, object?> parentGetter)
        {
            var props = targetType.GetProperties(BindingFlags.Public | BindingFlags.Instance);
            foreach (var p in props)
            {
                var attr = p.GetCustomAttribute<DataListAttribute>();
                if (attr != null)
                {
                    string listName = !string.IsNullOrWhiteSpace(attr.CustomListName)
                        ? attr.CustomListName!
                        : (p.Name.EndsWith("List", StringComparison.OrdinalIgnoreCase) ? p.Name : $"{p.Name}List");

                    results.Add(new PropertyDescriptor
                    {
                        ListName = listName,
                        Getter = obj =>
                        {
                            var parent = parentGetter(obj);
                            return parent != null ? p.GetValue(parent) : null;
                        }
                    });
                }
                else if (p.GetCustomAttribute<DataDetailAttribute>() != null ||
                         (p.PropertyType.IsClass && p.PropertyType != typeof(string) && !p.PropertyType.IsArray && !typeof(IEnumerable).IsAssignableFrom(p.PropertyType)))
                {
                    Scan(p.PropertyType, obj =>
                    {
                        var parent = parentGetter(obj);
                        return parent != null ? p.GetValue(parent) : null;
                    });
                }
            }
        }

        Scan(rootType, obj => obj);
        return results;
    }
}