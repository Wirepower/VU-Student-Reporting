namespace VUSR.SharePoint.Core;

public enum ColumnType
{
    Text,
    Note,
    Number,
    DateTime,
    Boolean
}

public sealed record ColumnDefinition(
    string DisplayName,
    ColumnType Type,
    string? InternalName = null,
    bool Indexed = false,
    IReadOnlyList<string>? ExcelHeaders = null)
{
    public string InternalName { get; } = string.IsNullOrWhiteSpace(InternalName)
        ? Sanitize(DisplayName)
        : InternalName!;

    /// <summary>Friendly SQL/list name plus raw Excel export names, for a later import step.</summary>
    public IReadOnlyList<string> ExcelHeaders { get; } = ExcelHeaders is { Count: > 0 }
        ? ExcelHeaders
        : new[] { DisplayName };

    public static string Sanitize(string displayName)
    {
        var chars = displayName
            .Where(c => char.IsLetterOrDigit(c) || c == '_')
            .ToArray();
        var name = new string(chars);
        if (name.Length == 0) name = "Field";
        if (char.IsDigit(name[0])) name = "F" + name;
        // SharePoint static names are limited to 32 characters. A longer name is created truncated,
        // then later writes that use the unsliced name fail with "Field is not recognized".
        if (name.Length > 32) name = name[..32];
        return name;
    }
}

public sealed record ListDefinition(
    string Title,
    string Description,
    IReadOnlyList<ColumnDefinition> Columns,
    IReadOnlyList<SeedItem>? SeedItems = null);

public sealed record LibraryDefinition(string Title, string Description);

public sealed record SeedItem(IReadOnlyDictionary<string, object?> Fields);

public enum ProvisionStatus
{
    /// <summary>None of the required lists or libraries exist.</summary>
    NotSetUp,
    /// <summary>Every required list and library exists. Do not change anything.</summary>
    Ready,
    /// <summary>Some, but not all, required lists or libraries exist. Do not auto-repair.</summary>
    Partial
}

public sealed class ProvisionCheckResult
{
    public required ProvisionStatus Status { get; init; }
    public IReadOnlyList<string> Present { get; init; } = Array.Empty<string>();
    public IReadOnlyList<string> Missing { get; init; } = Array.Empty<string>();
    public IReadOnlyList<string> Required { get; init; } = Array.Empty<string>();

    public string Summary => Status switch
    {
        ProvisionStatus.NotSetUp => "SharePoint is not set up yet.",
        ProvisionStatus.Ready => "SharePoint is ready. Nothing will be changed.",
        ProvisionStatus.Partial => "Some lists are already there, but these are missing: " +
                                   string.Join(", ", Missing) +
                                   ". Existing lists will not be altered.",
        _ => Status.ToString()
    };
}

public sealed class ProvisionActionResult
{
    public required bool Succeeded { get; init; }
    public bool ChangedAnything { get; init; }
    public bool RefusedBecausePartial { get; init; }
    public string Message { get; init; } = "";
    public IReadOnlyList<string> Created { get; init; } = Array.Empty<string>();
    public IReadOnlyList<string> Log { get; init; } = Array.Empty<string>();
}

public sealed record ProvisionProgress(string Message, int Current, int Total);

public sealed class StoredColumn
{
    public string DisplayName { get; set; } = "";
    public string InternalName { get; set; } = "";
    public string Type { get; set; } = "Text";
    public bool Indexed { get; set; }
}

public sealed class StoredList
{
    public string Title { get; set; } = "";
    public bool IsLibrary { get; set; }
    public List<StoredColumn> Columns { get; set; } = new();
    public List<Dictionary<string, object?>> Items { get; set; } = new();
    public int NextId { get; set; } = 1;
}
