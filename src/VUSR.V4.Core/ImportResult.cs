namespace VUSR.SharePoint.Core;

public sealed class ImportResult
{
    public bool Succeeded { get; init; }
    public string Message { get; init; } = "";
    public int RowsRead { get; init; }
    public int RowsKept { get; init; }
    public int RowsSkipped { get; init; }
    public IReadOnlyDictionary<string, int> SkipReasons { get; init; } = new Dictionary<string, int>();
    public int DistinctStudents { get; init; }
    public int DistinctBlocks { get; init; }
    public int StudentsWithUnitFlags { get; init; }
    public int Added { get; init; }
    public int Updated { get; init; }
    public int Deleted { get; init; }
    public int Unchanged { get; init; }
    public bool FrankTestRowAdded { get; init; }
    public TimeSpan Duration { get; init; }
    public TimeSpan SharePointEstimate { get; init; }
    public IReadOnlyList<string> Log { get; init; } = Array.Empty<string>();
    public IReadOnlyList<IReadOnlyDictionary<string, object?>> KeptRows { get; init; } = Array.Empty<IReadOnlyDictionary<string, object?>>();
    public string? SourcePath { get; init; }

    public string Summary => SummaryFor(sqlServer: false);

    /// <summary>2.0.0: on SQL Server there is no SharePoint time estimate, only the time taken.</summary>
    public string SummaryFor(bool sqlServer)
    {
        {
            var skips = SkipReasons.Count == 0
                ? "none"
                : string.Join("; ", SkipReasons.Select(kv => $"{kv.Value} {kv.Key}"));
            return $"{Message}\nRows read: {RowsRead}. Kept: {RowsKept}. Skipped: {RowsSkipped} ({skips}). " +
                   $"Distinct students: {DistinctStudents}. Distinct block groups: {DistinctBlocks}. " +
                   (StudentsWithUnitFlags > 0 ? $"Students with unit flags written: {StudentsWithUnitFlags}. " : "") +
                   $"Changes: {Added} added, {Updated} updated, {Deleted} removed, {Unchanged} unchanged. " +
                   (FrankTestRowAdded ? "Frank test row was added. " : "") +
                   (sqlServer ? $"Time taken: {Duration.TotalSeconds:0.0}s." : $"Local time: {Duration.TotalSeconds:0.0}s. Estimated SharePoint time: {SharePointEstimate.TotalSeconds:0.0}s.");
        }
    }
}
