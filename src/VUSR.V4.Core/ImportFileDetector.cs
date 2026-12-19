using System.Text;
using ExcelDataReader;

namespace VUSR.SharePoint.Core;

public enum ImportFileKind
{
    Unknown = 0,
    Agreements,
    UnitReport
}

public sealed class ImportFileClassification
{
    public required string Path { get; init; }
    public required ImportFileKind Kind { get; init; }
    public required DateTimeOffset LastWriteTime { get; init; }
    public string Reason { get; init; } = "";

    public string FileName => System.IO.Path.GetFileName(Path);
}

public sealed class ImportFolderScan
{
    public string Folder { get; init; } = "";
    public ImportFileClassification? LatestAgreements { get; init; }
    public ImportFileClassification? LatestUnitReport { get; init; }
    public IReadOnlyList<ImportFileClassification> Unknown { get; init; } = Array.Empty<ImportFileClassification>();
    public IReadOnlyList<ImportFileClassification> Classified { get; init; } = Array.Empty<ImportFileClassification>();
    public IReadOnlyList<string> Log { get; init; } = Array.Empty<string>();
}

/// <summary>
/// Identifies Agreements and Unit Report workbooks by their header rows, never by file name
/// (names usually carry a date stamp and will change). In a drop folder, the newest file of
/// each recognised type is chosen by last modified date. Unrecognised files are reported,
/// not imported.
/// </summary>
public static class ImportFileDetector
{
    public const int HeaderScanRows = 30;

    private static readonly string[] SupportedExtensions = { ".xlsx", ".xlsm", ".csv" };
    private static readonly object EncodingLock = new();
    private static bool _encodingRegistered;

    public static ImportFileClassification Classify(string path)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var writeTime = File.Exists(path)
            ? new DateTimeOffset(File.GetLastWriteTimeUtc(path), TimeSpan.Zero)
            : DateTimeOffset.MinValue;

        if (!File.Exists(path))
        {
            return new ImportFileClassification
            {
                Path = path,
                Kind = ImportFileKind.Unknown,
                LastWriteTime = writeTime,
                Reason = "The file could not be found."
            };
        }

        var ext = Path.GetExtension(path);
        if (string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase))
        {
            return Unknown(path, writeTime,
                "The old Excel 97–2003 format (.xls) is not supported. Save the file as an Excel workbook (.xlsx) or as CSV and try again.");
        }

        if (!SupportedExtensions.Contains(ext, StringComparer.OrdinalIgnoreCase))
        {
            return Unknown(path, writeTime,
                $"This file was not recognised as an Agreements or Unit Report file ({ext} is not a supported type). " +
                "The app looks at the header row, not the file name. Use .xlsx or .csv.");
        }

        try
        {
            var rows = ReadPreviewRows(path, HeaderScanRows);
            return ClassifyRows(path, writeTime, rows);
        }
        catch (Exception ex)
        {
            return Unknown(path, writeTime,
                "This file could not be read, so it was not recognised as an Agreements or Unit Report file. " + ex.Message);
        }
    }

    public static ImportFolderScan ScanFolder(string folder)
    {
        var log = new List<string>();
        if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
        {
            log.Add(string.IsNullOrWhiteSpace(folder)
                ? "No drop folder was given."
                : $"The drop folder does not exist yet: {folder}");
            return new ImportFolderScan { Folder = folder ?? "", Log = log };
        }

        var files = Directory.EnumerateFiles(folder)
            .Where(p =>
            {
                var name = Path.GetFileName(p);
                return !name.StartsWith("~$") && !name.StartsWith(".");
            })
            .ToArray();

        var classified = files.Select(Classify).ToList();
        var agreements = classified
            .Where(c => c.Kind == ImportFileKind.Agreements)
            .OrderByDescending(c => c.LastWriteTime)
            .ToList();
        var units = classified
            .Where(c => c.Kind == ImportFileKind.UnitReport)
            .OrderByDescending(c => c.LastWriteTime)
            .ToList();
        var unknown = classified.Where(c => c.Kind == ImportFileKind.Unknown).ToList();

        var latestAgreements = agreements.FirstOrDefault();
        var latestUnits = units.FirstOrDefault();

        log.Add($"Drop folder: {folder}");
        log.Add("File names are ignored. Each file is identified by its header row, and the newest file of each type (by modified date) is used.");

        if (latestAgreements is null)
            log.Add("No Agreements file was recognised.");
        else
        {
            log.Add($"Agreements file (newest by date): {latestAgreements.FileName}");
            foreach (var older in agreements.Skip(1))
                log.Add($"  Older Agreements file not used: {older.FileName}");
        }

        if (latestUnits is null)
            log.Add("No Unit Report file was recognised.");
        else
        {
            log.Add($"Unit Report file (newest by date): {latestUnits.FileName}");
            foreach (var older in units.Skip(1))
                log.Add($"  Older Unit Report file not used: {older.FileName}");
        }

        foreach (var item in unknown)
            log.Add($"Not recognised (ignored): {item.FileName} — {item.Reason}");

        return new ImportFolderScan
        {
            Folder = folder,
            LatestAgreements = latestAgreements,
            LatestUnitReport = latestUnits,
            Unknown = unknown,
            Classified = classified,
            Log = log
        };
    }

    internal static ImportFileClassification ClassifyRows(string path, DateTimeOffset writeTime, IReadOnlyList<IReadOnlyList<string>> rows)
    {
        var looksAgreements = LooksLikeAgreements(rows);
        var looksUnitReport = LooksLikeUnitReport(rows);

        if (looksAgreements && looksUnitReport)
        {
            return Unknown(path, writeTime,
                "This file looks like it has headers from both an Agreements file and a Unit Report, so it was not used. Check the workbook and try again.");
        }

        if (looksAgreements)
        {
            return new ImportFileClassification
            {
                Path = path,
                Kind = ImportFileKind.Agreements,
                LastWriteTime = writeTime,
                Reason = "Recognised as an Agreements file from the header row (title and/or AGREEMENT_ID / STUDENT_ID, or the matching friendly names)."
            };
        }

        if (looksUnitReport)
        {
            return new ImportFileClassification
            {
                Path = path,
                Kind = ImportFileKind.UnitReport,
                LastWriteTime = writeTime,
                Reason = "Recognised as a Unit Report from the header row (BlkGrp Block Group Code and/or Study Package Code)."
            };
        }

        var hasTitleOnly = RowsContain(rows, "Agreements Monitoring") && !HasAgreementsHeaders(rows);
        if (hasTitleOnly)
        {
            return Unknown(path, writeTime,
                "The file has an 'Agreements Monitoring' title, but the header row (AGREEMENT_ID and STUDENT_ID, or Agreement ID and Student ID) was not found in the first rows.");
        }

        return Unknown(path, writeTime,
            "This file was not recognised as an Agreements or Unit Report file. " +
            "The app looks at the header row, not the file name. " +
            "Agreements files have an 'Agreements Monitoring' title and AGREEMENT_ID / STUDENT_ID (or Agreement ID / Student ID) in the first rows. " +
            "Unit Report files have 'BlkGrp Block Group Code' and 'Study Package Code' in the first row.");
    }

    internal static bool LooksLikeAgreements(IReadOnlyList<IReadOnlyList<string>> rows) =>
        HasAgreementsHeaders(rows) && (RowsContain(rows, "Agreements Monitoring") || HasAgreementsHeaders(rows));

    // Headers alone are enough (a file might not include the title row). Title alone is not.
    private static bool HasAgreementsHeaders(IReadOnlyList<IReadOnlyList<string>> rows)
    {
        foreach (var row in rows)
        {
            var set = new HashSet<string>(row.Select(NormalizeHeader), StringComparer.OrdinalIgnoreCase);
            var raw = set.Contains("AGREEMENT_ID") && set.Contains("STUDENT_ID");
            var friendly = set.Contains("AGREEMENT ID") && set.Contains("STUDENT ID");
            if (raw || friendly) return true;
        }
        return false;
    }

    internal static bool LooksLikeUnitReport(IReadOnlyList<IReadOnlyList<string>> rows)
    {
        foreach (var row in rows)
        {
            var set = new HashSet<string>(row.Select(NormalizeHeader), StringComparer.OrdinalIgnoreCase);
            if (set.Contains("BLKGRP BLOCK GROUP CODE") && set.Contains("STUDY PACKAGE CODE"))
                return true;
            // Fallback: the four columns v3.2 required, without the BlkGrp heading.
            if (set.Contains("STUDY PACKAGE CODE") && set.Contains("STUDENT ID") &&
                set.Contains("GRADE CODE") && set.Contains("STUDENT STUDY PACKAGE STATUS"))
                return true;
        }
        return false;
    }

    private static bool RowsContain(IReadOnlyList<IReadOnlyList<string>> rows, string text) =>
        rows.Any(row => row.Any(cell =>
            NormalizeHeader(cell).IndexOf(NormalizeHeader(text), StringComparison.OrdinalIgnoreCase) >= 0));

    private static string NormalizeHeader(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return "";
        return StudentId.StripBom(value).Trim();
    }

    private static ImportFileClassification Unknown(string path, DateTimeOffset writeTime, string reason) =>
        new()
        {
            Path = path,
            Kind = ImportFileKind.Unknown,
            LastWriteTime = writeTime,
            Reason = reason
        };

    private static IReadOnlyList<IReadOnlyList<string>> ReadPreviewRows(string path, int maxRows)
    {
        var ext = Path.GetExtension(path);
        if (string.Equals(ext, ".csv", StringComparison.OrdinalIgnoreCase))
            return ReadCsvPreview(path, maxRows);

        EnsureEncoding();
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var rows = new List<IReadOnlyList<string>>();
        // First sheet only. The Unit Report workbook has a 'Search Criteria' sheet that must be ignored.
        do
        {
            var rowIndex = 0;
            while (reader.Read() && rowIndex < maxRows)
            {
                rowIndex++;
                var cells = new string[reader.FieldCount];
                for (var i = 0; i < reader.FieldCount; i++)
                    cells[i] = reader.GetValue(i)?.ToString() ?? "";
                rows.Add(cells);
            }
            break;
        } while (reader.NextResult());

        return rows;
    }

    private static IReadOnlyList<IReadOnlyList<string>> ReadCsvPreview(string path, int maxRows)
    {
        var rows = new List<IReadOnlyList<string>>();
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        for (var i = 0; i < maxRows && !reader.EndOfStream; i++)
        {
            var line = reader.ReadLine();
            if (line is null) break;
            rows.Add(SplitCsvLine(StudentId.StripBom(line)));
        }
        return rows;
    }

    internal static IReadOnlyList<string> SplitCsvLine(string line)
    {
        var cells = new List<string>();
        var current = new StringBuilder();
        var inQuotes = false;
        for (var i = 0; i < line.Length; i++)
        {
            var c = line[i];
            if (inQuotes)
            {
                if (c == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"')
                    {
                        current.Append('"');
                        i++;
                    }
                    else inQuotes = false;
                }
                else current.Append(c);
            }
            else if (c == '"') inQuotes = true;
            else if (c == ',')
            {
                cells.Add(current.ToString());
                current.Clear();
            }
            else current.Append(c);
        }
        cells.Add(current.ToString());
        return cells;
    }

    private static void EnsureEncoding()
    {
        if (_encodingRegistered) return;
        lock (EncodingLock)
        {
            if (_encodingRegistered) return;
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            _encodingRegistered = true;
        }
    }
}
