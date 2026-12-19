using System.Text;

namespace VUSR.SharePoint.Core;

/// <summary>EHA-57 (5 Dec 2026 build, mockups approved 4 Dec 2026): the Import StudentOne Reports drop area. One area takes one or more
/// files at once, from a folder (Explorer), from Outlook desktop (FileGroupDescriptorW + FileContents) or from new Outlook / Outlook on the
/// web (files or the same descriptor). Each file is identified by its header row (never its name). Agreements and Unit Report files are
/// imported; anything else is skipped with a message and the rest still import. One log line per file.</summary>
public static class ImportDrop
{
    public const string Title = "Drop an Agreements or Unit Report file here";
    public const string Release = "Release to import";
    public const string Formats = "Excel workbook (.xlsx or .csv) from an email attachment or a folder. One or both files at once.";
    public const string Ready = "Ready. Drop a file or use a button above.";

    public sealed record Dropped(string Path, string Source);

    public sealed record Step(Dropped File, ImportFileKind Kind, string? Skip, ImportFileClassification? Classification);

    /// <summary>Classifies the dropped files and returns them in import order (Agreements first, then the Unit Report). When more than one
    /// file of the same kind is dropped, the newest (last modified) is imported and the others are skipped, the same rule as the drop
    /// folder. Unknown files are skipped with the detector's reason.</summary>
    public static IReadOnlyList<Step> Plan(IReadOnlyList<Dropped> files, Func<string, ImportFileClassification>? classify = null)
    {
        classify ??= ImportFileDetector.Classify;
        var steps = files.Select(f =>
        {
            ImportFileClassification c;
            try { c = classify(f.Path); }
            catch (Exception ex) { return new Step(f, ImportFileKind.Unknown, "Could not be read: " + ex.Message, null); }
            return c.Kind == ImportFileKind.Unknown
                ? new Step(f, ImportFileKind.Unknown, string.IsNullOrWhiteSpace(c.Reason) ? "Not an Agreements or Unit Report file (the header row did not match)." : c.Reason, c)
                : new Step(f, c.Kind, null, c);
        }).ToList();
        foreach (var kind in new[] { ImportFileKind.Agreements, ImportFileKind.UnitReport })
        {
            var same = steps.Where(s => s.Kind == kind && s.Skip is null).ToList();
            if (same.Count < 2) continue;
            var keep = same.OrderByDescending(s => s.Classification!.LastWriteTime).First();
            foreach (var s in same.Where(s => s != keep))
                steps[steps.IndexOf(s)] = s with { Skip = $"A newer {Name(kind)} file was dropped too ({FileOf(keep.File.Path)}), so this one was not imported." };
        }
        return steps.OrderBy(s => s.Skip is null ? (s.Kind == ImportFileKind.Agreements ? 0 : 1) : 2).ToList();
    }

    public static string Name(ImportFileKind k) => k switch { ImportFileKind.Agreements => "Agreements", ImportFileKind.UnitReport => "Unit Report", _ => "unknown" };

    static string FileOf(string path) => path.Replace('/', '\\').Split('\\').Last();
    public static string DroppedLine(Dropped f) => $"Dropped: {FileOf(f.Path)} (from {f.Source})";
    public static string MatchedLine(ImportFileKind k) => $"Header row matched: {Name(k)}";
    public static string SkippedLine(Step s) => $"Skipped: {FileOf(s.File.Path)}. {s.Skip}";

    /// <summary>A log line with the local time in front, as on the mockup ("12:16 pm  Dropped: …").</summary>
    public static string Stamp(DateTime local, string line) => local.ToString("h:mm tt", System.Globalization.CultureInfo.GetCultureInfo("en-AU")).ToLowerInvariant().PadRight(8) + "  " + line;

    /// <summary>The file names in a Windows FILEGROUPDESCRIPTORW (Outlook desktop and browser attachment drags): a UINT count followed by
    /// 592-byte FILEDESCRIPTORW records with the name (WCHAR[260]) at offset 72.</summary>
    public static IReadOnlyList<string> DescriptorNames(byte[] data)
    {
        const int Size = 592, NameAt = 72;
        if (data.Length < 4) return [];
        var n = BitConverter.ToInt32(data, 0);
        var list = new List<string>();
        for (var i = 0; i < n && 4 + (i + 1) * Size <= data.Length; i++)
        {
            var raw = Encoding.Unicode.GetString(data, 4 + i * Size + NameAt, 520);
            var z = raw.IndexOf('\0');
            list.Add(z >= 0 ? raw[..z] : raw);
        }
        return list;
    }

    /// <summary>A safe file name for a dropped attachment (no folders, no characters Windows refuses). Keeps the extension.</summary>
    public static string SafeName(string name)
    {
        name = System.IO.Path.GetFileName(name.Replace('/', '\\').Split('\\').Last());
        var bad = new HashSet<char>(System.IO.Path.GetInvalidFileNameChars().Concat(['<', '>', ':', '"', '|', '?', '*', '\\', '/']));
        var s = new string(name.Select(c => bad.Contains(c) || char.IsControl(c) ? '_' : c).ToArray()).Trim().TrimEnd('.');
        return s == "" ? "attachment" : s;
    }

    /// <summary>Code review 5 Dec 2026: a safe file name not used yet in this drop. Two attachments with the same name (for example two
    /// "Report.xlsx" from different emails) are saved as "Report.xlsx" and "Report (2).xlsx" instead of the second overwriting the first.</summary>
    public static string UniqueName(string name, ISet<string> used)
    {
        var safe = SafeName(name);
        if (used.Add(safe)) return safe;
        var stem = System.IO.Path.GetFileNameWithoutExtension(safe); var ext = System.IO.Path.GetExtension(safe);
        for (var n = 2; ; n++) { var next = $"{stem} ({n}){ext}"; if (used.Add(next)) return next; }
    }

    /// <summary>Where dropped email attachments are saved before the header check (a new folder per drop under the given root).</summary>
    public static string SaveFolder(string root, DateTime now) => System.IO.Path.Combine(root, "Dropped imports", now.ToString("yyyyMMdd-HHmmss-fff"));
}
