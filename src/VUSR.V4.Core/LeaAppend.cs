using System.Globalization;

namespace VUSR.SharePoint.Core;

public sealed class LeaAppendRequest
{
    /// <summary>The earlier letter's bytes (read from its file or its shared copy).</summary>
    public required byte[] Existing { get; init; }
    /// <summary>The folder the updated letter is written to (the earlier letter's own folder, or the AppData fallback when it can't be reached).</summary>
    public required string OutputDirectory { get; init; }
    /// <summary>The earlier letter's file name, kept as it is.</summary>
    public required string FileName { get; init; }
    public required string TeacherName { get; init; }
    public DateTime Date { get; init; } = DateTime.Today;
    public string? SignatureImagePath { get; init; }
    public byte[]? SignatureImage { get; init; }
    /// <summary>6.0.0 (13 Dec 2026, fix 2): the student's address as it is in the Insert Students Address box. When it has text, the earlier letter's Address
    /// field is covered and written again with it (same field position, font fit and formatting as a new letter). Null or blank keeps the earlier letter's address.</summary>
    public string? Address { get; init; }
}

/// <summary>3.0.0 AQ: adds the Licensed (LEP) sign-off (Section 2: TeacherName2, Date2, Signature_2 and Stamp2, at the template positions)
/// to an earlier flattened Authority to Sit letter. Section 1 is not touched. The file keeps its name. The earlier version is copied into the
/// folder's ARCHIVE first, and the new file is written beside it and swapped in, so a failure never loses the letter.</summary>
public static class LeaAppend
{
    public const float FontSize = 10f;

    public static Task<string> AppendAsync(LeaAppendRequest request, TimeSpan? timeout = null, CancellationToken ct = default) =>
        LeaOutputPaths.RunWithTimeoutAsync(() => Append(request), timeout ?? LeaOutputPaths.FillTimeout, "Authority to Sit sign-off", ct);

    public static byte[] Stamp(byte[] existing, string teacherName, DateTime date, string? signaturePath, string? address = null)
    {
        // 6.0.0 EHA-73: PDFsharp in place of iTextSharp, drawing the name, date, stamp and signature at the same template positions as before.
        var template = LeaPdfGenerator.ReadResource(LeaPdfGenerator.TemplateResourceName);
        var teacher = new List<(int Page, LeaRect Rect)>();
        var day = new List<(int Page, LeaRect Rect)>();
        var signature = new List<(int Page, LeaRect Rect)>();
        var stamp = new List<(int Page, LeaRect Rect)>();
        var addressAt = new List<(int Page, LeaRect Rect)>();
        using (var t = LeaPdfCore.Open(template))
        {
            var f = LeaPdfCore.Widgets(t);
            if (!string.IsNullOrWhiteSpace(address)) LeaPdfGenerator.CollectFieldPosition(f, "Address", addressAt);
            LeaPdfGenerator.CollectFieldPosition(f, "TeacherName2", teacher);
            LeaPdfGenerator.CollectFieldPosition(f, "Date2", day);
            LeaPdfGenerator.CollectFieldPosition(f, "Signature_2", signature);
            LeaPdfGenerator.CollectStampPosition(f, "Stamp2", stamp);
        }
        using var doc = LeaPdfCore.Open(existing);
        var ops = new Dictionary<int, System.Text.StringBuilder>();
        System.Text.StringBuilder On(int page) => ops.TryGetValue(page, out var sb) ? sb : ops[page] = new System.Text.StringBuilder();
        var fonts = new Dictionary<int, string>();
        void Text(List<(int Page, LeaRect Rect)> at, string text)
        {
            foreach (var g in at.GroupBy(a => a.Page))
            {
                if (g.Key < 1 || g.Key > doc.Pages.Count) continue;
                if (!fonts.TryGetValue(g.Key, out var font)) fonts[g.Key] = font = LeaPdfCore.HelveticaResource(doc, doc.Pages[g.Key - 1]);
                On(g.Key).Append(LeaPdfCore.TextOps(font, FontSize, g.Select(x => x.Rect), text));
            }
        }
        // 6.0.0 (13 Dec 2026, fix 2): a changed address replaces the earlier one. The earlier letter's flattened Address text is rewritten in place (same position and
        // same fit as FillAndFlatten gives a new letter's Address field), so the old address is gone from the page. A letter without that text has the box covered and the new address drawn.
        foreach (var g in addressAt.GroupBy(a => a.Page))
        {
            if (g.Key < 1 || g.Key > doc.Pages.Count) continue;
            if (!fonts.TryGetValue(g.Key, out var font)) fonts[g.Key] = font = LeaPdfCore.HelveticaResource(doc, doc.Pages[g.Key - 1]);
            foreach (var (_, r) in g)
            {
                if (LeaPdfCore.ReplaceFlattenedText(doc, doc.Pages[g.Key - 1], r, address!.Trim())) continue;   // the earlier letter's own Address text is rewritten
                var app = LeaPdfCore.TextAppearance(address!.Trim(), r);
                var at = app.IndexOf("/Helv ", StringComparison.Ordinal);
                if (at >= 0) app = app[..at] + font + " " + app[(at + 6)..];
                On(g.Key).Append($"q 1 1 1 rg {LeaPdfCore.Num(r.Left)} {LeaPdfCore.Num(r.Bottom)} {LeaPdfCore.Num(r.Width)} {LeaPdfCore.Num(r.Height)} re f Q\nq 1 0 0 1 {LeaPdfCore.Num(r.Left)} {LeaPdfCore.Num(r.Bottom)} cm {app} Q\n");
            }
        }
        Text(teacher, teacherName);
        Text(day, date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture));
        LeaPdfGenerator.AddImageToPositions(doc, LeaImage.FromBytes(LeaPdfGenerator.ReadResource(LeaPdfGenerator.StampResourceName)), stamp, ops);
        if (!string.IsNullOrWhiteSpace(signaturePath) && File.Exists(signaturePath))
            LeaPdfGenerator.AddImageToPositions(doc, LeaImage.FromFile(signaturePath), signature, ops);
        foreach (var (page, sb) in ops) LeaPdfCore.Overlay(doc, doc.Pages[page - 1], sb.ToString());
        return LeaPdfCore.Save(doc);
    }

    public static string Append(LeaAppendRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        string? tempSignature = null;
        try
        {
            var signature = request.SignatureImagePath;
            if (request.SignatureImage is { Length: > 0 } img)
            {
                tempSignature = Path.Combine(Path.GetTempPath(), "vusr-signature-" + Guid.NewGuid().ToString("N") + ".png");
                File.WriteAllBytes(tempSignature, img);
                signature = tempSignature;
            }
            var updated = Stamp(request.Existing, request.TeacherName, request.Date, signature, request.Address);
            Directory.CreateDirectory(request.OutputDirectory);
            var target = Path.Combine(request.OutputDirectory, request.FileName);
            var temp = target + ".updating";
            File.WriteAllBytes(temp, updated);
            if (File.Exists(target))
            {
                var archive = Path.Combine(request.OutputDirectory, "ARCHIVE");
                Directory.CreateDirectory(archive);
                var before = Path.Combine(archive, Path.GetFileNameWithoutExtension(request.FileName) + "_before_LEP_" + DateTime.Now.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture) + ".pdf");
                File.Copy(target, before, overwrite: false);
                File.Copy(temp, target, overwrite: true);
                File.Delete(temp);
            }
            else File.Move(temp, target);
            return target;
        }
        finally { if (tempSignature is not null) try { File.Delete(tempSignature); } catch { /* ignore */ } }
    }
}

/// <summary>3.0.0 AQ and I: where the signed-off letter goes and where its bytes come from. The earlier letter's own folder when it can be
/// reached (in place, same name). When it can't (for example the LEA folder set in Settings is down), the bytes come from the shared copy
/// and the letter goes to AppData with the item I message naming both folders, and is queued to move back.</summary>
public static class LeaAppendSource
{
    public const string NotReadableText = "The earlier letter could not be read from its folder or from the shared copy. Use Browse to existing letter, or untick Licensed to make a new letter.";

    public static async Task<(byte[] Bytes, LeaOutputResolution Where)> PrepareAsync(EarlierLetter earlier, LeaOutputResolution forNew, AppSettings settings,
        ISiteStore store, string? sharedCopy, TimeSpan? timeout = null, CancellationToken ct = default)
    {
        var wait = timeout ?? LeaOutputPaths.ReachabilityTimeout;
        byte[]? bytes = null;
        if (earlier.Source != EarlierLetterSource.SharedCopy)
        {
            try { bytes = await LeaOutputPaths.RunWithTimeoutAsync(() => File.ReadAllBytes(earlier.Path), wait, "Earlier letter read", ct).ConfigureAwait(false); }
            catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Earlier letter could not be read from its folder: " + ex.GetType().Name); }
        }
        var shared = earlier.Source == EarlierLetterSource.SharedCopy ? earlier.Path : sharedCopy;
        if (bytes is null && !string.IsNullOrWhiteSpace(shared))
        {
            try { bytes = await LeaOutputPaths.RunWithTimeoutAsync(() => SharedLetterCopy.ReadAsync(store, shared, ct), LeaPublisher.UploadTimeout, "Shared letter copy read", ct).ConfigureAwait(false); }
            catch (Exception ex) when (ex is not OperationCanceledException) { LeaLog.Write("Shared letter copy could not be read: " + ex.GetType().Name); }
        }
        if (bytes is null || bytes.Length == 0) throw new IOException(NotReadableText);

        if (earlier.Source == EarlierLetterSource.SharedCopy) return (bytes, forNew);
        var dir = Path.GetDirectoryName(earlier.Path) ?? "";
        var local = LeaOutputPaths.LocalDirectory;
        if (dir.Length > 0 && await LeaOutputPaths.TryEnsureDirectoryAsync(dir, wait, ct).ConfigureAwait(false))
        {
            // In place. A letter kept in AppData still goes to the LEA folder later (queued) when that is somewhere else.
            var wanted = LeaOutputPaths.ConfiguredOrDefault(settings.LeaOutputPath);
            var queued = LeaOutputPaths.SamePath(dir, local) && !LeaOutputPaths.SamePath(wanted, local) && !settings.OfflineTestMode;
            return (bytes, new LeaOutputResolution(dir, queued, ""));
        }
        await LeaOutputPaths.EnsureDirectoryAsync(local, wait, ct).ConfigureAwait(false);
        return (bytes, new LeaOutputResolution(local, true, LeaOutputPaths.FallbackText(dir, local)));
    }
}
