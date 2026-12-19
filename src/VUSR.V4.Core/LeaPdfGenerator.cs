using System.Globalization;
using System.Reflection;

namespace VUSR.SharePoint.Core;

public sealed class LeaPdfRequest
{
    public required string FullName { get; init; }
    public required string Address { get; init; }
    public required string Email { get; init; }
    public required string Telephone { get; init; }
    public required string Epsilon { get; init; }
    public required string TeacherName { get; init; }
    public bool SafeAssessment { get; init; }
    public bool LicensedAssessment { get; init; }
    public DateTime Date { get; init; } = DateTime.Today;
    public required string OutputDirectory { get; init; }
    public required string FileName { get; init; }
    public string? SignatureImagePath { get; init; }
    /// <summary>3.0.0 J: the signer's saved signature image, used when no file was browsed to.</summary>
    public byte[]? SignatureImage { get; init; }
    public bool OpenGeneratedPdf { get; init; }
    public bool OpenArchiveFolder { get; init; }
}

/// <summary>Fills the embedded LEATemplate.pdf the same way v3.2 StudentUnits.PopulatePdfWithParameters does.</summary>
public static class LeaPdfGenerator
{
    public const string TemplateResourceName = "VUSR.SharePoint.Core.Assets.LEATemplate.pdf";
    public const string StampResourceName = "VUSR.SharePoint.Core.Assets.VUStamp.png";

    public static Task<string> FillAsync(LeaPdfRequest request, TimeSpan? timeout = null, CancellationToken cancellationToken = default)
    {
        return LeaOutputPaths.RunWithTimeoutAsync(
            () => Fill(request),
            timeout ?? LeaOutputPaths.FillTimeout,
            "LEA PDF generation",
            cancellationToken);
    }

    public static string Fill(LeaPdfRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (string.IsNullOrWhiteSpace(request.SignatureImagePath) && request.SignatureImage is { Length: > 0 } saved)
        {
            var temp = Path.Combine(Path.GetTempPath(), "vusr-signature-" + Guid.NewGuid().ToString("N") + ".png");
            File.WriteAllBytes(temp, saved);
            try { return FillCore(new LeaPdfRequest { FullName = request.FullName, Address = request.Address, Email = request.Email, Telephone = request.Telephone,
                Epsilon = request.Epsilon, TeacherName = request.TeacherName, SafeAssessment = request.SafeAssessment, LicensedAssessment = request.LicensedAssessment,
                Date = request.Date, OutputDirectory = request.OutputDirectory, FileName = request.FileName, SignatureImagePath = temp,
                OpenGeneratedPdf = request.OpenGeneratedPdf, OpenArchiveFolder = request.OpenArchiveFolder }); }
            finally { try { File.Delete(temp); } catch { /* ignore */ } }
        }
        return FillCore(request);
    }

    static string FillCore(LeaPdfRequest request)
    {
        if (string.IsNullOrWhiteSpace(request.OutputDirectory))
            throw new InvalidOperationException("Set the LEA output path in Settings before generating an Authority to Sit form.");

        Directory.CreateDirectory(request.OutputDirectory);
        var archive = Path.Combine(request.OutputDirectory, "ARCHIVE");
        Directory.CreateDirectory(archive);

        var outputPath = Path.Combine(request.OutputDirectory, request.FileName);
        var templateBytes = ReadResource(TemplateResourceName);

        // 6.0.0 EHA-73: PDFsharp in place of iTextSharp. The same fields are set, the form is flattened, then the stamp and signature are
        // drawn at the template positions, so the letter looks the same as before.
        var values = new Dictionary<string, string>
        {
            ["FullName"] = request.FullName ?? "", ["Address"] = request.Address ?? "", ["Email"] = request.Email ?? "",
            ["Telephone"] = request.Telephone ?? "", ["Epsilon"] = request.Epsilon ?? "",
        };
        var dateText = request.Date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
        if (request.SafeAssessment)
        {
            values["TeacherName"] = request.TeacherName ?? ""; values["Date"] = dateText;
            values["TeacherName2"] = ""; values["Date2"] = "";
        }
        if (request.LicensedAssessment) { values["TeacherName2"] = request.TeacherName ?? ""; values["Date2"] = dateText; }

        using var doc = LeaPdfCore.Open(templateBytes);
        var widgets = LeaPdfCore.Widgets(doc);
        var stampPositions = new List<(int Page, LeaRect Rect)>();
        var signature1 = new List<(int Page, LeaRect Rect)>();
        var signature2 = new List<(int Page, LeaRect Rect)>();
        if (request.SafeAssessment) CollectStampPosition(widgets, "Stamp1", stampPositions);
        if (request.LicensedAssessment) CollectStampPosition(widgets, "Stamp2", stampPositions);
        if (request.SafeAssessment) CollectFieldPosition(widgets, "Signature", signature1);
        if (request.LicensedAssessment) CollectFieldPosition(widgets, "Signature_2", signature2);
        LeaPdfCore.FillAndFlatten(doc, values);

        var ops = new Dictionary<int, System.Text.StringBuilder>();
        AddImageToPositions(doc, LeaImage.FromBytes(ReadResource(StampResourceName)), stampPositions, ops);
        if (!string.IsNullOrWhiteSpace(request.SignatureImagePath) && File.Exists(request.SignatureImagePath))
        {
            var sig = LeaImage.FromFile(request.SignatureImagePath);
            AddImageToPositions(doc, sig, signature1, ops);
            AddImageToPositions(doc, sig, signature2, ops);
        }
        foreach (var (page, sb) in ops) LeaPdfCore.Overlay(doc, doc.Pages[page - 1], sb.ToString());
        File.WriteAllBytes(outputPath, LeaPdfCore.Save(doc));

        // v3.2 opens the ARCHIVE folder; it does not copy the generated PDF there.
        Directory.CreateDirectory(archive);
        return outputPath;
    }

    public static string SuggestedFileName(string studentId, string givenName, string familyName, DateTime? date = null)
    {
        var day = (date ?? DateTime.Today).ToString("ddMMyyyy", CultureInfo.InvariantCulture);
        var safe = string.Join("_", new[] { studentId, givenName, familyName, day }.Select(SanitizeFilePart));
        return safe + ".pdf";
    }

    private static string SanitizeFilePart(string? value)
    {
        var text = string.IsNullOrWhiteSpace(value) ? "" : value.Trim();
        // Always strip Windows-invalid name characters as well as the local OS set,
        // so a letter generated anywhere can be copied onto the shared LEA folder.
        var invalid = new HashSet<char>(Path.GetInvalidFileNameChars());
        foreach (var c in new[] { '<', '>', ':', '"', '/', '\\', '|', '?', '*' })
            invalid.Add(c);
        var chars = text.ToCharArray();
        for (var i = 0; i < chars.Length; i++)
        {
            if (invalid.Contains(chars[i]) || char.IsControl(chars[i]))
                chars[i] = '_';
        }
        return new string(chars);
    }

    internal static byte[] ReadResource(string name)
    {
        var assembly = typeof(LeaPdfGenerator).Assembly;
        using var stream = assembly.GetManifestResourceStream(name)
            ?? throw new InvalidOperationException("The built-in LEA template or stamp was not found (" + name + ").");
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private static string NormalizeFieldKey(string key) =>
        string.IsNullOrEmpty(key) ? "" : key.Replace(" ", "").Replace("_", "").Replace("-", "").ToLowerInvariant();

    private static bool FieldKeyLikelyMatchesStamp(string key, int oneOrTwo)
    {
        var t = NormalizeFieldKey(key);
        if (t.Length == 0 || !t.Contains("stamp", StringComparison.Ordinal)) return false;
        if (oneOrTwo == 1)
        {
            if (t == "stampl") return true;
            return t.Contains("stamp1", StringComparison.Ordinal) ||
                   (t.Length >= 6 && t.StartsWith("stamp", StringComparison.Ordinal) && t.Contains('1') && !t.Contains('2'));
        }
        return t.Contains("stamp2", StringComparison.Ordinal) ||
               (t.Length >= 6 && t.StartsWith("stamp", StringComparison.Ordinal) && t.Contains('2') && !t.Contains('1'));
    }

    internal static void CollectStampPosition(List<LeaPdfCore.Widget> form, string fieldName, List<(int, LeaRect)> dest)
    {
        var tryNames = string.Equals(fieldName, "Stamp1", StringComparison.OrdinalIgnoreCase)
            ? new[] { "Stamp1", "Stamp 1", "Stampl", "STAMP1", "stampl", "Stampl1" }
            : new[] { "Stamp2", "Stamp 2", "Stampl2", "STAMP2" };
        foreach (var tryName in tryNames)
        {
            if (TryAddPosition(form, tryName, dest)) return;
        }
        if (TryAddPosition(form, fieldName, dest)) return;
        var wantOne = string.Equals(fieldName, "Stamp1", StringComparison.OrdinalIgnoreCase) ? 1 : 2;
        foreach (var key in form.Select(w => w.Name).Distinct())
        {
            if (FieldKeyLikelyMatchesStamp(key, wantOne) && TryAddPosition(form, key, dest)) return;
        }
    }

    internal static void CollectFieldPosition(List<LeaPdfCore.Widget> form, string fieldName, List<(int, LeaRect)> dest)
    {
        if (TryAddPosition(form, fieldName, dest)) return;
        foreach (var key in form.Select(w => w.Name).Distinct())
        {
            if (key.IndexOf(fieldName, StringComparison.OrdinalIgnoreCase) >= 0 && TryAddPosition(form, key, dest))
                return;
        }
    }

    private static bool TryAddPosition(List<LeaPdfCore.Widget> form, string name, List<(int, LeaRect)> dest)
    {
        var positions = LeaPdfCore.Positions(form, name);
        if (positions.Count == 0) return false;
        dest.Add(positions[0]);
        return true;
    }

    internal static void AddImageToPositions(PdfSharp.Pdf.PdfDocument doc, LeaImage img, List<(int Page, LeaRect Rect)> positions, Dictionary<int, System.Text.StringBuilder> ops)
    {
        foreach (var group in positions.GroupBy(p => p.Page))
        {
            if (!ops.TryGetValue(group.Key, out var sb)) ops[group.Key] = sb = new System.Text.StringBuilder();
            sb.Append(LeaPdfCore.ImageOps(doc, doc.Pages[group.Key - 1], img, group.Select(g => g.Rect)));
        }
    }
}
