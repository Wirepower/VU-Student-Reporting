using System.Globalization;
using System.IO.Compression;
using System.Text;
using PdfSharp.Pdf;
using PdfSharp.Pdf.Advanced;
using PdfSharp.Pdf.IO;

namespace VUSR.SharePoint.Core;

/// <summary>6.0.0 EHA-73: a rectangle in PDF points (lower left origin), as single precision values so the layout maths match the letters made before 6.0.0.</summary>
internal readonly record struct LeaRect(float Left, float Bottom, float Right, float Top)
{
    public float Width => Right - Left;
    public float Height => Top - Bottom;
}

/// <summary>6.0.0 EHA-73: the PDFsharp (MIT) engine behind the Authority to Sit letter. It fills the LEA template's text fields, flattens the form,
/// and stamps images and text, drawing every field, stamp and signature at the same place and size as the iTextSharp build did, so a letter made
/// with 6.0.0 looks the same as one made before. Only free open source code is used.</summary>
internal static class LeaPdfCore
{
    /// <summary>Numbers in content streams: two decimals (five below 1), trailing zeros dropped.</summary>
    public static string Num(double d)
    {
        if (Math.Abs(d) < 1.5E-05) return "0";
        var neg = d < 0; if (neg) d = -d;
        string s;
        if (d < 1.0)
        {
            d += 5E-06;
            if (d >= 1.0) return neg ? "-1" : "1";
            var n = (int)(d * 100000.0);
            s = ("0." + n.ToString("D5", CultureInfo.InvariantCulture)).TrimEnd('0');
        }
        else if (d <= 32767.0)
        {
            var n = (int)((d + 0.005) * 100.0);
            int whole = n / 100, frac = n % 100;
            s = whole.ToString(CultureInfo.InvariantCulture) + (frac == 0 ? "" : frac % 10 == 0 ? "." + (frac / 10).ToString(CultureInfo.InvariantCulture) : "." + frac.ToString("D2", CultureInfo.InvariantCulture));
        }
        else s = ((long)(d + 0.5)).ToString(CultureInfo.InvariantCulture);
        return neg ? "-" + s : s;
    }

    public static PdfDocument Open(byte[] bytes) => PdfReader.Open(new MemoryStream(bytes), PdfDocumentOpenMode.Modify);

    public static byte[] Save(PdfDocument doc)
    {
        using var ms = new MemoryStream();
        doc.Save(ms, false);
        return ms.ToArray();
    }

    static PdfDictionary? Deref(PdfItem? i) => i switch { PdfReference r => r.Value as PdfDictionary, PdfDictionary d => d, _ => null };
    static PdfArray? DerefArray(PdfItem? i) => i switch { PdfReference r => r.Value as PdfArray, PdfArray a => a, _ => null };
    static float F(PdfItem? i) => i switch
    {
        PdfReal r => (float)r.Value, PdfInteger n => n.Value, PdfLongInteger l => l.Value,
        PdfReference { Value: PdfRealObject rr } => (float)rr.Value, PdfReference { Value: PdfIntegerObject ni } => ni.Value, _ => 0f,
    };

    /// <summary>One widget of a form field.</summary>
    public sealed record Widget(string Name, int Page, LeaRect Rect, PdfDictionary Dict, PdfDictionary Merged);

    /// <summary>The form's widgets in form order (the AcroForm Fields tree), by full field name.</summary>
    public static List<Widget> Widgets(PdfDocument doc)
    {
        var list = new List<Widget>();
        var form = Deref(doc.Internals.Catalog.Elements["/AcroForm"]);
        var pages = new Dictionary<PdfDictionary, int>(ReferenceEqualityComparer.Instance);
        for (var i = 0; i < doc.Pages.Count; i++) pages[doc.Pages[i]] = i + 1;
        void Walk(PdfItem? item, string prefix, PdfDictionary? parent)
        {
            if (Deref(item) is not { } d) return;
            var t = d.Elements["/T"] is PdfString s ? s.Value : null;
            var name = t is null ? prefix : prefix.Length == 0 ? t : prefix + "." + t;
            if (DerefArray(d.Elements["/Kids"]) is { } kids && kids.Elements.Count > 0) { foreach (var k in kids.Elements) Walk(k, name, d); return; }
            var page = Deref(d.Elements["/P"]) is { } p && pages.TryGetValue(p, out var pn) ? pn : PageOf(doc, d);
            if (DerefArray(d.Elements["/Rect"]) is not { } r || r.Elements.Count < 4) return;
            float x1 = F(r.Elements[0]), y1 = F(r.Elements[1]), x2 = F(r.Elements[2]), y2 = F(r.Elements[3]);
            list.Add(new Widget(name, page, new LeaRect(Math.Min(x1, x2), Math.Min(y1, y2), Math.Max(x1, x2), Math.Max(y1, y2)), d, t is null && parent is not null ? parent : d));
        }
        if (DerefArray(form?.Elements["/Fields"]) is { } fields) foreach (var f in fields.Elements) Walk(f, "", null);
        return list;
    }

    static int PageOf(PdfDocument doc, PdfDictionary widget)
    {
        for (var i = 0; i < doc.Pages.Count; i++)
            if (DerefArray(doc.Pages[i].Elements["/Annots"]) is { } a && a.Elements.Any(x => ReferenceEquals(Deref(x), widget))) return i + 1;
        return 1;
    }

    static T? Inherited<T>(Widget w, string key) where T : PdfItem
    {
        for (var d = w.Dict; d is not null; d = Deref(d.Elements["/Parent"]))
            if (d.Elements[key] is { } v) return (v is PdfReference r ? r.Value : v) as T;
        return null;
    }

    static int Int(PdfItem? i) => i switch { PdfInteger n => n.Value, PdfReference { Value: PdfIntegerObject r } => r.Value, _ => 0 };

    // ---- text field appearances (single line, auto size, left aligned, as the old flatten drew them) ----

    const float Ascender = 718f, Descender = -207f, BBoxLly = -225f, BBoxUrx = 1000f;

    /// <summary>Codes and widths for one line of field text in the template's Helv font. Characters the font cannot show are left out.</summary>
    static (byte[] Bytes, float[] Widths) Encode(string text, IReadOnlyDictionary<int, (byte Code, int Width)> table)
    {
        var bytes = new List<byte>(); var widths = new List<float>();
        foreach (var ch in text)
        {
            if (table.TryGetValue(ch, out var e)) { bytes.Add(e.Code); widths.Add(e.Width * 0.001f * 1f); }
            else widths.Add(0f);
        }
        return (bytes.ToArray(), widths.ToArray());
    }

    /// <summary>The width of the text at 1 point, worked out a character at a time from a 20000 point line, as the old layout did.</summary>
    static float WidthAt1(float[] widths)
    {
        var left = 20000f;
        foreach (var w in widths) { left -= w; }
        return 20000f - left;
    }

    public static string Escape(byte[] b)
    {
        var sb = new StringBuilder(b.Length + 8);
        foreach (var c in b)
            switch (c)
            {
                case (byte)'\n': sb.Append("\\n"); break;
                case (byte)'\r': sb.Append("\\r"); break;
                case (byte)'\t': sb.Append("\\t"); break;
                case 8: sb.Append("\\b"); break;
                case 12: sb.Append("\\f"); break;
                case (byte)'(': case (byte)')': case (byte)'\\': sb.Append('\\').Append((char)c); break;
                default: sb.Append((char)c); break;
            }
        return sb.ToString();
    }

    /// <summary>The appearance stream of a one-line text field set to <paramref name="value"/> (font size 0 in the template, so the size fits the box).</summary>
    public static string TextAppearance(string value, LeaRect box)
    {
        var text = value.Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ');
        if (value.Length == 0) return "q Q /Tx BMC EMC ";
        float height = box.Height, width = box.Width;
        float num2 = height - 0f * 2f - 0f;
        const float num4 = 1f, num5 = 0f;
        var (bytes, widths) = Encode(text, LeaFontTables.FieldHelv);
        float byHeight = num2 / (BBoxUrx * 1f / 1000f - BBoxLly * 1f / 1000f);
        float w1 = WidthAt1(widths);
        float size = w1 != 0f ? Math.Min(byHeight, (width - 0f - 4f * num4) / w1) : byHeight;
        if (size < 4f) size = 4f;
        float ascent = Ascender * size / 1000f, descent = Descender * size / 1000f;
        float y = num5 + (height - 2f * num5 - ascent) / 2f;
        if (y < num5) y = num5;
        if (y - num5 < -descent) y = Math.Min(-descent + num5, Math.Max(y, height - num5 - ascent));
        float x = 0f + 2f * num4;
        return $"q Q /Tx BMC q {Num(num5)} {Num(num5)} {Num(width - 2f * num5)} {Num(height - 2f * num5)} re W n q BT 1 0 0 1 {Num(x)} {Num(y - 0f)} Tm /Helv {Num(size)} Tf 0 g ({Escape(bytes)})Tj 0 g ET Q Q EMC ";
    }

    public static byte[] Flate(byte[] data)
    {
        using var ms = new MemoryStream();
        using (var z = new ZLibStream(ms, CompressionLevel.Optimal, leaveOpen: true)) z.Write(data);
        return ms.ToArray();
    }

    static PdfDictionary Stream(PdfDocument doc, byte[] data, bool compress = true)
    {
        var d = new PdfDictionary(doc);
        if (compress) { d.CreateStream(Flate(data)); d.Elements.SetName("/Filter", "/FlateDecode"); }
        else d.CreateStream(data);
        doc.Internals.AddObject(d);
        return d;
    }

    static PdfDictionary Sub(PdfDocument doc, PdfDictionary owner, string key)
    {
        if (Deref(owner.Elements[key]) is { } d) return d;
        d = new PdfDictionary(doc); owner.Elements[key] = d; return d;
    }

    /// <summary>The page's resources dictionary (inherited resources are copied onto the page first).</summary>
    static PdfDictionary Resources(PdfDocument doc, PdfPage page)
    {
        if (Deref(page.Elements["/Resources"]) is { } r) return r;
        for (var p = Deref(page.Elements["/Parent"]); p is not null; p = Deref(p.Elements["/Parent"]))
            if (Deref(p.Elements["/Resources"]) is { } inh) { var copy = (PdfDictionary)inh.Clone(); page.Elements["/Resources"] = copy; return copy; }
        var n = new PdfDictionary(doc); page.Elements["/Resources"] = n; return n;
    }

    static string AddResource(PdfDocument doc, PdfPage page, string type, PdfDictionary obj, string prefix)
    {
        var res = Sub(doc, Resources(doc, page), type);
        var i = 0; string name;
        do name = "/" + prefix + i++; while (res.Elements.ContainsKey(name));
        res.Elements[name] = obj.Reference!;
        return name;
    }

    /// <summary>Wraps the page's existing content in q and Q so the overlay is drawn in the page's default space, then appends the overlay.</summary>
    public static void Overlay(PdfDocument doc, PdfPage page, string content)
    {
        var contents = page.Elements["/Contents"];
        var arr = new PdfArray(doc);
        var pre = Stream(doc, Encoding.Latin1.GetBytes("q\n"), compress: false);
        arr.Elements.Add(pre.Reference!);
        if (DerefArray(contents) is { } existing) foreach (var e in existing.Elements) arr.Elements.Add(e);
        else if (contents is not null) arr.Elements.Add(contents);
        var post = Stream(doc, Encoding.Latin1.GetBytes(" Q\n" + content));
        arr.Elements.Add(post.Reference!);
        page.Elements["/Contents"] = arr;
    }

    /// <summary>Sets text field values and flattens every printable widget into the page content, at the widget's lower left corner. A field
    /// that was set gets a new appearance. Any other field keeps its own (so the stamp boxes keep their grey border). The form is then emptied.</summary>
    public static void FillAndFlatten(PdfDocument doc, IReadOnlyDictionary<string, string> values)
    {
        var widgets = Widgets(doc);
        var form = Deref(doc.Internals.Catalog.Elements["/AcroForm"]);
        var helv = Deref(form?.Elements["/DR"])?.Elements is { } dre && Deref(dre["/Font"]) is { } fonts ? fonts.Elements["/Helv"] : null;
        var perPage = new Dictionary<int, StringBuilder>();
        foreach (var w in widgets)
        {
            var flags = Int(w.Dict.Elements["/F"]);
            if ((flags & 4) == 0 || (flags & 2) != 0) continue;
            PdfDictionary? xo = null;
            if (values.TryGetValue(w.Name, out var v) && Inherited<PdfName>(w, "/FT")?.Value == "/Tx")
            {
                var app = TextAppearance(v ?? "", w.Rect);
                xo = Stream(doc, Encoding.Latin1.GetBytes(app));
                xo.Elements.SetName("/Type", "/XObject"); xo.Elements.SetName("/Subtype", "/Form");
                var res = new PdfDictionary(doc);
                if (helv is not null) { var f = new PdfDictionary(doc); f.Elements["/Helv"] = helv; res.Elements["/Font"] = f; }
                xo.Elements["/Resources"] = res;
                xo.Elements["/BBox"] = new PdfLiteral($"[0 0 {Num(w.Rect.Width)} {Num(w.Rect.Height)}]");
                xo.Elements.SetInteger("/FormType", 1);
                xo.Elements["/Matrix"] = new PdfLiteral("[1 0 0 1 0 0]");
            }
            else if (Deref(w.Dict.Elements["/AP"]) is { } ap)
            {
                var n = ap.Elements["/N"];
                var nd = Deref(n);
                if (nd is not null && nd.Stream is null && w.Dict.Elements["/AS"] is PdfName state) nd = Deref(nd.Elements[state.Value]);
                if (nd?.Stream is not null) xo = nd;
            }
            if (xo is null) continue;
            var page = doc.Pages[w.Page - 1];
            var name = AddResource(doc, page, "/XObject", xo, "Xi");
            if (!perPage.TryGetValue(w.Page, out var sb)) perPage[w.Page] = sb = new StringBuilder();
            sb.Append($"q 1 0 0 1 {Num(w.Rect.Left)} {Num(w.Rect.Bottom)} cm {name} Do Q\n");
        }
        // take the widgets off the pages and empty the form, as a flattened form is
        var all = new HashSet<PdfDictionary>(widgets.Select(w => w.Dict), ReferenceEqualityComparer.Instance);
        foreach (var page in doc.Pages)
        {
            if (DerefArray(page.Elements["/Annots"]) is not { } annots) continue;
            for (var i = annots.Elements.Count - 1; i >= 0; i--) if (Deref(annots.Elements[i]) is { } a && all.Contains(a)) annots.Elements.RemoveAt(i);
            if (annots.Elements.Count == 0) page.Elements.Remove("/Annots");
        }
        if (form is not null)
        {
            var da = form.Elements["/DA"];
            form.Elements.Clear();
            if (da is not null) form.Elements["/DA"] = da;
            form.Elements["/Fields"] = new PdfArray(doc);
        }
        foreach (var (p, sb) in perPage) Overlay(doc, doc.Pages[p - 1], sb.ToString());
    }

    /// <summary>The template positions of a field (page and rectangle), or none.</summary>
    public static List<(int Page, LeaRect Rect)> Positions(List<Widget> widgets, string name) =>
        widgets.Where(w => w.Name == name).Select(w => (w.Page, w.Rect)).Take(1).ToList();

    /// <summary>Draws an image scaled to fit each rectangle (keeping its shape) and centred in it.</summary>
    public static string ImageOps(PdfDocument doc, PdfPage page, LeaImage img, IEnumerable<LeaRect> rects)
    {
        var sb = new StringBuilder();
        string? name = null;
        foreach (var r in rects)
        {
            name ??= AddResource(doc, page, "/XObject", img.XObject(doc), "Xi");
            float px = r.Width * 100f / img.Width, py = r.Height * 100f / img.Height;
            var p = px < py ? px : py;
            float w = img.Width * p / 100f, h = img.Height * p / 100f;
            float x = r.Left + (r.Width - w) / 2f, y = r.Bottom + (r.Height - h) / 2f;
            sb.Append($"q {Num(w)} 0 0 {Num(h)} {Num(x)} {Num(y)} cm {name} Do Q\n");
        }
        return sb.ToString();
    }

    /// <summary>6.0.0 (13 Dec 2026, fix 2): rewrites a text field that an earlier letter flattened. FillAndFlatten drew each set field as its own form XObject at the
    /// field's lower left corner ("1 0 0 1 left bottom cm /XiN Do"). The XObject drawn at this rectangle is given the new appearance, so the old text is gone from the
    /// page (not just covered). False when no such XObject is on the page (a letter made some other way).</summary>
    public static bool ReplaceFlattenedText(PdfDocument doc, PdfPage page, LeaRect rect, string value)
    {
        var xos = Deref(page.Elements["/Resources"]) is { } res ? Deref(res.Elements["/XObject"]) : null;
        if (xos is null) return false;
        var parts = new List<PdfDictionary>();
        var contents = page.Elements["/Contents"];
        if (DerefArray(contents) is { } arr) { foreach (var e in arr.Elements) if (Deref(e) is { Stream: not null } d) parts.Add(d); }
        else if (Deref(contents) is { Stream: not null } one) parts.Add(one);
        var pattern = new System.Text.RegularExpressions.Regex(@"1 0 0 1 (-?[0-9.]+) (-?[0-9.]+) cm (/[A-Za-z0-9_]+) Do");
        foreach (var part in parts)
        {
            var text = Encoding.Latin1.GetString(part.Stream!.UnfilteredValue);
            foreach (System.Text.RegularExpressions.Match m in pattern.Matches(text))
            {
                if (!double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var x) || !double.TryParse(m.Groups[2].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var y)) continue;
                if (Math.Abs(x - rect.Left) > 0.06 || Math.Abs(y - rect.Bottom) > 0.06) continue;
                if (Deref(xos.Elements[m.Groups[3].Value]) is not { Stream: not null } xo) continue;
                var data = Flate(Encoding.Latin1.GetBytes(TextAppearance(value, rect)));
                xo.Stream!.Value = data;
                xo.Elements.SetName("/Filter", "/FlateDecode"); xo.Elements.Remove("/DecodeParms");
                var font = new PdfDictionary(doc);
                font.Elements.SetName("/Type", "/Font"); font.Elements.SetName("/Subtype", "/Type1");
                font.Elements.SetName("/BaseFont", "/Helvetica"); font.Elements.SetName("/Encoding", "/WinAnsiEncoding");
                doc.Internals.AddObject(font);
                var fonts = new PdfDictionary(doc); fonts.Elements["/Helv"] = font.Reference!;
                var r = new PdfDictionary(doc); r.Elements["/Font"] = fonts;
                xo.Elements["/Resources"] = r;
                return true;
            }
        }
        return false;
    }

    /// <summary>Helvetica (not embedded, WinAnsi), for text drawn straight onto a page.</summary>
    public static string HelveticaResource(PdfDocument doc, PdfPage page)
    {
        var f = new PdfDictionary(doc);
        f.Elements.SetName("/Type", "/Font"); f.Elements.SetName("/Subtype", "/Type1");
        f.Elements.SetName("/BaseFont", "/Helvetica"); f.Elements.SetName("/Encoding", "/WinAnsiEncoding");
        doc.Internals.AddObject(f);
        return AddResource(doc, page, "/Font", f, "Xi");
    }

    public static string TextOps(string font, float size, IEnumerable<LeaRect> rects, string text)
    {
        var (bytes, _) = Encode(text, LeaFontTables.WinAnsiHelv);
        var sb = new StringBuilder();
        foreach (var r in rects)
            sb.Append($"BT\n{font} {Num(size)} Tf\n1 0 0 1 {Num(r.Left + 2f)} {Num(r.Bottom + Math.Max(1f, (r.Height - size) / 2f))} Tm\n({Escape(bytes)})Tj\nET\n");
        return sb.ToString();
    }
}
