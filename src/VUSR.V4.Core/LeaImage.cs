using System.IO.Compression;
using PdfSharp.Pdf;

namespace VUSR.SharePoint.Core;

/// <summary>6.0.0 EHA-73: a PNG, JPEG, GIF or BMP image (the VU stamp or a signature) ready to be drawn on the Authority to Sit letter. Each format
/// is written the way the old letters wrote it (the same colour space, gamma, palette and transparency), so stamps and signatures look the same.</summary>
internal sealed class LeaImage
{
    public int Width { get; private init; }
    public int Height { get; private init; }
    readonly Func<PdfDocument, PdfDictionary> _make;
    PdfDictionary? _made;
    LeaImage(int w, int h, Func<PdfDocument, PdfDictionary> make) { Width = w; Height = h; _make = make; }

    public PdfDictionary XObject(PdfDocument doc) => _made ??= _make(doc);

    public static LeaImage FromFile(string path) => FromBytes(File.ReadAllBytes(path));

    public static LeaImage FromBytes(byte[] b)
    {
        if (b.Length > 8 && b[0] == 0x89 && b[1] == 'P' && b[2] == 'N' && b[3] == 'G') return Png(b);
        if (b.Length > 3 && b[0] == 0xFF && b[1] == 0xD8) return Jpeg(b);
        if (b.Length > 6 && b[0] == 'G' && b[1] == 'I' && b[2] == 'F' && b[3] == '8') return Gif(b);
        if (b.Length > 26 && b[0] == 'B' && b[1] == 'M') return Bmp(b);
        throw new InvalidOperationException("The signature or stamp image must be a PNG, JPG, GIF or BMP file.");
    }

    // ---------------- PDF objects ----------------

    static PdfDictionary ImageDict(PdfDocument doc, int w, int h, int bpc, PdfItem colorSpace, byte[] data, bool deflate = true)
    {
        var d = new PdfDictionary(doc);
        d.Elements.SetName("/Type", "/XObject"); d.Elements.SetName("/Subtype", "/Image");
        d.Elements.SetInteger("/Width", w); d.Elements.SetInteger("/Height", h);
        d.Elements["/ColorSpace"] = colorSpace;
        d.Elements.SetInteger("/BitsPerComponent", bpc);
        if (deflate) { d.CreateStream(LeaPdfCore.Flate(data)); d.Elements.SetName("/Filter", "/FlateDecode"); }
        else d.CreateStream(data);
        doc.Internals.AddObject(d);
        return d;
    }

    static PdfDictionary SoftMask(PdfDocument doc, int w, int h, byte[] alpha) => ImageDict(doc, w, h, 8, new PdfName("/DeviceGray"), alpha);

    static PdfDictionary StencilMask(PdfDocument doc, int w, int h, byte[] bits)
    {
        var d = new PdfDictionary(doc);
        d.Elements.SetName("/Type", "/XObject"); d.Elements.SetName("/Subtype", "/Image");
        d.Elements.SetInteger("/Width", w); d.Elements.SetInteger("/Height", h);
        d.Elements.SetBoolean("/ImageMask", true);
        d.Elements.SetInteger("/BitsPerComponent", 1);
        d.CreateStream(LeaPdfCore.Flate(bits)); d.Elements.SetName("/Filter", "/FlateDecode");
        doc.Internals.AddObject(d);
        return d;
    }

    static PdfLiteral Indexed(string baseSpace, byte[] palette) =>
        new($"[/Indexed {baseSpace} {palette.Length / 3 - 1} <{Convert.ToHexString(palette)}>]");

    static PdfLiteral Lit(string s) => new(s);

    // ---------------- PNG ----------------

    sealed class PngInfo
    {
        public int W, H, Depth, Type, Interlace;
        public byte[]? Plte, Trns, Icc;
        public float Gamma = 1f; public bool Chrm; public string? Intent;
        public float xW, yW, xR, yR, xG, yG, xB, yB;
        public int TransGray = -1, TransG = -1, TransB = -1;
        public string? ColourKey;
        public MemoryStream Idat = new();
    }

    static int I32(byte[] b, int o) => (b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3];
    static int U16(byte[] b, int o) => (b[o] << 8) | b[o + 1];

    static void Srgb(PngInfo p) { p.xW = 0.3127f; p.yW = 0.329f; p.xR = 0.64f; p.yR = 0.33f; p.xG = 0.3f; p.yG = 0.6f; p.xB = 0.15f; p.yB = 0.06f; p.Chrm = true; }

    static PngInfo ReadPng(byte[] b)
    {
        var p = new PngInfo(); var o = 8;
        while (o + 8 <= b.Length)
        {
            var len = I32(b, o); var type = System.Text.Encoding.ASCII.GetString(b, o + 4, 4); var d = o + 8;
            if (len < 0 || d + len > b.Length) throw new InvalidOperationException("The PNG image is damaged.");
            switch (type)
            {
                case "IHDR": p.W = I32(b, d); p.H = I32(b, d + 4); p.Depth = b[d + 8]; p.Type = b[d + 9]; p.Interlace = b[d + 12]; break;
                case "IDAT": p.Idat.Write(b, d, len); break;
                case "PLTE": if (p.Type == 3) p.Plte = b[d..(d + len)]; break;
                case "tRNS":
                    if (p.Type == 0 && len >= 2) { var g = U16(b, d); if (p.Depth == 16) p.TransGray = g; else p.ColourKey = $"[{g} {g}]"; }
                    else if (p.Type == 2 && len >= 6) { int r = U16(b, d), g = U16(b, d + 2), bl = U16(b, d + 4); if (p.Depth == 16) { p.TransGray = r; p.TransG = g; p.TransB = bl; } else p.ColourKey = $"[{r} {r} {g} {g} {bl} {bl}]"; }
                    else if (p.Type == 3 && len > 0) p.Trns = b[d..(d + len)];
                    break;
                case "cHRM":
                    p.xW = I32(b, d) / 100000f; p.yW = I32(b, d + 4) / 100000f; p.xR = I32(b, d + 8) / 100000f; p.yR = I32(b, d + 12) / 100000f;
                    p.xG = I32(b, d + 16) / 100000f; p.yG = I32(b, d + 20) / 100000f; p.xB = I32(b, d + 24) / 100000f; p.yB = I32(b, d + 28) / 100000f;
                    p.Chrm = new[] { p.xW, p.yW, p.xR, p.yR, p.xG, p.yG, p.xB, p.yB }.All(v => !(Math.Abs(v) < 0.0001f));
                    break;
                case "sRGB": p.Intent = b[d] switch { 0 => "/Perceptual", 1 => "/RelativeColorimetric", 2 => "/Saturation", 3 => "/AbsoluteColorimetric", _ => null }; p.Gamma = 2.2f; Srgb(p); break;
                case "gAMA": { var g = I32(b, d); if (g != 0) { p.Gamma = 100000f / g; if (!p.Chrm) Srgb(p); } break; }
                case "iCCP":
                    {
                        var z = Array.IndexOf(b, (byte)0, d, len);
                        if (z > 0) try { using var zs = new ZLibStream(new MemoryStream(b, z + 2, d + len - z - 2), CompressionMode.Decompress); using var ms = new MemoryStream(); zs.CopyTo(ms); p.Icc = ms.ToArray(); } catch { p.Icc = null; }
                        break;
                    }
            }
            if (type == "IEND") break;
            o = d + len + 4;
        }
        if (p.W <= 0 || p.H <= 0) throw new InvalidOperationException("The PNG image is damaged.");
        return p;
    }

    static string Fmt(float f) => LeaPdfCore.Num(f);

    static string PngSpace(PngInfo p, bool grey)
    {
        if (p.Icc is not null || (p.Gamma == 1f && !p.Chrm)) return grey ? "/DeviceGray" : "/DeviceRGB";
        if (grey) return p.Gamma == 1f ? "/DeviceGray" : $"[/CalGray <</Gamma {Fmt(p.Gamma)} /WhitePoint [1 1 1]>>]";
        var parts = new List<string>();
        if (p.Gamma != 1f) parts.Add($"/Gamma [{Fmt(p.Gamma)} {Fmt(p.Gamma)} {Fmt(p.Gamma)}]");
        var white = "[1 1 1]";
        if (p.Chrm)
        {
            float xW = p.xW, yW = p.yW, xR = p.xR, yR = p.yR, xG = p.xG, yG = p.yG, xB = p.xB, yB = p.yB;
            float z = yW * ((xG - xB) * yR - (xR - xB) * yG + (xR - xG) * yB);
            float YA = yR * ((xG - xB) * yW - (xW - xB) * yG + (xW - xG) * yB) / z;
            float XA = YA * xR / yR;
            float ZA = YA * ((1f - xR) / yR - 1f);
            float YB = -yG * ((xR - xB) * yW - (xW - xB) * yR + (xW - xR) * yB) / z;
            float XB = YB * xG / yG;
            float ZB = YB * ((1f - xG) / yG - 1f);
            float YC = yB * ((xR - xG) * yW - (xW - xG) * yW + (xW - xR) * yG) / z;
            float XC = YC * xB / yB;
            float ZC = YC * ((1f - xB) / yB - 1f);
            white = $"[{Fmt(XA + XB + XC)} 1 {Fmt(ZA + ZB + ZC)}]";
            parts.Add($"/Matrix [{Fmt(XA)} {Fmt(YA)} {Fmt(ZA)} {Fmt(XB)} {Fmt(YB)} {Fmt(ZB)} {Fmt(XC)} {Fmt(YC)} {Fmt(ZC)}]");
        }
        parts.Add("/WhitePoint " + white);
        return "[/CalRGB <<" + string.Join(" ", parts) + ">>]";
    }

    static byte[] Inflate(byte[] z)
    {
        using var zs = new ZLibStream(new MemoryStream(z), CompressionMode.Decompress);
        using var ms = new MemoryStream(); zs.CopyTo(ms); return ms.ToArray();
    }

    /// <summary>The PNG samples, unfiltered and de-interlaced, one int a sample (16-bit samples whole), row by row.</summary>
    static int[][] PngRows(PngInfo p, int bands)
    {
        var raw = Inflate(p.Idat.ToArray());
        var rows = new int[p.H][];
        for (var y = 0; y < p.H; y++) rows[y] = new int[p.W * bands];
        var bitsPerPixel = p.Depth * bands; var bpp = Math.Max(1, bitsPerPixel / 8);
        var pos = 0;
        void Pass(int x0, int y0, int dx, int dy, int pw, int ph)
        {
            if (pw == 0 || ph == 0) return;
            var stride = (pw * bitsPerPixel + 7) / 8;
            var prev = new byte[stride]; var cur = new byte[stride];
            for (var r = 0; r < ph; r++)
            {
                var filter = raw[pos++];
                Array.Copy(raw, pos, cur, 0, stride); pos += stride;
                for (var i = 0; i < stride; i++)
                {
                    int a = i >= bpp ? cur[i - bpp] : 0, up = prev[i], c = i >= bpp ? prev[i - bpp] : 0;
                    cur[i] = filter switch
                    {
                        1 => (byte)(cur[i] + a), 2 => (byte)(cur[i] + up), 3 => (byte)(cur[i] + (a + up) / 2),
                        4 => (byte)(cur[i] + Paeth(a, up, c)), _ => cur[i],
                    };
                }
                var y = y0 + r * dy;
                for (var i = 0; i < pw; i++)
                    for (var k = 0; k < bands; k++)
                        rows[y][(x0 + i * dx) * bands + k] = Sample(cur, i * bands + k, p.Depth);
                (prev, cur) = (cur, prev);
            }
        }
        if (p.Interlace != 1) Pass(0, 0, 1, 1, p.W, p.H);
        else
        {
            Pass(0, 0, 8, 8, (p.W + 7) / 8, (p.H + 7) / 8); Pass(4, 0, 8, 8, (p.W + 3) / 8, (p.H + 7) / 8);
            Pass(0, 4, 4, 8, (p.W + 3) / 4, (p.H + 3) / 8); Pass(2, 0, 4, 4, (p.W + 1) / 4, (p.H + 3) / 4);
            Pass(0, 2, 2, 4, (p.W + 1) / 2, (p.H + 1) / 4); Pass(1, 0, 2, 2, p.W / 2, (p.H + 1) / 2);
            Pass(0, 1, 1, 2, p.W, p.H / 2);
        }
        return rows;
    }

    static int Paeth(int a, int b, int c) { int p = a + b - c, pa = Math.Abs(p - a), pb = Math.Abs(p - b), pc = Math.Abs(p - c); return pa <= pb && pa <= pc ? a : pb <= pc ? b : c; }

    static int Sample(byte[] row, int index, int depth) => depth switch
    {
        8 => row[index],
        16 => (row[index * 2] << 8) | row[index * 2 + 1],
        _ => (row[index * depth / 8] >> (8 - depth - (index * depth % 8))) & ((1 << depth) - 1),
    };

    static byte[] Pack(int w, int h, int depth, Func<int, int, int> value)
    {
        var stride = (w * depth + 7) / 8; var o = new byte[stride * h];
        for (var y = 0; y < h; y++)
            for (var x = 0; x < w; x++)
            {
                var v = value(x, y);
                if (depth == 8) o[stride * y + x] = (byte)v;
                else o[stride * y + x / (8 / depth)] |= (byte)(v << (8 - depth * (x % (8 / depth)) - depth));
            }
        return o;
    }

    static LeaImage Png(byte[] b)
    {
        var p = ReadPng(b);
        int zeroCount = 0, zeroIndex = 0; var shades = false;
        if (p.Trns is not null)
            for (var i = 0; i < p.Trns.Length; i++)
            {
                var a = p.Trns[i];
                if (a == 0) { zeroCount++; zeroIndex = i; }
                if (a != 0 && a != 255) { shades = true; break; }
            }
        if ((p.Type & 4) != 0) shades = true;
        var bwMask = !shades && (zeroCount > 1 || p.TransGray >= 0);
        var key = p.ColourKey;
        if (!shades && !bwMask && zeroCount == 1) key = $"[{zeroIndex} {zeroIndex}]";
        var decode = p.Interlace == 1 || p.Depth == 16 || (p.Type & 4) != 0 || shades || bwMask;
        var inBands = p.Type switch { 2 => 3, 4 => 2, 6 => 4, _ => 1 };
        var colours = (p.Type & 4) != 0 ? inBands - 1 : inBands;
        var bpcOut = p.Depth == 16 ? 8 : p.Depth;
        var grey = (p.Type & 2) == 0;
        string space = p.Type == 3 && p.Plte is not null ? Indexed(PngSpace(p, grey: false), p.Plte).Value : PngSpace(p, grey);
        byte[]? icc = p.Icc;
        return new LeaImage(p.W, p.H, doc =>
        {
            PdfItem cs = icc is not null ? IccSpace(doc, icc, colours, p.Type == 3 ? space : null) : Lit(space);
            PdfDictionary img;
            int[][]? rows = decode ? PngRows(p, inBands) : null;
            var keepIdat = !decode || (p.Type == 3 && p.Interlace != 1);
            if (keepIdat)
            {
                img = ImageDict(doc, p.W, p.H, p.Depth, cs, p.Idat.ToArray(), deflate: false);
                img.Elements.SetName("/Filter", "/FlateDecode");
                img.Elements["/DecodeParms"] = Lit($"<</BitsPerComponent {p.Depth} /Predictor 15 /Columns {p.W} /Colors {(p.Type == 3 || grey ? 1 : 3)}>>");
            }
            else if (p.Type == 3)
                img = ImageDict(doc, p.W, p.H, p.Depth, cs, Pack(p.W, p.H, p.Depth, (x, y) => rows![y][x]));
            else
            {
                var data = new byte[p.W * p.H * colours * (bpcOut == 8 ? 1 : 0) + (bpcOut == 8 ? 0 : (p.W * colours * bpcOut + 7) / 8 * p.H)];
                if (bpcOut == 8)
                {
                    var i = 0;
                    for (var y = 0; y < p.H; y++) for (var x = 0; x < p.W; x++) for (var k = 0; k < colours; k++) { var v = rows![y][x * inBands + k]; data[i++] = (byte)(p.Depth == 16 ? v >> 8 : v); }
                }
                else data = Pack(p.W * colours, p.H, bpcOut, (x, y) => rows![y][(x / colours) * inBands + x % colours]);
                img = ImageDict(doc, p.W, p.H, bpcOut, cs, data);
            }
            if (key is not null) img.Elements["/Mask"] = Lit(key);
            if (p.Intent is not null) img.Elements.SetName("/Intent", p.Intent);
            if (shades)
            {
                var alpha = new byte[p.W * p.H]; var i = 0;
                for (var y = 0; y < p.H; y++)
                    for (var x = 0; x < p.W; x++)
                    {
                        int a;
                        if ((p.Type & 4) != 0) { a = rows![y][x * inBands + colours]; if (p.Depth == 16) a >>= 8; }
                        else { var idx = rows![y][x]; a = idx < p.Trns!.Length ? p.Trns[idx] : 255; }
                        alpha[i++] = (byte)a;
                    }
                img.Elements["/SMask"] = SoftMask(doc, p.W, p.H, alpha).Reference!;
            }
            if (bwMask)
            {
                var bits = Pack(p.W, p.H, 1, (x, y) => p.Type switch
                {
                    3 => rows![y][x] < p.Trns!.Length && p.Trns[rows[y][x]] == 0 ? 1 : 0,
                    0 => rows![y][x] == p.TransGray ? 1 : 0,
                    2 => rows![y][x * 3] == p.TransGray && rows[y][x * 3 + 1] == p.TransG && rows[y][x * 3 + 2] == p.TransB ? 1 : 0,
                    _ => 0,
                });
                img.Elements["/Mask"] = StencilMask(doc, p.W, p.H, bits).Reference!;
            }
            return img;
        });
    }

    static PdfItem IccSpace(PdfDocument doc, byte[] icc, int n, string? indexedSpace)
    {
        var s = new PdfDictionary(doc);
        s.CreateStream(LeaPdfCore.Flate(icc)); s.Elements.SetName("/Filter", "/FlateDecode"); s.Elements.SetInteger("/N", n);
        doc.Internals.AddObject(s);
        var arr = new PdfArray(doc); arr.Elements.Add(new PdfName("/ICCBased")); arr.Elements.Add(s.Reference!);
        if (indexedSpace is null) return arr;
        return Lit(indexedSpace.Replace("/DeviceRGB", $"[/ICCBased {s.Reference!.ObjectNumber} {s.Reference!.GenerationNumber} R]"));
    }

    // ---------------- JPEG ----------------

    static LeaImage Jpeg(byte[] b)
    {
        int o = 2, w = 0, h = 0, comps = 0, bpc = 8; var adobe = false; var icc = new SortedDictionary<int, byte[]>();
        while (o + 4 <= b.Length)
        {
            if (b[o] != 0xFF) { o++; continue; }
            var m = b[o + 1];
            if (m == 0xD8 || m == 0x01 || (m >= 0xD0 && m <= 0xD7)) { o += 2; continue; }
            if (m == 0xFF) { o++; continue; }
            var len = U16(b, o + 2);
            if (m == 0xEE && len >= 12 && System.Text.Encoding.ASCII.GetString(b, o + 4, 5) == "Adobe") adobe = true;
            if (m == 0xE2 && len > 16 && System.Text.Encoding.ASCII.GetString(b, o + 4, 11) == "ICC_PROFILE") icc[b[o + 16]] = b[(o + 18)..(o + 2 + len)];
            if (m is >= 0xC0 and <= 0xCF and not 0xC4 and not 0xC8 and not 0xCC)
            {
                bpc = b[o + 4]; h = U16(b, o + 5); w = U16(b, o + 7); comps = b[o + 9];
                break;
            }
            if (m == 0xDA) break;
            o += 2 + len;
        }
        if (w <= 0 || h <= 0 || comps is not (1 or 3 or 4)) throw new InvalidOperationException("The JPG image is damaged or uses an unsupported format.");
        var profile = icc.Count > 0 ? icc.Values.SelectMany(x => x).ToArray() : null;
        return new LeaImage(w, h, doc =>
        {
            PdfItem cs = profile is not null ? IccSpace(doc, profile, comps, null) : new PdfName(comps switch { 1 => "/DeviceGray", 3 => "/DeviceRGB", _ => "/DeviceCMYK" });
            var d = ImageDict(doc, w, h, bpc, cs, b, deflate: false);
            d.Elements.SetName("/Filter", "/DCTDecode");
            if (comps == 4 && adobe) d.Elements["/Decode"] = Lit("[1 0 1 0 1 0 1 0]");
            return d;
        });
    }

    // ---------------- GIF (first frame) ----------------

    static int Bpc(int bits) => bits switch { 1 or 2 or 4 => bits, 3 => 4, _ => 8 };

    static LeaImage Gif(byte[] b)
    {
        var o = 6;
        int U(int at) => b[at] | (b[at + 1] << 8);
        var flags = b[o + 4]; var gct = (flags & 0x80) != 0; var gbits = (flags & 7) + 1; o += 7;
        byte[]? global = null;
        byte[] Table(int bits) { var n = 1 << bits; var t = new byte[(1 << Bpc(bits)) * 3]; Array.Copy(b, o, t, 0, n * 3); o += n * 3; return t; }
        if (gct) global = Table(gbits);
        bool trans = false; int transIndex = 0;
        while (o < b.Length)
        {
            var c = b[o++];
            if (c == 0x21)
            {
                var label = b[o++];
                if (label == 0xF9) { var size = b[o]; var pf = b[o + 1]; trans = (pf & 1) != 0; transIndex = b[o + 4]; o += size + 1; }
                while (o < b.Length && b[o] != 0) o += b[o] + 1;
                o++;
                continue;
            }
            if (c != 0x2C) break;
            int iw = U(o + 4), ih = U(o + 6); var f = b[o + 8]; o += 9;
            var lct = (f & 0x80) != 0; var interlace = (f & 0x40) != 0;
            var bpc = Bpc(gbits); var table = global;
            if (lct) { table = Table((f & 7) + 1); bpc = Bpc((f & 7) + 1); }
            if (table is null) throw new InvalidOperationException("The GIF image has no colour table.");
            if (trans && transIndex >= table.Length / 3) trans = false;
            if (trans && bpc == 1) { var t2 = new byte[12]; Array.Copy(table, 0, t2, 0, 6); table = t2; bpc = 2; }
            var minCode = b[o++];
            var data = new MemoryStream();
            while (o < b.Length && b[o] != 0) { data.Write(b, o + 1, b[o]); o += b[o] + 1; }
            var idx = Lzw(data.ToArray(), minCode, iw * ih);
            var order = new int[ih];
            if (!interlace) for (var y = 0; y < ih; y++) order[y] = y;
            else { var k = 0; foreach (var (start, step) in new[] { (0, 8), (4, 8), (2, 4), (1, 2) }) for (var y = start; y < ih; y += step) order[k++] = y; }
            var rowsByY = new byte[ih][];
            for (var r = 0; r < ih; r++) { rowsByY[order[r]] = new byte[iw]; Array.Copy(idx, r * iw, rowsByY[order[r]], 0, Math.Max(0, Math.Min(iw, idx.Length - r * iw))); }
            var packed = Pack(iw, ih, bpc, (x, y) => rowsByY[y][x]);
            var pal = table; var ti = transIndex; var tr = trans; var bp = bpc;
            return new LeaImage(iw, ih, doc =>
            {
                var d = ImageDict(doc, iw, ih, bp, Indexed("/DeviceRGB", pal), packed);
                if (tr) d.Elements["/Mask"] = Lit($"[{ti} {ti}]");
                return d;
            });
        }
        throw new InvalidOperationException("The GIF image has no picture in it.");
    }

    static byte[] Lzw(byte[] data, int minCode, int count)
    {
        var output = new byte[count]; var n = 0;
        int clear = 1 << minCode, end = clear + 1, size = minCode + 1, next = clear + 2;
        var prefix = new int[4096]; var suffix = new byte[4096]; var stack = new byte[4097];
        for (var i = 0; i < clear; i++) suffix[i] = (byte)i;
        int bits = 0, acc = 0, pos = 0, old = -1, first = 0;
        while (n < count)
        {
            while (bits < size) { if (pos >= data.Length) return output; acc |= data[pos++] << bits; bits += 8; }
            var code = acc & ((1 << size) - 1); acc >>= size; bits -= size;
            if (code == clear) { size = minCode + 1; next = clear + 2; old = -1; continue; }
            if (code == end || code > next) break;
            if (old == -1) { output[n++] = suffix[code]; old = code; first = code; continue; }
            var sp = 0; var cur = code;
            if (code == next) { stack[sp++] = (byte)first; cur = old; }
            while (cur >= clear) { stack[sp++] = suffix[cur]; cur = prefix[cur]; }
            first = suffix[cur];
            stack[sp++] = (byte)first;
            if (next < 4096) { prefix[next] = old; suffix[next] = (byte)first; next++; if ((next & ((1 << size) - 1)) == 0 && next < 4096) size++; }
            old = code;
            while (sp > 0 && n < count) output[n++] = stack[--sp];
        }
        return output;
    }

    // ---------------- BMP ----------------

    static LeaImage Bmp(byte[] b)
    {
        int I(int at) => b[at] | (b[at + 1] << 8) | (b[at + 2] << 16) | (b[at + 3] << 24);
        int S(int at) => b[at] | (b[at + 1] << 8);
        var dataAt = I(10); var hs = I(14);
        int w, h, bits, comp = 0, used = 0; var palEntry = 4;
        if (hs == 12) { w = S(18); h = (short)S(20); bits = S(24); palEntry = 3; }
        else { w = I(18); h = I(22); bits = S(28); comp = I(30); used = I(46); }
        var topDown = h < 0; h = Math.Abs(h);
        if (w <= 0 || h <= 0) throw new InvalidOperationException("The BMP image is damaged.");
        var stride = (w * bits + 31) / 32 * 4;
        int Row(int y) => dataAt + (topDown ? y : h - 1 - y) * stride;
        if (bits <= 8)
        {
            var entries = used > 0 ? used : 1 << bits;
            var palAt = 14 + hs;
            var pal = new byte[entries * 3];
            for (var i = 0; i < entries; i++) { var e = palAt + i * palEntry; pal[i * 3] = b[e + 2]; pal[i * 3 + 1] = b[e + 1]; pal[i * 3 + 2] = b[e]; }
            byte[] packed;
            if (comp is 1 or 2)
            {
                // Run-length BMP (RLE8 and RLE4), decoded into palette indexes as the old letters did.
                var size = I(34); if (size == 0) size = I(2) - dataAt;
                var idx = Rle(b, dataAt, Math.Min(size, b.Length - dataAt), w, h, comp == 1);
                if (!topDown) { var flip = new byte[idx.Length]; for (var y = 0; y < h; y++) Array.Copy(idx, (h - 1 - y) * w, flip, y * w, w); idx = flip; }
                bits = comp == 1 ? 8 : 4;
                packed = Pack(w, h, bits, (x, y) => idx[y * w + x]);
            }
            else
            {
                int Px(int x, int y) { var o = Row(y); return bits == 8 ? b[o + x] : (b[o + x * bits / 8] >> (8 - bits - (x * bits % 8))) & ((1 << bits) - 1); }
                packed = Pack(w, h, bits, Px);
            }
            return new LeaImage(w, h, doc => ImageDict(doc, w, h, bits, Indexed("/DeviceRGB", pal), packed));
        }
        var rgb = new byte[w * h * 3];
        uint rm = 0xFF0000, gm = 0xFF00, bm = 0xFF;
        if (bits == 16) { rm = 0x7C00; gm = 0x3E0; bm = 0x1F; }
        if (comp == 3 && hs >= 40) { var m = hs == 40 ? 14 + 40 : 14 + 40; rm = (uint)I(m); gm = (uint)I(m + 4); bm = (uint)I(m + 8); }
        static int Shift(uint mask) { var s = 0; if (mask == 0) return 0; while ((mask & 1) == 0) { mask >>= 1; s++; } return s; }
        static int Scale(uint v, uint mask) { if (mask == 0) return 0; var s = Shift(mask); var max = mask >> s; return (int)(((v >> s) & max) * 256 / (max + 1)); }
        for (var y = 0; y < h; y++)
            for (var x = 0; x < w; x++)
            {
                var o = Row(y); var t = (y * w + x) * 3;
                if (bits == 24) { rgb[t] = b[o + x * 3 + 2]; rgb[t + 1] = b[o + x * 3 + 1]; rgb[t + 2] = b[o + x * 3]; }
                else if (bits == 32 && comp != 3) { rgb[t] = b[o + x * 4 + 2]; rgb[t + 1] = b[o + x * 4 + 1]; rgb[t + 2] = b[o + x * 4]; }
                else
                {
                    uint v = bits == 16 ? (uint)S(o + x * 2) : (uint)I(o + x * 4);
                    rgb[t] = (byte)Scale(v, rm); rgb[t + 1] = (byte)Scale(v, gm); rgb[t + 2] = (byte)Scale(v, bm);
                }
            }
        return new LeaImage(w, h, doc => ImageDict(doc, w, h, 8, new PdfName("/DeviceRGB"), rgb));
    }

    static byte[] Rle(byte[] src, int at, int len, int w, int h, bool is8)
    {
        var o = new byte[w * h];
        try
        {
            int i = at, end = at + len, x = 0, y = 0, k = 0;
            while (y < h && i < end)
            {
                int n = src[i++];
                if (n != 0)
                {
                    int v = src[i++];
                    for (var j = 0; j < n; j++) o[k++] = (byte)(is8 ? v : (j & 1) == 1 ? v & 0xF : (v >> 4) & 0xF);
                    x += n; continue;
                }
                n = src[i++];
                if (n == 0) { x = 0; y++; k = y * w; continue; }
                if (n == 1) break;
                if (n == 2) { x += src[i++]; y += src[i++]; k = y * w + x; continue; }
                var t = 0;
                for (var j = 0; j < n; j++)
                {
                    if (is8) o[k++] = src[i++];
                    else { if ((j & 1) == 0) t = src[i++]; o[k++] = (byte)((j & 1) == 1 ? t & 0xF : (t >> 4) & 0xF); }
                }
                x += n;
                if (is8 ? (n & 1) == 1 : (n & 3) is 1 or 2) i++;
            }
        }
        catch (IndexOutOfRangeException ignoredEx) { VUSR.SharePoint.Core.SrIgnored.Note("StudentReporting.Core", "Handled and carried on (LeaImage.cs line 507)", ignoredEx); }
        return o;
    }
}
