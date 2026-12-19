using System.Text;

namespace VUSR.SharePoint.Core;

/// <summary>
/// RFC 4180 CSV reader: quoted fields, embedded newlines, doubled quotes, and a UTF-8 BOM.
/// </summary>
public static class CsvParser
{
    public static IReadOnlyList<IReadOnlyList<object?>> ReadFile(string path)
    {
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        return Read(stream);
    }

    public static IReadOnlyList<IReadOnlyList<object?>> Read(Stream stream, Encoding? encoding = null)
    {
        using var reader = new StreamReader(stream, encoding ?? Encoding.UTF8, detectEncodingFromByteOrderMarks: true, bufferSize: 4096, leaveOpen: true);
        return Read(reader);
    }

    public static IReadOnlyList<IReadOnlyList<object?>> Read(TextReader reader)
    {
        var rows = new List<IReadOnlyList<object?>>();
        var fields = new List<object?>();
        var field = new StringBuilder();
        var inQuotes = false;
        var fieldStarted = false;
        var rowHasContent = false;

        void EndField()
        {
            var value = field.ToString();
            if (rows.Count == 0 && fields.Count == 0)
                value = StudentId.StripBom(value);
            fields.Add(value);
            field.Clear();
            fieldStarted = false;
        }

        void EndRow()
        {
            EndField();
            if (rowHasContent || fields.Any(f => f is string s && s.Length > 0))
                rows.Add(fields.ToArray());
            fields.Clear();
            rowHasContent = false;
            inQuotes = false;
        }

        while (true)
        {
            var next = reader.Read();
            if (next < 0)
            {
                if (fieldStarted || inQuotes || fields.Count > 0 || field.Length > 0)
                    EndRow();
                break;
            }

            var ch = (char)next;
            if (inQuotes)
            {
                if (ch == '"')
                {
                    var peek = reader.Peek();
                    if (peek == '"')
                    {
                        reader.Read();
                        field.Append('"');
                        fieldStarted = true;
                        rowHasContent = true;
                    }
                    else
                    {
                        inQuotes = false;
                    }
                }
                else
                {
                    field.Append(ch);
                    fieldStarted = true;
                    rowHasContent = true;
                }
                continue;
            }

            if (ch == '"')
            {
                inQuotes = true;
                fieldStarted = true;
                rowHasContent = true;
                continue;
            }

            if (ch == ',')
            {
                EndField();
                fieldStarted = true;
                rowHasContent = true;
                continue;
            }

            if (ch == '\r' || ch == '\n')
            {
                if (ch == '\r' && reader.Peek() == '\n')
                    reader.Read();
                EndRow();
                continue;
            }

            field.Append(ch);
            fieldStarted = true;
            rowHasContent = true;
        }

        return rows;
    }
}
