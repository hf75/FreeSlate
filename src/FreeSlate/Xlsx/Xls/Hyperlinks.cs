using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The hyperlink objects of HLink records ([MS-XLS] 2.4.140; the object as [MS-OSHARED] 2.3.7 has it): a target (a URL
/// moniker or a file moniker), a place in the target or in the workbook, a text to show, a frame. Read into what a
/// package's hyperlink gives: the target, the location, the display text.
/// </summary>
static class Hyperlinks
{
    // The class of a standard hyperlink and the monikers' classes, as their bytes are stored.
    static readonly Guid StdLink = new("79EAC9D0-BAF9-11CE-8C82-00AA004BA90B");
    static readonly Guid UrlMoniker = new("79EAC9E0-BAF9-11CE-8C82-00AA004BA90B");
    static readonly Guid FileMoniker = new("00000303-0000-0000-C000-000000000046");

    const uint HasMoniker = 0x01, HasLocation = 0x08, HasDisplayName = 0x10, HasGuid = 0x20,
        HasCreationTime = 0x40, HasFrameName = 0x80, MonikerSavedAsString = 0x100;

    /// <summary>Reads the hyperlink object after the record's range into the link.</summary>
    public static void Read(BiffRecord record, XlsHyperlink link)
    {
        var clsid = new Guid(record.Bytes(16));
        if (clsid != StdLink)
            throw new InvalidDataException("A hyperlink of another class than the standard one.");
        if (record.U32() != 2)
            throw new InvalidDataException("A hyperlink object of an unknown version.");
        var flags = record.U32();
        if ((flags & HasDisplayName) != 0)
            link.Display = HyperlinkString(record);
        if ((flags & HasFrameName) != 0)
            link.Frame = HyperlinkString(record);
        if ((flags & HasMoniker) != 0)
        {
            if ((flags & MonikerSavedAsString) != 0)
                link.Target = HyperlinkString(record);
            else
                link.Target = Moniker(record);
            link.External = link.Target != null;
        }
        if ((flags & HasLocation) != 0)
            link.Location = HyperlinkString(record);
        if ((flags & HasGuid) != 0)
            record.Skip(16);
        if ((flags & HasCreationTime) != 0)
            record.Skip(8);
    }

    /// <summary>A HyperlinkString: its length in characters with the closing zero, then the characters of two bytes.</summary>
    static string HyperlinkString(BiffRecord record)
    {
        var count = record.U32();
        if (count > (uint)record.Remaining / 2)
            throw new InvalidDataException("A hyperlink's string is longer than its record.");
        var text = Utf16(record.Bytes((int)count * 2));
        return text;
    }

    static string Utf16(ReadOnlySpan<byte> bytes)
    {
        var text = Encoding.Unicode.GetString(bytes);
        var end = text.IndexOf('\0');
        return end >= 0 ? text[..end] : text;
    }

    /// <summary>A moniker ([MS-OSHARED] 2.3.7.2): a URL, or a file's path with the folders up it starts with.</summary>
    static string? Moniker(BiffRecord record)
    {
        var clsid = new Guid(record.Bytes(16));
        if (clsid == UrlMoniker)
        {
            var length = record.U32();
            if (length > record.Remaining)
                throw new InvalidDataException("A URL moniker is longer than its record.");
            return Utf16(record.Bytes((int)length));
        }
        if (clsid == FileMoniker)
        {
            var up = record.U16();
            var ansiLength = record.U32();
            if (ansiLength > record.Remaining)
                throw new InvalidDataException("A file moniker is longer than its record.");
            var ansi = record.Bytes((int)ansiLength);
            var path = CodePagesEncodingProvider.Instance.GetEncoding(1252)!.GetString(ansi).TrimEnd('\0');
            record.Skip(2 + 2 + 16 + 4);
            var unicodeSize = record.U32();
            if (unicodeSize > 0 && unicodeSize <= record.Remaining)
            {
                var bytes = record.U32();
                record.Skip(2);
                if (bytes <= record.Remaining)
                    path = Utf16(record.Bytes((int)bytes));
            }
            // A path from the drive on is a URL of a file (measured: file:///D:\Test.xlsx).
            if (path.Length > 2 && path[1] == ':' && char.IsAsciiLetter(path[0]))
                return "file:///" + path;
            var prefix = new StringBuilder();
            for (var i = 0; i < up && i < 64; i++)
                prefix.Append("..\\");
            return prefix + path;
        }
        // Another kind of moniker (composite, item): its target is not followed.
        return null;
    }
}
