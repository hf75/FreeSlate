using System.Text;

namespace FreeSlate;

public sealed partial class PdfFilePath
{
    const int MaxPath = 4 * 1024 * 1024;

    /// <summary>Build a simple file specification from byte components. The caller
    /// identifies characters containing separator bytes in a multibyte encoding.</summary>
    public static PdfFilePath FromComponents(bool absolute, IEnumerable<byte[]> components)
    {
        ArgumentNullException.ThrowIfNull(components);
        var copy = new List<byte[]>();
        int budget = MaxPath;
        foreach (var item in components)
        {
            ArgumentNullException.ThrowIfNull(item);
            if ((budget -= item.Length) < 0 || copy.Count == 65536)
                throw new InvalidDataException("PDF path component limit.");
            copy.Add(item.ToArray());
        }
        if (copy.Count == 0) copy.Add([]);
        if (!absolute && copy.Count > 1 && copy[0].Length == 0)
            throw new ArgumentException("An initial empty component would make the path absolute.", nameof(components));
        return new(absolute, copy);
    }

    /// <summary>Return a canonical PDF byte string value, before any PDF literal
    /// string escaping. Both literal 2F and 5C bytes retain their component.</summary>
    public byte[] ToSpecificationBytes()
    {
        using var buffer = new MemoryStream();
        for (int i = 0; i < parts.Length; i++)
        {
            if (Absolute || i != 0) buffer.WriteByte((byte)'/');
            foreach (byte value in parts[i])
            {
                if (value is 47 or 92) buffer.WriteByte((byte)'\\');
                buffer.WriteByte(value);
            }
            if (buffer.Length > MaxPath) throw new InvalidDataException("Encoded PDF path length limit.");
        }
        return buffer.ToArray();
    }

    /// <summary>Convert platform bytes with single-byte delimiters to a PDF spelling.
    /// Accepts both UNC and historical server/share: syntax. Mac absolute paths
    /// start with a volume, relative paths start with a colon or have a single name.</summary>
    public static PdfFilePath FromPlatformBytes(ReadOnlySpan<byte> path, PdfPathPlatform platform)
    {
        if (path.Length > MaxPath) throw new InvalidDataException("PDF file specification length limit.");
        byte separator = platform switch
        {
            PdfPathPlatform.Unix => (byte)'/', PdfPathPlatform.Mac => (byte)':',
            PdfPathPlatform.Dos => (byte)'\\', _ => throw new ArgumentOutOfRangeException(nameof(platform))
        };
        bool absolute = path.StartsWith("/"u8) && platform == PdfPathPlatform.Unix;
        int start = absolute ? 1 : 0;
        var components = new List<byte[]>();
        if (platform == PdfPathPlatform.Dos)
        {
            if (path.StartsWith("\\\\"u8))
            {
                absolute = true;
                start = 2;
                int server = path[start..].IndexOf(separator);
                if (server < 1 || start + server + 1 >= path.Length || path[start + server + 1] == separator)
                    throw new InvalidDataException("Expected a server and share in a UNC path.");
            }
            else if (path.StartsWith("\\"u8))
            {
                absolute = true;
                components.Add([]);
                start = 1;
            }
            else if (path.IndexOf((byte)':') is >= 0 and var colon)
            {
                if (colon < 1 || colon + 1 >= path.Length || path[colon + 1] != separator)
                    throw new InvalidDataException("Ambiguous drive-relative path.");
                int slash = path[..colon].IndexOf((byte)'/');
                if (slash >= 0)
                {
                    if (slash == 0 || slash + 1 == colon || path[..colon].LastIndexOf((byte)'/') != slash)
                        throw new InvalidDataException("Expected a DOS server and share.");
                    components.Add(path[..slash].ToArray());
                    components.Add(path[(slash + 1)..colon].ToArray());
                }
                else components.Add(path[..colon].ToArray());
                absolute = true;
                start = colon + 2;
            }
        }
        else if (platform == PdfPathPlatform.Mac)
        {
            int colon = path.IndexOf(separator);
            absolute = colon > 0;
            if (colon == 0) start = 1;
        }
        for (int i = start; i <= path.Length; i++)
        {
            if (i != path.Length && path[i] != separator) continue;
            if (components.Count >= 65536) throw new InvalidDataException("PDF path component limit.");
            components.Add(path[start..i].ToArray());
            start = i + 1;
        }
        return FromComponents(absolute, components);
    }

    /// <summary>Produce the escaped URL spelling without opening it. PDF 1.7 uses
    /// RFC 1738 and RFC 1808. PDF 2.0 uses RFC 3986. Returning text preserves
    /// unresolved parent segments and escapes that System.Uri would normalize.</summary>
    public string ResolveUrlText(Uri containingFile, string edition = "2.0")
    {
        ArgumentNullException.ThrowIfNull(containingFile);
        if (Absolute || !containingFile.IsAbsoluteUri ||
            containingFile.Host.Length == 0 && !containingFile.IsFile)
            throw new ArgumentException("Expected a relative PDF path and an absolute hierarchical URL.");
        if (edition is not ("1.7" or "2.0")) throw new ArgumentException("Expected 1.7 or 2.0.", nameof(edition));
        bool legacy = edition == "1.7";
        if (parts.Length == 1 && parts[0].Length == 0)
            return legacy ? containingFile.AbsoluteUri : containingFile.GetLeftPart(UriPartial.Query);
        string root = containingFile.GetLeftPart(UriPartial.Authority);
        string path = containingFile.AbsolutePath;
        if (path.Length > 65535) throw new InvalidDataException("Base URL length limit.");
        if (legacy && path.IndexOf(';') is >= 0 and var parameter) path = path[..parameter];
        int slash = path.LastIndexOf('/');
        var destination = new List<string>();
        if (slash > 0) destination.AddRange(path[1..slash].Split('/'));
        const string hex = "0123456789ABCDEF";
        int room = 65535 - root.Length - path.Length;
        for (int i = 0; i < parts.Length; i++)
        {
            var part = parts[i].AsSpan();
            bool parent = part.SequenceEqual(".."u8);
            if (parent || part.SequenceEqual("."u8))
            {
                if (parent)
                {
                    if (destination.Count != 0 && destination[^1] != "..")
                        destination.RemoveAt(destination.Count - 1);
                    else if (legacy) { destination.Add(".."); continue; }
                }
                if (i == parts.Length - 1) destination.Add("");
                continue;
            }
            var encoded = new StringBuilder();
            foreach (byte value in part)
            {
                char c = (char)value;
                if (c is '?' or '#' or ';' || i == 0 && c == ':')
                    throw new InvalidDataException("A URL-based relative file specification must be a path only.");
                if (char.IsAsciiLetterOrDigit(c) || "-._!$&'()*+,=:@".Contains(c) || c == '~' && !legacy)
                    encoded.Append(c);
                else encoded.Append('%').Append(hex[value >> 4]).Append(hex[value & 15]);
                if (encoded.Length > room) throw new InvalidDataException("Resolved PDF URL limit.");
            }
            room -= encoded.Length + 1;
            if (room < 0) throw new InvalidDataException("Resolved PDF URL limit.");
            destination.Add(encoded.ToString());
        }
        string url = root + "/" + string.Join('/', destination);
        if (url.Length > 65535) throw new InvalidDataException("Resolved PDF URL limit.");
        return url;
    }
}
