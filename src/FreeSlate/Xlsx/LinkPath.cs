using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// How a file names another workbook: the target of its relationship, and what Microsoft 365 writes beside it for the case
/// that one of the two is moved: the whole path, and the way from this workbook's folder.
/// </summary>
readonly record struct LinkWays(string Target, string? Whole = null, string? Near = null);

/// <summary>
/// Paths of other workbooks as files write them (the target of a relationship) and as Excel shows them, measured with
/// links of every kind: "sub/deep%20er/x.xlsx" beside C:\Reports\Book.xlsx is C:\Reports\sub\deep er\x.xlsx, "/far/x.xlsx"
/// C:\far\x.xlsx, "file:///C:\far\x.xlsx" and "file:///\\server\share\x.xlsx" what stands behind the slashes; an address of
/// the web stays one. Of signs written with a percent sign only those of ASCII are read (x%C3%A4%23.xlsx is x%C3%A4#.xlsx).
/// </summary>
static class LinkPath
{
    /// <summary>Whether a path is an address of the web (https://…), whose parts are parted by slashes.</summary>
    public static bool IsAddress(string path) => path.IndexOf("://", StringComparison.Ordinal) > 1 && !path.StartsWith("file:", StringComparison.OrdinalIgnoreCase);

    /// <summary>An address with its letters beyond ASCII written with percent signs, as browsers and LibreOffice have them.</summary>
    public static string Encoded(string address) => string.Concat(address.EnumerateRunes().Select(r => r.IsAscii ? r.ToString() : Uri.EscapeDataString(r.ToString())));

    /// <summary>
    /// The way back of <see cref="Encoded"/>: as Office has them. In the formulas of OpenDocument files Excel writes each letter by its number alone (%F6; measured), of
    /// which only those of Western Europe are known here.
    /// </summary>
    public static string Decoded(string address) => address.Contains('%') ? System.Text.RegularExpressions.Regex.Replace(address, "(?:%[89A-Fa-f][0-9A-Fa-f])+", m =>
    {
        var bytes = Convert.FromHexString(m.Value.Replace("%", "", StringComparison.Ordinal));
        try
        {
            return new System.Text.UTF8Encoding(false, true).GetString(bytes);
        }
        catch (System.Text.DecoderFallbackException)
        {
            return System.Text.Encoding.Latin1.GetString(bytes);
        }
    }) : address;

    static bool IsDrive(string path) => path.Length > 1 && char.IsAsciiLetter(path[0]) && path[1] == ':';

    static bool IsShare(string path) => path.StartsWith("\\\\", StringComparison.Ordinal);

    /// <summary>Whether a path says by itself where the file lies.</summary>
    public static bool IsWhole(string path) => IsAddress(path) || IsDrive(path) || IsShare(path) || path.StartsWith('/');

    /// <summary>The path a relationship's target names, from the folder the workbook lies in; as it is written where that is not known.</summary>
    public static string Shown(string target, string? folder)
    {
        if (IsAddress(target))
            return Read(target);
        var path = Read(target);
        if (path.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
        {
            path = path[5..];
            // file:///C:\x.xlsx, file:///\\server\share\x.xlsx, file://server/share/x.xlsx, file:x.xlsx, file:///home/x.xlsx
            var slashes = path.Length - path.TrimStart('/').Length;
            var rest = path[slashes..];
            path = IsDrive(rest) || IsShare(rest) ? rest : slashes == 2 ? "\\\\" + rest : slashes == 3 ? "/" + rest : rest;
        }
        if (folder != null && IsAddress(folder))
            return Within(folder, path.Replace('\\', '/'), '/');
        // A folder written with slashes alone lies on a system whose paths are so.
        if (folder != null && folder.Contains('/') && !folder.Contains('\\'))
            return path.StartsWith('/') ? path : Within(folder, path.Replace('\\', '/'), '/');
        if (folder == null && path.StartsWith('/'))
            return path;
        path = path.Replace('/', '\\');
        if (IsDrive(path) || IsShare(path) || folder == null)
            return path;
        return path.StartsWith('\\') ? Root(folder) + path : Within(folder, path, '\\');
    }

    /// <summary>What a folder's paths begin with: its drive, or its server and share.</summary>
    static string Root(string folder)
    {
        if (IsDrive(folder))
            return folder[..2];
        if (!IsShare(folder))
            return "";
        var server = folder.IndexOf('\\', 2);
        var share = server < 0 ? -1 : folder.IndexOf('\\', server + 1);
        return share < 0 ? folder.TrimEnd('\\') : folder[..share];
    }

    /// <summary>A path beside a folder, with the steps upwards taken ("..\x.xlsx").</summary>
    static string Within(string folder, string path, char separator)
    {
        var root = separator == '\\' ? Root(folder) : IsAddress(folder) ? folder[..Math.Max(folder.IndexOf("://", StringComparison.Ordinal) + 3, 0)] : "";
        var steps = folder[root.Length..].Split(separator, StringSplitOptions.RemoveEmptyEntries).ToList();
        foreach (var step in path.Split(separator))
        {
            if (step is "" or ".")
                continue;
            if (step != "..")
                steps.Add(step);
            else if (steps.Count > 0)
                steps.RemoveAt(steps.Count - 1);
        }
        var start = IsAddress(folder) ? root : root + separator;
        return start + string.Join(separator, steps);
    }

    /// <summary>
    /// How a file names a workbook (measured): one in the workbook's folder or below by the way from there; one elsewhere on
    /// the drive from the drive's root (/far/x.xlsx), with the way from the folder beside it (../../far/x.xlsx); one on
    /// another drive, or where the workbook's own folder is not known, by the whole path. Beside each stands the whole path,
    /// also where that is the target itself, unless the file could not be found.
    /// </summary>
    public static LinkWays Ways(string path, string? folder, bool found = true)
    {
        if (IsAddress(path))
            return new(Write(path));
        if (path.Contains('/') && !path.Contains('\\'))
        {
            // Of a system whose paths have slashes.
            if (!path.StartsWith('/'))
                return new(Write(path));
            var rooted = "file://" + Write(path);
            return new(folder != null && path.StartsWith(folder, StringComparison.Ordinal) ? Write(path[folder.Length..]) : rooted, found ? rooted : null);
        }
        if (!IsDrive(path) && !IsShare(path))
            return new(Write(path.Replace('\\', '/')));
        var whole = "file:///" + Write(path);
        var beside = found ? whole : null;
        if (folder == null)
            return new(whole, beside);
        if (!Root(folder).Equals(Root(path), StringComparison.OrdinalIgnoreCase))
            return new(whole);
        if (path.StartsWith(folder, StringComparison.OrdinalIgnoreCase))
            return new(Write(path[folder.Length..].Replace('\\', '/')), beside);
        if (!IsDrive(path))
            return new(whole);
        var from = folder[2..].Split('\\', StringSplitOptions.RemoveEmptyEntries);
        var to = path[2..].Split('\\', StringSplitOptions.RemoveEmptyEntries);
        var common = 0;
        while (common < from.Length && common < to.Length - 1 && from[common].Equals(to[common], StringComparison.OrdinalIgnoreCase))
            common++;
        var way = string.Join('/', Enumerable.Repeat("..", from.Length - common).Concat(to[common..]));
        return new(Write(path[2..].Replace('\\', '/')), beside, Write(way));
    }

    /// <summary>The folder of a path with the separator at its end, and the file's name.</summary>
    public static (string Folder, string File) Split(string path)
    {
        var at = path.LastIndexOfAny(['\\', '/']);
        return (path[..(at + 1)], path[(at + 1)..]);
    }

    /// <summary>Whether two paths name one file, as Windows compares them.</summary>
    public static bool Same(string a, string b) => string.Equals(a.Replace('/', '\\'), b.Replace('/', '\\'), StringComparison.OrdinalIgnoreCase);

    /// <summary>A target of a relationship without the signs that stand for others there: Other%20book.xlsm is Other book.xlsm.</summary>
    public static string Read(string target)
    {
        if (!target.Contains('%'))
            return target;
        var text = new StringBuilder(target.Length);
        for (var i = 0; i < target.Length; i++)
        {
            if (target[i] == '%' && i + 2 < target.Length && char.IsAsciiHexDigit(target[i + 1]) && char.IsAsciiHexDigit(target[i + 2])
                && Convert.ToInt32(target.Substring(i + 1, 2), 16) is >= 32 and < 127 and var sign)
            {
                text.Append((char)sign);
                i += 2;
            }
            else
                text.Append(target[i]);
        }
        return text.ToString();
    }

    static string Write(string path)
    {
        var text = new StringBuilder(path.Length + 8);
        foreach (var c in path)
        {
            if (c is ' ' or '#' or '%')
                text.Append('%').Append(((int)c).ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
            else
                text.Append(c);
        }
        return text.ToString();
    }
}
