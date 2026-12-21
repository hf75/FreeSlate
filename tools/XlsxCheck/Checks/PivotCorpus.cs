using System.IO.Compression;
using System.Xml.Linq;

namespace XlsxCheck.Checks;

/// <summary>
/// The corpus's workbooks with pivot tables, found by their parts, and whether each is one to ask Excel about: those
/// whose caches come from outside the workbook (another workbook, a connection to a database, OLAP, the data model),
/// from a consolidation of ranges or from scenarios are left out, and so are macro-enabled workbooks, workbooks with
/// passwords and files made to break their readers.
/// </summary>
public static partial class PivotCorpus
{
    static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>The workbooks with pivot tables among those the filters choose, each with the reason it is left out (null for one that is not).</summary>
    public static List<(string Name, string? Skip)> Books(IEnumerable<string> filters)
    {
        var books = new List<(string, string?)>();
        foreach (var name in Repo.Selected(filters))
        {
            string? skip;
            try
            {
                if (!HasPivotTables(File.ReadAllBytes(Repo.File(name)), out skip))
                    continue;
            }
            catch (Exception e) when (e is InvalidDataException or IOException or System.Xml.XmlException)
            {
                continue;
            }
            if (skip == null && Path.GetExtension(name).ToLowerInvariant() is ".xlsm" or ".xltm")
                skip = "macro-enabled";
            else if (skip == null && Hostile().IsMatch(Path.GetFileName(name)))
                skip = "made to break its readers";
            else if (skip == null && Repo.Password(name) != null)
                skip = "protected with a password";
            books.Add((name, skip));
        }
        return books;
    }

    /// <summary>The name of the file the answers about a workbook are kept in: its name with the folders joined by "__".</summary>
    public static string FileName(string name) => name.Replace("/", "__", StringComparison.Ordinal);

    [System.Text.RegularExpressions.GeneratedRegex("fuzz|crash|cve-|poc[-_]|bomb|xxe|forcepoint|^sec[0-9]|exploit", System.Text.RegularExpressions.RegexOptions.IgnoreCase)]
    private static partial System.Text.RegularExpressions.Regex Hostile();

    /// <summary>Whether a workbook's sheets have pivot tables, and why its caches are not to be refreshed (null where they all can be).</summary>
    public static bool HasPivotTables(byte[] file, out string? skip)
    {
        skip = null;
        if (file.Length < 4 || file[0] != (byte)'P' || file[1] != (byte)'K')
        {
            skip = "no package (encrypted?)";
            return false;
        }
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        XDocument? Part(string name)
        {
            var entry = zip.Entries.FirstOrDefault(e => string.Equals(e.FullName.Replace('\\', '/'), name.TrimStart('/'), StringComparison.OrdinalIgnoreCase));
            if (entry == null)
                return null;
            using var stream = entry.Open();
            return XDocument.Load(stream);
        }
        List<(string Type, string Target, bool External)> Rels(string part)
        {
            var folder = part == "/" ? "/" : part[..(part.LastIndexOf('/') + 1)];
            var rels = Part(part == "/" ? "/_rels/.rels" : folder + "_rels/" + part[(part.LastIndexOf('/') + 1)..] + ".rels");
            if (rels == null)
                return [];
            return rels.Root!.Elements(Relationships + "Relationship")
                .Select(r => ((string?)r.Attribute("Type") ?? "", Resolve(folder, (string?)r.Attribute("Target") ?? ""),
                    string.Equals((string?)r.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase))).ToList();
        }
        var main = Rels("/").FirstOrDefault(r => r.Type.EndsWith("/officeDocument", StringComparison.Ordinal)).Target;
        if (main == null)
            return false;
        var any = false;
        var reasons = new SortedSet<string>(StringComparer.Ordinal);
        foreach (var sheet in Rels(main).Where(r => !r.External && r.Type.EndsWith("/worksheet", StringComparison.Ordinal)))
        {
            foreach (var table in Rels(sheet.Target).Where(r => !r.External && r.Type.EndsWith("/pivotTable", StringComparison.Ordinal)))
            {
                any = true;
                var cache = Rels(table.Target).FirstOrDefault(r => r.Type.EndsWith("/pivotCacheDefinition", StringComparison.Ordinal));
                if (cache.Target == null || cache.External || Part(cache.Target) is not { } definition)
                {
                    reasons.Add("a pivot table without its cache");
                    continue;
                }
                if (Source(definition) is { } reason)
                    reasons.Add(reason);
            }
        }
        if (reasons.Count > 0)
            skip = string.Join("; ", reasons);
        return any;
    }

    /// <summary>Why a cache's source is not one to refresh: outside the workbook, OLAP, a consolidation; null for a range, table or name of the workbook.</summary>
    static string? Source(XDocument definition)
    {
        var root = definition.Root!;
        var source = root.Elements().FirstOrDefault(e => e.Name.LocalName == "cacheSource");
        if (source == null)
            return "a cache without a source";
        var type = (string?)source.Attribute("type");
        if (root.Elements().Any(e => e.Name.LocalName == "cacheHierarchies"))
            return "an OLAP cache";
        if (type == "external")
            return (string?)source.Attribute("connectionId") is not null ? "an external source (a connection or the data model)" : "an external source";
        if (type is "consolidation" or "scenario")
            return "a source of type " + type;
        if (type != "worksheet")
            return "a source of type " + (type ?? "none");
        var worksheet = source.Elements().FirstOrDefault(e => e.Name.LocalName == "worksheetSource");
        if (worksheet == null)
            return "a worksheet source that names nothing";
        if (worksheet.Attributes().Any(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None))
            return "a range of another workbook";
        return null;
    }

    static string Resolve(string folder, string target)
    {
        var parts = new List<string>((target.StartsWith('/') ? "" : folder).Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var segment in Uri.UnescapeDataString(target.Replace('\\', '/')).Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (segment == "..")
            {
                if (parts.Count > 0)
                    parts.RemoveAt(parts.Count - 1);
            }
            else if (segment != ".")
                parts.Add(segment);
        }
        return "/" + string.Join('/', parts);
    }
}
