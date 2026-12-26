using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// The history of a shared workbook as its parts keep it (ECMA-376 Part 1, 18.11): a list of the times it was saved
/// (revisionHeaders.xml), each with who saved it and with a log of what was changed since the time before
/// (revisionLogN.xml).
/// </summary>
sealed class ChangeLog
{
    const string RelationshipTypes = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const string ContentTypes = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    /// <summary>The part of the headers, and what it holds.</summary>
    public required string Part { get; init; }
    public required XElement Root { get; init; }

    /// <summary>The times the workbook was saved, in the order of the file: the oldest first.</summary>
    public List<Save> Saves { get; } = [];

    public XNamespace Main => Root.Name.Namespace;

    /// <summary>The number of the last change: a new one gets the next.</summary>
    public int Last => Records.Select(r => r.Id).Concat(Saves.SelectMany(s => new[] { Number(s.Header, "minRId"), Number(s.Header, "maxRId") })).Append(Number(Root, "revisionId")).Max();

    /// <summary>One time the workbook was saved.</summary>
    public sealed class Save(XElement header, string? part)
    {
        public readonly XElement Header = header;

        /// <summary>The part of the log; null for one that has none, or that was not written yet.</summary>
        public string? Part = part;

        public string User => (string?)Header.Attribute("userName") ?? "";

        /// <summary>What a save is known by, also in copies of the workbook.</summary>
        public string Id => (string?)Header.Attribute("guid") ?? "";

        /// <summary>When the workbook was saved, by the clock of the machine that saved it (the file names no time zone).</summary>
        public readonly DateTime Time = DateTime.TryParse((string?)header.Attribute("dateTime"), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var time) ? time : default;

        /// <summary>The numbers of the changes that were accepted or rejected before this time.</summary>
        public readonly List<int> Reviewed = [.. header.Elements(header.Name.Namespace + "reviewedList").Elements().Select(e => Number(e, "rId"))];

        public List<Record> Records { get; } = [];
    }

    /// <summary>One change of a log.</summary>
    public sealed class Record(Save save, XElement element)
    {
        public readonly Save Save = save;
        public readonly XElement Element = element;

        /// <summary>What it is: rcc, rrc, rm, ris, rsnm, rdn, rcmt, rfmt, raf, rqt, rcv or rcft.</summary>
        public readonly string Name = element.Name.LocalName;

        /// <summary>The change's number; 0 for one that has none, as formats and notes.</summary>
        public readonly int Id = Number(element, "rId");

        public readonly int SheetId = Number(element, element.Name.LocalName is "rcc" or "rrc" ? "sId" : "sheetId");

        /// <summary>Whether the change came from rejecting another one, and whether taking a rejection back was refused.</summary>
        public readonly bool Undoes = Flag(element, "ua"), Refused = Flag(element, "ra");
    }

    /// <summary>Every record in the order of the file.</summary>
    public IEnumerable<Record> Records => Saves.SelectMany(s => s.Records);

    /// <summary>The most saves and records that are read, and the deepest elements: what a file has beyond them is left where it is.</summary>
    const int MostSaves = 100_000, MostRecords = 5_000_000, Deepest = 100;

    /// <summary>The history of a workbook; null for one that is not shared, or whose history cannot be read.</summary>
    /// <param name="logs">Whether the logs are read too, not only when and by whom the workbook was saved.</param>
    public static ChangeLog? Read(OpcPackage package, string book, bool logs = true)
    {
        if (Link(package, book) is not { } link || Parsed(package, link.Target) is not { } root || root.Name.LocalName != "headers")
            return null;
        var log = new ChangeLog { Part = link.Target, Root = root };
        var parts = package.Relationships(log.Part).Where(r => !r.External && package.Exists(r.Target)).ToLookup(r => r.Id, r => r.Target);
        var records = 0;
        var read = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var header in root.Elements(log.Main + "header").Take(MostSaves))
        {
            var id = header.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var save = new Save(header, id == null ? null : parts[id].FirstOrDefault());
            log.Saves.Add(save);
            // A log belongs to one save.
            if (!logs || save.Part == null || records > MostRecords || !read.Add(save.Part) || Parsed(package, save.Part) is not { } revisions)
                continue;
            foreach (var element in revisions.Elements().Where(e => e.Name.Namespace == log.Main))
            {
                if (++records > MostRecords)
                    break;
                save.Records.Add(new Record(save, element));
            }
        }
        return log;
    }

    /// <summary>Whether a workbook has a history that says it is shared, as it does where it says nothing else.</summary>
    public static bool Shared(OpcPackage package, string book)
    {
        if (Link(package, book) is not { } link)
            return false;
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(package.ReadBytes(link.Target), false));
            return reader.MoveToContent() == XmlNodeType.Element && reader.LocalName == "headers" && reader.GetAttribute("shared") is not ("0" or "false");
        }
        catch (Exception e) when (e is XmlException or InvalidDataException) { return false; }
    }

    /// <summary>The relationship of a workbook's history; null for a workbook without one.</summary>
    public static Relationship? Link(OpcPackage package, string book) =>
        package.Relationships(book).FirstOrDefault(r => r.Is("revisionHeaders") && !r.External && package.Exists(r.Target));

    /// <summary>
    /// A time the workbook is saved, to get its changes and to be written then (see <see cref="Write"/>). The time is that of the
    /// machine's clock, without its zone, as Excel writes it.
    /// </summary>
    /// <param name="sheets">The numbers of the workbook's sheets in the order of their tabs.</param>
    public Save Begin(string user, DateTime time, IReadOnlyList<int> sheets)
    {
        var header = new XElement(Main + "header", new XAttribute("guid", NewGuid()), new XAttribute("dateTime", time.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture)),
            new XAttribute("maxSheetId", sheets.DefaultIfEmpty(0).Max() + 1), new XAttribute("userName", user),
            new XElement(Main + "sheetIdMap", new XAttribute("count", sheets.Count), sheets.Select(n => new XElement(Main + "sheetId", new XAttribute("val", n)))));
        var save = new Save(header, null);
        Saves.Add(save);
        return save;
    }

    /// <summary>
    /// The history of a workbook that is shared now: one time it was saved, with a log that says nothing, and an empty list of the
    /// users who have it open. What Excel writes besides, a view of the workbook for each user, it makes itself where there is none.
    /// </summary>
    /// <param name="main">The namespace of the workbook's part.</param>
    public static void Create(OpcPackage package, Dictionary<string, byte[]?> parts, string book, XNamespace main, string user, DateTime time, IReadOnlyList<int> sheets)
    {
        XNamespace relations = main.NamespaceName.Contains("purl.oclc.org", StringComparison.Ordinal) ? "http://purl.oclc.org/ooxml/officeDocument/relationships" : RelationshipTypes[..^1];
        string Free(string name)
        {
            var number = 0;
            string part;
            do
                part = PackageParts.Sibling(book, $"revisions/{name}{(number++ is > 0 and var n ? n : "")}.xml");
            while (parts.ContainsKey(part) || package.Exists(part));
            return part;
        }
        var log = new ChangeLog { Part = Free("revisionHeaders"), Root = new XElement(main + "headers", new XAttribute(XNamespace.Xmlns + "r", relations.NamespaceName)) };
        PackageParts.Add(package, parts, book, log.Part, "revisionHeaders", ContentTypes + "revisionHeaders+xml");
        log.Write(package, parts, log.Begin(user, time, sheets));
        // A workbook nobody changed yet has no count of that (measured).
        foreach (var name in new[] { "diskRevisions", "revisionId", "version" })
            log.Root.SetAttributeValue(name, null);
        log.WriteHeaders(parts);
        var users = Free("userNames");
        PackageParts.Add(package, parts, book, users, "usernames", ContentTypes + "userNames+xml");
        parts[users] = PackageParts.Bytes(new XDocument(new XElement(main + "users", new XAttribute("count", "0"))));
    }

    /// <summary>Takes a workbook's history away, with the list of its users.</summary>
    public static void Delete(OpcPackage package, Dictionary<string, byte[]?> parts, string book)
    {
        foreach (var link in package.Relationships(book).Where(r => !r.External && (r.Is("revisionHeaders") || r.Is("usernames"))).ToList())
        {
            foreach (var log in package.Relationships(link.Target).Where(r => !r.External && r.Is("revisionLog")).ToList())
                PackageParts.Remove(package, parts, link.Target, log);
            var links = OpcPackage.RelationshipsPart(link.Target);
            if (package.Exists(links) || parts.ContainsKey(links))
                parts[links] = null;
            PackageParts.Remove(package, parts, book, link);
        }
    }

    /// <summary>For how many days changes are kept.</summary>
    public int Days
    {
        get => int.TryParse((string?)Root.Attribute("preserveHistory"), NumberStyles.None, CultureInfo.InvariantCulture, out var days) ? days : 30;
        set => Root.SetAttributeValue("preserveHistory", value == 30 ? null : value);
    }

    /// <summary>Takes out what was saved before a time, with its logs; the last save stays (measured). How many are gone.</summary>
    public int Forget(OpcPackage package, Dictionary<string, byte[]?> parts, DateTime before)
    {
        var old = Saves.SkipLast(1).Where(s => s.Time < before).ToList();
        foreach (var save in old)
        {
            save.Header.Remove();
            Saves.Remove(save);
            if (save.Part != null && package.Relationships(Part).FirstOrDefault(r => !r.External && string.Equals(r.Target, save.Part, StringComparison.OrdinalIgnoreCase)) is { } link)
                PackageParts.Remove(package, parts, Part, link);
        }
        WriteHeaders(parts);
        return old.Count;
    }

    static Relationship? UsersLink(OpcPackage package, string book) => package.Relationships(book).FirstOrDefault(r => r.Is("usernames") && !r.External && package.Exists(r.Target));

    /// <summary>Those who have a shared workbook open.</summary>
    public static List<SharedUser> Users(OpcPackage package, string book) =>
        UsersLink(package, book) is { } link && Parsed(package, link.Target) is { } root ? [.. root.Elements(root.Name.Namespace + "userInfo").Take(MostSaves).Select(User)] : [];

    static SharedUser User(XElement element) => new((string?)element.Attribute("name") ?? "",
        DateTime.TryParse((string?)element.Attribute("dateTime"), CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var time) ? time : default) { Id = (string?)element.Attribute("id") ?? "" };

    /// <summary>Takes a user off the list.</summary>
    public static void Remove(OpcPackage package, Dictionary<string, byte[]?> parts, string book, SharedUser user)
    {
        if (UsersLink(package, book) is not { } link || Parsed(package, link.Target) is not { } root)
            return;
        root.Elements(root.Name.Namespace + "userInfo").FirstOrDefault(e => User(e) == user)?.Remove();
        root.SetAttributeValue("count", root.Elements().Count());
        parts[link.Target] = PackageParts.Bytes(new XDocument(root));
    }

    static string NewGuid() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    /// <summary>
    /// Writes a save's log as a part of its own and its header behind the others. The headers name the last save, the number of
    /// the last change and how many times the workbook was saved (measured; Excel names the first and the last number of a
    /// save's changes, only one where it has one).
    /// </summary>
    /// <param name="parts">The parts that differ from the package's (see <see cref="PackageParts"/>).</param>
    public void Write(OpcPackage package, Dictionary<string, byte[]?> parts, Save save)
    {
        XNamespace relations = Root.Elements().Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Name.NamespaceName ?? RelationshipTypes[..^1];
        var number = Saves.Count;
        do
            save.Part = PackageParts.Sibling(Part, $"revisionLog{number++}.xml");
        while (parts.ContainsKey(save.Part) || package.Exists(save.Part));
        parts[save.Part] = PackageParts.Bytes(new XDocument(new XElement(Main + "revisions", new XAttribute(XNamespace.Xmlns + "r", relations.NamespaceName), save.Records.Select(r => r.Element))));
        var id = PackageParts.Add(package, parts, Part, save.Part, "revisionLog", ContentTypes + "revisionLog+xml");
        var header = save.Header;
        header.SetAttributeValue(relations + "id", id);
        var numbers = save.Records.Where(r => r.Id > 0 && r.Name != "rcft").Select(r => r.Id).ToList();
        if (numbers.Count > 0)
            header.SetAttributeValue("minRId", numbers.Min());
        if (numbers.Count > 1)
            header.SetAttributeValue("maxRId", numbers.Max());
        Root.Add(header);
        Root.SetAttributeValue("guid", (string?)header.Attribute("guid"));
        Root.SetAttributeValue("diskRevisions", "1");
        Root.SetAttributeValue("revisionId", numbers.Append(Number(Root, "revisionId")).Max());
        Root.SetAttributeValue("version", Number(Root, "version") + 1);
        WriteHeaders(parts);
    }

    /// <summary>Writes the headers as they are now.</summary>
    public void WriteHeaders(Dictionary<string, byte[]?> parts) => parts[Part] = PackageParts.Bytes(new XDocument(Root));

    /// <summary>Marks changes as reviewed, each in the header of the save it is from.</summary>
    public void Review(IReadOnlySet<int> changes)
    {
        foreach (var save in Saves)
        {
            var added = save.Records.Where(r => r.Id > 0 && r.Name != "rcft" && changes.Contains(r.Id)).Select(r => r.Id).ToHashSet();
            if (added.Count == 0 || added.IsSubsetOf(save.Reviewed))
                continue;
            added.UnionWith(save.Reviewed);
            save.Reviewed.Clear();
            save.Reviewed.AddRange(added.Order());
            save.Header.Elements(Main + "reviewedList").Remove();
            var list = new XElement(Main + "reviewedList", new XAttribute("count", added.Count), save.Reviewed.Select(n => new XElement(Main + "reviewed", new XAttribute("rId", n))));
            if (save.Header.Element(Main + "sheetIdMap") is { } map)
                map.AddAfterSelf(list);
            else
                save.Header.AddFirst(list);
        }
    }

    /// <summary>A part as XML; null for one that is none, or that is nested deeper than any history is (reading such a one takes time by the square of its depth).</summary>
    static XElement? Parsed(OpcPackage package, string part)
    {
        try
        {
            using (var reader = XmlReader.Create(new MemoryStream(package.ReadBytes(part), false)))
            {
                while (reader.Read())
                {
                    if (reader.Depth > Deepest)
                        return null;
                }
            }
            return package.ReadXml(part).Root;
        }
        catch (Exception e) when (e is XmlException or InvalidDataException) { return null; }
    }

    public static int Number(XElement element, string name) =>
        int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0;

    public static bool Flag(XElement element, string name, bool otherwise = false) =>
        (string?)element.Attribute(name) is { } value ? value is "1" or "true" : otherwise;
}
