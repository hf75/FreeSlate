using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// What a workbook keeps its queries in ([MS-QDEFF]): a custom XML part with one element, DataMashup, whose text is a
/// binary in base64. The binary holds a package of its own with the section document the formulas stand in, what the user
/// allows the queries, data about each query (where it loads to, what its last load gave), and a checksum over the first
/// two that only the user's Windows can make: without it Excel takes what it allows by itself, which is what the
/// specification asks of a reader.
/// </summary>
sealed class Mashup
{
    public const string Namespace = "http://schemas.microsoft.com/DataMashup";
    const string SectionPart = "/Formulas/Section1.m", ConfigPart = "/Config/Package.xml";

    /// <summary>The largest binary read; a part of a file that says it holds more is damaged.</summary>
    const int Longest = 1 << 28;

    /// <summary>The attributes of the element beside its namespace: an id Excel sends home.</summary>
    string? id;
    byte[] package = [], permissions = [], content = [], bindings = [0];

    /// <summary>The section document as the package has it.</summary>
    string written = "";

    /// <summary>The section document the formulas stand in; what is changed of it is written with the part.</summary>
    public required MashupSection Section
    {
        get;
        init
        {
            field = value;
            written = value.Text;
        }
    }

    public required MashupMetadata Metadata { get; init; }

    /// <summary>Whether what several sources give may be combined only where their privacy allows it, which Excel holds to unless the user turns it off.</summary>
    public bool Firewall
    {
        get => Permission()?.Value.Trim() is not ("false" or "0");
        set
        {
            if (value == Firewall)
                return;
            permissions = Permissions(value);
            // The checksum covers what is allowed too.
            bindings = [0];
        }
    }

    XElement? Permission()
    {
        try
        {
            return Xml(permissions)?.Root?.Elements().FirstOrDefault(e => e.Name.LocalName == "FirewallEnabled");
        }
        catch (XmlException)
        {
            return null;
        }
    }

    static byte[] Permissions(bool firewall) => [0xEF, 0xBB, 0xBF, .. Encoding.UTF8.GetBytes(
        $"{Head}<PermissionList {Schemas}><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>{(firewall ? "true" : "false")}</FirewallEnabled></PermissionList>")];

    /// <summary>The culture texts are read as numbers and dates in, "de-DE"; null where the file names none.</summary>
    public string? Culture { get; private init; }

    /// <summary>An empty container as Excel writes one for a workbook's first query.</summary>
    public static Mashup New(string culture)
    {
        using var zip = new MemoryStream();
        using (var archive = new System.IO.Compression.ZipArchive(zip, System.IO.Compression.ZipArchiveMode.Create, true))
        {
            Put("Config/Package.xml", $"{Head}<Package {Schemas}><Version>{Version}</Version><MinVersion>{MinVersion}</MinVersion><Culture>{culture}</Culture></Package>", true);
            Put("[Content_Types].xml", $"{Head}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"text/xml\" /><Default Extension=\"m\" ContentType=\"application/x-ms-m\" /></Types>", true);
            Put("Formulas/Section1.m", SectionText.Empty, false);

            void Put(string name, string text, bool mark)
            {
                var entry = archive.CreateEntry(name, System.IO.Compression.CompressionLevel.Optimal);
                entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var stream = entry.Open();
                if (mark)
                    stream.Write([0xEF, 0xBB, 0xBF]);
                stream.Write(Encoding.UTF8.GetBytes(text));
            }
        }
        return new Mashup
        {
            package = zip.ToArray(), Culture = culture, Metadata = MashupMetadata.New(), Section = MashupSection.Parse(SectionText.Empty),
            permissions = Permissions(true),
            content = EmptyZip,
        };
    }

    internal const string Head = "<?xml version=\"1.0\" encoding=\"utf-8\"?>",
        Schemas = "xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"";

    /// <summary>What Excel is told of the maker of a new container: the oldest version of its queries that reads it, which it writes itself, and that one again.</summary>
    const string Version = "2.21.0.0", MinVersion = "2.21.0.0";

    /// <summary>A ZIP file without entries: its directory's end alone.</summary>
    static readonly byte[] EmptyZip = [0x50, 0x4B, 5, 6, .. new byte[18]];

    /// <summary>Whether the bytes of a custom XML part begin as the queries' does, in any of the encodings such parts are written in.</summary>
    public static bool Is(ReadOnlySpan<byte> part)
    {
        var start = part[..Math.Min(part.Length, 1024)];
        return start.IndexOf("DataMashup"u8) >= 0 || start.IndexOf(Encoding.Unicode.GetBytes("DataMashup")) >= 0 || start.IndexOf(Encoding.BigEndianUnicode.GetBytes("DataMashup")) >= 0;
    }

    /// <summary>Reads the part.</summary>
    /// <exception cref="InvalidDataException">The part is damaged.</exception>
    public static Mashup Read(byte[] part)
    {
        byte[] bytes;
        string? id;
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(part, false), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            var root = XDocument.Load(reader).Root!;
            if (root.Name.LocalName != "DataMashup")
                throw new InvalidDataException("The part holds no queries.");
            id = (string?)root.Attribute("sqmid");
            bytes = Convert.FromBase64String(root.Value);
        }
        catch (Exception e) when (e is XmlException or FormatException)
        {
            throw new InvalidDataException("The part of the workbook's queries cannot be read.", e);
        }
        var at = 4;
        var (package, permissions, metadata, bindings) = (Next(), Next(), Next(), at < bytes.Length ? Next() : [0]);
        using var inner = Inner(package);
        MashupSection section;
        try
        {
            section = inner.Exists(SectionPart) ? MashupSection.Parse(Decoded(inner.ReadBytes(SectionPart))) : throw new InvalidDataException("The workbook's queries have no formulas.");
        }
        catch (MashupSyntaxException wrong)
        {
            // Excel lists none of the queries either where one formula cannot be read (measured: shared B = let x = ;).
            throw new InvalidDataException("The formulas of the workbook's queries cannot be read.", wrong);
        }
        string? culture = null;
        try
        {
            culture = inner.Exists(ConfigPart) ? Xml(inner.ReadBytes(ConfigPart))?.Root?.Elements().FirstOrDefault(e => e.Name.LocalName == "Culture")?.Value : null;
        }
        catch (XmlException)
        {
        }
        var (data, content) = MashupMetadata.Read(metadata);
        return new Mashup { id = id, package = package, permissions = permissions, bindings = bindings, Section = section, Metadata = data, content = content, Culture = culture };

        byte[] Next()
        {
            if (bytes.Length - at < 4)
                throw new InvalidDataException("The part of the workbook's queries ends too early.");
            var length = BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(at));
            at += 4;
            if (length > Longest || length > bytes.Length - at)
                throw new InvalidDataException("The part of the workbook's queries ends too early.");
            at += (int)length;
            return bytes[(at - (int)length)..at];
        }
    }

    static OpcPackage Inner(byte[] package)
    {
        try
        {
            return new OpcPackage(new MemoryStream(package, false));
        }
        catch (Exception e) when (e is XmlException or InvalidDataException)
        {
            throw new InvalidDataException("The package of the workbook's queries cannot be read.", e);
        }
    }

    internal static string Decoded(byte[] bytes) => bytes is [0xEF, 0xBB, 0xBF, ..] ? Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3) : Encoding.UTF8.GetString(bytes);

    internal static XDocument? Xml(byte[] bytes)
    {
        if (bytes.Length == 0)
            return null;
        using var reader = XmlReader.Create(new MemoryStream(bytes, false), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        return XDocument.Load(reader);
    }

    /// <summary>
    /// The part's bytes. Where the formulas are as they were read, the package is too, and the checksum over it holds;
    /// with other formulas nobody but the user's Excel can make one.
    /// </summary>
    public byte[] Write()
    {
        if (Section.Text != written)
        {
            using var inner = Inner(package);
            inner.Replace(SectionPart, Encoding.UTF8.GetBytes(Section.Text));
            using var saved = new MemoryStream();
            inner.Save(saved);
            (package, bindings, written) = (saved.ToArray(), [0], Section.Text);
        }
        using var made = new MemoryStream();
        made.Write([0, 0, 0, 0]);
        var data = Metadata.Write(content);
        Span<byte> length = stackalloc byte[4];
        foreach (var piece in new[] { package, permissions, data, bindings })
        {
            BinaryPrimitives.WriteInt32LittleEndian(length, piece.Length);
            made.Write(length);
            made.Write(piece);
        }
        // Excel writes the part in UTF-16 with a byte order mark.
        var text = new StringBuilder("<?xml version=\"1.0\" encoding=\"utf-16\"?><DataMashup ");
        if (id != null)
            text.Append("sqmid=\"").Append(System.Security.SecurityElement.Escape(id)).Append("\" ");
        text.Append("xmlns=\"").Append(Namespace).Append("\">").Append(Convert.ToBase64String(made.GetBuffer(), 0, (int)made.Length)).Append("</DataMashup>");
        return [0xFF, 0xFE, .. Encoding.Unicode.GetBytes(text.ToString())];
    }
}

/// <summary>
/// The data a workbook keeps about its queries: one item for all of them, one for each query and one for each of its steps,
/// with entries of a name and a value whose first letter says what it is (l a whole number or yes and no, f a number,
/// s a text, d a time, c the name of a binary).
/// </summary>
sealed class MashupMetadata
{
    readonly XDocument document;

    MashupMetadata(XDocument document) => this.document = document;

    public static MashupMetadata New() => new(XDocument.Parse(
        $"<LocalPackageMetadataFile {Mashup.Schemas}><Items><Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation><StableEntries /></Item></Items></LocalPackageMetadataFile>"));

    /// <summary>Reads the data and the package of binaries behind it; data nobody can read is left out.</summary>
    public static (MashupMetadata Data, byte[] Content) Read(byte[] bytes)
    {
        if (bytes.Length < 8 || BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(4)) is var length && length > bytes.Length - 8)
            return (New(), []);
        try
        {
            var document = Mashup.Xml(bytes[8..(8 + (int)length)]);
            var rest = bytes.AsSpan(8 + (int)length);
            var content = rest.Length >= 4 && BinaryPrimitives.ReadUInt32LittleEndian(rest) <= rest.Length - 4 ? rest.Slice(4, (int)BinaryPrimitives.ReadUInt32LittleEndian(rest)).ToArray() : [];
            return (document?.Root == null ? New() : new MashupMetadata(document), content);
        }
        catch (XmlException)
        {
            return (New(), []);
        }
    }

    public byte[] Write(byte[] content)
    {
        var text = Encoding.UTF8.GetBytes(Mashup.Head + document.Root!.ToString(SaveOptions.DisableFormatting));
        var made = new byte[8 + 3 + text.Length + 4 + content.Length];
        BinaryPrimitives.WriteInt32LittleEndian(made.AsSpan(4), 3 + text.Length);
        (made[8], made[9], made[10]) = (0xEF, 0xBB, 0xBF);
        text.CopyTo(made, 11);
        BinaryPrimitives.WriteInt32LittleEndian(made.AsSpan(11 + text.Length), content.Length);
        content.CopyTo(made, 15 + text.Length);
        return made;
    }

    XNamespace Main => document.Root!.Name.Namespace;

    XElement Items
    {
        get
        {
            var root = document.Root!;
            if (root.Element(Main + "Items") is { } items)
                return items;
            root.Add(items = new XElement(Main + "Items"));
            return items;
        }
    }

    /// <summary>The path of an item: that of the section and the query, and of a step, each name with its signs as in an address.</summary>
    static string Path(string query, string? step = null) => "Section1/" + Uri.EscapeDataString(query) + (step == null ? "" : "/" + Uri.EscapeDataString(step));

    /// <summary>The names in an item's path, the section's first; none for the item of all queries.</summary>
    string[] Names(XElement item) => item.Element(Main + "ItemLocation") is { } place && (string?)place.Element(Main + "ItemType") == "Formula" && (string?)place.Element(Main + "ItemPath") is { } path
        ? path.Split('/') : [];

    static bool Same(string escaped, string name) => Uri.UnescapeDataString(escaped) == name;

    /// <summary>The item of a query; of all queries where none is given.</summary>
    XElement? ItemOf(string? query)
    {
        foreach (var item in Items.Elements(Main + "Item"))
        {
            if (query == null ? (string?)item.Element(Main + "ItemLocation")?.Element(Main + "ItemType") == "AllFormulas" : Names(item) is [_, var name] && Same(name, query))
                return item;
        }
        return null;
    }

    IEnumerable<XElement> StepsOf(string query) => Items.Elements(Main + "Item").Where(item => Names(item) is [_, var name, _] && Same(name, query));

    XElement Made(string? query, string? step = null)
    {
        var item = new XElement(Main + "Item",
            new XElement(Main + "ItemLocation", new XElement(Main + "ItemType", query == null ? "AllFormulas" : "Formula"), new XElement(Main + "ItemPath", query == null ? null : Path(query, step))),
            new XElement(Main + "StableEntries"));
        return item;
    }

    /// <summary>An entry's value with the letter before it; null where there is none.</summary>
    public string? this[string? query, string name]
    {
        get => (string?)ItemOf(query)?.Element(Main + "StableEntries")?.Elements(Main + "Entry").FirstOrDefault(e => (string?)e.Attribute("Type") == name)?.Attribute("Value");
        set
        {
            var item = ItemOf(query);
            if (item == null)
            {
                if (value == null)
                    return;
                item = Made(query);
                if (query == null)
                    Items.AddFirst(item);
                else
                    Items.Add(item);
            }
            var entries = item.Element(Main + "StableEntries");
            if (entries == null)
                item.Add(entries = new XElement(Main + "StableEntries"));
            var entry = entries.Elements(Main + "Entry").FirstOrDefault(e => (string?)e.Attribute("Type") == name);
            if (value == null)
                entry?.Remove();
            else if (entry == null)
                entries.Add(new XElement(Main + "Entry", new XAttribute("Type", name), new XAttribute("Value", value)));
            else
                entry.SetAttributeValue("Value", value);
        }
    }

    public string? Text(string? query, string name) => this[query, name] is ['s', ..] value ? value[1..] : null;

    public long? Number(string? query, string name) =>
        this[query, name] is ['l', ..] value && long.TryParse(value.AsSpan(1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) ? number : null;

    public bool Flag(string? query, string name) => Number(query, name) is not (null or 0);

    public DateTime? Time(string? query, string name) =>
        this[query, name] is ['d', ..] value && DateTime.TryParse(value.AsSpan(1), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var time) ? time : null;

    public void SetText(string? query, string name, string value) => this[query, name] = "s" + value;

    public void SetNumber(string? query, string name, long value) => this[query, name] = "l" + value.ToString(CultureInfo.InvariantCulture);

    public void SetFlag(string? query, string name, bool value) => SetNumber(query, name, value ? 1 : 0);

    public void SetTime(string? query, string name, DateTime value) =>
        this[query, name] = "d" + value.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fffffff'Z'", CultureInfo.InvariantCulture);

    /// <summary>Whether there is an item of a query.</summary>
    public bool Has(string query) => ItemOf(query) != null;

    /// <summary>Lists a query's steps behind it, as Excel writes them: one item without entries for each; what an item of a step there says stays.</summary>
    public void SetSteps(string query, IEnumerable<string> steps)
    {
        if (ItemOf(query) is not { } item)
            Items.Add(item = Made(query));
        var known = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var step in StepsOf(query).ToList())
        {
            known.TryAdd(Uri.UnescapeDataString(Names(step)[2]), step);
            step.Remove();
        }
        var after = item;
        foreach (var name in steps)
        {
            if (!known.Remove(name, out var step))
                step = Made(query, name);
            after.AddAfterSelf(step);
            after = step;
        }
    }

    public void Remove(string query)
    {
        foreach (var step in StepsOf(query).ToList())
            step.Remove();
        ItemOf(query)?.Remove();
    }

    /// <summary>Gives another query what is said of one, its steps included.</summary>
    public void Copy(string query, string name)
    {
        Remove(name);
        foreach (var item in new[] { ItemOf(query) }.OfType<XElement>().Concat(StepsOf(query)).ToList())
        {
            var copy = new XElement(item);
            copy.Element(Main + "ItemLocation")!.SetElementValue(Main + "ItemPath", Names(item) is [_, _, var step] ? Path(name) + "/" + step : Path(name));
            Items.Add(copy);
        }
    }

    public void Rename(string query, string name)
    {
        foreach (var step in StepsOf(query).ToList())
            step.Element(Main + "ItemLocation")!.SetElementValue(Main + "ItemPath", Path(name) + "/" + Names(step)[2]);
        ItemOf(query)?.Element(Main + "ItemLocation")!.SetElementValue(Main + "ItemPath", Path(name));
    }
}
