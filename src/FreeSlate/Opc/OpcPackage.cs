using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Opc;

public sealed record Relationship(string Id, string Type, string Target, bool External)
{
    /// <summary>True if the relationship type ends with the given name, e.g. "slideLayout" (transitional and strict URIs).</summary>
    public bool Is(string typeName) => Type.EndsWith("/" + typeName, StringComparison.Ordinal);
}

/// <summary>The parts a package was given new bytes for and those taken away, at a moment.</summary>
sealed class PackageChanges(IReadOnlyDictionary<string, byte[]> replaced, IReadOnlySet<string> removed)
{
    public readonly IReadOnlyDictionary<string, byte[]> Replaced = replaced;
    public readonly IReadOnlySet<string> Removed = removed;

    public bool Same(PackageChanges other) => ReferenceEquals(this, other)
        || Replaced.Count == other.Replaced.Count && Removed.SetEquals(other.Removed)
        && Replaced.All(p => other.Replaced.TryGetValue(p.Key, out var bytes) && (ReferenceEquals(bytes, p.Value) || bytes.AsSpan().SequenceEqual(p.Value)));
}

/// <summary>
/// A tolerant reader for Open Packaging Conventions packages (ECMA-376 Part 2): parts, content types and
/// relationships of a ZIP container. Part names are absolute ("/ppt/slides/slide1.xml") and case-insensitive.
/// </summary>
public sealed class OpcPackage : IDisposable
{
    const string RelationshipsNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    const string ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";

    readonly Stream source;
    readonly ZipArchive zip;
    readonly Dictionary<string, ZipArchiveEntry> entries;
    readonly Dictionary<string, List<Relationship>> relationships = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, string> defaults = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, string> overrides = new(StringComparer.OrdinalIgnoreCase);

    public OpcPackage(Stream stream)
    {
        source = stream;
        zip = new ZipArchive(stream, ZipArchiveMode.Read);
        entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in zip.Entries)
            entries[PartName(entry)] = entry;

        if (entries.ContainsKey(ContentTypesPart))
            ReadContentTypes();
    }

    /// <summary>A package over the archive of another one, without what that one was changed in.</summary>
    OpcPackage(OpcPackage other)
    {
        (source, zip, entries) = (other.source, other.zip, other.entries);
        if (entries.ContainsKey(ContentTypesPart))
            ReadContentTypes();
    }

    /// <summary>The package as it was opened, whatever was changed in it since; it closes with this one.</summary>
    internal OpcPackage Opened() => replaced.Count == 0 && removed.Count == 0 ? this : new OpcPackage(this);

    /// <summary>A package that says now what this one says, to be changed by itself; it closes with this one.</summary>
    internal OpcPackage Copy()
    {
        var copy = new OpcPackage(this);
        copy.Restore(Changes);
        return copy;
    }

    /// <summary>Whether the package had a part when it was opened.</summary>
    internal bool Had(string partName) => entries.ContainsKey(partName);

    /// <summary>The name of a part as the archive writes it, percent signs and all, which is its address.</summary>
    internal string Address(string partName) => entries.TryGetValue(partName, out var entry) && !replaced.ContainsKey(partName) ? "/" + entry.FullName.Replace('\\', '/') : Coded(partName);

    /// <summary>
    /// A part's name as an archive writes it. Office opens no file in which one of ! ' ( ) * ~ is written by its number, though the
    /// addresses of today may do so (measured with Word, Excel and PowerPoint).
    /// </summary>
    internal static string Coded(string name) => Uri.EscapeDataString(name).Replace("%2F", "/", StringComparison.Ordinal).Replace("%21", "!", StringComparison.Ordinal).Replace("%27", "'", StringComparison.Ordinal)
        .Replace("%28", "(", StringComparison.Ordinal).Replace("%29", ")", StringComparison.Ordinal).Replace("%2A", "*", StringComparison.Ordinal);

    /// <summary>Whether the archive has two entries of one name: another program may read the other one.</summary>
    internal bool Ambiguous => zip.Entries.Count != entries.Count;

    /// <summary>The part that names the content types of the others.</summary>
    public const string ContentTypesPart = "/[Content_Types].xml";

    /// <summary>The content types of the parts (by extension, and by part name where they differ), as the package reads now.</summary>
    void ReadContentTypes()
    {
        defaults.Clear();
        overrides.Clear();
        using var s = new MemoryStream(ReadBytes(ContentTypesPart), false);
        var doc = BoundedXml.Load(s);
        foreach (var d in doc.Root!.Elements(XName.Get("Default", ContentTypesNs)))
            defaults[(string?)d.Attribute("Extension") ?? ""] = (string?)d.Attribute("ContentType") ?? "";
        foreach (var o in doc.Root!.Elements(XName.Get("Override", ContentTypesNs)))
            overrides[(string?)o.Attribute("PartName") ?? ""] = (string?)o.Attribute("ContentType") ?? "";
    }

    /// <summary>
    /// Opens a package file; a password-protected one (a compound file with an encrypted package) is decrypted
    /// first with the password, or with Office's default password when none is given (catalog: package.encryption).
    /// An OpenDocument text, presentation or drawing opens as the package it becomes (see Odf/OdfReader).
    /// </summary>
    /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
    public static OpcPackage Open(string path, string? password = null)
    {
        // A file Word, Excel or PowerPoint has open is read all the same, as they read one another program has open.
        var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        var head = new byte[Odf.OdfReader.Head];
        var length = stream.ReadAtLeast(head, head.Length, throwOnEndOfStream: false);
        stream.Position = 0;
        if (!(length >= 8 && head[0] == 0xD0 && head[1] == 0xCF) && !Odf.OdfPackage.Might(head.AsSpan(0, length)))
            return new OpcPackage(stream);
        using (stream)
        {
            var bytes = new byte[stream.Length];
            stream.ReadExactly(bytes);
            return Open(bytes, password);
        }
    }

    /// <summary>
    /// Opens a package from the bytes of its file (see Open), which it reads from memory: the file can be written while
    /// the package is open.
    /// </summary>
    /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
    public static OpcPackage Open(byte[] bytes, string? password = null)
    {
        if (bytes is [0xD0, 0xCF, _, _, _, _, _, _, ..])
            return Decrypted(bytes, password);
        bytes = Odf.OdfReader.Package(bytes, password, out var foreign, out var signed) ?? bytes;
        return new OpcPackage(new MemoryStream(bytes, writable: false)) { origin = bytes, Foreign = foreign, Signed = signed };
    }

    /// <summary>Opens a package from the bytes of its file, where that is encrypted for the holders of OpenPGP keys with one of these, else as Open does.</summary>
    /// <exception cref="PasswordException">The file is not encrypted for the key, or takes a password.</exception>
    internal static OpcPackage Open(byte[] bytes, OpenPgpKey key)
    {
        var plain = Odf.OdfPackage.Unlocked(bytes, key, out var signed);
        var package = Open(plain);
        // Its signatures were made of the file as it was enciphered.
        if (!ReferenceEquals(plain, bytes))
            package.Signed = signed;
        return package;
    }

    /// <summary>The file of OpenDocument the package was made of (see Odf/OdfReader), without its password; null for one that was none.</summary>
    internal byte[]? Foreign { get; private init; }

    /// <summary>The signatures of that file; null where it has none.</summary>
    internal Odf.OdfSigned? Signed { get; set; }

    /// <summary>The bytes of the package as it was opened, where it was opened from bytes.</summary>
    internal byte[]? Origin => origin;

    /// <summary>The core properties of the document in a file (see Open), without making a package of one of OpenDocument's; null where it has none.</summary>
    /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
    internal static XElement? CoreProperties(string path, string? password)
    {
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        {
            var head = new byte[Odf.OdfReader.Head];
            if (Odf.OdfPackage.Might(head.AsSpan(0, stream.ReadAtLeast(head, head.Length, throwOnEndOfStream: false))))
            {
                var bytes = new byte[stream.Length];
                stream.Position = 0;
                stream.ReadExactly(bytes);
                if (Odf.OdfReader.Properties(bytes, password) is { } said)
                    return said;
            }
        }
        using var package = Open(path, password);
        return package.FirstRelationship("/", "core-properties")?.Target is { } part && package.Exists(part) ? package.ReadXml(part).Root : null;
    }

    static OpcPackage Decrypted(byte[] bytes, string? password)
    {
        var decrypted = Decrypt(bytes, password);
        return new OpcPackage(new MemoryStream(decrypted, writable: false)) { origin = decrypted };
    }

    /// <summary>Whether a compound file holds a package encrypted with a password.</summary>
    internal static bool IsEncrypted(byte[] bytes) => OfficeCrypto.IsEncrypted(new CompoundFile(bytes));

    /// <summary>The bytes of the package a compound file holds encrypted.</summary>
    /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
    internal static byte[] Decrypt(byte[] bytes, string? password)
    {
        var file = new CompoundFile(bytes);
        if (!OfficeCrypto.IsEncrypted(file))
            throw new InvalidDataException("The file is a compound file without an encrypted package (a binary .ppt?).");
        return OfficeCrypto.Decrypt(file, password);
    }

    public bool Exists(string partName) => replaced.ContainsKey(partName) || entries.ContainsKey(partName) && !removed.Contains(partName);

    /// <summary>A part's bytes as ReadBytes gives them, kept where asked: reading the part as XML takes them then (see ReadXml), not unpacking it again.</summary>
    public byte[] ReadBytes(string partName, bool keep)
    {
        var bytes = ReadBytes(partName);
        if (keep)
            kept[partName] = bytes;
        return bytes;
    }

    /// <summary>The bytes of parts kept as they were read (see ReadBytes).</summary>
    readonly Dictionary<string, byte[]> kept = new(StringComparer.OrdinalIgnoreCase);

    public byte[] ReadBytes(string partName)
    {
        if (replaced.TryGetValue(partName, out var bytes))
            return bytes;
        if (removed.Contains(partName))
            throw new KeyNotFoundException($"The part {partName} was taken away.");
        if (kept.TryGetValue(partName, out var read))
            return read;
        return Original(partName) ?? throw new KeyNotFoundException($"The package has no part {partName}.");
    }

    /// <summary>How a part begins: as many of its bytes as asked for, or as many as it has. The rest is not unpacked.</summary>
    public byte[] ReadStart(string partName, int count)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        if (replaced.ContainsKey(partName) || removed.Contains(partName) || kept.ContainsKey(partName) || !entries.TryGetValue(partName, out var entry))
            return ReadBytes(partName) is var whole && whole.Length > count ? whole[..count] : whole;
        using var stream = entry.Open();
        var start = new byte[(int)Math.Min(count, Math.Max(0, entry.Length))];
        return start[..stream.ReadAtLeast(start, start.Length, throwOnEndOfStream: false)];
    }

    /// <summary>A part's bytes as the package had them when it was opened, null for a part it did not have.</summary>
    public byte[]? Original(string partName)
    {
        if (!entries.TryGetValue(partName, out var entry))
            return null;
        using var stream = entry.Open();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    /// <summary>The names of the package's parts as it reads now.</summary>
    public IEnumerable<string> PartNames => entries.Keys.Where(n => !removed.Contains(n) && !replaced.ContainsKey(n)).Concat(replaced.Keys);

    /// <summary>The parts given new bytes (see Replace), by part name, and those taken away (see Remove).</summary>
    readonly Dictionary<string, byte[]> replaced = new(StringComparer.OrdinalIgnoreCase);
    readonly HashSet<string> removed = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Gives a part new bytes, or adds it: reading and saving take them from now on; new content types (a part of its
    /// own) and relationships are read from new bytes of their parts.
    /// </summary>
    public void Replace(string partName, byte[] bytes)
    {
        kept.Remove(partName);
        replaced[partName] = bytes;
        removed.Remove(partName);
        Changed(partName);
    }

    /// <summary>Takes a part away: it no longer exists, and saving leaves it out.</summary>
    public void Remove(string partName)
    {
        kept.Remove(partName);
        replaced.Remove(partName);
        if (entries.ContainsKey(partName))
            removed.Add(partName);
        Changed(partName);
    }

    void Changed(string partName)
    {
        changes = null;
        if (partName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            relationships.Clear();
        else if (string.Equals(partName, ContentTypesPart, StringComparison.OrdinalIgnoreCase) && Exists(ContentTypesPart))
            ReadContentTypes();
    }

    PackageChanges? changes;

    /// <summary>What the package says otherwise than its file, to be kept and put back (see Restore): the same object as long as nothing changes.</summary>
    internal PackageChanges Changes => changes ??= new PackageChanges(
        new Dictionary<string, byte[]>(replaced, StringComparer.OrdinalIgnoreCase), new HashSet<string>(removed, StringComparer.OrdinalIgnoreCase));

    /// <summary>Gives the package the changes it had at a moment; the names of the parts that are others now.</summary>
    internal IReadOnlyCollection<string> Restore(PackageChanges kept)
    {
        if (ReferenceEquals(kept, changes))
            return [];
        var others = replaced.Where(p => !kept.Replaced.TryGetValue(p.Key, out var bytes) || !ReferenceEquals(bytes, p.Value)).Select(p => p.Key)
            .Concat(kept.Replaced.Keys.Where(n => !replaced.ContainsKey(n))).Concat(removed.Where(n => !kept.Removed.Contains(n))).Concat(kept.Removed.Where(n => !removed.Contains(n)))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        replaced.Clear();
        foreach (var (name, bytes) in kept.Replaced)
            replaced[name] = bytes;
        removed.Clear();
        removed.UnionWith(kept.Removed);
        foreach (var name in others)
        {
            this.kept.Remove(name);
            Changed(name);
        }
        changes = kept;
        return others;
    }

    /// <summary>
    /// Writes the package as a ZIP file of its own (catalog: package.opc): its entries in their order, each part with its
    /// bytes as they were read or as Replace gave them, the parts it added at the end. Entries it did not change are
    /// copied as they are stored, not unpacked and packed again (a document of large photos saves in the time it takes
    /// to write it: 6.9 s before for 349 MB of JPEG photos); new bytes are deflated. A password-protected package is
    /// written without its password. With <paramref name="instead"/> a copy of it that has those parts so (null: without
    /// them), the package itself staying as it is.
    /// </summary>
    public void Save(Stream output, IReadOnlyDictionary<string, byte[]?>? instead = null)
    {
        var (gone, given) = (removed, replaced);
        if (instead != null)
        {
            gone = new HashSet<string>(removed, StringComparer.OrdinalIgnoreCase);
            given = new Dictionary<string, byte[]>(replaced, StringComparer.OrdinalIgnoreCase);
            foreach (var (name, bytes) in instead)
            {
                if (bytes != null)
                {
                    given[name] = bytes;
                    gone.Remove(name);
                }
                else
                {
                    given.Remove(name);
                    if (entries.ContainsKey(name))
                        gone.Add(name);
                }
            }
        }
        given = Typed(given);
        var records = ZipStore.Records(source);
        var entryList = zip.Entries;
        var added = given.Keys.Count(name => !entries.ContainsKey(name));
        if (records == null || records.Count != entryList.Count || records.Count + added >= 0xFFFF
            || source.Length + given.Values.Sum(b => (long)b.Length) + 0x1000000 >= uint.MaxValue
            || records.Zip(entryList).Any(pair => pair.First.Name.All(b => b < 0x80) && Encoding.ASCII.GetString(pair.First.Name) != pair.Second.FullName))
        {
            Repack(output, gone, given);
            return;
        }
        var writer = new ZipStore.Writer(output);
        var written = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var k = 0; k < records.Count; k++)
        {
            var (entry, record) = (entryList[k], records[k]);
            var name = PartName(entry);
            written.Add(name);
            if (gone.Contains(name))
                continue;
            if (given.TryGetValue(name, out var bytes))
                writer.Add(record.Name, record.Flags, record.Time, record.Date, bytes);
            else if (record.Method is 0 or 8)
                writer.Copy(source, record);
            else
            {
                // Packed in a way that is not copied (Deflate64 …): unpacked and deflated.
                using var stream = entry.Open();
                using var buffer = new MemoryStream();
                stream.CopyTo(buffer);
                writer.Add(record.Name, record.Flags, record.Time, record.Date, buffer.ToArray());
            }
        }
        var (time, date) = ZipStore.DosTime(DateTime.Now);
        foreach (var (name, bytes) in given)
        {
            if (written.Contains(name))
                continue;
            var (entryName, flags) = ZipStore.Name(Coded(name.TrimStart('/')));
            writer.Add(entryName, flags, time, date, bytes);
        }
        writer.Finish();
    }

    /// <summary>What the parts that hold relationships are.</summary>
    internal const string RelationshipsType = "application/vnd.openxmlformats-package.relationships+xml";

    /// <summary>
    /// The parts a save writes anew, with a type for those of relationships that are new: a package that gives each of its own a type by
    /// itself, as LibreOffice once wrote them, has none for others, and Excel opens no file with a part without one (measured).
    /// </summary>
    Dictionary<string, byte[]> Typed(Dictionary<string, byte[]> given)
    {
        var added = given.Keys.Where(n => n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && !entries.ContainsKey(n)).ToList();
        if (added.Count == 0 || (given.GetValueOrDefault(ContentTypesPart) ?? Original(ContentTypesPart)) is not { } bytes)
            return given;
        using var stream = new MemoryStream(bytes, false);
        var types = BoundedXml.Load(stream);
        var named = types.Root!.Elements().Where(e => e.Name.LocalName == "Override").Select(e => (string?)e.Attribute("PartName")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        if (added.TrueForAll(named.Contains) || types.Root.Elements().Any(e => e.Name.LocalName == "Default" && string.Equals((string?)e.Attribute("Extension"), "rels", StringComparison.OrdinalIgnoreCase)))
            return given;
        types.Root.AddFirst(new XElement(types.Root.Name.Namespace + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", RelationshipsType)));
        return new Dictionary<string, byte[]>(given, StringComparer.OrdinalIgnoreCase) { [ContentTypesPart] = Xlsx.PackageParts.Bytes(types) };
    }

    /// <summary>Save through ZipArchive, every entry unpacked and deflated again: for packages ZipStore does not copy (ZIP64).</summary>
    void Repack(Stream output, HashSet<string> gone, Dictionary<string, byte[]> given)
    {
        using var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
        var written = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in zip.Entries)
        {
            var name = PartName(entry);
            written.Add(name);
            if (gone.Contains(name))
                continue;
            using var target = Created(archive, entry.FullName, entry.LastWriteTime);
            if (given.TryGetValue(name, out var bytes))
                target.Write(bytes);
            else
            {
                using var source = entry.Open();
                source.CopyTo(target);
            }
        }
        foreach (var (name, bytes) in given)
        {
            if (written.Contains(name))
                continue;
            using var target = Created(archive, Coded(name.TrimStart('/')), null);
            target.Write(bytes);
        }

        static Stream Created(ZipArchive archive, string name, DateTimeOffset? time)
        {
            var entry = archive.CreateEntry(name, CompressionLevel.Optimal);
            // ZIP keeps DOS times, 1980 to 2107.
            if (time is { Year: >= 1980 and < 2107 } at)
                entry.LastWriteTime = at;
            return entry.Open();
        }
    }

    static string PartName(ZipArchiveEntry entry) => "/" + Uri.UnescapeDataString(entry.FullName.Replace('\\', '/'));

    /// <summary>
    /// A part as XML, whitespace kept: a run of spaces (&lt;a:t&gt; &lt;/a:t&gt;) is text, and dropping it joins the words
    /// around it. With <paramref name="lines"/>, each element knows where it was read (line info), which PartText finds
    /// in the part's text to write it back.
    /// </summary>
    public XDocument ReadXml(string partName, bool lines = false)
    {
        using var stream = replaced.TryGetValue(partName, out var bytes) ? new MemoryStream(bytes, false)
            : removed.Contains(partName) ? throw new KeyNotFoundException($"The part {partName} was taken away.")
            : kept.TryGetValue(partName, out var read) ? new MemoryStream(read, false) : entries[partName].Open();
        return Strict.Transition(BoundedXml.Load(stream, lines ? LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo : LoadOptions.PreserveWhitespace));
    }

    public string ContentType(string partName)
    {
        if (overrides.TryGetValue(partName, out var type))
            return type;
        var extension = Path.GetExtension(partName).TrimStart('.');
        return defaults.TryGetValue(extension, out type) ? type : "application/octet-stream";
    }

    /// <summary>Whether the package gives a part a content type of its own or by its extension: an entry of the archive that has none, as a folder's, is no part.</summary>
    public bool HasContentType(string partName) => overrides.ContainsKey(partName) || defaults.ContainsKey(Path.GetExtension(partName).TrimStart('.'));

    /// <summary>Relationships of a part; "/" for the package relationships.</summary>
    public IReadOnlyList<Relationship> Relationships(string partName)
    {
        if (relationships.TryGetValue(partName, out var cached))
            return cached;

        var relsName = RelationshipsPart(partName);
        var list = Exists(relsName) ? Parsed(partName, ReadXml(relsName)) : [];
        relationships[partName] = list;
        return list;
    }

    /// <summary>Relationships of a part as the package had them when it was opened (see Original); none for a part it did not have.</summary>
    public IReadOnlyList<Relationship> OriginalRelationships(string partName)
    {
        if (Original(RelationshipsPart(partName)) is not { } bytes)
            return [];
        using var stream = new MemoryStream(bytes, writable: false);
        return Parsed(partName, Strict.Transition(BoundedXml.Load(stream)));
    }

    /// <summary>The relationships a part's relationships part lists, their targets resolved against the part's folder.</summary>
    internal static List<Relationship> Parsed(string partName, XDocument rels)
    {
        var list = new List<Relationship>();
        var directory = partName == "/" ? "/" : partName[..(partName.LastIndexOf('/') + 1)];
        foreach (var r in rels.Root!.Elements(XName.Get("Relationship", RelationshipsNs)))
        {
            var external = string.Equals((string?)r.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
            var target = (string?)r.Attribute("Target") ?? "";
            list.Add(new Relationship(
                (string?)r.Attribute("Id") ?? "",
                (string?)r.Attribute("Type") ?? "",
                external ? target : Resolve(directory, target),
                external));
        }
        return list;
    }

    /// <summary>The part that holds a part's relationships ("/word/_rels/document.xml.rels"); "/" for the package's.</summary>
    public static string RelationshipsPart(string partName) =>
        partName == "/" ? "/_rels/.rels" : $"{partName[..(partName.LastIndexOf('/') + 1)]}_rels/{partName[(partName.LastIndexOf('/') + 1)..]}.rels";

    /// <summary>The part whose relationships a relationships part holds (see RelationshipsPart): "/" for the package's.</summary>
    public static string SourcePart(string relationshipsPart)
    {
        var at = relationshipsPart.LastIndexOf("/_rels/", StringComparison.OrdinalIgnoreCase);
        var name = relationshipsPart[(at + 7)..^5];
        return at == 0 && name.Length == 0 ? "/" : relationshipsPart[..(at + 1)] + name;
    }

    public Relationship? Relationship(string partName, string id) =>
        Relationships(partName).FirstOrDefault(r => r.Id == id);

    public Relationship? FirstRelationship(string partName, string typeName) =>
        Relationships(partName).FirstOrDefault(r => r.Is(typeName));

    /// <summary>Resolves a relative target against the directory of the source part.</summary>
    static string Resolve(string directory, string target)
    {
        target = Uri.UnescapeDataString(target.Replace('\\', '/'));
        var segments = new List<string>((target.StartsWith('/') ? "" : directory).Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var segment in target.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (segment == "..") { if (segments.Count > 0) segments.RemoveAt(segments.Count - 1); }
            else if (segment != ".") segments.Add(segment);
        }
        return "/" + string.Join('/', segments);
    }

    public void Dispose() => zip.Dispose();

    /// <summary>The bytes the package was opened from (see Open), which a reader of its own reads too (see Reader); null for a file or a stream.</summary>
    byte[]? origin;

    /// <summary>The package as opened, read apart from it (see Reader).</summary>
    Apart? apart;

    /// <summary>
    /// A part's bytes as the package had them when it was opened, read by a reader of its own (an archive of its own over
    /// the bytes the package was opened from): it reads while the package does, on another thread too, and once the
    /// package is closed. Null for a package opened from a file or a stream, and for a part it did not have as opened or
    /// gave other bytes since (see Replace, Remove).
    /// </summary>
    public Func<byte[]>? Reader(string partName)
    {
        if (origin == null || replaced.ContainsKey(partName) || removed.Contains(partName) || !entries.TryGetValue(partName, out var entry))
            return null;
        var reading = apart ??= new Apart(origin);
        var name = entry.FullName;
        return () => reading.Read(name);
    }

    /// <summary>An archive of its own over the bytes a package was opened from, which reads one part at a time (see Reader).</summary>
    sealed class Apart(byte[] bytes)
    {
        readonly Lock gate = new();
        ZipArchive? zip;

        public byte[] Read(string name)
        {
            lock (gate)
            {
                zip ??= new ZipArchive(new MemoryStream(bytes, writable: false), ZipArchiveMode.Read);
                using var stream = (zip.GetEntry(name) ?? throw new KeyNotFoundException($"The package has no part {name}.")).Open();
                using var buffer = new MemoryStream();
                stream.CopyTo(buffer);
                return buffer.ToArray();
            }
        }
    }
}
