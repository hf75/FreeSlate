using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>What an OpenDocument file holds.</summary>
enum OdfKind
{
    Unknown, Text, Master, Web, Spreadsheet, Presentation, Drawing, Chart, Image, Formula, Database,
}

/// <summary>
/// The files of an OpenDocument package (ODF 1.3 part 2): a ZIP archive whose first entry, the stored "mimetype",
/// says what the document is, with content.xml, styles.xml, meta.xml and settings.xml, the pictures, and the objects
/// (charts, formulas) in folders of their own; or a flat document, one XML file with everything in it, which reads here as
/// a package of one entry. Entries are read with bounds: a damaged or hostile archive ends in an
/// <see cref="InvalidDataException"/>, not in memory beyond reason. Entries enciphered with a password are opened with it, those for the
/// holders of OpenPGP keys with one of these.
/// </summary>
sealed class OdfPackage : IDisposable
{
    /// <summary>The most one entry may unpack to, and all together.</summary>
    const long MaxEntry = 512L << 20, MaxTotal = 1L << 30;

    /// <summary>The most entries an archive may have.</summary>
    const int MaxEntries = 100_000;

    public const string ManifestName = "META-INF/manifest.xml", MimeName = "mimetype", WholeName = "encrypted-package";

    readonly ZipArchive? zip;
    readonly Dictionary<string, ZipArchiveEntry> entries = new(StringComparer.Ordinal);
    readonly Dictionary<string, OdfCrypto.Seal> seals = new(StringComparer.Ordinal);
    readonly Dictionary<string, string> types = new(StringComparer.Ordinal);
    readonly OdfCrypto.Keys? keys;
    readonly byte[]? flat;
    byte[] raw = [];
    long unpacked;

    OdfPackage(byte[] flat) => this.flat = flat;

    /// <param name="closed">Whether what is enciphered is read as it is.</param>
    OdfPackage(ZipArchive zip, string? password, OpenPgpKey? key, bool closed)
    {
        this.zip = zip;
        if (zip.Entries.Count > MaxEntries)
            throw new InvalidDataException("The file has more entries than a document has.");
        foreach (var entry in zip.Entries)
            entries.TryAdd(entry.FullName.Replace('\\', '/').TrimStart('/'), entry);
        if (!Exists(ManifestName))
            return;
        try
        {
            var manifest = Xml(Read(ManifestName)).Root;
            Named = OdfPackageWriter.For((string?)manifest?.Attribute(OdfNs.Manifest + "version"));
            foreach (var file in manifest?.Elements(OdfNs.Manifest + "file-entry") ?? [])
            {
                if ((string?)file.Attribute(OdfNs.Manifest + "full-path") is not { } path)
                    continue;
                types.TryAdd(path, (string?)file.Attribute(OdfNs.Manifest + "media-type") ?? "");
                if (OdfCrypto.Seal.Of(file) is { } seal)
                    seals.TryAdd(path, seal);
            }
            if (manifest != null)
                Sent = OdfSentKeys.Of(manifest);
        }
        catch (XmlException)
        {
            // A manifest that is no XML tells nothing; the document reads without it.
        }
        if (seals.Count == 0 || closed)
            return;
        if (seals.Values.Any(s => s.Derivation == OdfCrypto.Sent))
            keys = new OdfCrypto.Keys("", Sent?.Open(key) ?? throw new InvalidDataException("The manifest has no key for the entries that are encrypted with one."));
        else if (string.IsNullOrEmpty(password))
            throw new PasswordException("The OpenDocument file is encrypted with a password.");
        else
            keys = new OdfCrypto.Keys(password);
    }

    /// <summary>Whether bytes begin as an OpenDocument package does, or a flat document of the kind.</summary>
    public static bool Is(ReadOnlySpan<byte> bytes) => IsPackage(bytes) || IsFlat(bytes);

    /// <summary>
    /// Whether a ZIP archive begins with the entry "mimetype" of a kind OpenDocument names; or has it packed or further on, as
    /// the archives have that somebody unpacked and packed again, or a manifest and a content alone.
    /// </summary>
    static bool IsPackage(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length <= 80 || bytes[0] != 'P' || bytes[1] != 'K')
            return false;
        if (bytes[30..].StartsWith("mimetype"u8) && bytes[38..Math.Min(bytes.Length, 160)].IndexOf("application/vnd.oasis.opendocument"u8) >= 0)
            return true;
        return !BeginsAsOffice(bytes) && (bytes.IndexOf("mimetypeapplication/vnd.oasis.opendocument"u8) >= 0
            || Lists(bytes, "content.xml"u8) && (Lists(bytes, "mimetype"u8) || Lists(bytes, "META-INF/manifest.xml"u8)));
    }

    /// <summary>What kind of document the bytes of a package hold, by the type at its beginning or, where that stands elsewhere, by what is in it.</summary>
    public static OdfKind KindIn(byte[] bytes)
    {
        if (!IsPackage(bytes))
            return OdfKind.Unknown;
        if (bytes.AsSpan(30).StartsWith("mimetype"u8) && bytes.AsSpan(38, Math.Min(bytes.Length, 160) - 38) is var head && head.IndexOf("application/vnd.oasis.opendocument."u8) is >= 0 and var at)
        {
            var end = at + 35;
            while (end < head.Length && (char.IsAsciiLetterLower((char)head[end]) || head[end] == '-'))
                end++;
            return KindOf(Encoding.ASCII.GetString(head[at..end]));
        }
        try
        {
            using var package = Open(bytes);
            return KindOf(package.MediaType);
        }
        catch (Exception e) when (e is InvalidDataException or PasswordException)
        {
            return OdfKind.Unknown;
        }
    }

    /// <summary>Whether the directory at an archive's end names an entry.</summary>
    static bool Lists(ReadOnlySpan<byte> bytes, ReadOnlySpan<byte> name)
    {
        for (var at = bytes.IndexOf("PK\x01\x02"u8); at >= 0 && at + 46 + name.Length <= bytes.Length;)
        {
            if (bytes[(at + 46)..].StartsWith(name) && bytes[at + 28] == name.Length && bytes[at + 29] == 0)
                return true;
            var next = bytes[(at + 4)..].IndexOf("PK\x01\x02"u8);
            at = next < 0 ? -1 : at + 4 + next;
        }
        return false;
    }

    /// <summary>Whether a ZIP archive's first entry is one of those the programs of Office Open XML begin with.</summary>
    static bool BeginsAsOffice(ReadOnlySpan<byte> bytes)
    {
        var name = bytes[30..];
        return name.StartsWith("[Content_Types].xml"u8) || name.StartsWith("_rels/"u8) || name.StartsWith("docProps/"u8) || name.StartsWith("word/"u8) || name.StartsWith("ppt/"u8)
            || name.StartsWith("xl/"u8) || name.StartsWith("customXml/"u8);
    }

    /// <summary>Whether a file could be one of OpenDocument's, by its first bytes: all of them tell.</summary>
    public static bool Might(ReadOnlySpan<byte> bytes) => bytes.Length > 80 && bytes[0] == 'P' && bytes[1] == 'K' ? !BeginsAsOffice(bytes) : IsFlat(bytes);

    /// <summary>Whether bytes begin as an XML document of OpenDocument does.</summary>
    public static bool IsFlat(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length < 2 || bytes[0] is not ((byte)'<' or 0xEF or 0xFE or 0xFF or (byte)' ' or (byte)'\n' or (byte)'\r' or (byte)'\t'))
            return false;
        var start = bytes[..Math.Min(bytes.Length, 16384)];
        var head = (start[0] == 0xFE ? Encoding.BigEndianUnicode : start[0] == 0xFF ? Encoding.Unicode : Encoding.UTF8).GetString(start).TrimStart('\uFEFF', ' ', '\t', '\r', '\n');
        return head.StartsWith('<') && head.Contains("urn:oasis:names:tc:opendocument:xmlns:office:1.0", StringComparison.Ordinal);
    }

    /// <summary>
    /// Opens the bytes of an OpenDocument file. A file that is no ZIP archive and no flat document, or that has no
    /// content.xml, is refused.
    /// </summary>
    /// <param name="key">What opens a file that is encrypted for the holders of OpenPGP keys.</param>
    /// <exception cref="PasswordException">The file is encrypted, and the password or the key is missing or a wrong one.</exception>
    public static OdfPackage Open(byte[] bytes, string? password = null, OpenPgpKey? key = null)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        return IsFlat(bytes) ? new OdfPackage(bytes) { raw = bytes } : Open(bytes, password, key, closed: false);
    }

    /// <summary>
    /// A file that is encrypted for the holders of OpenPGP keys as it is without that; any other as it is, which whoever opens it looks at.
    /// </summary>
    /// <param name="signed">The signatures of the file that was encrypted, where it has any.</param>
    /// <exception cref="PasswordException">The file is not encrypted for the key, or the secret part of that is missing or locked.</exception>
    public static byte[] Unlocked(byte[] bytes, OpenPgpKey key, out OdfSigned? signed)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        ArgumentNullException.ThrowIfNull(key);
        signed = null;
        if (!IsPackage(bytes))
            return bytes;
        using (var closed = Closed(bytes))
        {
            if (closed.Sent == null)
                return bytes;
        }
        using var package = Open(bytes, null, key);
        if (package.Locked == null)
            return bytes;
        signed = OdfSigned.Of(package);
        return package.Plain();
    }

    /// <summary>A package as its archive has it: what is enciphered in it reads as it is. Signatures are made of that (ODF 1.3 part 2, 5.2).</summary>
    public static OdfPackage Closed(byte[] bytes) => Open(bytes, null, null, closed: true);

    static OdfPackage Open(byte[] bytes, string? password, OpenPgpKey? key, bool closed)
    {
        if (bytes is not [(byte)'P', (byte)'K', ..])
            throw new InvalidDataException("The file is no OpenDocument file: it is not a ZIP archive.");
        ZipArchive zip;
        try
        {
            zip = new ZipArchive(new MemoryStream(bytes, writable: false), ZipArchiveMode.Read);
        }
        catch (Exception e) when (e is InvalidDataException or ArgumentException or IOException or NotSupportedException)
        {
            throw new InvalidDataException("The file is no OpenDocument file: its archive cannot be read.", e);
        }
        OdfPackage? package = null;
        try
        {
            package = new OdfPackage(zip, password, key, closed) { raw = bytes };
            package.Locked = package.keys != null ? bytes : null;
            if (package.seals.ContainsKey(WholeName) && !closed)
            {
                var inner = package.Read(WholeName);
                package.Dispose();
                package = Open(inner);
                package.Locked = bytes;
                return package;
            }
            if (!package.Exists("content.xml") && !closed)
                throw new InvalidDataException("The file is no OpenDocument file: it has no content.xml.");
            return package;
        }
        catch
        {
            if (package != null)
                package.Dispose();
            else
                zip.Dispose();
            throw;
        }
    }

    /// <summary>Whether the document is one XML file.</summary>
    public bool Flat => flat != null;

    /// <summary>The bytes of a flat document.</summary>
    public byte[] Whole => flat ?? [];

    public bool Exists(string name) => entries.ContainsKey(name.TrimStart('/'));

    public IEnumerable<string> Names => entries.Keys;

    /// <summary>The version the manifest names; 1.2, which was the first to have one, where it names none.</summary>
    public string Named { get; private set; } = OdfPackageWriter.For(null);

    /// <summary>The file's key, encrypted for the holders of others; null where the manifest has none.</summary>
    public OdfSentKeys? Sent { get; }

    /// <summary>Whether an entry is enciphered.</summary>
    public bool IsLocked(string name) => seals.ContainsKey(name);

    /// <summary>Whether the archive has two entries of one name: another program may read the other one.</summary>
    public bool Ambiguous => zip != null && zip.Entries.Count != entries.Count;

    /// <summary>The folders the manifest names, those of the documents within.</summary>
    public IEnumerable<string> Folders => types.Keys.Where(k => k.Length > 1 && k.EndsWith('/'));

    /// <summary>The media type the mimetype entry names, or else the manifest; null where the package says none.</summary>
    public string? MediaType => Exists(MimeName) ? Encoding.ASCII.GetString(Read(MimeName)).Trim() : types.GetValueOrDefault("/");

    /// <summary>The media type the manifest gives an entry or a folder; empty where it says none.</summary>
    public string TypeOf(string name) => types.GetValueOrDefault(name) ?? "";

    /// <summary>What kind of document a media type names.</summary>
    public static OdfKind KindOf(string? type)
    {
        const string Start = "application/vnd.oasis.opendocument.";
        if (type == null || !type.StartsWith(Start, StringComparison.Ordinal))
            return type == "application/vnd.oasis.opendocument.base" ? OdfKind.Database : OdfKind.Unknown;
        var name = type[Start.Length..];
        if (name.EndsWith("-template", StringComparison.Ordinal) && name != "text-master-template")
            name = name[..^"-template".Length];
        return name switch
        {
            "text" => OdfKind.Text,
            "text-master" or "text-master-template" => OdfKind.Master,
            "text-web" => OdfKind.Web,
            "spreadsheet" => OdfKind.Spreadsheet,
            "presentation" => OdfKind.Presentation,
            "graphics" => OdfKind.Drawing,
            "chart" => OdfKind.Chart,
            "image" => OdfKind.Image,
            "formula" => OdfKind.Formula,
            "database" or "base" => OdfKind.Database,
            _ => OdfKind.Unknown,
        };
    }

    /// <summary>An entry's bytes, unpacked within the bounds and opened with the password.</summary>
    /// <exception cref="PasswordException">The password is a wrong one.</exception>
    /// <exception cref="InvalidDataException">The entry is damaged, or too large.</exception>
    public byte[] Read(string name)
    {
        name = name.TrimStart('/');
        var bytes = Stored(name);
        if (keys == null || !seals.TryGetValue(name, out var seal))
            return bytes;
        if ((name == WholeName ? OdfCrypto.OpenWhole(seal, keys, bytes, MaxTotal) : OdfCrypto.Open(seal, keys, bytes, MaxEntry)) is { } opened)
            return opened;
        // A password that opens the content is the right one: then the entry is not as it was. A key that stood in the manifest is so anyway.
        const string content = "content.xml";
        throw seal.Derivation == OdfCrypto.Sent || name != content && seals.TryGetValue(content, out var main) && OdfCrypto.Open(main, keys, Stored(content), MaxEntry) != null
            ? new InvalidDataException($"The encrypted entry {name} is damaged.") : new PasswordException("The password does not open the OpenDocument file.", wrongPassword: true);
    }

    /// <summary>An entry's bytes as the archive has them, unpacked within the bounds.</summary>
    byte[] Stored(string name)
    {
        if (!entries.TryGetValue(name, out var entry))
            throw new KeyNotFoundException($"The package has no entry {name}.");
        if (entry.Length > MaxEntry)
            throw new InvalidDataException($"The entry {name} is larger than a document's part may be.");
        try
        {
            using var stream = entry.Open();
            using var buffer = new MemoryStream();
            var chunk = new byte[81920];
            int read;
            while ((read = stream.Read(chunk, 0, chunk.Length)) > 0)
            {
                buffer.Write(chunk, 0, read);
                unpacked += read;
                if (buffer.Length > MaxEntry || unpacked > MaxTotal)
                    throw new InvalidDataException($"The entry {name} unpacks to more than a document's part may be.");
            }
            return buffer.ToArray();
        }
        catch (Exception e) when (e is IOException or NotSupportedException)
        {
            throw new InvalidDataException($"The entry {name} cannot be unpacked.", e);
        }
    }

    /// <summary>An entry's bytes, null where the package does not have it.</summary>
    public byte[]? TryRead(string name) => Exists(name) ? Read(name) : null;

    /// <summary>A part that says nothing of the content (meta.xml, settings.xml); null also where it is broken: that keeps nobody from reading the rest.</summary>
    public XElement? Beside(string name)
    {
        try
        {
            return TryRead(name) is { Length: > 0 } bytes ? Xml(bytes).Root : null;
        }
        catch (Exception e) when (e is System.Xml.XmlException or InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>The file as it was opened, where it is enciphered.</summary>
    public byte[]? Locked { get; private set; }

    /// <summary>The file as it is without a password.</summary>
    public byte[] Plain() => keys == null ? raw : Again(new Dictionary<string, byte[]?>(), []);

    /// <summary>
    /// The file its signatures were made of, or null where it has none: what is enciphered was signed as it is, but where the
    /// signatures are enciphered with it, it was signed before (ODF 1.3 part 2, 5.2).
    /// </summary>
    public byte[]? Signed()
    {
        string[] all = [.. new[] { OdfSignatures.OfDocument, OdfSignatures.OfMacros }.Where(Exists)];
        return all.Length == 0 ? null : keys != null && Array.Exists(all, seals.ContainsKey) ? Again(all.ToDictionary(n => n, n => (byte[]?)Read(n), StringComparer.Ordinal), []) : raw;
    }

    /// <summary>
    /// The package once more, with some of its entries changed: all others stay as they are and where they are, with what the manifest
    /// says of them. A signature of the document is no longer one then and goes, where it is not given anew; one of the macros
    /// stays while these are what was signed.
    /// </summary>
    /// <param name="changed">New bytes by entry; null for an entry that goes.</param>
    /// <param name="added">What comes to it: entries, and folders that are documents of their own (without bytes).</param>
    /// <param name="mediaType">What kind of document it becomes, where that changes.</param>
    /// <param name="closed">What it is enciphered with; null for a file without.</param>
    public byte[] Again(IReadOnlyDictionary<string, byte[]?> changed, IReadOnlyCollection<(string Name, string Type, byte[]? Bytes)> added, string? mediaType = null, OdfLock? closed = null)
    {
        var m = OdfNs.Manifest;
        XElement? manifest = null;
        try
        {
            manifest = Exists(ManifestName) ? Xml(Read(ManifestName)).Root : null;
        }
        catch (XmlException)
        {
            // One that cannot be read is written anew.
        }
        manifest ??= new XElement(m + "manifest", new XAttribute(XNamespace.Xmlns + "manifest", m.NamespaceName), new XAttribute(m + "version", OdfPackageWriter.Version),
            Names.Where(n => n != MimeName && n != ManifestName).Prepend("/").Select(n => new XElement(m + "file-entry", new XAttribute(m + "full-path", n), new XAttribute(m + "media-type", n == "/" ? MediaType ?? "" : ""))));
        var hold = Exists(OdfSignatures.OfMacros) && !changed.ContainsKey(OdfSignatures.OfMacros)
            && OdfSignatures.Hold([.. Names.Where(n => !(changed.TryGetValue(n, out var bytes) && bytes == null)), .. added.Where(a => a.Bytes != null).Select(a => a.Name)],
                name => changed.GetValueOrDefault(name) ?? added.FirstOrDefault(a => a.Name == name && a.Bytes != null).Bytes ?? Read(name));
        // Macros that are signed are so as they are: enciphered each by itself they would not be what was signed.
        if (hold && closed != null)
            return OdfCrypto.Whole(Again(changed, added, mediaType), mediaType ?? MediaType ?? "", OdfPackageWriter.For((string?)manifest.Attribute(m + "version")), closed);
        bool Goes(string name) => changed.TryGetValue(name, out var bytes) ? bytes == null : name == OdfSignatures.OfDocument || name == OdfSignatures.OfMacros && !hold;
        static void Remove(XElement element)
        {
            if (element.PreviousNode is XText blank && string.IsNullOrWhiteSpace(blank.Value))
                blank.Remove();
            element.Remove();
        }
        // A key of the file as it was opens nothing any more.
        foreach (var key in manifest.Elements().Where(OdfSentKeys.Is).ToList())
            Remove(key);
        var said = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var file in manifest.Elements(m + "file-entry").ToList())
        {
            var path = (string?)file.Attribute(m + "full-path") ?? "";
            if (path.Length > 1 && !path.EndsWith('/') && (!Exists(path) || Goes(path)) || path.EndsWith('/') && path.Length > 1 && changed.TryGetValue(path, out var folder) && folder == null)
            {
                Remove(file);
                continue;
            }
            file.Elements(m + "encryption-data").Remove();
            file.Attributes(m + "size").Remove();
            said.TryAdd(path, file);
        }
        if (mediaType != null && said.TryGetValue("/", out var whole))
            whole.SetAttributeValue(m + "media-type", mediaType);
        XElement Said(string name, string type)
        {
            if (said.TryGetValue(name, out var known))
                return known;
            var entry = new XElement(m + "file-entry", new XAttribute(m + "full-path", name),
                name.EndsWith('/') ? new XAttribute(m + "version", Version(added.FirstOrDefault(a => a.Name == name + "content.xml").Bytes)) : null, new XAttribute(m + "media-type", type));
            manifest.Add(entry);
            return said[name] = entry;
        }
        foreach (var (name, type, _) in added)
            Said(name, type);
        if (closed != null && (string?)manifest.Attribute(m + "version") is null or "1.0" or "1.1")
            manifest.SetAttributeValue(m + "version", "1.2");
        var with = closed?.New(whole: false, (string)manifest.Attribute(m + "version")!);
        if (with is { Sent: { Length: > 0 } sent })
        {
            if (manifest.GetPrefixOfNamespace(OdfNs.Loext) == null)
                manifest.Add(new XAttribute(XNamespace.Xmlns + "loext", OdfNs.Loext.NamespaceName));
            manifest.AddFirst(sent);
        }
        using var buffer = new MemoryStream();
        using (var again = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Put(string name, byte[] bytes, bool stored, DateTimeOffset time)
            {
                if (with is { } key && name != MimeName && !name.StartsWith("META-INF/", StringComparison.Ordinal))
                {
                    var (data, sealing) = OdfCrypto.Close(key, bytes);
                    Said(name, TypeOf(name)).Add(new XAttribute(m + "size", bytes.Length), sealing);
                    (bytes, stored) = (data, true);
                }
                var entry = again.CreateEntry(name, stored ? CompressionLevel.NoCompression : CompressionLevel.Optimal);
                entry.LastWriteTime = time;
                using var stream = entry.Open();
                stream.Write(bytes);
            }
            var usual = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
            if (Exists(MimeName) || mediaType != null)
                Put(MimeName, mediaType != null ? Encoding.ASCII.GetBytes(mediaType) : Read(MimeName), stored: true, usual);
            var late = usual;
            foreach (var (name, entry) in entries)
            {
                if (name == MimeName || Goes(name))
                    continue;
                if (name == ManifestName)
                    late = entry.LastWriteTime;
                else
                    Put(name, changed.GetValueOrDefault(name) ?? Read(name), entry.CompressedLength == entry.Length, entry.LastWriteTime);
            }
            foreach (var (name, type, bytes) in added)
            {
                if (bytes != null)
                    Put(name, bytes, type.StartsWith("image/", StringComparison.Ordinal) && !type.Contains("svg", StringComparison.Ordinal) && !type.Contains("bmp", StringComparison.Ordinal), usual);
            }
            Put(ManifestName, OdfPackageWriter.Bytes(manifest), stored: false, late);
        }
        return buffer.ToArray();
    }

    /// <summary>
    /// The archive once more with some entries put into it, or taken out: what the others hold stays to the letter, what is enciphered too,
    /// and the manifest hears nothing of it.
    /// </summary>
    public byte[] With(IReadOnlyDictionary<string, byte[]?> changed)
    {
        using var buffer = new MemoryStream();
        // An archive that .NET adds to where it lies loses the end of its last entry, where that has its sizes there: LibreOffice does not open it.
        using (var again = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, entry) in entries.Where(e => !changed.ContainsKey(e.Key)))
                Put(name, Read(name), entry.CompressedLength == entry.Length, entry.LastWriteTime);
            foreach (var (name, bytes) in changed)
            {
                if (bytes != null)
                    Put(name, bytes, stored: false, new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero));
            }

            void Put(string name, byte[] bytes, bool stored, DateTimeOffset time)
            {
                var entry = again.CreateEntry(name, stored ? CompressionLevel.NoCompression : CompressionLevel.Optimal);
                entry.LastWriteTime = time;
                using var stream = entry.Open();
                stream.Write(bytes);
            }
        }
        return buffer.ToArray();
    }

    /// <summary>The version a manifest has to name for the document in a folder ("" for the package's own), which is what its content names.</summary>
    public string Version(string folder = "") => Version(TryRead(folder + "content.xml"));

    static string Version(byte[]? content)
    {
        try
        {
            using var reader = content != null ? Reader(content) : null;
            return OdfPackageWriter.For(reader?.MoveToContent() == XmlNodeType.Element ? reader.GetAttribute("version", OdfNs.Office.NamespaceName) : null);
        }
        catch (XmlException)
        {
            return OdfPackageWriter.For(null);
        }
    }

    /// <summary>A document that lies in a folder of the package, "Object 1/", as a file of its own.</summary>
    /// <param name="kind">What the document is where the file does not say it; null for what the file itself is.</param>
    public byte[] Part(string folder, string? kind = null)
    {
        var writer = new OdfPackageWriter(TypeOf(folder) is { Length: > 0 } type ? type : kind ?? MediaType ?? "") { Named = Version(folder) };
        foreach (var name in Names.Where(n => n.Length > folder.Length && n.StartsWith(folder, StringComparison.Ordinal) && !n.EndsWith('/')).ToList())
            writer.Add(name[folder.Length..], TypeOf(name), Read(name));
        return writer.ToArray();
    }

    /// <summary>How entries are read as XML: no document type definitions, no entities from outside, nothing resolved.</summary>
    public static readonly XmlReaderSettings Settings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true,
        CheckCharacters = false, MaxCharactersFromEntities = 0,
    };

    static readonly XmlReaderSettings Lenient = new()
    {
        // Old files name the document type of MathML and of OpenOffice's own markup; the name is passed over.
        DtdProcessing = DtdProcessing.Ignore, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true, CheckCharacters = false,
    };

    public static XmlReader Reader(byte[] bytes) => new BoundedXml(XmlReader.Create(new MemoryStream(bytes, writable: false), Settings));

    /// <summary>An entry as XML, its white space kept.</summary>
    public static XDocument Xml(byte[] bytes)
    {
        try
        {
            using var reader = new BoundedXml(XmlReader.Create(new MemoryStream(bytes, writable: false), Lenient));
            return Clean(XDocument.Load(reader, LoadOptions.PreserveWhitespace), bytes);
        }
        catch (XmlException) when (Array.Exists(OdfNs.Usual, n => bytes.AsSpan().IndexOf(System.Text.Encoding.UTF8.GetBytes("xmlns:" + n.Prefix + "=")) < 0))
        {
            // Without the declarations of the usual prefixes the text itself may still be whole.
            var known = new XmlNamespaceManager(new NameTable());
            foreach (var (prefix, name) in OdfNs.Usual)
                known.AddNamespace(prefix, name.NamespaceName);
            using var reader = new BoundedXml(XmlReader.Create(new MemoryStream(bytes, writable: false), Lenient, new XmlParserContext(null, known, null, XmlSpace.None)));
            return Clean(XDocument.Load(reader, LoadOptions.PreserveWhitespace), bytes);
        }
    }

    static readonly System.Buffers.SearchValues<byte> Controls = System.Buffers.SearchValues.Create([.. Enumerable.Range(0, 32).Where(c => c is not (9 or 10 or 13)).Select(c => (byte)c)]);

    /// <summary>Leaves out the signs XML has no room for, which a file may hold all the same: nothing that is made of it could be read again with them.</summary>
    static XDocument Clean(XDocument document, ReadOnlySpan<byte> bytes)
    {
        if (bytes.IndexOf("&#"u8) < 0 && bytes.IndexOfAny(Controls) < 0)
            return document;
        foreach (var node in document.DescendantNodes())
        {
            if (node is XText text && OdfMeta.Clean(text.Value) is { } kept && kept.Length < text.Value.Length)
                text.Value = kept;
            else if (node is XElement element)
            {
                foreach (var attribute in element.Attributes())
                {
                    if (OdfMeta.Clean(attribute.Value) is { } left && left.Length < attribute.Value.Length)
                        attribute.Value = left;
                }
            }
        }
        return document;
    }

    public void Dispose() => zip?.Dispose();
}

/// <summary>Puts an OpenDocument package together: the type first and stored, the manifest of all parts last; or a flat document.</summary>
sealed class OdfPackageWriter(string mediaType)
{
    readonly List<(string Name, string Type, byte[] Bytes)> parts = [];
    readonly HashSet<string> names = new(StringComparer.Ordinal);
    readonly List<(string Name, string Type, string Version)> folders = [];

    public const string Version = "1.3";

    /// <summary>The version the manifest names: that of the document's parts, or LibreOffice takes the package for a broken one.</summary>
    public string Named { get; init; } = Version;

    /// <summary>The version a manifest has to name for a part that names one, or none: manifests have had it since 1.2.</summary>
    public static string For(string? version) => version != null && string.CompareOrdinal(version, "1.2") > 0 ? version : "1.2";

    public string MediaType { get; } = mediaType;

    public bool Has(string name) => names.Contains(name);

    public void Add(string name, string type, byte[] bytes)
    {
        if (names.Add(name))
            parts.Add((name, type, bytes));
    }

    public void Add(string name, XElement root) => Add(name, "text/xml", Bytes(root));

    /// <summary>Names a folder that is a document of its own, "Object 1/", with its type.</summary>
    public void Folder(string name, string type, string version = Version) => folders.Add((name, type, version));

    /// <summary>An XML part as bytes: UTF-8 without a byte order mark, no white space of its own, which OpenDocument would read as text.</summary>
    public static byte[] Bytes(XElement root)
    {
        using var buffer = new MemoryStream();
        using (var writer = XmlWriter.Create(buffer, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, CheckCharacters = false, NewLineHandling = NewLineHandling.Entitize }))
            root.Save(writer);
        return buffer.ToArray();
    }

    /// <summary>The package's bytes, its parts enciphered where a password is given.</summary>
    public byte[] ToArray(string? password = null)
    {
        var m = OdfNs.Manifest;
        var manifest = new XElement(m + "manifest", new XAttribute(XNamespace.Xmlns + "manifest", m.NamespaceName), new XAttribute(m + "version", Named),
            new XElement(m + "file-entry", new XAttribute(m + "full-path", "/"), new XAttribute(m + "version", Named), new XAttribute(m + "media-type", MediaType)));
        foreach (var (name, type, version) in folders)
            manifest.Add(new XElement(m + "file-entry", new XAttribute(m + "full-path", name), new XAttribute(m + "version", version), new XAttribute(m + "media-type", type)));
        var with = OdfLock.Of(password)?.New(whole: false, Named);
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Put(string name, byte[] bytes, CompressionLevel level)
            {
                var entry = zip.CreateEntry(name, level);
                // The same document gives the same bytes: no time of day.
                entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var stream = entry.Open();
                stream.Write(bytes);
            }
            Put("mimetype", Encoding.ASCII.GetBytes(MediaType), CompressionLevel.NoCompression);
            foreach (var (name, type, bytes) in parts)
            {
                var entry = new XElement(m + "file-entry", new XAttribute(m + "full-path", name), new XAttribute(m + "media-type", type));
                if (with is { } key)
                {
                    var (data, sealing) = OdfCrypto.Close(key, bytes);
                    entry.Add(new XAttribute(m + "size", bytes.Length), sealing);
                    Put(name, data, CompressionLevel.NoCompression);
                }
                else
                    Put(name, bytes, type.StartsWith("image/", StringComparison.Ordinal) && !type.Contains("svg", StringComparison.Ordinal) && bytes.Length > 0 && !type.Contains("bmp", StringComparison.Ordinal) ? CompressionLevel.Fastest : CompressionLevel.Optimal);
                manifest.Add(entry);
            }
            Put("META-INF/manifest.xml", Bytes(manifest), CompressionLevel.Optimal);
        }
        return buffer.ToArray();
    }
}
