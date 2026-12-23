using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>A file of the database a model is kept as.</summary>
sealed class BackupFile
{
    readonly ReadOnlyMemory<byte> stored;
    readonly bool packed;
    readonly uint checksum;

    /// <summary>A file of a part that was read; <paramref name="size"/> is what the log says it is long.</summary>
    internal BackupFile(string name, ReadOnlyMemory<byte> stored, uint checksum, bool packed, long size) =>
        (Name, this.stored, this.checksum, this.packed, Size) = (name, stored, checksum, packed, size);

    /// <summary>A file of a part that is to be written.</summary>
    public BackupFile(string name, ReadOnlyMemory<byte> bytes)
    {
        (Name, Size) = (name, bytes.Length);
        stored = Blocks.Pack(bytes.Span);
        checksum = Checksum.Of(stored.Span);
        packed = true;
    }

    /// <summary>Its path in the folder of the engine's databases: "&lt;database&gt;.0.db\Sales.0.dim\0.Sales.Region.dictionary".</summary>
    public string Name { get; }

    /// <summary>How many bytes it has.</summary>
    public long Size { get; }

    /// <summary>Its bytes, unpacked at each call.</summary>
    /// <exception cref="InvalidDataException">They are damaged.</exception>
    public byte[] Bytes()
    {
        if (Checksum.Of(stored.Span) != checksum)
            throw new InvalidDataException($"The file {Name} of the data model is damaged: its checksum is another.");
        var bytes = packed ? Blocks.Unpack(stored.Span, Size) : stored.ToArray();
        return bytes.Length == Size ? bytes : throw new InvalidDataException($"The file {Name} of the data model has {bytes.Length} bytes instead of {Size}.");
    }

    /// <summary>The bytes as a packed part holds them, and their checksum behind them.</summary>
    internal void WriteTo(Stream to)
    {
        var bytes = packed ? stored.Span : Blocks.Pack(Bytes());
        to.Write(bytes);
        Span<byte> behind = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(behind, packed ? checksum : Checksum.Of(bytes));
        to.Write(behind);
    }
}

/// <summary>Files of one object of the database (a table's dimension, its measure group …), as the log lists them.</summary>
sealed record BackupGroup(int Kind, string Id, string Name, int Version, int Place, string Folder, string ObjectId, List<BackupFile> Files)
{
    // The kinds of objects: [MS-XLDM] 2.1.2.3.1.3.1.1.
    public const int Database = 100002, DataSource = 100003, Dimension = 100006, Cube = 100010, MeasureGroup = 100016, Partition = 100021,
        DataSourceView = 100053, Perspective = 100054, Script = 100060;
}

/// <summary>
/// The part a data model is kept in: the backup of a database of the engine behind it ([MS-XLDM] 2.1). A header says where the directory
/// stands; the directory tells where each file stands under a key without meaning; the last file, the log, tells what the files were called and
/// which object of the database each belongs to.
/// </summary>
sealed partial class Backup
{
    /// <summary>Header, files and directory begin at multiples of this.</summary>
    const int Page = 4096;

    const string Signature = "STREAM_STORAGE_SIGNATURE_)!@#$%^&*(";

    /// <summary>Far more than any model has (a table of 16,000 columns has some 100,000), to bound what a damaged part can ask for.</summary>
    const int MostFiles = 4_000_000;

    static readonly XmlReaderSettings Safe = new() { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CheckCharacters = false };

    readonly Dictionary<string, BackupFile> byName;

    Backup(List<BackupGroup> groups, string id, int language, DateTime saved)
    {
        (Groups, DatabaseId, Language, Saved) = (groups, id, language, saved);
        byName = new(StringComparer.OrdinalIgnoreCase);
        foreach (var file in groups.SelectMany(g => g.Files))
            byName[file.Name] = file;
    }

    public IReadOnlyList<BackupGroup> Groups { get; }

    public string DatabaseId { get; }

    public int Language { get; }

    /// <summary>When the part was written, in universal time.</summary>
    public DateTime Saved { get; }

    /// <summary>The file of a name; null where there is none.</summary>
    public BackupFile? this[string name] => byName.GetValueOrDefault(name);

    /// <summary>Reads what files there are; their bytes stay packed.</summary>
    /// <exception cref="InvalidDataException">The part is no backup of a model, or damaged.</exception>
    public static Backup Read(byte[] part)
    {
        var start = Encoding.Unicode.GetBytes("\uFEFF" + Signature);
        if (part.Length < Page || !part.AsSpan().StartsWith(start))
            throw new InvalidDataException("The part is no data model: its signature is missing.");
        var header = Parse(part.AsSpan(start.Length, Page - start.Length), "header");
        if (Text(header, "EncryptionFlag") == "true")
            throw new InvalidDataException("The data model is encrypted.");
        var packed = Text(header, "ApplyCompression") == "true";
        long offset = Number(header, "m_cbOffsetHeader"), size = Number(header, "DataSize");
        if (offset < Page || size < 0 || offset > part.Length || size > part.Length - offset)
            throw Damaged("the directory stands outside of it");

        var places = new Dictionary<string, (long Offset, long Size, long Time)>(StringComparer.OrdinalIgnoreCase);
        foreach (var file in Parse(part.AsSpan((int)offset, (int)size), "directory").Elements("BackupFile"))
        {
            var place = (Offset: Number(file, "m_cbOffsetHeader"), Size: Number(file, "Size"), Number(file, "LastWriteTime"));
            if (place.Offset < 0 || place.Size < 4 || place.Offset > part.Length || place.Size > part.Length - place.Offset)
                throw Damaged("a file stands outside of it");
            places[Text(file, "Path")] = place;
            if (places.Count > MostFiles)
                throw Damaged("it has too many files");
        }
        // The log is the last file, never packed (as the list of partitions, the first, which says nothing the others do not).
        if (!places.TryGetValue("LOG", out var logPlace))
            throw Damaged("it has no log");
        var bytes = part.AsSpan((int)logPlace.Offset, (int)logPlace.Size);
        if (Checksum.Of(bytes[..^4]) != BinaryPrimitives.ReadUInt32LittleEndian(bytes[^4..]))
            throw Damaged("the log's checksum is another");
        var log = Parse(bytes[..^4], "log");

        var root = Text(log, "ServerRoot").TrimEnd('\\');
        var groups = new List<BackupGroup>();
        foreach (var group in log.Element("FileGroups")?.Elements("FileGroup") ?? [])
        {
            var files = new List<BackupFile>();
            foreach (var file in group.Element("FileList")?.Elements("BackupFile") ?? [])
            {
                if (!places.TryGetValue(Text(file, "StoragePath"), out var place))
                    throw Damaged("the log names a file the directory does not have");
                var stored = part.AsMemory((int)place.Offset, (int)place.Size);
                files.Add(new BackupFile(Below(root, Text(file, "Path")), stored[..^4], BinaryPrimitives.ReadUInt32LittleEndian(stored.Span[^4..]), packed, Number(file, "Size")));
            }
            groups.Add(new BackupGroup((int)Number(group, "Class"), Text(group, "ID"), Text(group, "Name"), (int)Number(group, "ObjectVersion"),
                (int)Number(group, "PersistLocation"), Below(root, Text(group, "PersistLocationPath")), Text(group, "ObjectID"), files));
        }
        return new Backup(groups, Text(log, "ObjectId"), Integer(log.Element("Languages")?.Element("Language")?.Value) is > 0 and < 0x10000 and var language ? (int)language : 1033,
            logPlace.Time is > 0 and < 2_650_467_744_000_000_000 ? DateTime.FromFileTimeUtc(logPlace.Time) : default);
    }

    /// <summary>The path behind that of the folder all files stood in.</summary>
    static string Below(string root, string path) => path.StartsWith(root + "\\", StringComparison.OrdinalIgnoreCase) ? path[(root.Length + 1)..] : path;

    /// <summary>The document at the start of some bytes (UTF-16, zeros may follow).</summary>
    static XElement Parse(ReadOnlySpan<byte> bytes, string what)
    {
        var text = Encoding.Unicode.GetString(bytes).TrimStart('\uFEFF').TrimEnd('\0');
        try
        {
            using var reader = XmlReader.Create(new StringReader(text), Safe);
            return XElement.Load(reader);
        }
        catch (XmlException e)
        {
            throw new InvalidDataException($"The {what} of the data model is damaged: {e.Message}", e);
        }
    }

    static string Text(XElement of, string name) => of.Element(name)?.Value ?? "";

    static long Integer(string? text) => long.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) ? number : -1;

    static long Number(XElement of, string name) => Integer(of.Element(name)?.Value);

    static InvalidDataException Damaged(string what) => new($"The data model is damaged: {what}.");

}
