using System.IO.Compression;
using System.Xml;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The files of an OpenDocument package (ODF 1.3 part 2): a ZIP archive whose first entry, the stored "mimetype",
/// says what the document is, with content.xml, styles.xml, meta.xml and settings.xml, the pictures, and the objects
/// (charts) in folders of their own. Entries are read with bounds: a damaged or hostile archive ends in an
/// <see cref="InvalidDataException"/>, not in memory beyond reason.
/// </summary>
sealed class OdsPackage : IDisposable
{
    /// <summary>The most one entry may unpack to, and all together.</summary>
    const long MaxEntry = 512L << 20, MaxTotal = 1L << 30;

    /// <summary>The most entries an archive may have.</summary>
    const int MaxEntries = 100_000;

    public const string SpreadsheetType = "application/vnd.oasis.opendocument.spreadsheet";
    public const string TemplateType = "application/vnd.oasis.opendocument.spreadsheet-template";

    readonly ZipArchive zip;
    readonly Dictionary<string, ZipArchiveEntry> entries = new(StringComparer.Ordinal);
    long unpacked;

    OdsPackage(ZipArchive zip)
    {
        this.zip = zip;
        if (zip.Entries.Count > MaxEntries)
            throw new InvalidDataException("The file has more entries than a spreadsheet has.");
        foreach (var entry in zip.Entries)
            entries.TryAdd(entry.FullName.Replace('\\', '/').TrimStart('/'), entry);
    }

    /// <summary>
    /// Opens the bytes of an OpenDocument spreadsheet. A file that is no ZIP archive, has no content.xml, or is encrypted
    /// (its manifest names how), is refused.
    /// </summary>
    public static OdsPackage Open(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        if (bytes is not [(byte)'P', (byte)'K', ..])
            throw new InvalidDataException("The file is no OpenDocument spreadsheet: it is not a ZIP archive.");
        ZipArchive zip;
        try
        {
            zip = new ZipArchive(new MemoryStream(bytes, writable: false), ZipArchiveMode.Read);
        }
        catch (Exception e) when (e is InvalidDataException or ArgumentException or IOException or NotSupportedException)
        {
            throw new InvalidDataException("The file is no OpenDocument spreadsheet: its archive cannot be read.", e);
        }
        var package = new OdsPackage(zip);
        if (!package.Exists("content.xml"))
        {
            package.Dispose();
            throw new InvalidDataException("The file is no OpenDocument spreadsheet: it has no content.xml.");
        }
        if (package.Exists("META-INF/manifest.xml") && package.Encrypted())
        {
            package.Dispose();
            throw new PasswordException("The OpenDocument spreadsheet is encrypted with a password.");
        }
        return package;
    }

    public bool Exists(string name) => entries.ContainsKey(name.TrimStart('/'));

    public IEnumerable<string> Names => entries.Keys;

    /// <summary>The media type the mimetype entry names; null where the package has none.</summary>
    public string? MediaType => Exists("mimetype") ? System.Text.Encoding.ASCII.GetString(Read("mimetype")).Trim() : null;

    /// <summary>An entry's bytes, unpacked within the bounds.</summary>
    public byte[] Read(string name)
    {
        if (!entries.TryGetValue(name.TrimStart('/'), out var entry))
            throw new KeyNotFoundException($"The package has no entry {name}.");
        if (entry.Length > MaxEntry)
            throw new InvalidDataException($"The entry {name} is larger than a spreadsheet's part may be.");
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
                    throw new InvalidDataException($"The entry {name} unpacks to more than a spreadsheet's part may be.");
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

    /// <summary>How entries are read as XML: no document type definitions, no entities from outside, nothing resolved.</summary>
    public static readonly XmlReaderSettings Settings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true,
        CheckCharacters = false, MaxCharactersFromEntities = 0,
    };

    public static XmlReader Reader(byte[] bytes) => XmlReader.Create(new MemoryStream(bytes, writable: false), Settings);

    /// <summary>Whether the manifest says that entries are encrypted.</summary>
    bool Encrypted()
    {
        try
        {
            using var reader = Reader(Read("META-INF/manifest.xml"));
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "encryption-data")
                    return true;
            }
        }
        catch (XmlException)
        {
        }
        return false;
    }

    public void Dispose() => zip.Dispose();
}
