using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.IO;

/// <summary>
/// The parts of a package that are changed piece by piece (drawings, charts), kept as documents as long as the package has
/// the bytes they were read from: whoever gives a part new bytes makes the next reader read those.
/// </summary>
sealed class PartCache(OpcPackage package)
{
    readonly Dictionary<string, (byte[] Bytes, XDocument Document)> kept = new(StringComparer.OrdinalIgnoreCase);

    public XDocument Read(string part)
    {
        var bytes = package.ReadBytes(part, keep: true);
        if (kept.TryGetValue(part, out var known) && ReferenceEquals(known.Bytes, bytes))
            return known.Document;
        var document = package.ReadXml(part);
        kept[part] = (bytes, document);
        return document;
    }

    /// <summary>A part that others can do without: null where the package has none, or one that is no XML.</summary>
    public XDocument? Find(string part)
    {
        if (!package.Exists(part))
            return null;
        try
        {
            return Read(part);
        }
        catch (XmlException)
        {
            return null;
        }
    }

    /// <summary>Counts the parts written: what was read from them holds as long as it stays.</summary>
    public int Writes { get; private set; }

    /// <summary>Parts were given other bytes from elsewhere.</summary>
    public void Renewed() => Writes++;

    /// <summary>Gives the package what a document says now.</summary>
    public void Write(string part, XDocument document)
    {
        Writes++;
        var bytes = PackageParts.Bytes(document);
        package.Replace(part, bytes);
        kept[part] = (bytes, document);
    }
}
