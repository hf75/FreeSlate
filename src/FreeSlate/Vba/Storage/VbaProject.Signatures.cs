using System.Buffers.Binary;
using FreeSlate.Opc;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

// Who signed a project.
public sealed partial class VbaProject
{
    /// <summary>What the file keeps as signatures of the project.</summary>
    IReadOnlyList<(VbaSignatureKind Kind, byte[] Bytes)> signed = [];

    IReadOnlyList<VbaSignature>? signatures;

    /// <summary>
    /// The signatures of the project: one for all versions of Office, and those for newer ones that cover more of it. They are for the project as it was signed:
    /// once something in it is changed there are none, and it is saved without them, as Office does where it cannot sign it anew. All of them have to hold: Word
    /// calls the macros manipulated as soon as one does not, also an older one beside a newer that does (measured).
    /// </summary>
    public IReadOnlyList<VbaSignature> Signatures => signed.Count == 0 || IsChanged ? [] : signatures ??= [.. signed.Select(s => new VbaSignature(s.Kind, s.Bytes, origin!.Storage))];

    /// <summary>Reads the project of a workbook, a document or a deck with its signatures; null where it has none.</summary>
    /// <exception cref="InvalidDataException">The project is damaged.</exception>
    public static VbaProject? Read(OpcPackage package)
    {
        ArgumentNullException.ThrowIfNull(package);
        return package.FirstRelationship("/", "officeDocument") is { External: false } main && package.FirstRelationship(main.Target, "vbaProject") is { External: false } project && package.Exists(project.Target)
            ? Read(package, project.Target) : null;
    }

    /// <summary>Reads the project a part of the package holds, with the signatures that belong to the part.</summary>
    internal static VbaProject Read(OpcPackage package, string part)
    {
        var project = Read(package.ReadBytes(part));
        project.signed = [.. from link in package.Relationships(part) where !link.External && package.Exists(link.Target) && KindOf(link) != null select (KindOf(link)!.Value, package.ReadBytes(link.Target))];
        return project;
    }

    /// <summary>The kind of signature a relationship of a project's part leads to; null for one to something else.</summary>
    internal static VbaSignatureKind? KindOf(Relationship link) => link.Is("vbaProjectSignature") ? VbaSignatureKind.Legacy : link.Is("vbaProjectSignatureAgile") ? VbaSignatureKind.Agile
        : link.Is("vbaProjectSignatureV3") ? VbaSignatureKind.V3 : null;

    /// <summary>What Excel calls the part of a signature, and the type of the relationship that leads to it from the project's.</summary>
    internal static (string Name, string Relationship) PartOf(VbaSignatureKind kind)
    {
        var (name, year) = kind switch { VbaSignatureKind.Legacy => ("vbaProjectSignature", "2006"), VbaSignatureKind.Agile => ("vbaProjectSignatureAgile", "2014"), _ => ("vbaProjectSignatureV3", "2020/07") };
        return (name, "http://schemas.microsoft.com/office/" + year + "/relationships/" + name);
    }

    /// <summary>
    /// Where a file of Excel 97 to 2003 keeps the signatures: among the properties of the document summary, the first where [MS-OSHARED] 2.3.3.2.2.1 says, the two later ones where
    /// Excel puts them (measured).
    /// </summary>
    static readonly (VbaSignatureKind Kind, uint Property)[] Properties = [(VbaSignatureKind.Legacy, 0x18), (VbaSignatureKind.Agile, 0x19), (VbaSignatureKind.V3, 0x1E)];

    /// <summary>The signatures among the properties of such a file, each as a part of today's files has it: without its length and the place where it begins, which stand before it there.</summary>
    internal static IReadOnlyList<(VbaSignatureKind Kind, byte[] Bytes)> SignaturesOf(byte[]? properties)
    {
        if (properties == null || PropertySet.Read(properties).Find(s => s.Format == PropertySet.DocumentSummary) is not { } set)
            return [];
        return [.. from place in Properties where set[place.Property] is byte[] { Length: > 8 } select (place.Kind, ((byte[])set[place.Property]!)[8..])];
    }

    /// <summary>The signatures as values of the properties for such a file; none where the project was changed since.</summary>
    internal IEnumerable<(uint Property, byte[] Value)> SignatureValues()
    {
        foreach (var (kind, bytes) in IsChanged ? [] : signed)
        {
            var value = new byte[8 + bytes.Length];
            BinaryPrimitives.WriteInt32LittleEndian(value, bytes.Length);
            value[4] = 8;
            bytes.CopyTo(value, 8);
            yield return (Array.Find(Properties, p => p.Kind == kind).Property, value);
        }
    }
}
