using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx;

namespace FreeSlate.Docx;

// What the lines for signatures show that were signed.
public sealed partial class DocumentContext
{
    /// <summary>Whether the lines show their signatures: as long as the document is as it was opened, since it loses them when it is saved changed.</summary>
    internal bool ShowsSigned { get; init; } = true;

    /// <summary>Whom to trust when the signatures are judged.</summary>
    internal SignatureTrust? Trust { get; init; }

    /// <summary>Whether the document has a line that somebody signed, as far as it was read.</summary>
    internal bool HasSigned { get; private set; }

    Dictionary<Guid, PackageSignature>? onLines;

    /// <summary>
    /// What a line for a signature (o:signatureline) shows that was signed: who did it, and whether that holds. Without a picture where
    /// another program than Office signed: Word shows the one the file has of the line then. Null for a line nobody signed.
    /// </summary>
    internal LineLook? Signed(XElement line)
    {
        if (!Guid.TryParse((string?)line.Attribute("id"), out var id) || !(onLines ??= PackageSignatures.OnLines(Package, Trust)).TryGetValue(id, out var signature))
            return null;
        HasSigned = true;
        if (!ShowsSigned)
            return null;
        if (signature.Provider != default)
            return default(LineLook);
        var fonts = BookFonts.Of(FontLocator);
        string? Said(string name) => (string?)line.Attribute(Vml.O + name) ?? (string?)line.Attribute(name);
        return SignaturePicture.Draw(fonts.Measurer, fonts, Culture, Said("suggestedsigner"), Said("suggestedsigner2"), signature, Said("showsigndate") is not ("f" or "false" or "0"));
    }
}
