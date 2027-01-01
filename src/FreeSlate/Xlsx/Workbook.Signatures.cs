using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate;

// Digital signatures.
public sealed partial class Workbook
{
    /// <summary>
    /// Whether the file the workbook was opened from has digital signatures. A workbook that is saved changed loses them, as
    /// in Excel, which asks before it lets a signed one be edited: a host looks here before the first change. Saved without
    /// one, it keeps them. In a file of OpenDocument the macros can be signed by themselves: such a signature stays while they
    /// are unchanged, and does not count here (see <see cref="PackageSignature.Scope"/>).
    /// </summary>
    public bool IsSigned => PackageSignatures.Any(Package);

    /// <summary>
    /// The digital signatures the workbook was opened with, each held against the file as it was opened: whether everything
    /// that was signed is in it unchanged, and whether an authority the host trusts knows the signer. Without anybody to
    /// trust no signature is better than <see cref="SignatureState.Untrusted"/>; that nothing was changed is
    /// <see cref="PackageSignature.Holds"/>. An empty list for a workbook nobody signed. Of a file of OpenDocument these are
    /// the signatures of the document, which have to sign all that is in it, and behind them those of its macros
    /// (<see cref="SignatureScope.Macros"/>).
    /// </summary>
    public IReadOnlyList<PackageSignature> VerifySignatures(SignatureTrust? trust = null) => PackageSignatures.Read(Package, trust ?? SignatureTrust);

    /// <summary>
    /// Whom to trust when the workbook shows its lines for signatures, and where <see cref="VerifySignatures"/> is not told. Without
    /// anybody a signed line says what Excel says of a signer it does not know: "Recoverable Signature".
    /// </summary>
    public SignatureTrust? SignatureTrust { get; set; }

    /// <summary>
    /// The lines the sheets have for signatures (Insert &gt; Signature Line), in the order of the sheets, signed or not: a
    /// signature that belongs to one names it (<see cref="PackageSignature.Line"/>).
    /// </summary>
    public IReadOnlyList<SignatureLine> SignatureLines =>
        [.. from sheet in Sheets from link in sheet.Part is { } part ? Package.Relationships(part) : []
            where (link.Is("vmlDrawing") || link.Is("drawing")) && !link.External && Package.Exists(link.Target) from line in PackageSignatures.Lines(Package, link.Target) select line];

    /// <summary>The signatures made on lines, by the lines, and whom was trusted when they were judged; null before a line is shown.</summary>
    (SignatureTrust? Trust, Dictionary<Guid, PackageSignature> Made)? onLines;

    /// <summary>
    /// What a line for a signature shows that was signed, as a picture of a drawing would say it: who did it, and whether that holds.
    /// Null for any other object, for a line another program than Office signed, which shows the picture the file has of it, and as soon
    /// as something was changed, since the workbook loses its signatures then.
    /// </summary>
    internal XElement? Signed(KeptObject one)
    {
        if (!IsSigned || !IsAsOpened || Xlsx.SignatureLine.Of(one) is not { } markup || !Guid.TryParse((string?)markup.Attribute("id"), out var id))
            return null;
        if (onLines is not var (trust, made) || !ReferenceEquals(trust, SignatureTrust))
            onLines = (trust, made) = (SignatureTrust, PackageSignatures.OnLines(Package, SignatureTrust));
        if (!made.TryGetValue(id, out var signature) || signature.Provider != default)
            return null;
        var line = new Xlsx.SignatureLine(new Xlsx.SheetDrawing(one.Sheet, one));
        return SignaturePicture.Draw(TextMeasurer, Faces, SheetDrawings.Language(Culture), line.Signer, line.SignerTitle, signature, line.ShowsDate).OnSheet(one.Id);
    }
}
