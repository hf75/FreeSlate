using FreeSlate.Opc;

namespace FreeSlate;

// Digital signatures.
public sealed partial class Workbook
{
    /// <summary>
    /// Whether the file the workbook was opened from has digital signatures. A workbook that is saved changed loses them, as
    /// in Excel, which asks before it lets a signed one be edited: a host looks here before the first change. Saved without
    /// one, it keeps them.
    /// </summary>
    public bool IsSigned => PackageSignatures.Any(Package);

    /// <summary>
    /// The digital signatures the workbook was opened with, each held against the file as it was opened: whether everything
    /// that was signed is in it unchanged, and whether an authority the host trusts knows the signer. Without anybody to
    /// trust no signature is better than <see cref="SignatureState.Untrusted"/>; that nothing was changed is
    /// <see cref="PackageSignature.Holds"/>. An empty list for a workbook nobody signed.
    /// </summary>
    public IReadOnlyList<PackageSignature> VerifySignatures(SignatureTrust? trust = null) => PackageSignatures.Read(Package, trust);

    /// <summary>
    /// The lines the sheets have for signatures (Insert &gt; Signature Line), in the order of the sheets, signed or not: a
    /// signature that belongs to one names it (<see cref="PackageSignature.Line"/>).
    /// </summary>
    public IReadOnlyList<SignatureLine> SignatureLines =>
        [.. from sheet in Sheets from link in sheet.Part is { } part ? Package.Relationships(part) : []
            where (link.Is("vmlDrawing") || link.Is("drawing")) && !link.External && Package.Exists(link.Target) from line in PackageSignatures.Lines(Package, link.Target) select line];
}
