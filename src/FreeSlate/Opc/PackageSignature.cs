namespace FreeSlate.Opc;

/// <summary>What is to be said of a signature on a file, in the order it is found out: what it signs, then who signed.</summary>
public enum SignatureState
{
    /// <summary>The file says what it said when it was signed, and an authority the host trusts knows the signer.</summary>
    Valid,

    /// <summary>The file says what it said, but nobody the host trusts vouches for the signer: Excel's "recoverable error".</summary>
    Untrusted,

    /// <summary>The file says what it said, but the signer's certificate is past its time, or not yet good.</summary>
    Expired,

    /// <summary>Something that was signed is another one now, is gone, or was not signed at all: Excel's "invalid signature".</summary>
    Changed,

    /// <summary>The signature cannot be read or judged: no certificate, an OpenPGP key that is not known, damaged XML, a method that is not known.</summary>
    Unreadable,
}

/// <summary>What of a file a signature is about.</summary>
public enum SignatureScope
{
    /// <summary>The whole document: changed, it is no longer what was signed.</summary>
    Document,

    /// <summary>
    /// The macros of a file alone, which are signed by themselves (in LibreOffice by Tools &gt; Macros &gt; Digital Signature, in Office by
    /// the command of the same name in the editor of macros): what else the document says may change, and the signature stays right.
    /// </summary>
    Macros,
}

/// <summary>What the signer declares by signing, as Excel offers it.</summary>
public enum SignatureCommitment
{
    /// <summary>Nothing is said.</summary>
    None,

    /// <summary>"Created and approved this document".</summary>
    CreatedAndApproved,

    /// <summary>"Approved this document".</summary>
    Approved,

    /// <summary>"Created this document".</summary>
    Created,

    /// <summary>Something else, which <see cref="PackageSignature.CommitmentText"/> says.</summary>
    Other,
}

/// <summary>
/// Whom to trust when signatures are judged. The engine asks no service and no store of the machine: the host names the
/// authorities, for instance those of its platform (X509Store on the desktop), and the OpenPGP keys it knows. What is on lists of
/// revoked certificates is not looked up.
/// </summary>
public sealed record SignatureTrust
{
    /// <summary>The certificates of the authorities trusted at the root. A signer's own certificate may stand here too.</summary>
    public IReadOnlyCollection<SignerCertificate> Roots { get; init; } = [];

    /// <summary>Certificates between a signer's and a root's that may not travel with the signature.</summary>
    public IReadOnlyCollection<SignerCertificate> Others { get; init; } = [];

    /// <summary>
    /// The OpenPGP keys of those the host knows, with which files of OpenDocument may be signed as well: whoever signed with one of
    /// them is trusted. A key that comes with the file is one anybody could have made.
    /// </summary>
    public IReadOnlyCollection<OpenPgpKey> Keys { get; init; } = [];

    /// <summary>The time the certificates and keys have to be good at; now where it is not given.</summary>
    public DateTimeOffset? Time { get; init; }
}

/// <summary>A place in a document kept for a signature: Insert &gt; Signature Line.</summary>
public sealed record SignatureLine
{
    /// <summary>What a signature names the line by.</summary>
    public required Guid Id { get; init; }

    /// <summary>Who is to sign, with their title and address.</summary>
    public string? Signer { get; init; }
    public string? Title { get; init; }
    public string? Address { get; init; }

    /// <summary>What the signer is told before signing.</summary>
    public string? Instructions { get; init; }

    /// <summary>Whether the signer may add a comment, and whether the line shows the date of signing.</summary>
    public bool AllowsComments { get; init; }
    public bool ShowsDate { get; init; }

    /// <summary>The program that is to sign, by an id of its own; all zeros for Office.</summary>
    public Guid Provider { get; init; }

    /// <summary>The part of the file the line stands in.</summary>
    public required string Part { get; init; }
}

/// <summary>A digital signature on a file of Office or of OpenDocument: who signed what and when, and whether it holds.</summary>
public sealed class PackageSignature
{
    /// <summary>What is to be said of it; <see cref="Findings"/> tells why.</summary>
    public required SignatureState State { get; init; }

    /// <summary>Whether what was signed is in the file as it was signed, whoever the signer is.</summary>
    public bool Holds => State is SignatureState.Valid or SignatureState.Untrusted or SignatureState.Expired;

    /// <summary>What it is about: the document, or in an OpenDocument file its macros alone. Those of Office's files have a <see cref="Vba.VbaSignature"/>.</summary>
    public SignatureScope Scope { get; init; }

    /// <summary>What speaks against the signature, each in a sentence; empty for a valid one.</summary>
    public IReadOnlyList<string> Findings { get; init; } = [];

    /// <summary>The signer's certificate; null where the signature has none.</summary>
    public SignerCertificate? Certificate { get; init; }

    /// <summary>The signer's OpenPGP key, with which files of OpenDocument may be signed in place of a certificate's; null for others.</summary>
    public OpenPgpKey? Key { get; init; }

    /// <summary>The signer's name as the certificate gives it, or the first one of the OpenPGP key.</summary>
    public string? Signer => Certificate?.Name ?? Key?.Name;

    /// <summary>When the signer's machine said it was. No service vouches for it.</summary>
    public DateTimeOffset? Time { get; init; }

    /// <summary>
    /// When an authority for time stamps saw the signature, and its certificate; null where none did, or its stamp is one of something
    /// else. Where the host trusts the authority too, a certificate that has run out since counts as it did then.
    /// </summary>
    public DateTimeOffset? Stamped { get; init; }
    public SignerCertificate? StampedBy { get; init; }

    /// <summary>What the signer wrote as the purpose of signing.</summary>
    public string? Comment { get; init; }

    public SignatureCommitment Commitment { get; init; }

    /// <summary>What the signer declares, in the words of the file.</summary>
    public string? CommitmentText { get; init; }

    /// <summary>The part the signer has in the matter, as the signer put it ("Chair").</summary>
    public string? Role { get; init; }

    /// <summary>Where it was signed: address, town, state, postal code and country, as far as said.</summary>
    public string? Place { get; init; }

    /// <summary>The signature line this signs, named by <see cref="SignatureLine.Id"/>; null for a signature that shows nowhere.</summary>
    public Guid? Line { get; init; }

    /// <summary>The program that signed, by an id of its own; all zeros for Office and for the engine.</summary>
    public Guid Provider { get; init; }

    /// <summary>
    /// The name the signer typed on the line, and the picture chosen in its place (its bytes as a file); of an OpenDocument
    /// file the picture of the whole line as signed, which is one in SVG.
    /// </summary>
    public string? Text { get; init; }
    public ReadOnlyMemory<byte> Picture { get; init; }

    /// <summary>The parts of the file the signature covers, by the names they have in it ("/xl/workbook.xml", "content.xml").</summary>
    public IReadOnlyList<string> SignedParts { get; init; } = [];

    /// <summary>The part of the file that is the signature.</summary>
    public required string Part { get; init; }
}
