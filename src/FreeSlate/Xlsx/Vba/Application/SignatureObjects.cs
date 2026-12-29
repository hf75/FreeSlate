using FreeSlate.Opc;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// Workbook.Signatures: the lines for signatures and the signatures of the workbook. What they say is measured where nothing is signed; signing is for those who hold the
/// certificate, not for a macro.
/// </summary>
sealed class SignatureSetObject(Workbook book) : BookPart(book)
{
    const string Certificate = "needs a certificate and the person it belongs to";

    /// <summary>msoSignatureSubsetSignaturesAllSigs, the choice a macro begins with; it is kept for the workbook.</summary>
    int Subset => Excel.KeptOf(Book).TryGetValue("Signatures.Subset", out var kept) ? kept.ToInt32() : 0;

    public static readonly VbaType Described = VbaType.Of<SignatureSetObject>("SignatureSet", t =>
    {
        t.Collection("Signature", o => o.All.Count, (o, index) => o.All.ElementAtOrDefault(index.ToInt32() - 1) ?? throw ExcelErrors.OutOfRange());
        t.Property("Subset As MsoSignatureSubset", o => o.Subset, (o, value) => o.Excel.KeptOf(o.Book)["Signatures.Subset"] = value.ToInt32());
        t.Get("CanAddSignatureLine As Boolean", o => o.Book.ActiveSheet.HasCells && !o.Book.ActiveSheet.IsProtected);
        t.Method("AddSignatureLine([varSigProv]) As Signature", (o, a) =>
        {
            var sheet = o.Book.ActiveSheet;
            if (!sheet.HasCells)
                throw ExcelErrors.NotForIt();
            var german = o.Excel.Culture.Language.Name == "de";
            var cell = new RangeObject(sheet, new RangeRef(sheet.ActiveCell));
            var line = sheet.AddSignatureLine(german ? "Signiert von " + (o.Lines.Count + 1) : "Signer " + (o.Lines.Count + 1), cell.Call("Left").ToDouble(), cell.Call("Top").ToDouble());
            line.Signature!.Instructions = german ? "Prüfe vor dem Signieren, ob der Inhalt stimmt." : "Check that what you sign is right before you sign.";
            return new SignatureObject(o, line, null);
        });
        t.Let("ShowSignaturesPane As Boolean", (SignatureSetObject _, VbaValue _) => { });
        t.Harmless("ShowSignaturesPane");
        t.Refused("Add, AddNonVisibleSignature, Commit", Certificate);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public List<SheetDrawing> Lines => [.. Book.Sheets.SelectMany(s => s.Drawings).Where(d => d.Signature != null)];

    List<SignatureObject> All
    {
        get
        {
            var made = Book.IsSigned ? Book.VerifySignatures().Where(s => s.Scope == SignatureScope.Document).ToList() : [];
            var lines = Lines.Select(l => new SignatureObject(this, l, made.FirstOrDefault(s => s.Line == l.Signature!.Id))).ToList();
            var others = made.Where(s => !lines.Exists(l => l.Made == s)).Select(s => new SignatureObject(this, null, s));
            return Subset switch
            {
                0 => [.. lines.Where(l => l.Made != null), .. others],
                1 => [.. others],
                2 => lines,
                3 => lines.FindAll(l => l.Made != null),
                4 => lines.FindAll(l => l.Made == null),
                _ => [.. lines, .. others],
            };
        }
    }

    /// <summary>The place of one among all, as Office sorts them.</summary>
    public int PlaceOf(SignatureObject one) => one.Line is { } line ? Lines.FindIndex(l => l.Signature!.Id == line.Signature!.Id) + 1 : Lines.Count + 1;
}

/// <summary>One line for a signature, or a signature.</summary>
/// <param name="set">The set it is of.</param>
/// <param name="line">The line on the sheet; null for a signature without one.</param>
/// <param name="made">The signature; null for a line nobody has signed.</param>
sealed class SignatureObject(SignatureSetObject set, SheetDrawing? line, PackageSignature? made) : BookPart(set.Book)
{
    public static readonly VbaType Described = VbaType.Of<SignatureObject>("Signature", t =>
    {
        t.Get("IsSigned As Boolean", o => o.Made != null);
        t.Get("IsSignatureLine As Boolean", o => o.Line != null);
        t.Get("CanSetup As Boolean", o => o.Line != null && o.Made == null);
        t.Get("SortHint As Long", o => o.Set.PlaceOf(o));
        t.Get("SignatureLineShape As Object", o => o.Line is { } line ? new ShapeObject(line) : throw ExcelErrors.NoSuchMember());
        t.Get("Setup As SignatureSetup", o => o.Line != null ? new SignatureSetupObject(o) : throw ExcelErrors.NoSuchMember());
        t.Get("Details As SignatureInfo", o => new SignatureInfoObject(o, o.Signed));
        t.Get("Signer As String", o => o.Signed.Signer ?? "");
        t.Get("Issuer As String", o => o.Signed.Certificate?.IssuerName ?? "");
        t.Get("SignDate", o => o.Signed.Time is { } time ? VbaValue.Date(time.LocalDateTime) : VbaValue.Empty);
        t.Get("ExpireDate", o => o.Signed.Certificate is { } certificate ? VbaValue.Date(certificate.NotAfter.LocalDateTime) : VbaValue.Empty);
        t.Get("IsValid As Boolean", o => o.Signed.Holds);
        t.Get("IsCertificateExpired As Boolean", o => o.Signed.State == SignatureState.Expired);
        // Whether an authority took a certificate back is not asked for: that is said on the web.
        t.Get("IsCertificateRevoked As Boolean", o => o.Signed is null);
        t.Kept("AttachCertificate As Boolean", true);
        t.Method("Delete", o =>
        {
            // A line nobody has signed stays (measured); it is deleted as a shape.
            if (o.Made != null)
                throw ExcelErrors.NotDone("Signature.Delete takes no single signature away: they go when the workbook is changed and saved");
        });
        t.Refused("Sign", "needs a certificate and the person it belongs to");
        t.Refused("ShowDetails", "shows a dialog of Office");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => set;

    SignatureSetObject Set => set;

    public SheetDrawing? Line => line;

    public PackageSignature? Made => made;

    /// <exception cref="VbaException">Nobody has signed the line: as if the object had no such member (measured).</exception>
    PackageSignature Signed => made ?? throw ExcelErrors.NoSuchMember();
}

/// <summary>What a line asks of the person who is to sign.</summary>
sealed class SignatureSetupObject(SignatureObject of) : BookPart(of.Book)
{
    public static readonly VbaType Described = VbaType.Of<SignatureSetupObject>("SignatureSetup", t =>
    {
        t.Get("ReadOnly As Boolean", o => o.IsSigned);
        t.Get("Id As String", o => o.Asked.Id.ToString("B").ToUpperInvariant());
        t.Get("SignatureProvider As String", o => o.Asked.Provider.ToString("B").ToUpperInvariant());
        t.Property("SuggestedSigner As String", o => o.Asked.Signer, (o, value) => o.Open.Signer = value.ToText());
        t.Property("SuggestedSignerLine2 As String", o => o.Asked.SignerTitle, (o, value) => o.Open.SignerTitle = value.ToText());
        t.Property("SuggestedSignerEmail As String", o => o.Asked.SignerEmail, (o, value) => o.Open.SignerEmail = value.ToText());
        t.Property("SigningInstructions As String", o => o.Asked.Instructions, (o, value) => o.Open.Instructions = value.ToText());
        t.Property("AllowComments As Boolean", o => o.Asked.AllowsComments, (o, value) => o.Open.AllowsComments = value.ToBoolean());
        t.Property("ShowSignDate As Boolean", o => o.Asked.ShowsDate, (o, value) => o.Open.ShowsDate = value.ToBoolean());
        t.Kept("AdditionalXml As String", "");
        t.Harmless("AdditionalXml");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => of;

    bool IsSigned => of.Made != null;

    SignatureLine Asked => of.Line!.Signature ?? throw ExcelErrors.Gone();

    SignatureLine Open => IsSigned ? throw ExcelErrors.NotForIt() : Asked;
}

/// <summary>What a signature says of the person, the certificate and what was signed.</summary>
sealed class SignatureInfoObject(SignatureObject of, PackageSignature made) : BookPart(of.Book)
{
    public static readonly VbaType Described = VbaType.Of<SignatureInfoObject>("SignatureInfo", t =>
    {
        t.Get("ReadOnly As Boolean", _ => true);
        t.Get("SignatureProvider As String", o => (o.Line?.Provider ?? Guid.Empty).ToString("B").ToUpperInvariant());
        t.Get("SignatureText As String", o => o.Made.Text ?? "");
        t.Get("SignatureComment As String", o => o.Made.Comment ?? "");
        t.Get("IsValid As Boolean", o => o.Made.Holds);
        t.Get("IsCertificateExpired As Boolean", o => o.Made.State == SignatureState.Expired);
        t.Get("IsCertificateRevoked As Boolean", _ => false);
        t.Get("IsCertificateUntrusted As Boolean", o => o.Made.State == SignatureState.Untrusted);
        // contverresError 0, contverresValid 3, contverresModified 4; certverresError 0, certverresValid 3, certverresExpired 5, certverresUntrusted 7.
        t.Get("ContentVerificationResults As ContentVerificationResults", o => o.Made.State switch { SignatureState.Changed => 4, SignatureState.Unreadable => 0, _ => 3 });
        t.Get("CertificateVerificationResults As CertificateVerificationResults", o => o.Made.State switch { SignatureState.Unreadable => 0, SignatureState.Expired => 5, SignatureState.Untrusted => 7, _ => 3 });
        t.Method("GetSignatureDetail(sigdet As SignatureDetail) As Variant", (o, a) => a[0].ToInt32() switch
        {
            0 => o.Made.Time is { } time ? VbaValue.Date(time.LocalDateTime) : VbaValue.Empty,
            _ => VbaValue.Empty,
        });
        t.Method("GetCertificateDetail(certdet As CertificateDetail) As Variant", (o, a) => (a[0].ToInt32(), o.Made.Certificate) switch
        {
            (0, var c) => c != null,
            (1, { } c) => c.Name,
            (2, { } c) => c.IssuerName,
            (3, { } c) => VbaValue.Date(c.NotAfter.LocalDateTime),
            _ => VbaValue.Empty,
        });
        t.Refused("SignatureImage", "is a picture object of Windows");
        t.Refused("ShowSignatureCertificate, SelectSignatureCertificate, SelectCertificateDetailByThumbprint", "works with the certificates of Windows");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => of;

    PackageSignature Made => made;

    SignatureLine? Line => of.Line?.Signature;
}
