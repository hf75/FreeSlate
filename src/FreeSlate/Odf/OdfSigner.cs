using System.Globalization;
using System.Numerics;
using System.Security;
using System.Text;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>
/// Signs files of OpenDocument (ODF 1.3 part 2, chapter 5) as LibreOffice does it: with a W3C XML Signature that has the
/// properties of XAdES and signs every entry of the archive, those that are XML in their canonical form. What is enciphered is
/// signed as it is. Every rule here was measured by asking LibreOffice 26.8 whether the signature holds.
/// </summary>
static class OdfSigner
{
    const string Sha256 = "http://www.w3.org/2001/04/xmlenc#sha256", Xades = "http://uri.etsi.org/01903/v1.3.2#", Properties = "http://uri.etsi.org/01903#SignedProperties";

    /// <summary>
    /// The canonical form of what the signature says itself, which leaves out what is declared around it: LibreOffice does not look at
    /// the declarations of the element the signatures stand in, though the usual form has them (measured with one of a prefix there).
    /// </summary>
    const string Exclusive = "http://www.w3.org/2001/10/xml-exc-c14n#";

    /// <summary>A file that is written and then protected as it is asked for.</summary>
    /// <param name="flat">Whether the file is one XML document.</param>
    /// <param name="write">Writes it, enciphered with the password where it gets one.</param>
    /// <exception cref="NotSupportedException">A file that is one XML document is to be signed.</exception>
    public static byte[] Secured(OpenDocumentSecurity security, bool flat, Func<string?, byte[]> write)
    {
        if (security.Signers is not { Count: > 0 } signers)
            return write(security.Password);
        if (flat)
            throw new NotSupportedException("An OpenDocument file that is one XML document cannot be signed.");
        var file = write(security.Password);
        // Of a file that is enciphered as a whole the one within is signed.
        using var package = OdfPackage.Closed(file);
        if (!package.Exists(OdfPackage.WholeName))
            return Sign(file, signers);
        using var inner = OdfPackage.Open(file, security.Password);
        return OdfCrypto.Whole(Sign(inner.Plain(), signers), inner.MediaType ?? "", inner.Named, security.Password!);
    }

    /// <summary>The password of a file of another kind, which has that alone.</summary>
    /// <exception cref="NotSupportedException">The file is to be signed.</exception>
    public static string? Alone(OpenDocumentSecurity security) => security.Signers is { Count: > 0 }
        ? throw new NotSupportedException("Only files of OpenDocument are signed (.odt, .ods, .odp and the like); Office signs its own.") : security.Password;

    /// <summary>A file with signatures put to those it has.</summary>
    /// <exception cref="InvalidOperationException">The macros are to be signed of a file that has none.</exception>
    public static byte[] Sign(byte[] file, IReadOnlyList<DocumentSigner> signers)
    {
        // The macros first: their signatures are among what the document's sign.
        foreach (var scope in new[] { SignatureScope.Macros, SignatureScope.Document })
        {
            if (signers.Where(s => s.Scope == scope).ToList() is { Count: > 0 } own)
                file = Signed(file, scope, own);
        }
        return file;
    }

    static byte[] Signed(byte[] file, SignatureScope scope, List<DocumentSigner> signers)
    {
        using var package = OdfPackage.Closed(file);
        if (package.Ambiguous)
            throw new InvalidDataException("The file has two entries of one name: nobody could say which one was signed.");
        var entry = scope == SignatureScope.Macros ? OdfSignatures.OfMacros : OdfSignatures.OfDocument;
        var names = package.Names.Where(n => OdfSignatures.Counts(n, scope)).ToList();
        if (names.Count == 0)
            throw new InvalidOperationException("The document has no macros that could be signed.");
        var references = new StringBuilder();
        foreach (var name in names)
        {
            var bytes = package.Read(name);
            var canonical = Canonical(package, name, bytes);
            references.Append("<Reference URI=\"").Append(SecurityElement.Escape(Address(name))).Append("\">")
                .Append(canonical != null ? $"<Transforms><Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>" : "")
                .Append(Digest(canonical ?? SignerCertificate.Hash("SHA256", bytes))).Append("</Reference>");
        }
        var markup = package.TryRead(entry) is { } had && OdfSignatures.In(had).Count > 0 ? Encoding.UTF8.GetString(had).TrimStart('\uFEFF')
            : $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<document-signatures xmlns=\"{OdfSignatures.Space}\" xmlns:dsig=\"{OdfSignatures.Space}\" dsig:version=\"{package.Named}\"></document-signatures>";
        foreach (var signer in signers)
            markup = With(markup, signer, references.ToString());
        var changes = new Dictionary<string, byte[]?>(StringComparer.Ordinal) { [entry] = Encoding.UTF8.GetBytes(markup) };
        // Signatures of the document are of those of its macros, too.
        if (scope == SignatureScope.Macros)
            changes[OdfSignatures.OfDocument] = null;
        return package.With(changes);
    }

    /// <summary>
    /// The digest of the canonical form of an entry that is signed in it: of the XML of the document. Null for one that is signed by
    /// its bytes, as pictures are, and all that is enciphered.
    /// </summary>
    static byte[]? Canonical(OdfPackage package, string name, byte[] bytes)
    {
        if (package.IsLocked(name) || package.TypeOf(name) != "text/xml" && name is not (OdfPackage.ManifestName or OdfSignatures.OfMacros))
            return null;
        try
        {
            return CanonicalXml.Digest(bytes, "SHA256");
        }
        catch (InvalidDataException)
        {
            // It is called XML and is none.
            return null;
        }
    }

    /// <summary>
    /// The name of an entry as an address, which it is in a signature. LibreOffice holds these against each other as they are written: what
    /// it leaves as it is has to stay so.
    /// </summary>
    static string Address(string name)
    {
        var address = new StringBuilder();
        foreach (var sign in Encoding.UTF8.GetBytes(name))
        {
            if (char.IsAsciiLetterOrDigit((char)sign) || "-_.~!*'();@&=+$,/".Contains((char)sign, StringComparison.Ordinal))
                address.Append((char)sign);
            else
                address.Append('%').Append(sign.ToString("X2", CultureInfo.InvariantCulture));
        }
        return address.ToString();
    }

    static string Digest(byte[] digest) => $"<DigestMethod Algorithm=\"{Sha256}\"/><DigestValue>{Convert.ToBase64String(digest)}</DigestValue>";

    /// <summary>The markup of an entry with signatures, with one more.</summary>
    static string With(string markup, DocumentSigner signer, string references)
    {
        var certificate = signer.Certificate;
        var (id, date, comment) = (NewId(), NewId(), signer.Comment is { Length: > 0 } ? NewId() : null);
        var properties = "idSignedProperties_" + id;
        var time = (signer.Time ?? DateTimeOffset.UtcNow).UtcDateTime.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
        var bytes = Convert.ToBase64String(certificate.Bytes.Span);
        var number = new BigInteger(Convert.FromHexString(certificate.SerialNumber), isUnsigned: false, isBigEndian: true).ToString(CultureInfo.InvariantCulture);
        var given = $"<X509IssuerName>{Escaped(certificate.Issuer)}</X509IssuerName><X509SerialNumber>{number}</X509SerialNumber>";
        var method = "http://www.w3.org/2001/04/xmldsig-more#" + (certificate.IsRsa ? "rsa-" : "ecdsa-") + certificate.Strength.ToLowerInvariant();
        string Object(string name) => $"<Reference URI=\"#{name}\"{(name == properties ? $" Type=\"{Properties}\"" : "")}>"
            + $"<Transforms><Transform Algorithm=\"{Exclusive}\"/></Transforms><DigestMethod Algorithm=\"{Sha256}\"/><DigestValue>{Place(name)}</DigestValue></Reference>";
        string Property(string name, string markup) => $"<SignatureProperty Id=\"{name}\" Target=\"#{id}\">{markup}</SignatureProperty>";
        string[] objects = comment == null ? [date, properties] : [date, properties, comment];
        var signature = $"<Signature xmlns=\"{SignatureReader.Dsig}\" Id=\"{id}\"><SignedInfo><CanonicalizationMethod Algorithm=\"{Exclusive}\"/><SignatureMethod Algorithm=\"{method}\"/>"
            + references + string.Concat(objects.Select(Object)) + $"</SignedInfo><SignatureValue>{Place(id)}</SignatureValue>"
            + $"<KeyInfo><X509Data><X509IssuerSerial>{given}</X509IssuerSerial><X509Certificate>{bytes}</X509Certificate></X509Data></KeyInfo>"
            + $"<Object><SignatureProperties>{Property(date, $"<dc:date xmlns:dc=\"{OdfNs.Dc}\">{time}</dc:date>")}"
            + (comment == null ? "" : Property(comment, $"<dc:description xmlns:dc=\"{OdfNs.Dc}\">{Escaped(signer.Comment!)}</dc:description>")) + "</SignatureProperties></Object>"
            + $"<Object xmlns:xd=\"{Xades}\"><xd:QualifyingProperties Target=\"#{id}\"><xd:SignedProperties Id=\"{properties}\"><xd:SignedSignatureProperties><xd:SigningTime>{time}</xd:SigningTime>"
            + $"<xd:SigningCertificate><xd:Cert><xd:CertDigest>{Digest(SignerCertificate.Hash("SHA256", certificate.Bytes.ToArray()))}</xd:CertDigest><xd:IssuerSerial>{given}</xd:IssuerSerial></xd:Cert></xd:SigningCertificate>"
            + "<xd:SignaturePolicyIdentifier><xd:SignaturePolicyImplied/></xd:SignaturePolicyIdentifier></xd:SignedSignatureProperties></xd:SignedProperties>"
            + $"<xd:UnsignedProperties Id=\"idUnsignedProperties_{id}\"><xd:UnsignedSignatureProperties><xd:CertificateValues><xd:EncapsulatedX509Certificate>{bytes}</xd:EncapsulatedX509Certificate>"
            + string.Concat(signer.Authorities.Select(a => $"<xd:EncapsulatedX509Certificate>{Convert.ToBase64String(a.Bytes.Span)}</xd:EncapsulatedX509Certificate>"))
            + "</xd:CertificateValues></xd:UnsignedSignatureProperties></xd:UnsignedProperties></xd:QualifyingProperties></Object></Signature>";
        var end = markup.LastIndexOf("</", StringComparison.Ordinal);
        markup = markup[..end] + signature + markup[end..];

        // What is signed of the signature itself is its canonical form at its place in the document.
        var mine = Mine();
        foreach (var name in objects)
            markup = markup.Replace(Place(name), Convert.ToBase64String(SignerCertificate.Hash("SHA256", CanonicalXml.Of(mine.All().First(e => e["Id"] == name), Exclusive))), StringComparison.Ordinal);
        return markup.Replace(Place(id), Convert.ToBase64String(signer.Sign(CanonicalXml.Of(Mine().Child("SignedInfo")!, Exclusive))), StringComparison.Ordinal);

        SignedElement Mine() => OdfSignatures.In(Encoding.UTF8.GetBytes(markup)).Find(s => s["Id"] == id) ?? throw new InvalidDataException("The signatures of the file cannot be added to.");

        static string Place(string name) => $"[{name}]";

        static string NewId() => "ID_" + Guid.NewGuid().ToString("N");
    }

    static string Escaped(string text) => SecurityElement.Escape(string.Concat(text.Where(c => System.Xml.XmlConvert.IsXmlChar(c) || char.IsSurrogate(c)))).Replace("\r", "&#xD;", StringComparison.Ordinal);
}
