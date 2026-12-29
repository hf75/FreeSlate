using System.Globalization;
using System.Numerics;
using System.Security;
using System.Text;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>
/// Signs files of OpenDocument (ODF 1.3 part 2, chapter 5) as LibreOffice does it: with a W3C XML Signature that has the
/// properties of XAdES and signs every entry of the archive, those that are XML in their canonical form. What is enciphered is
/// signed as it is. Every rule here was measured by asking LibreOffice 26.8 whether the signature holds; what is written of OpenPGP
/// keys is what stands in files of LibreOffice 6, since it judges these with GnuPG alone.
/// </summary>
static class OdfSigner
{
    const string Xades = "http://uri.etsi.org/01903/v1.3.2#", Properties = "http://uri.etsi.org/01903#SignedProperties";

    /// <summary>
    /// The canonical form of what the signature says itself, which leaves out what is declared around it: LibreOffice does not look at
    /// the declarations of the element the signatures stand in, though the usual form has them (measured with one of a prefix there).
    /// </summary>
    const string Exclusive = "http://www.w3.org/2001/10/xml-exc-c14n#";

    /// <summary>A file that is written and then protected as it is asked for.</summary>
    /// <param name="flat">Whether the file is one XML document.</param>
    /// <param name="opened">What the document was opened from, without its password, and the signatures of that; null for none.</param>
    /// <param name="write">Writes it, enciphered with the password where it gets one.</param>
    /// <exception cref="NotSupportedException">A file that is one XML document is to be signed or encrypted, a database encrypted, or one with a password for the holders of keys, too.</exception>
    /// <exception cref="InvalidOperationException">The macros are to be signed of a file that has none, or a recipient's key encrypts nothing.</exception>
    public static byte[] Secured(OpenDocumentSecurity security, bool flat, (byte[]? File, OdfSigned? Signed) opened, Func<string?, byte[]> write)
    {
        var signers = security.Signers is { Count: > 0 } all ? all : [];
        if (security.Recipients is { Count: > 0 } recipients)
            return For(recipients, security.Password, signers, flat, opened, write);
        if (signers.Count == 0)
            return write(security.Password);
        if (flat)
            throw new NotSupportedException("An OpenDocument file that is one XML document cannot be signed.");
        var file = write(security.Password);
        // Of a file that is enciphered as a whole the one within is signed.
        using var package = OdfPackage.Closed(file);
        if (!package.Exists(OdfPackage.WholeName))
            return Sign(file, signers);
        using var inner = OdfPackage.Open(file, security.Password);
        return OdfCrypto.Whole(Sign(inner.Plain(), signers), inner.MediaType ?? "", inner.Named, OdfLock.Of(security.Password)!);
    }

    /// <summary>A file that is encrypted for the holders of keys.</summary>
    static byte[] For(IReadOnlyList<OpenPgpKey> recipients, string? password, IReadOnlyList<DocumentSigner> signers, bool flat, (byte[]? File, OdfSigned? Signed) opened, Func<string?, byte[]> write)
    {
        if (!string.IsNullOrEmpty(password))
            throw new NotSupportedException("An OpenDocument file is encrypted with a password or for the holders of OpenPGP keys, not both.");
        if (flat)
            throw new NotSupportedException("An OpenDocument file that is one XML document cannot be encrypted.");
        var file = write(null);
        // One that is signed and that nobody changed stays as it is while it is for the same (see OdfMerge.Still).
        if (ReferenceEquals(file, opened.File) && opened.Signed?.For(recipients) is { } still)
            return Sign(still, signers);
        using var package = OdfPackage.Open(file);
        if (OdfPackage.KindOf(package.MediaType) == OdfKind.Database)
            throw new NotSupportedException("OpenDocument databases are not encrypted.");
        var closed = OdfLock.For(recipients);
        file = package.Again(new Dictionary<string, byte[]?>(), [], null, closed);
        using var made = OdfPackage.Closed(file);
        // Nobody but the recipients opens it again: what is enciphered as a whole has to be signed before.
        return signers.Count > 0 && made.Exists(OdfPackage.WholeName) ? OdfCrypto.Whole(Sign(package.Again(new Dictionary<string, byte[]?>(), []), signers), package.MediaType ?? "", package.Named, closed) : Sign(file, signers);
    }

    /// <summary>The password of a file of another kind, which has that alone.</summary>
    /// <exception cref="NotSupportedException">The file is to be signed, or encrypted for the holders of keys.</exception>
    public static string? Alone(OpenDocumentSecurity security) => security.Signers is { Count: > 0 }
        ? throw new NotSupportedException("Only files of OpenDocument are signed (.odt, .ods, .odp and the like); Office signs its own.")
        : security.Recipients is { Count: > 0 } ? throw new NotSupportedException("Only files of OpenDocument are encrypted for the holders of OpenPGP keys (.odt, .ods, .odp and the like).") : security.Password;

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
        var references = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var hash in signers.Select(HashOf).Distinct())
        {
            var all = new StringBuilder();
            foreach (var name in names)
            {
                var bytes = package.Read(name);
                var canonical = Canonical(package, name, bytes, hash);
                all.Append("<Reference URI=\"").Append(SecurityElement.Escape(Address(name))).Append("\">")
                    .Append(canonical != null ? $"<Transforms><Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>" : "")
                    .Append(Digest(hash, canonical ?? SignerCertificate.Hash(hash, bytes))).Append("</Reference>");
            }
            references[hash] = all.ToString();
        }
        var markup = package.TryRead(entry) is { } had && OdfSignatures.In(had).Count > 0 ? Encoding.UTF8.GetString(had).TrimStart('\uFEFF')
            : $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<document-signatures xmlns=\"{OdfSignatures.Space}\" xmlns:dsig=\"{OdfSignatures.Space}\" dsig:version=\"{package.Named}\"></document-signatures>";
        // LibreOffice where there is no GnuPG judges none of the signatures behind one with an OpenPGP key (measured): those with certificates go first.
        foreach (var signer in signers.OrderBy(s => s.Key != null))
            markup = With(markup, signer, references[HashOf(signer)]);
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
    static byte[]? Canonical(OdfPackage package, string name, byte[] bytes, string hash)
    {
        if (package.IsLocked(name) || package.TypeOf(name) != "text/xml" && name is not (OdfPackage.ManifestName or OdfSignatures.OfMacros))
            return null;
        try
        {
            return CanonicalXml.Digest(bytes, hash);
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

    /// <summary>The digest what is signed is known by: LibreOffice takes the longer one for OpenPGP keys.</summary>
    static string HashOf(DocumentSigner signer) => signer.Key != null ? "SHA512" : "SHA256";

    static string Method(string hash) => $"<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#{hash.ToLowerInvariant()}\"/>";

    static string Digest(string hash, byte[] digest) => $"{Method(hash)}<DigestValue>{Convert.ToBase64String(digest)}</DigestValue>";

    /// <summary>What a signature says of the one who made it.</summary>
    /// <param name="Method">The algorithm it names.</param>
    /// <param name="Info">The certificate or the key.</param>
    /// <param name="Said">The digest of that and who gave it, which are signed.</param>
    /// <param name="Beside">The certificates that come with it, unsigned.</param>
    readonly record struct Maker(string Method, string Info, string Said, string Beside);

    static Maker Of(SignerCertificate certificate, IReadOnlyList<SignerCertificate> authorities)
    {
        var number = new BigInteger(Convert.FromHexString(certificate.SerialNumber), isUnsigned: false, isBigEndian: true).ToString(CultureInfo.InvariantCulture);
        var given = $"<X509IssuerName>{Escaped(certificate.Issuer)}</X509IssuerName><X509SerialNumber>{number}</X509SerialNumber>";
        return new Maker((certificate.IsRsa ? "rsa-" : "ecdsa-") + certificate.Strength.ToLowerInvariant(),
            $"<X509Data><X509IssuerSerial>{given}</X509IssuerSerial><X509Certificate>{Convert.ToBase64String(certificate.Bytes.Span)}</X509Certificate></X509Data>",
            $"<xd:CertDigest>{Digest("SHA256", SignerCertificate.Hash("SHA256", certificate.Bytes.ToArray()))}</xd:CertDigest><xd:IssuerSerial>{given}</xd:IssuerSerial>",
            string.Concat(authorities.Prepend(certificate).Select(a => $"<xd:EncapsulatedX509Certificate>{Convert.ToBase64String(a.Bytes.Span)}</xd:EncapsulatedX509Certificate>")));
    }

    /// <summary>
    /// An OpenPGP key in the places of a certificate: its fingerprint as text for the digest, and the method of RSA whatever the key is, since
    /// the value is a signature of OpenPGP that says it itself.
    /// </summary>
    static Maker Of(OpenPgpKey key)
    {
        var name = Encoding.ASCII.GetBytes(key.Fingerprint + "\0");
        return new Maker("rsa-sha512",
            $"<PGPData xmlns:loext=\"{OdfNs.Loext}\"><PGPKeyID>{Convert.ToBase64String(name)}</PGPKeyID><PGPKeyPacket>{Convert.ToBase64String(key.ToPublicArray())}</PGPKeyPacket><loext:PGPOwner>{Escaped(key.Name)}</loext:PGPOwner></PGPData>",
            $"<xd:CertDigest>{Digest("SHA256", name)}</xd:CertDigest><xd:IssuerSerial><X509IssuerName/><X509SerialNumber/></xd:IssuerSerial>", "");
    }

    /// <summary>The markup of an entry with signatures, with one more.</summary>
    static string With(string markup, DocumentSigner signer, string references)
    {
        var (maker, hash) = (signer.Key != null ? Of(signer.Key) : Of(signer.Certificate!, signer.Authorities), HashOf(signer));
        var (id, date, comment) = (NewId(), NewId(), signer.Comment is { Length: > 0 } ? NewId() : null);
        var properties = "idSignedProperties_" + id;
        var time = (signer.Time ?? DateTimeOffset.UtcNow).UtcDateTime.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
        string Object(string name) => $"<Reference URI=\"#{name}\"{(name == properties ? $" Type=\"{Properties}\"" : "")}>"
            + $"<Transforms><Transform Algorithm=\"{Exclusive}\"/></Transforms>{Method(hash)}<DigestValue>{Place(name)}</DigestValue></Reference>";
        string Property(string name, string markup) => $"<SignatureProperty Id=\"{name}\" Target=\"#{id}\">{markup}</SignatureProperty>";
        string[] objects = comment == null ? [date, properties] : [date, properties, comment];
        var signature = $"<Signature xmlns=\"{SignatureReader.Dsig}\" Id=\"{id}\"><SignedInfo><CanonicalizationMethod Algorithm=\"{Exclusive}\"/><SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#{maker.Method}\"/>"
            + references + string.Concat(objects.Select(Object)) + $"</SignedInfo><SignatureValue>{Place(id)}</SignatureValue>"
            + $"<KeyInfo>{maker.Info}</KeyInfo>"
            + $"<Object><SignatureProperties>{Property(date, $"<dc:date xmlns:dc=\"{OdfNs.Dc}\">{time}</dc:date>")}"
            + (comment == null ? "" : Property(comment, $"<dc:description xmlns:dc=\"{OdfNs.Dc}\">{Escaped(signer.Comment!)}</dc:description>")) + "</SignatureProperties></Object>"
            + $"<Object xmlns:xd=\"{Xades}\"><xd:QualifyingProperties Target=\"#{id}\"><xd:SignedProperties Id=\"{properties}\"><xd:SignedSignatureProperties><xd:SigningTime>{time}</xd:SigningTime>"
            + $"<xd:SigningCertificate><xd:Cert>{maker.Said}</xd:Cert></xd:SigningCertificate>"
            + "<xd:SignaturePolicyIdentifier><xd:SignaturePolicyImplied/></xd:SignaturePolicyIdentifier></xd:SignedSignatureProperties></xd:SignedProperties>"
            + $"<xd:UnsignedProperties Id=\"idUnsignedProperties_{id}\"><xd:UnsignedSignatureProperties><xd:CertificateValues>{maker.Beside}</xd:CertificateValues></xd:UnsignedSignatureProperties></xd:UnsignedProperties></xd:QualifyingProperties></Object></Signature>";
        var end = markup.LastIndexOf("</", StringComparison.Ordinal);
        markup = markup[..end] + signature + markup[end..];

        // What is signed of the signature itself is its canonical form at its place in the document.
        var mine = Mine();
        foreach (var name in objects)
            markup = markup.Replace(Place(name), Convert.ToBase64String(SignerCertificate.Hash(hash, CanonicalXml.Of(mine.All().First(e => e["Id"] == name), Exclusive))), StringComparison.Ordinal);
        return markup.Replace(Place(id), Convert.ToBase64String(signer.Sign(CanonicalXml.Of(Mine().Child("SignedInfo")!, Exclusive))), StringComparison.Ordinal);

        SignedElement Mine() => OdfSignatures.In(Encoding.UTF8.GetBytes(markup)).Find(s => s["Id"] == id) ?? throw new InvalidDataException("The signatures of the file cannot be added to.");

        static string Place(string name) => $"[{name}]";

        static string NewId() => "ID_" + Guid.NewGuid().ToString("N");
    }

    static string Escaped(string text) => SecurityElement.Escape(string.Concat(text.Where(c => System.Xml.XmlConvert.IsXmlChar(c) || char.IsSurrogate(c)))).Replace("\r", "&#xD;", StringComparison.Ordinal);
}
