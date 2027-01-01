using System.Globalization;
using System.Numerics;
using System.Text;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Opc;

/// <summary>
/// Signs files of Word, Excel and PowerPoint (ISO/IEC 29500-2, digital signatures; [MS-OFFCRYPTO] 2.5; W3C XML Signature; ETSI
/// XAdES) as Office does it. A signature is a part of its own that covers what has to be covered (see <see cref="SignedKinds"/>) and
/// nothing else: the document's properties, its picture and data of its own may be changed later, as in files Office signed. The
/// form of the parts is that of three files Office signed; every rule here was held against what Word, Excel and PowerPoint say of
/// files signed by this.
/// </summary>
static partial class PackageSigner
{
    const string Digital = "http://schemas.openxmlformats.org/package/2006/digital-signature", Office = "http://schemas.microsoft.com/office/2006/digsig";
    const string Xades = "http://uri.etsi.org/01903/v1.3.2#", Commitments = "http://uri.etsi.org/01903/v1.2.2#", Sha256 = "http://www.w3.org/2001/04/xmlenc#sha256";

    /// <summary>The longest texts there is room for: the comment and the name on a line ([MS-OFFCRYPTO] 2.5.2.5).</summary>
    const int MostComment = 255, MostText = 100;

    /// <summary>A file of Office that is written and then protected as it is asked for.</summary>
    /// <param name="write">Writes it, encrypted with the password where it gets one.</param>
    /// <exception cref="NotSupportedException">The file is to be encrypted for the holders of keys, or is one of Office 97 to 2003 and to be signed.</exception>
    /// <exception cref="InvalidOperationException">There is something to be signed that cannot be, or a signer says what has no place in such a file.</exception>
    public static byte[] Secured(OpenDocumentSecurity security, Func<string?, byte[]> write)
    {
        if (security.Recipients is { Count: > 0 })
            throw new NotSupportedException("Only files of OpenDocument are encrypted for the holders of OpenPGP keys (.odt, .ods, .odp and the like).");
        if (security.Signers is not { Count: > 0 } signers)
            return write(security.Password);
        // What is encrypted is the signed file.
        var file = Sign(write(null), signers);
        return string.IsNullOrEmpty(security.Password) ? file : OfficeCrypto.Encrypt(file, security.Password);
    }

    /// <summary>A file with signatures put to those it has.</summary>
    /// <exception cref="NotSupportedException">The file is none of Office Open XML, or a signer brings an OpenPGP key.</exception>
    /// <exception cref="InvalidOperationException">There is something to be signed that cannot be, or a signer says what has no place in such a file.</exception>
    public static byte[] Sign(byte[] file, IReadOnlyList<DocumentSigner> signers)
    {
        foreach (var signer in signers)
            Fits(signer);
        if (file is not [0x50, 0x4B, ..])
            throw new NotSupportedException("Only files of Office Open XML are signed (.docx, .xlsx, .pptx and the like), not those of Office 97 to 2003.");
        // The document's do not cover the signatures of its macros, but its macros: they may be signed before and after.
        var (macros, own) = (signers.Where(s => s.Scope == SignatureScope.Macros).ToList(), signers.Where(s => s.Scope == SignatureScope.Document).ToList());
        if (macros.Count > 1)
            throw new InvalidOperationException("The macros of a file of Office have one signer.");
        if (macros.Count > 0)
        {
            using var with = Opened(file);
            file = Saved(with, Vba.Storage.VbaSigner.Signed(with, macros[0]));
        }
        if (own.Count == 0)
            return file;
        file = Ready(file);
        using var package = Opened(file);
        var parts = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        var origin = package.Relationships("/").FirstOrDefault(r => r.Type == PackageSignatures.Origin && !r.External)?.Target;
        if (origin == null)
        {
            origin = Free("origin", "sigs");
            parts[origin] = [];
            PackageParts.Add(package, parts, "/", origin, "origin", PackageSignatures.Kinds + "origin", PackageSignatures.Origin);
        }
        var covered = Covered(package);
        var lines = own.Exists(s => s.Line != null) ? PackageSignatures.Lines(package).ToDictionary(l => l.Id) : [];
        var taken = lines.Count > 0 ? PackageSignatures.OnLines(package, null).Keys.ToHashSet() : [];
        foreach (var signer in own)
        {
            SignatureLine? line = null;
            if (signer.Line is { } id && !lines.TryGetValue(id, out line))
                throw new InvalidOperationException($"The file has no signature line {id:B}.");
            if (line != null && !taken.Add(line.Id))
                throw new InvalidOperationException("The signature line is signed already.");
            var name = Free("sig", "xml", 1);
            parts[name] = Signature(signer, line, covered);
            PackageParts.Add(package, parts, origin, name, "signature", PackageSignatures.Kinds + "xmlsignature+xml", PackageSignatures.Signature);
        }
        var signed = Saved(package, parts);
        Held(signed, own.Count);
        return signed;

        // The names Office gives them; another program may have put its signatures elsewhere.
        string Free(string name, string ending, int number = 0)
        {
            string At(int number) => $"/_xmlsignatures/{name}{(number == 0 ? "" : number.ToString(CultureInfo.InvariantCulture))}.{ending}";
            while (package.Exists(At(number)) || parts.ContainsKey(At(number)))
                number++;
            return At(number);
        }
    }

    static OpcPackage Opened(byte[] file)
    {
        var package = OpcPackage.Open(file);
        if (package.Foreign == null && !package.Ambiguous)
            return package;
        var foreign = package.Foreign != null;
        package.Dispose();
        throw foreign ? new NotSupportedException("The file is one of OpenDocument, which is signed when it is saved.") : new InvalidDataException("The file has two parts of one name: nobody could say which one was signed.");
    }

    static byte[] Saved(OpcPackage package, Dictionary<string, byte[]?> parts)
    {
        using var buffer = new MemoryStream();
        package.Save(buffer, parts);
        return buffer.ToArray();
    }

    /// <summary>A file without its signatures, or without the one that is a part of it; the same where it has none.</summary>
    /// <exception cref="ArgumentException">The part is no signature of the file.</exception>
    public static byte[] Without(byte[] file, SignatureScope scope, string? part)
    {
        using var package = OpcPackage.Open(file);
        if (package.Foreign != null)
            throw new NotSupportedException("The file is one of OpenDocument.");
        if ((scope == SignatureScope.Macros ? Vba.Storage.VbaSigner.Without(package) : PackageSignatures.Without(package, part)) is not { } parts)
            return file;
        return Saved(package, parts);
    }

    /// <summary>What a signer says has to have a place in a file of Office.</summary>
    static void Fits(DocumentSigner signer)
    {
        if (signer.Certificate == null)
            throw new NotSupportedException("Files of Office are signed with certificates, not with OpenPGP keys.");
        if (signer.Comment?.Length > MostComment)
            throw new InvalidOperationException($"The comment of a signature on a file of Office has up to {MostComment} characters.");
        if (signer.Text?.Length > MostText)
            throw new InvalidOperationException($"The name on a signature line has up to {MostText} characters.");
        if (signer.Commitment == SignatureCommitment.Other)
            throw new InvalidOperationException("A signature on a file of Office declares that the signer created the document, approved it, or both.");
    }

    /// <summary>No signature is given that does not hold: what stands in the way of one is told instead.</summary>
    static void Held(byte[] signed, int count)
    {
        using var package = OpcPackage.Open(signed);
        foreach (var signature in PackageSignatures.Read(package, null).TakeLast(count))
        {
            if (!signature.Holds)
                throw new InvalidOperationException("The file cannot be signed: " + string.Join(' ', signature.Findings));
        }
    }

    /// <summary>
    /// What is signed of the file, by names and digests: from the package on every relationship that counts and the part it leads to, in
    /// the order of the names. Where no relationship of a part counts, there is no word of its relationships: to Office it is an error to
    /// name none.
    /// </summary>
    /// <exception cref="InvalidOperationException">A relationship that counts leads to a part the file does not have.</exception>
    static string Covered(OpcPackage package)
    {
        // The names as the archive has them, whatever letters the relationships write.
        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var name in package.PartNames)
            names[name] = name;
        var parts = new SortedDictionary<string, string>(StringComparer.Ordinal);
        var (waiting, seen) = (new Queue<string>(["/"]), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        while (waiting.TryDequeue(out var source))
        {
            var ids = new HashSet<string>(StringComparer.Ordinal);
            var filled = SignedKinds.Filled(package, source);
            foreach (var link in package.Relationships(source).Where(r => SignedKinds.Counts(package, r) || SignedKinds.Resembles(package, r) || filled(r)))
            {
                ids.Add(link.Id);
                if (link.External || !seen.Add(link.Target))
                    continue;
                // Office finds an error in every signature of such a file, and opens none that does not say what its parts are (measured).
                if (!names.TryGetValue(link.Target, out var target))
                    throw new InvalidOperationException($"The file cannot be signed: the relationship {link.Id} of {(source == "/" ? "the file" : source)} leads to {link.Target}, which it does not have.");
                if (!package.HasContentType(target) || package.ContentType(target).Length > 1000)
                    throw new InvalidOperationException($"The file cannot be signed: it does not say what kind of part {target} is, or in more words than one has.");
                waiting.Enqueue(target);
                Put(target, "", package.ReadBytes(target));
            }
            if (ids.Count == 0)
                continue;
            var part = names.GetValueOrDefault(OpcPackage.RelationshipsPart(source)) ?? OpcPackage.RelationshipsPart(source);
            var chosen = string.Concat(ids.Order(StringComparer.Ordinal).Select(id => $"<mdssi:RelationshipReference xmlns:mdssi=\"{Digital}\" SourceId=\"{Escaped(id)}\"/>"));
            Put(part, $"<Transforms><Transform Algorithm=\"{PackageSignatures.RelationshipTransform}\">{chosen}</Transform><Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>",
                CanonicalXml.Of(PackageSignatures.Selected(SignedMarkup.Read(package.ReadBytes(part)), r => ids.Contains(r["Id"] ?? ""))));
        }
        return string.Concat(parts.Values);

        void Put(string name, string transforms, byte[] bytes)
        {
            // A file that does not say what its relationships are gets the word when it is written.
            var (address, kind) = (package.Address(name), package.HasContentType(name) ? SignedKinds.Spelled(package.ContentType(name)) : OpcPackage.RelationshipsType);
            parts[address] = $"<Reference URI=\"{Escaped(address)}?ContentType={Escaped(kind)}\">{transforms}{Digest(bytes)}</Reference>";
        }
    }

    /// <summary>Text as it stands in a signature: a line ends with one sign, since Office takes what has a carriage return for changed (measured).</summary>
    static string Escaped(string? text) => Odf.OdfSigner.Escaped((text ?? "").Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n'));

    static string Digest(byte[] bytes) => $"<DigestMethod Algorithm=\"{Sha256}\"/><DigestValue>{Convert.ToBase64String(SignerCertificate.Hash("SHA256", bytes))}</DigestValue>";

    /// <summary>The part that is a signature.</summary>
    static byte[] Signature(DocumentSigner signer, SignatureLine? line, string covered)
    {
        const string open = $"<Signature xmlns=\"{SignatureReader.Dsig}\" Id=\"idPackageSignature\">";
        var objects = Objects(signer, line, covered);
        var root = Read(open + string.Concat(objects.Select(o => o.Markup)) + "</Signature>");
        var info = $"<SignedInfo><CanonicalizationMethod Algorithm=\"{CanonicalXml.Inclusive}\"/><SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#{(signer.Certificate!.IsRsa ? "rsa-" : "ecdsa-")}{signer.Certificate.Strength.ToLowerInvariant()}\"/>"
            + string.Concat(objects.Select(o => Named(o.Id))) + "</SignedInfo>";
        var value = $"<SignatureValue>{Convert.ToBase64String(signer.Sign(Canonical(info)))}</SignatureValue>";
        // An authority that saw the signature vouches for the time it was there; it saw the element with the value.
        var stamp = signer.Stamp(Canonical(value));
        var beside = (stamp == null ? "" : $"<xd:SignatureTimeStamp><CanonicalizationMethod Algorithm=\"{CanonicalXml.Inclusive}\"/><xd:EncapsulatedTimeStamp>{Convert.ToBase64String(stamp)}</xd:EncapsulatedTimeStamp></xd:SignatureTimeStamp>")
            + (signer.Authorities.Count == 0 ? "" : $"<xd:CertificateValues>{string.Concat(signer.Authorities.Select(a => $"<xd:EncapsulatedX509Certificate>{Convert.ToBase64String(a.Bytes.Span)}</xd:EncapsulatedX509Certificate>"))}</xd:CertificateValues>");
        return Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\r\n" + open + info + value
            + $"<KeyInfo><X509Data><X509Certificate>{Convert.ToBase64String(signer.Certificate.Bytes.Span)}</X509Certificate></X509Data></KeyInfo>"
            + string.Concat(objects.Select(o => o.Markup)).Replace(Beside, beside.Length == 0 ? "" : $"<xd:UnsignedProperties><xd:UnsignedSignatureProperties>{beside}</xd:UnsignedSignatureProperties></xd:UnsignedProperties>", StringComparison.Ordinal)
            + "</Signature>");

        static SignedElement Read(string markup) => SignedMarkup.Read(Encoding.UTF8.GetBytes(markup)).Root;

        static byte[] Canonical(string element) => CanonicalXml.Of(Read(open + element + "</Signature>").Elements.First());

        // An object by the digest of its canonical form, which it has at its place in the signature.
        string Named(string id)
        {
            var element = CanonicalXml.Of(root.All().First(e => e["Id"] == id));
            return id == Properties
                ? $"<Reference Type=\"http://uri.etsi.org/01903#SignedProperties\" URI=\"#{id}\"><Transforms><Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>{Digest(element)}</Reference>"
                : $"<Reference Type=\"{SignatureReader.Dsig}Object\" URI=\"#{id}\">{Digest(element)}</Reference>";
        }
    }

    const string Properties = "idSignedProperties";

    /// <summary>Where what is not signed comes to stand behind the signed properties: a comment nobody else can have written there, since what callers say is escaped.</summary>
    const string Beside = "<!--beside-->";

    /// <summary>As much of a name as there is room for, without the first half of a sign of two.</summary>
    static string Cut(string name) => name.Length <= MostText ? name : name[..(char.IsHighSurrogate(name[MostText - 1]) ? MostText - 1 : MostText)];

    /// <summary>The objects a signature consists of, each with the name of what is signed of it.</summary>
    static List<(string Id, string Markup)> Objects(DocumentSigner signer, SignatureLine? line, string covered)
    {
        // Word's dialog asks for a name or a picture before it signs a line.
        var text = line != null && string.IsNullOrEmpty(signer.Text) && signer.Picture.IsEmpty && signer.Certificate!.Name is { } known ? Cut(known) : signer.Text;
        var time = (signer.Time ?? DateTimeOffset.UtcNow).UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        var (certificate, place) = (signer.Certificate!, signer.Place);
        List<(string, string)> objects =
        [
            ("idPackageObject", $"<Object Id=\"idPackageObject\"><Manifest>{covered}</Manifest><SignatureProperties><SignatureProperty Id=\"idSignatureTime\" Target=\"#idPackageSignature\"><mdssi:SignatureTime xmlns:mdssi=\"{Digital}\">"
                + $"<mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format><mdssi:Value>{time}</mdssi:Value></mdssi:SignatureTime></SignatureProperty></SignatureProperties></Object>"),
            // What Office says of the machine is not known here: the numbers have to be there, and be more than zero.
            ("idOfficeObject", $"<Object Id=\"idOfficeObject\"><SignatureProperties><SignatureProperty Id=\"idOfficeV1Details\" Target=\"#idPackageSignature\"><SignatureInfoV1 xmlns=\"{Office}\">"
                + $"<SetupID>{signer.Line?.ToString("B").ToUpperInvariant()}</SetupID><SignatureText>{Escaped(text)}</SignatureText><SignatureImage>{(signer.Picture.IsEmpty ? "" : Convert.ToBase64String(signer.Picture.Span))}</SignatureImage>"
                + $"<SignatureComments>{Escaped(signer.Comment)}</SignatureComments><WindowsVersion>10.0</WindowsVersion><OfficeVersion>16.0</OfficeVersion><ApplicationVersion>16.0</ApplicationVersion>"
                + "<Monitors>1</Monitors><HorizontalResolution>1920</HorizontalResolution><VerticalResolution>1080</VerticalResolution><ColorDepth>32</ColorDepth>"
                + "<SignatureProviderId>{00000000-0000-0000-0000-000000000000}</SignatureProviderId><SignatureProviderUrl></SignatureProviderUrl><SignatureProviderDetails>9</SignatureProviderDetails>"
                + $"<SignatureType>{(signer.Line == null ? 1 : 2)}</SignatureType></SignatureInfoV1>"
                + (place?.Address == null && place?.Address2 == null ? "" : $"<SignatureInfoV2 xmlns=\"{Office}\"><Address1>{Escaped(place.Address)}</Address1><Address2>{Escaped(place.Address2)}</Address2></SignatureInfoV2>")
                + "</SignatureProperty></SignatureProperties></Object>"),
        ];
        var number = new BigInteger(Convert.FromHexString(certificate.SerialNumber), isUnsigned: false, isBigEndian: true).ToString(CultureInfo.InvariantCulture);
        var commitment = signer.Commitment switch
        {
            SignatureCommitment.CreatedAndApproved => ("ProofOfOrigin", "Created and approved this document"),
            SignatureCommitment.Approved => ("ProofOfApproval", "Approved this document"),
            SignatureCommitment.Created => ("ProofOfCreation", "Created this document"),
            _ => default,
        };
        objects.Add((Properties, $"<Object><xd:QualifyingProperties xmlns:xd=\"{Xades}\" Target=\"#idPackageSignature\"><xd:SignedProperties Id=\"{Properties}\"><xd:SignedSignatureProperties><xd:SigningTime>{time}</xd:SigningTime>"
            + $"<xd:SigningCertificate><xd:Cert><xd:CertDigest>{Digest(certificate.Bytes.ToArray())}</xd:CertDigest><xd:IssuerSerial><X509IssuerName>{Escaped(certificate.Issuer)}</X509IssuerName><X509SerialNumber>{number}</X509SerialNumber></xd:IssuerSerial></xd:Cert></xd:SigningCertificate>"
            + "<xd:SignaturePolicyIdentifier><xd:SignaturePolicyImplied/></xd:SignaturePolicyIdentifier>"
            + (place == null || place is { City: null, State: null, PostalCode: null, Country: null } ? "" : $"<xd:SignatureProductionPlace><xd:City>{Escaped(place.City)}</xd:City><xd:StateOrProvince>{Escaped(place.State)}</xd:StateOrProvince>"
                + $"<xd:PostalCode>{Escaped(place.PostalCode)}</xd:PostalCode><xd:CountryName>{Escaped(place.Country)}</xd:CountryName></xd:SignatureProductionPlace>")
            + (string.IsNullOrEmpty(signer.Role) ? "" : $"<xd:SignerRole><xd:ClaimedRoles><xd:ClaimedRole>{Escaped(signer.Role)}</xd:ClaimedRole></xd:ClaimedRoles></xd:SignerRole>") + "</xd:SignedSignatureProperties>"
            + (commitment.Item1 == null ? "" : $"<xd:SignedDataObjectProperties><xd:CommitmentTypeIndication><xd:CommitmentTypeId><xd:Identifier>{Commitments}{commitment.Item1}</xd:Identifier><xd:Description>{commitment.Item2}</xd:Description></xd:CommitmentTypeId>"
                + $"<xd:AllSignedDataObjects/><xd:CommitmentTypeQualifiers><xd:CommitmentTypeQualifier>{Escaped(signer.Comment)}</xd:CommitmentTypeQualifier></xd:CommitmentTypeQualifiers></xd:CommitmentTypeIndication></xd:SignedDataObjectProperties>")
            + $"</xd:SignedProperties>{Beside}</xd:QualifyingProperties></Object>"));
        // What the line shows while the signature holds and when it does not, for programs that do not draw it ([MS-OFFCRYPTO] 2.5.2.5:
        // both have to be there). Word and Excel do, and show neither (measured). The words are English and the day is one that reads
        // alike everywhere, since nobody knows who will open the file.
        if (line != null)
        {
            var words = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            words.DateTimeFormat.ShortDatePattern = "yyyy-MM-dd";
            foreach (var (id, state) in new[] { ("idValidSigLnImg", SignatureState.Valid), ("idInvalidSigLnImg", SignatureState.Changed) })
            {
                var shown = new PackageSignature { State = state, Part = "", Certificate = certificate, Time = signer.Time ?? DateTimeOffset.UtcNow, Text = text, Picture = signer.Picture };
                var image = SignaturePicture.Draw(BookFonts.Default.Measurer, BookFonts.Default, words, line.Signer, line.Title, shown, line.ShowsDate, whole: true).Image;
                objects.Add((id, $"<Object Id=\"{id}\">{Convert.ToBase64String(image)}</Object>"));
            }
        }
        return objects;
    }
}
