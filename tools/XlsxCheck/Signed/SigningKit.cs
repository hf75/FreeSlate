using System.Globalization;
using System.IO.Compression;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace XlsxCheck.Signed;

/// <summary>How a package is signed for a check: as Excel does it, unless said otherwise.</summary>
sealed record Signing
{
    public required X509Certificate2 Signer { get; init; }

    /// <summary>Certificates that go into the signature beside the signer's.</summary>
    public X509Certificate2[] Others { get; init; } = [];

    /// <summary>sha1, sha256, sha384 or sha512, for the digests and the signature; another one for the digests of the parts alone.</summary>
    public string Hash { get; init; } = "sha256";
    public string? PartHash { get; init; }

    /// <summary>The canonical form of the signed information; the relationships' and the objects' is always the inclusive one.</summary>
    public string Form { get; init; } = CanonicalXml.Inclusive;

    /// <summary>Which parts are signed, beyond what Excel leaves out by itself.</summary>
    public Func<string, bool> Signs { get; init; } = static _ => true;

    /// <summary>Which relationships of a part are signed.</summary>
    public Func<string, Relationship, bool> SignsLink { get; init; } = static (_, _) => true;

    public DateTime Time { get; init; } = new(2026, 3, 4, 5, 6, 7, DateTimeKind.Utc);
    public string Comment { get; init; } = "for a check";
    public string Text { get; init; } = "";
    public Guid? Line { get; init; }

    /// <summary>The commitment: Origin, Approval, Creation, or none.</summary>
    public string? Commitment { get; init; }
    public string? Role { get; init; }

    /// <summary>Whether the signature has Office's own object, the properties of XAdES, the time of the package's own object, and the certificate.</summary>
    public bool Office { get; init; } = true;
    public bool Properties { get; init; } = true;
    public bool Stamp { get; init; } = true;
    public bool Certificate { get; init; } = true;

    /// <summary>What happens to the objects before they are signed, and to the signature after it.</summary>
    public Func<string, string>? Before { get; init; }
    public Func<string, string>? After { get; init; }

    /// <summary>What happens to the signed information before the key signs it.</summary>
    public Func<string, string>? Info { get; init; }

    /// <summary>The prefix of the elements of XML-DSig, as programs of other makers write them; Office writes none.</summary>
    public string? Prefix { get; init; }
}

/// <summary>
/// Signs packages for the checks, in memory and with certificates made for them: nothing touches the user's certificates.
/// The signatures are built as Excel builds them (ISO/IEC 29500-2, digital signatures; [MS-OFFCRYPTO] 2.5).
/// </summary>
static partial class SigningKit
{
    const string Dsig = "http://www.w3.org/2000/09/xmldsig#", More = "http://www.w3.org/2001/04/xmldsig-more#", Enc = "http://www.w3.org/2001/04/xmlenc#";
    const string Package = "http://schemas.openxmlformats.org/package/2006/digital-signature";
    const string Links = "application/vnd.openxmlformats-package.relationships+xml";

    /// <summary>A certificate of its own authority, or one an authority gives; key is rsa (2048 bits), p256, p384 or p521.</summary>
    public static X509Certificate2 Certificate(string name, string key = "rsa", X509Certificate2? issuer = null, DateTime? from = null, DateTime? to = null, bool authority = false,
        X509KeyUsageFlags? usage = null, string? purpose = null, string hash = "sha256")
    {
        var (start, end) = (from ?? new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Utc), to ?? new DateTime(2045, 1, 1, 0, 0, 0, DateTimeKind.Utc));
        using var rsa = key == "rsa" ? RSA.Create(2048) : null;
        using var curve = rsa == null ? ECDsa.Create(key switch { "p256" => ECCurve.NamedCurves.nistP256, "p384" => ECCurve.NamedCurves.nistP384, _ => ECCurve.NamedCurves.nistP521 }) : null;
        var request = rsa != null ? new CertificateRequest(name, rsa, Name(hash), RSASignaturePadding.Pkcs1) : new CertificateRequest(name, curve!, Name(hash));
        if (authority)
            request.CertificateExtensions.Add(new X509BasicConstraintsExtension(true, false, 0, true));
        if ((usage ?? (authority ? X509KeyUsageFlags.KeyCertSign | X509KeyUsageFlags.CrlSign : null)) is { } flags)
            request.CertificateExtensions.Add(new X509KeyUsageExtension(flags, true));
        if (purpose != null)
            request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension([new Oid(purpose)], purpose == StampKit.Purpose));
        if (issuer == null)
            return request.CreateSelfSigned(start, end);
        var generator = issuer.GetRSAPrivateKey() is { } own ? X509SignatureGenerator.CreateForRSA(own, RSASignaturePadding.Pkcs1) : X509SignatureGenerator.CreateForECDsa(issuer.GetECDsaPrivateKey()!);
        using var given = request.Create(issuer.SubjectName, generator, start, end, RandomNumberGenerator.GetBytes(12));
        return rsa != null ? given.CopyWithPrivateKey(rsa) : given.CopyWithPrivateKey(curve!);
    }

    /// <summary>Another certificate for the key (of RSA) a certificate has.</summary>
    public static X509Certificate2 Twin(X509Certificate2 certificate, string name)
    {
        using var key = certificate.GetRSAPrivateKey()!;
        return new CertificateRequest(name, key, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1).CreateSelfSigned(certificate.NotBefore, certificate.NotAfter);
    }

    static HashAlgorithmName Name(string hash) => new(hash.ToUpperInvariant());

    static string Digest(string hash) => hash switch { "sha1" => Dsig + "sha1", "sha384" => More + "sha384", _ => Enc + hash };

    static byte[] Hashed(string hash, byte[] bytes) => hash switch { "sha1" => SHA1.HashData(bytes), "sha384" => SHA384.HashData(bytes), "sha512" => SHA512.HashData(bytes), _ => SHA256.HashData(bytes) };

    /// <summary>The package with a signature more.</summary>
    public static byte[] Sign(byte[] file, Signing how)
    {
        using var package = OpcPackage.Open(file);
        var signature = Signature(package, how);
        var origin = package.FirstRelationship("/", "origin");
        var parts = package.PartNames.ToDictionary(n => n, package.ReadBytes, StringComparer.OrdinalIgnoreCase);
        var number = 1;
        while (parts.ContainsKey($"/_xmlsignatures/sig{number}.xml"))
            number++;
        parts[$"/_xmlsignatures/sig{number}.xml"] = Encoding.UTF8.GetBytes(signature);
        if (origin == null)
        {
            parts["/_xmlsignatures/origin.sigs"] = [];
            Link("/_rels/.rels", "origin", "_xmlsignatures/origin.sigs");
            Types("<Default Extension=\"sigs\" ContentType=\"application/vnd.openxmlformats-package.digital-signature-origin\"/>", false);
        }
        Link("/_xmlsignatures/_rels/origin.sigs.rels", "signature", $"sig{number}.xml");
        Types($"<Override PartName=\"/_xmlsignatures/sig{number}.xml\" ContentType=\"application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml\"/>", true);
        return Pack(parts);

        void Link(string part, string type, string target)
        {
            var text = parts.TryGetValue(part, out var bytes) ? Encoding.UTF8.GetString(bytes)
                : "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";
            parts[part] = Encoding.UTF8.GetBytes(text.Replace("</Relationships>",
                $"<Relationship Id=\"rIdSigned{number}\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/{type}\" Target=\"{target}\"/></Relationships>", StringComparison.Ordinal));
        }

        void Types(string line, bool last)
        {
            var text = Encoding.UTF8.GetString(parts[OpcPackage.ContentTypesPart]);
            var at = last ? text.LastIndexOf("</Types>", StringComparison.Ordinal) : text.IndexOf('>', text.IndexOf("<Types", StringComparison.Ordinal)) + 1;
            parts[OpcPackage.ContentTypesPart] = Encoding.UTF8.GetBytes(text.Insert(at, line));
        }
    }

    /// <summary>A package of parts by name.</summary>
    public static byte[] Pack(IReadOnlyDictionary<string, byte[]> parts)
    {
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, true))
        {
            foreach (var (name, bytes) in parts.OrderBy(p => p.Key == OpcPackage.ContentTypesPart ? 0 : p.Key == "/_rels/.rels" ? 1 : 2).ThenBy(p => p.Key, StringComparer.Ordinal))
            {
                using var entry = zip.CreateEntry(name[1..]).Open();
                entry.Write(bytes);
            }
        }
        return buffer.ToArray();
    }

    /// <summary>The package with parts changed: given its name and its bytes (null where there is none), a part gets others, null for none.</summary>
    public static byte[] Change(byte[] file, params (string Part, Func<byte[]?, byte[]?> Change)[] changes)
    {
        using var package = OpcPackage.Open(file);
        var parts = package.PartNames.ToDictionary(n => n, package.ReadBytes, StringComparer.OrdinalIgnoreCase);
        foreach (var (part, change) in changes)
        {
            if (change(parts.GetValueOrDefault(part)) is { } bytes)
                parts[part] = bytes;
            else
                parts.Remove(part);
        }
        return Pack(parts);
    }

    /// <summary>A change of a part's text.</summary>
    public static (string, Func<byte[]?, byte[]?>) Text(string part, Func<string, string> change) => (part, bytes => Encoding.UTF8.GetBytes(change(Encoding.UTF8.GetString(bytes!))));

    static string Signature(OpcPackage package, Signing how)
    {
        var time = how.Time.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        var objects = new StringBuilder("<Object Id=\"idPackageObject\"><Manifest>");
        static bool Loose(Relationship link) => link.Is("extended-properties") || link.Is("extendedProperties") || link.Type.EndsWith("/metadata/core-properties", StringComparison.Ordinal)
            || link.Type.EndsWith("/metadata/thumbnail", StringComparison.Ordinal) || link.Type.EndsWith("/digital-signature/origin", StringComparison.Ordinal);
        var loose = package.Relationships("/").Where(r => Loose(r) && !r.External).Select(r => r.Target).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var name in package.PartNames.Order(StringComparer.Ordinal))
        {
            // Excel signs neither the document's properties nor the list of content types, nor signatures. A folder's entry in the
            // archive has no content type and is no part: it is signed here all the same, which Excel calls a changed workbook.
            if (name == OpcPackage.ContentTypesPart || name.StartsWith("/_xmlsignatures/", StringComparison.Ordinal) || loose.Contains(name) || !how.Signs(name))
                continue;
            var hash = how.PartHash ?? how.Hash;
            objects.Append($"<Reference URI=\"{SecurityElement.Escape(name)}?ContentType={package.ContentType(name)}\">");
            byte[] bytes;
            if (name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                var signed = package.Relationships(OpcPackage.SourcePart(name)).Where(r => how.SignsLink(name, r) && (name != "/_rels/.rels" || !Loose(r))).OrderBy(r => r.Id, StringComparer.Ordinal).ToList();
                objects.Append("<Transforms><Transform Algorithm=\"http://schemas.openxmlformats.org/package/2006/RelationshipTransform\">");
                foreach (var link in signed)
                    objects.Append($"<mdssi:RelationshipReference xmlns:mdssi=\"{Package}\" SourceId=\"{SecurityElement.Escape(link.Id)}\"/>");
                objects.Append($"</Transform><Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>");
                bytes = Relationships(package.ReadBytes(name), signed);
            }
            else
                bytes = package.ReadBytes(name);
            objects.Append($"<DigestMethod Algorithm=\"{Digest(hash)}\"/><DigestValue>{Convert.ToBase64String(Hashed(hash, bytes))}</DigestValue></Reference>");
        }
        objects.Append("</Manifest>");
        if (how.Stamp)
        {
            objects.Append("<SignatureProperties><SignatureProperty Id=\"idSignatureTime\" Target=\"#idPackageSignature\">"
                + $"<mdssi:SignatureTime xmlns:mdssi=\"{Package}\"><mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format><mdssi:Value>{time}</mdssi:Value></mdssi:SignatureTime></SignatureProperty></SignatureProperties>");
        }
        objects.Append("</Object>");
        if (how.Office)
        {
            objects.Append("<Object Id=\"idOfficeObject\"><SignatureProperties><SignatureProperty Id=\"idOfficeV1Details\" Target=\"#idPackageSignature\"><SignatureInfoV1 xmlns=\"http://schemas.microsoft.com/office/2006/digsig\">"
                + $"<SetupID>{how.Line?.ToString("B").ToUpperInvariant()}</SetupID><SignatureText>{SecurityElement.Escape(how.Text)}</SignatureText><SignatureImage/><SignatureComments>{SecurityElement.Escape(how.Comment)}</SignatureComments>"
                + "<WindowsVersion>10.0</WindowsVersion><OfficeVersion>16.0.10000/19</OfficeVersion><ApplicationVersion>16.0.10000</ApplicationVersion><Monitors>1</Monitors><HorizontalResolution>1920</HorizontalResolution>"
                + "<VerticalResolution>1080</VerticalResolution><ColorDepth>32</ColorDepth><SignatureProviderId>{00000000-0000-0000-0000-000000000000}</SignatureProviderId><SignatureProviderUrl></SignatureProviderUrl>"
                + $"<SignatureProviderDetails>9</SignatureProviderDetails><SignatureType>{(how.Line == null ? 1 : 2)}</SignatureType></SignatureInfoV1></SignatureProperty></SignatureProperties></Object>");
        }
        if (how.Properties)
        {
            objects.Append("<Object><xd:QualifyingProperties xmlns:xd=\"http://uri.etsi.org/01903/v1.3.2#\" Target=\"#idPackageSignature\"><xd:SignedProperties Id=\"idSignedProperties\"><xd:SignedSignatureProperties>"
                + $"<xd:SigningTime>{time}</xd:SigningTime><xd:SigningCertificate><xd:Cert><xd:CertDigest><DigestMethod Algorithm=\"{Digest("sha256")}\"/><DigestValue>{Convert.ToBase64String(SHA256.HashData(how.Signer.RawData))}</DigestValue></xd:CertDigest>"
                + $"<xd:IssuerSerial><X509IssuerName>{SecurityElement.Escape(how.Signer.IssuerName.Name)}</X509IssuerName><X509SerialNumber>{new System.Numerics.BigInteger(how.Signer.SerialNumberBytes.Span, true, true).ToString(CultureInfo.InvariantCulture)}</X509SerialNumber></xd:IssuerSerial></xd:Cert></xd:SigningCertificate>"
                + "<xd:SignaturePolicyIdentifier><xd:SignaturePolicyImplied/></xd:SignaturePolicyIdentifier>");
            if (how.Role != null)
                objects.Append($"<xd:SignerRole><xd:ClaimedRoles><xd:ClaimedRole>{SecurityElement.Escape(how.Role)}</xd:ClaimedRole></xd:ClaimedRoles></xd:SignerRole>");
            objects.Append("</xd:SignedSignatureProperties>");
            if (how.Commitment != null)
            {
                objects.Append($"<xd:SignedDataObjectProperties><xd:CommitmentTypeIndication><xd:CommitmentTypeId><xd:Identifier>http://uri.etsi.org/01903/v1.2.2#ProofOf{how.Commitment}</xd:Identifier><xd:Description>A commitment</xd:Description></xd:CommitmentTypeId>"
                    + $"<xd:AllSignedDataObjects/><xd:CommitmentTypeQualifiers><xd:CommitmentTypeQualifier>{SecurityElement.Escape(how.Comment)}</xd:CommitmentTypeQualifier></xd:CommitmentTypeQualifiers></xd:CommitmentTypeIndication></xd:SignedDataObjectProperties>");
            }
            objects.Append("</xd:SignedProperties>");
            if (how.Others.Length > 0)
            {
                objects.Append("<xd:UnsignedProperties><xd:UnsignedSignatureProperties><xd:CertificateValues>" + string.Concat(how.Others.Select(o => $"<xd:EncapsulatedX509Certificate>{Convert.ToBase64String(o.RawData)}</xd:EncapsulatedX509Certificate>"))
                    + "</xd:CertificateValues></xd:UnsignedSignatureProperties></xd:UnsignedProperties>");
            }
            objects.Append("</xd:QualifyingProperties></Object>");
        }
        var content = Prefixed(how.Before?.Invoke(objects.ToString()) ?? objects.ToString());

        // The objects are digested as they stand in the signature, where they have its default namespace.
        var (head, tail) = how.Prefix is { } prefix ? ($"<{prefix}:Signature xmlns:{prefix}=\"{Dsig}\" Id=\"idPackageSignature\">", $"</{prefix}:Signature>") : ($"<Signature xmlns=\"{Dsig}\" Id=\"idPackageSignature\">", "</Signature>");
        var shell = SignedMarkup.Read(Encoding.UTF8.GetBytes(head + content + tail)).Root;
        var info = new StringBuilder($"<SignedInfo><CanonicalizationMethod Algorithm=\"{how.Form}\"/><SignatureMethod Algorithm=\"{(how.Hash == "sha1" ? Method() == "rsa" ? Dsig : More : More)}{Method()}-{how.Hash}\"/>");
        foreach (var (id, type, transform) in new[] { ("idPackageObject", Dsig + "Object", false), ("idOfficeObject", Dsig + "Object", false), ("idMore", Dsig + "Object", false), ("idSignedProperties", "http://uri.etsi.org/01903#SignedProperties", true) })
        {
            if (shell.All().FirstOrDefault(e => e["Id"] == id) is not { } element)
                continue;
            info.Append($"<Reference Type=\"{type}\" URI=\"#{id}\">{(transform ? $"<Transforms><Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>" : "")}<DigestMethod Algorithm=\"{Digest(how.Hash)}\"/>"
                + $"<DigestValue>{Convert.ToBase64String(Hashed(how.Hash, CanonicalXml.Of(element)))}</DigestValue></Reference>");
        }
        info.Append("</SignedInfo>");
        var said = Prefixed(how.Info?.Invoke(info.ToString()) ?? info.ToString());
        var signed_ = SignedMarkup.Read(Encoding.UTF8.GetBytes(head + said + tail)).Root;
        var bytesToSign = CanonicalXml.Of(signed_.Child("SignedInfo")!, how.Form);
        byte[] value;
        if (how.Signer.GetRSAPrivateKey() is { } rsa)
        {
            using (rsa)
                value = rsa.SignData(bytesToSign, Name(how.Hash), RSASignaturePadding.Pkcs1);
        }
        else
        {
            using var curve = how.Signer.GetECDsaPrivateKey()!;
            value = curve.SignData(bytesToSign, Name(how.Hash));
        }
        var key = how.Certificate ? Key(how.Signer) : "";
        var whole = $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>{head}{said}{Prefixed($"<SignatureValue>{Convert.ToBase64String(value)}</SignatureValue>{key}")}{content}{tail}";
        return how.After?.Invoke(whole) ?? whole;

        string Prefixed(string text) => how.Prefix == null ? text : OfDsig().Replace(text, "<$1" + how.Prefix + ":");

        string Method() => how.Signer.GetRSAPublicKey() != null ? "rsa" : "ecdsa";
    }

    /// <summary>What a signature says of its key: one certificate, or several.</summary>
    public static string Key(params X509Certificate2[] certificates) => $"<KeyInfo><X509Data>{string.Concat(certificates.Select(c => $"<X509Certificate>{Convert.ToBase64String(c.RawData)}</X509Certificate>"))}</X509Data></KeyInfo>";

    [GeneratedRegex("<(/?)(?=(?:SignedInfo|CanonicalizationMethod|SignatureMethod|Reference|Transforms|Transform|DigestMethod|DigestValue|SignatureValue|KeyInfo|X509Data|X509Certificate|X509IssuerName|X509SerialNumber|Object|Manifest|SignatureProperties|SignatureProperty)[ />])", RegexOptions.CultureInvariant)]
    private static partial Regex OfDsig();

    /// <summary>The relationships as they are digested: those signed, by their names, each with its target mode, in canonical form.</summary>
    static byte[] Relationships(byte[] part, List<Relationship> signed)
    {
        XNamespace space = "http://schemas.openxmlformats.org/package/2006/relationships";
        var links = XDocument.Load(new MemoryStream(part)).Root!.Elements(space + "Relationship").ToDictionary(e => (string)e.Attribute("Id")!, StringComparer.Ordinal);
        var text = new StringBuilder($"<Relationships xmlns=\"{space}\">");
        foreach (var link in signed)
        {
            var element = links[link.Id];
            text.Append($"<Relationship Id=\"{SecurityElement.Escape(link.Id)}\" Target=\"{SecurityElement.Escape((string)element.Attribute("Target")!)}\" TargetMode=\"{(string?)element.Attribute("TargetMode") ?? "Internal"}\" Type=\"{link.Type}\"/>");
        }
        return CanonicalXml.Of(SignedMarkup.Read(Encoding.UTF8.GetBytes(text.Append("</Relationships>").ToString())));
    }
}
