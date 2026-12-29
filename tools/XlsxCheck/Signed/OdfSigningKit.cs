using System.Globalization;
using System.IO.Compression;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using FreeSlate.Odf;
using FreeSlate.Opc;

namespace XlsxCheck.Signed;

/// <summary>How a file of OpenDocument is signed for a check: as LibreOffice does it, unless said otherwise.</summary>
sealed record OdfSigning
{
    /// <summary>The certificate it is signed with, or the OpenPGP key.</summary>
    public X509Certificate2? Signer { get; init; }
    public OpenPgpMade? Key { get; init; }

    /// <summary>What stands in the file of that key: its public part as LibreOffice 6.4 writes it; and how a signature is made with it.</summary>
    public Func<OpenPgpMade, byte[]> Packet { get; init; } = static key => key.Open;
    public Func<OpenPgpMade, byte[], byte[]> Value { get; init; } = static (key, data) => OpenPgpKit.Sign(key, data);

    /// <summary>What the signature names the key by: LibreOffice puts a zero behind it.</summary>
    public Func<OpenPgpMade, string> Known { get; init; } = static key => key.Name + "\0";

    /// <summary>Certificates that stand beside the signer's in the signature.</summary>
    public X509Certificate2[] Others { get; init; } = [];

    /// <summary>Whether the macros are signed alone.</summary>
    public bool Macros { get; init; }

    /// <summary>sha1, sha256, sha384 or sha512, for the digests and the signature.</summary>
    public string Hash { get; init; } = "sha256";

    /// <summary>The canonical form of the signed information and of the entries that are XML.</summary>
    public string Form { get; init; } = CanonicalXml.Inclusive;

    /// <summary>Which entries are signed of those that have to be, and how their names are written.</summary>
    public Func<string, bool> Signs { get; init; } = static _ => true;
    public Func<string, string> Address { get; init; } = static name => name.Replace("%", "%25", StringComparison.Ordinal).Replace(" ", "%20", StringComparison.Ordinal);

    public string Space { get; init; } = OdfSignatures.Space;

    /// <summary>The time in both places it is said, as LibreOffice writes it: in the computer's own time and to a billionth of a second.</summary>
    public string Time { get; init; } = "2026-03-04T05:06:07.123456789";
    public string? Comment { get; init; }

    /// <summary>The signature line that is signed, and the picture of it.</summary>
    public Guid? Line { get; init; }

    /// <summary>Whether the signature has the properties of XAdES, which name the certificate.</summary>
    public bool Properties { get; init; } = true;

    /// <summary>What happens to the objects before they are signed, and to the signature after it.</summary>
    public Func<string, string>? Before { get; init; }
    public Func<string, string>? After { get; init; }
}

/// <summary>
/// Signs files of OpenDocument for the checks in the form LibreOffice 26.8 gives its signatures, which is another one than the engine's
/// own: the inclusive canonical form everywhere, no version, times in parts of seconds, names of its own for what it adds.
/// </summary>
static class OdfSigningKit
{
    const string Dsig = "http://www.w3.org/2000/09/xmldsig#", More = "http://www.w3.org/2001/04/xmldsig-more#", Enc = "http://www.w3.org/2001/04/xmlenc#";

    /// <summary>The file with one signature more.</summary>
    public static byte[] Sign(byte[] file, OdfSigning how)
    {
        using var package = OdfPackage.Closed(file);
        var entry = how.Macros ? OdfSignatures.OfMacros : OdfSignatures.OfDocument;
        var names = package.Names.Where(n => !n.EndsWith('/') && (how.Macros ? n.StartsWith("Basic/", StringComparison.Ordinal) || n.StartsWith("Dialogs/", StringComparison.Ordinal) || n.StartsWith("Scripts/", StringComparison.Ordinal)
            : n != OdfSignatures.OfDocument)).Where(how.Signs).ToList();
        var had = package.TryRead(entry) is { } bytes ? Encoding.UTF8.GetString(bytes) : $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<document-signatures xmlns=\"{how.Space}\"></document-signatures>";
        var references = string.Concat(names.Select(name =>
        {
            var plain = package.Read(name);
            var xml = !package.IsLocked(name) && (package.TypeOf(name) == "text/xml" || name.StartsWith("META-INF/", StringComparison.Ordinal));
            return $"<Reference URI=\"{SecurityElement.Escape(how.Address(name))}\">{(xml ? $"<Transforms><Transform Algorithm=\"{how.Form}\"/></Transforms>" : "")}{Value(xml ? CanonicalXml.Digest(plain, how.Hash.ToUpperInvariant(), how.Form) : Hashed(plain))}</Reference>";
        }));
        var id = "ID_" + Guid.NewGuid().ToString("N");
        return Change(file, (entry, _ => Encoding.UTF8.GetBytes(had.Insert(had.LastIndexOf("</", StringComparison.Ordinal), Signature()))));

        string Digested(byte[] data) => Value(Hashed(data));

        string Value(byte[] digest) => $"<DigestMethod Algorithm=\"{(how.Hash == "sha1" ? Dsig : how.Hash == "sha384" ? More : Enc)}{how.Hash}\"/><DigestValue>{Convert.ToBase64String(digest)}</DigestValue>";

        byte[] Hashed(byte[] data) => how.Hash switch { "sha1" => SHA1.HashData(data), "sha384" => SHA384.HashData(data), "sha512" => SHA512.HashData(data), _ => SHA256.HashData(data) };

        string Signature()
        {
            static string Known(string text) => Convert.ToBase64String(Encoding.ASCII.GetBytes(text));
            string Data(X509Certificate2 certificate, bool named) => "<X509Data>"
                + (named ? $"<X509IssuerSerial><X509IssuerName>{SecurityElement.Escape(certificate.IssuerName.Name)}</X509IssuerName><X509SerialNumber>{Number(certificate)}</X509SerialNumber></X509IssuerSerial>" : "")
                + $"<X509Certificate>{Convert.ToBase64String(certificate.RawData)}</X509Certificate></X509Data>";
            static string Number(X509Certificate2 certificate) => new System.Numerics.BigInteger(certificate.SerialNumberBytes.Span, true, true).ToString(CultureInfo.InvariantCulture);
            var objects = new StringBuilder($"<Object><SignatureProperties><SignatureProperty Id=\"ID_date\" Target=\"#{id}\"><dc:date xmlns:dc=\"http://purl.org/dc/elements/1.1/\">{how.Time}</dc:date></SignatureProperty>");
            if (how.Comment != null)
                objects.Append($"<SignatureProperty Id=\"ID_comment\" Target=\"#{id}\"><dc:description xmlns:dc=\"http://purl.org/dc/elements/1.1/\">{SecurityElement.Escape(how.Comment)}</dc:description></SignatureProperty>");
            objects.Append("</SignatureProperties></Object>");
            if (how.Line is { } line)
            {
                objects.Append($"<Object Id=\"ID_line\"><loext:SignatureLine xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\"><loext:SignatureLineId>{line.ToString("B").ToUpperInvariant()}</loext:SignatureLineId>"
                    + $"<loext:SignatureLineValidImage>{Convert.ToBase64String("<svg/>"u8)}</loext:SignatureLineValidImage><loext:SignatureLineInvalidImage>AAAA</loext:SignatureLineInvalidImage></loext:SignatureLine></Object>");
            }
            if (how.Properties)
            {
                objects.Append($"<Object xmlns:xd=\"http://uri.etsi.org/01903/v1.3.2#\"><xd:QualifyingProperties Target=\"#{id}\"><xd:SignedProperties Id=\"idSignedProperties_{id}\"><xd:SignedSignatureProperties><xd:SigningTime>{how.Time}</xd:SigningTime>"
                    + $"<xd:SigningCertificate><xd:Cert><xd:CertDigest>{(how.Key is { } known ? $"<DigestMethod Algorithm=\"{Enc}sha256\"/><DigestValue>{Known(how.Known(known))}</DigestValue>" : Digested(how.Signer!.RawData))}</xd:CertDigest>"
                    + $"<xd:IssuerSerial><X509IssuerName>{SecurityElement.Escape(how.Signer?.IssuerName.Name)}</X509IssuerName><X509SerialNumber>{(how.Signer != null ? Number(how.Signer) : "")}</X509SerialNumber></xd:IssuerSerial></xd:Cert></xd:SigningCertificate>"
                    + "<xd:SignaturePolicyIdentifier><xd:SignaturePolicyImplied/></xd:SignaturePolicyIdentifier></xd:SignedSignatureProperties></xd:SignedProperties></xd:QualifyingProperties></Object>");
            }
            var content = how.Before?.Invoke(objects.ToString()) ?? objects.ToString();

            // What the signature signs of itself is digested as it stands in the entry.
            SignedElement In(string signature) => SignedMarkup.Read(Encoding.UTF8.GetBytes(had.Insert(had.LastIndexOf("</", StringComparison.Ordinal), signature))).Root.All().Last(e => e.Name == "Signature");
            var shell = In($"<Signature xmlns=\"{Dsig}\" Id=\"{id}\">{content}</Signature>");
            var info = new StringBuilder($"<SignedInfo><CanonicalizationMethod Algorithm=\"{how.Form}\"/><SignatureMethod Algorithm=\"{(how.Hash == "sha1" && Method() == "rsa" ? Dsig : More)}{Method()}-{how.Hash}\"/>{references}");
            foreach (var name in new[] { "ID_date", "ID_comment", "ID_line", "idSignedProperties_" + id })
            {
                if (shell.All().FirstOrDefault(e => e["Id"] == name) is { } element)
                {
                    info.Append($"<Reference URI=\"#{name}\"{(name[0] == 'i' ? " Type=\"http://uri.etsi.org/01903#SignedProperties\"" : "")}>{(name[0] == 'i' ? $"<Transforms><Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>" : "")}"
                        + Digested(CanonicalXml.Of(element)) + "</Reference>");
                }
            }
            info.Append("</SignedInfo>");
            var bytesToSign = CanonicalXml.Of(In($"<Signature xmlns=\"{Dsig}\" Id=\"{id}\">{info}</Signature>").Child("SignedInfo")!, how.Form);
            var hash = new HashAlgorithmName(how.Hash.ToUpperInvariant());
            using var rsa = how.Signer?.GetRSAPrivateKey();
            using var curve = how.Signer?.GetECDsaPrivateKey();
            var value = how.Key != null ? how.Value(how.Key, bytesToSign) : rsa != null ? rsa.SignData(bytesToSign, hash, RSASignaturePadding.Pkcs1) : curve!.SignData(bytesToSign, hash);
            var own = how.Key is { } key ? $"<PGPData xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\"><PGPKeyID>{Known(how.Known(key))}</PGPKeyID><PGPKeyPacket>{Convert.ToBase64String(how.Packet(key))}</PGPKeyPacket><loext:PGPOwner>{SecurityElement.Escape(key.How.Name)}</loext:PGPOwner></PGPData>"
                : Data(how.Signer!, true);
            var whole = $"<Signature xmlns=\"{Dsig}\" Id=\"{id}\">{info}<SignatureValue>{Convert.ToBase64String(value)}</SignatureValue><KeyInfo>{own}{string.Concat(how.Others.Select(o => Data(o, false)))}</KeyInfo>{content}</Signature>";
            return how.After?.Invoke(whole) ?? whole;
        }

        // LibreOffice names RSA with every OpenPGP key.
        string Method() => how.Key != null || how.Signer!.GetRSAPublicKey() != null ? "rsa" : "ecdsa";
    }

    /// <summary>The archive with entries changed: given its bytes (null where there is none), an entry gets others, null for none. What is new comes last.</summary>
    public static byte[] Change(byte[] file, params (string Entry, Func<byte[]?, byte[]?> Change)[] changes)
    {
        using var source = new ZipArchive(new MemoryStream(file));
        using var buffer = new MemoryStream();
        using (var target = new ZipArchive(buffer, ZipArchiveMode.Create, true))
        {
            foreach (var entry in source.Entries)
            {
                using var from = entry.Open();
                using var bytes = new MemoryStream();
                from.CopyTo(bytes);
                Put(entry.FullName, changes.Aggregate((byte[]?)bytes.ToArray(), (b, c) => c.Entry == entry.FullName ? c.Change(b) : b));
            }
            foreach (var (name, change) in changes.Where(c => source.GetEntry(c.Entry) == null))
                Put(name, change(null));

            void Put(string name, byte[]? bytes)
            {
                if (bytes == null)
                    return;
                using var to = target.CreateEntry(name, name == "mimetype" ? CompressionLevel.NoCompression : CompressionLevel.Optimal).Open();
                to.Write(bytes);
            }
        }
        return buffer.ToArray();
    }

    /// <summary>A change of an entry's text, which has to be one.</summary>
    public static (string, Func<byte[]?, byte[]?>) Text(string entry, string from, string to) => (entry, bytes =>
    {
        var text = Encoding.UTF8.GetString(bytes!);
        return text.Contains(from, StringComparison.Ordinal) ? Encoding.UTF8.GetBytes(text.Replace(from, to, StringComparison.Ordinal)) : throw new InvalidOperationException($"{entry} has no {from}.");
    });
}
