using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace FreeSlate.Opc;

/// <summary>
/// The digital signatures of an Office file (ISO/IEC 29500-2, digital signatures; [MS-OFFCRYPTO] 2.5; W3C XML Signature;
/// ETSI XAdES): what they say, whether they hold, and how a file that is saved changed loses them. A signature is XML
/// that signs objects of its own; one of them lists the parts of the file with their content types and digests, of the
/// relationships those that count, another tells what the signer wrote.
/// </summary>
static partial class PackageSignatures
{
    const string Dsig = "http://www.w3.org/2000/09/xmldsig#";
    const string Digital = "http://schemas.openxmlformats.org/package/2006/digital-signature";
    const string Office = "http://schemas.microsoft.com/office/2006/digsig";
    const string RelationshipTransform = "http://schemas.openxmlformats.org/package/2006/RelationshipTransform";
    const string Links = "http://schemas.openxmlformats.org/package/2006/relationships";
    const string Origin = Links + "/digital-signature/origin", Signature = Links + "/digital-signature/signature", Certificates = Links + "/digital-signature/certificate";

    /// <summary>The largest signature read, how many of them and how many references: more no program writes, and reading them would take a file's reader hostage.</summary>
    const int Largest = 32 << 20, Most = 100, References = 100_000;

    /// <summary>The parts of the signatures the package had when it was opened, in the order of their relationships.</summary>
    static List<string> Parts(OpcPackage opened)
    {
        var parts = new List<string>();
        foreach (var origin in opened.Relationships("/").Where(r => r.Type == Origin && !r.External))
        {
            foreach (var signature in opened.Relationships(origin.Target))
            {
                if (signature.Type == Signature && !signature.External && opened.Exists(signature.Target) && !parts.Contains(signature.Target, StringComparer.OrdinalIgnoreCase) && parts.Count < Most)
                    parts.Add(signature.Target);
            }
        }
        return parts;
    }

    /// <summary>Whether the package had signatures when it was opened.</summary>
    public static bool Any(OpcPackage package)
    {
        // Most files have none: the package's own relationships say so.
        if (!package.OriginalRelationships("/").Any(r => r.Type == Origin))
            return false;
        return Parts(package.Opened()).Count > 0;
    }

    /// <summary>
    /// The parts a package is saved with (see <see cref="OpcPackage.Save"/>), without its signatures where the file will say
    /// something else than the one that was opened: they would not hold.
    /// </summary>
    public static Dictionary<string, byte[]?>? Settled(OpcPackage package, Dictionary<string, byte[]?>? parts = null)
    {
        if (!Any(package) || Unchanged(package, parts))
            return parts;
        parts ??= new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        Remove(package, parts);
        return parts;
    }

    /// <summary>Whether a file saved with these parts has every part as the one that was opened.</summary>
    static bool Unchanged(OpcPackage package, Dictionary<string, byte[]?>? parts)
    {
        var changes = package.Changes;
        return changes.Removed.All(name => parts != null && parts.TryGetValue(name, out var bytes) && Same(name, bytes))
            && changes.Replaced.All(r => parts != null && parts.ContainsKey(r.Key) || Same(r.Key, r.Value)) && (parts == null || parts.All(p => Same(p.Key, p.Value)));

        bool Same(string name, byte[]? bytes) => bytes.AsSpan().SequenceEqual(package.Original(name)) && bytes == null == !package.Had(name);
    }

    /// <summary>
    /// Takes the signatures off a copy of the package that is saved: the parts with their relationships and their content
    /// types, as Excel leaves them out of every file it saves.
    /// </summary>
    static void Remove(OpcPackage package, Dictionary<string, byte[]?> parts)
    {
        foreach (var origin in package.Relationships("/").Where(r => r.Type == Origin && !r.External).ToList())
        {
            foreach (var signature in package.Relationships(origin.Target).ToList())
            {
                if (signature.External)
                    continue;
                foreach (var certificate in package.Relationships(signature.Target).Where(r => !r.External).ToList())
                    Xlsx.PackageParts.Remove(package, parts, signature.Target, certificate);
                if (package.Exists(OpcPackage.RelationshipsPart(signature.Target)))
                    parts[OpcPackage.RelationshipsPart(signature.Target)] = null;
                Xlsx.PackageParts.Remove(package, parts, origin.Target, signature);
            }
            if (package.Exists(OpcPackage.RelationshipsPart(origin.Target)))
                parts[OpcPackage.RelationshipsPart(origin.Target)] = null;
            Xlsx.PackageParts.Remove(package, parts, "/", origin);
        }
    }

    /// <summary>
    /// The signature lines a part draws: the element signatureline of a VML drawing (ECMA-376 Part 4, 19.2.2.30), or
    /// signatureLine of a DrawingML one ([MS-ODRAWXML] 2.12.1.4), which say the same. Old drawings are not always XML,
    /// and are read as text.
    /// </summary>
    public static IEnumerable<SignatureLine> Lines(OpcPackage package, string part)
    {
        foreach (Match element in LineElement().Matches(Encoding.UTF8.GetString(package.ReadBytes(part))))
        {
            var said = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (Match attribute in LineAttribute().Matches(element.Value))
                said[attribute.Groups[1].Value] = WebUtility.HtmlDecode(attribute.Groups[2].Value);
            if (!Set("issignatureline", false) || !Guid.TryParse(said.GetValueOrDefault("id"), out var id))
                continue;
            yield return new SignatureLine
            {
                Id = id, Part = part, Signer = Filled("suggestedsigner"), Title = Filled("suggestedsigner2"), Address = Filled("suggestedsigneremail"), Instructions = Filled("signinginstructions"),
                AllowsComments = Set("allowcomments", false), ShowsDate = Set("showsigndate", true),
            };

            bool Set(string name, bool otherwise) => said.TryGetValue(name, out var value) ? value is "t" or "true" or "1" : otherwise;

            string? Filled(string name) => said.GetValueOrDefault(name) is { Length: > 0 } value ? value : null;
        }
    }

    [GeneratedRegex("<(?:[\\w.-]+:)?signatureline\\b[^<>]*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex LineElement();

    [GeneratedRegex("(?<![\\w.-])(?:[\\w.-]+:)?([\\w.-]+)\\s*=\\s*\"([^\"]*)\"", RegexOptions.CultureInvariant)]
    private static partial Regex LineAttribute();

    /// <summary>What the signatures of the package say, as it was when it was opened.</summary>
    public static IReadOnlyList<PackageSignature> Read(OpcPackage package, SignatureTrust? trust)
    {
        var opened = package.Opened();
        var digests = new Dictionary<(string, string, string), byte[]>();
        return Parts(opened).ConvertAll(part => new Reader(opened, part, trust ?? new SignatureTrust(), digests).Judge());
    }

    /// <summary>Reads one signature.</summary>
    sealed class Reader(OpcPackage package, string part, SignatureTrust trust, Dictionary<(string Part, string How, string Hash), byte[]> digests)
    {
        readonly List<string> changed = [], unknown = [], signed = [];
        readonly Dictionary<string, SignedElement?> named = new(StringComparer.Ordinal);

        /// <summary>The objects of the signature it signs itself: only what they say was said by the signer.</summary>
        readonly List<SignedElement> objects = [];
        int references;

        /// <summary>The relationships that are signed, by the part that holds them.</summary>
        readonly Dictionary<string, Func<Relationship, bool>> links = new(StringComparer.OrdinalIgnoreCase);

        public PackageSignature Judge()
        {
            SignedElement root;
            try
            {
                var bytes = package.ReadBytes(part);
                if (bytes.Length > Largest)
                    throw new InvalidDataException("The signature is larger than signatures are.");
                root = SignedMarkup.Read(bytes).Root;
                if (root.Name != "Signature" || root.Space != Dsig)
                    throw new InvalidDataException("The part is no signature.");
            }
            catch (InvalidDataException e)
            {
                return new PackageSignature { State = SignatureState.Unreadable, Part = part, Findings = [e.Message] };
            }
            foreach (var element in root.All())
            {
                // An object two elements claim to be could be one for the judge and the other for the reader.
                if (element["Id"] is { } id && !named.TryAdd(id, element))
                    named[id] = null;
            }
            var certificate = Signer(root, out var others);
            Info(root, certificate);
            var state = unknown.Count > 0 ? SignatureState.Unreadable : changed.Count > 0 ? SignatureState.Changed : SignatureState.Valid;
            var findings = new List<string>([.. unknown, .. changed]);
            if (state == SignatureState.Valid)
                state = Vouched(certificate!, others, findings);
            return Told(certificate, state, findings);
        }

        /// <summary>The certificate whose key made the signature, and the others that came with it.</summary>
        SignerCertificate? Signer(SignedElement root, out List<SignerCertificate> others)
        {
            var all = new List<SignerCertificate>();
            foreach (var data in root.Children("KeyInfo").SelectMany(k => k.Children("X509Data")).SelectMany(d => d.Children("X509Certificate")))
                Take(data.Text);
            var own = all.Count;
            // A package may keep the certificate in a part of its own.
            foreach (var link in package.Relationships(part).Where(r => r.Type == Certificates && !r.External && package.Exists(r.Target)).Take(10))
                Add(package.ReadBytes(link.Target));
            own = own == 0 ? all.Count : own;
            foreach (var value in root.All().Where(e => e.Name == "EncapsulatedX509Certificate").Take(50))
                Take(value.Text);
            others = all;
            // The signer's is the one the signature names by its digest where there are several.
            if (own == 0)
                return null;
            var named = root.All().FirstOrDefault(e => e.Name is "SigningCertificate" or "SigningCertificateV2")?.Elements.FirstOrDefault()?.Elements.FirstOrDefault(e => e.Name == "CertDigest");
            if (named?.Child("DigestMethod", Dsig)?["Algorithm"] is { } method && Hash(method) is { } hash && Bytes(named.Child("DigestValue", Dsig)?.Text) is { } digest
                && all.Take(own).FirstOrDefault(c => SignerCertificate.Hash(hash, c.Bytes.ToArray()).AsSpan().SequenceEqual(digest)) is { } meant)
                return meant;
            return all[0];

            void Take(string text)
            {
                if (Bytes(text) is { } bytes)
                    Add(bytes);
            }

            void Add(byte[] bytes)
            {
                try { all.Add(new SignerCertificate(bytes)); }
                catch (InvalidDataException) { }
            }
        }

        /// <summary>The signed information: that the signer's key signed it, and that all it names is as it says.</summary>
        void Info(SignedElement root, SignerCertificate? certificate)
        {
            if (root.Child("SignedInfo") is not { } info || Bytes(root.Child("SignatureValue")?.Text) is not { } value)
            {
                unknown.Add("The signature signs nothing.");
                return;
            }
            var form = info.Child("CanonicalizationMethod");
            var method = info.Child("SignatureMethod")?["Algorithm"];
            if (certificate == null)
                unknown.Add("The signature has no certificate.");
            else if (!CanonicalXml.Knows(form?["Algorithm"]) || Method(method) is not var (family, hash))
                unknown.Add("The signature is made in a way that is not known.");
            else if ((family == "rsa" ? !certificate.IsRsa : !certificate.IsCurve) || !certificate.Verifies(hash, CanonicalXml.Of(info, form!["Algorithm"]!, Listed(form)), value))
                changed.Add("The signature was not made with the certificate it has, or it was changed.");
            foreach (var reference in info.Children("Reference"))
            {
                if (Check(reference) is { } element)
                    objects.Add(element);
            }
            // Of the parts only what a signed object lists is signed.
            foreach (var manifest in objects.SelectMany(o => o.All()).Where(e => e.Name == "Manifest" && e.Space == Dsig).Distinct().ToList())
            {
                foreach (var reference in manifest.Children("Reference"))
                    Check(reference);
            }
            Coverage();
            if (package.Ambiguous)
                changed.Add("The file has two parts of one name: another program may read the other one.");
        }

        /// <summary>Holds what a reference names against its digest; the element, where it names one of the signature.</summary>
        SignedElement? Check(SignedElement reference)
        {
            if (++references > References)
            {
                if (references == References + 1)
                    unknown.Add("The signature names more parts than files have.");
                return null;
            }
            var uri = reference["URI"];
            if (uri == null || Hash(reference.Child("DigestMethod")?["Algorithm"]) is not { } hash || Bytes(reference.Child("DigestValue")?.Text) is not { } digest)
            {
                unknown.Add($"What the signature says of {uri ?? "a part"} is not known.");
                return null;
            }
            var transforms = reference.Child("Transforms")?.Children("Transform").ToList() ?? [];
            if (uri.StartsWith('#'))
            {
                if (named.GetValueOrDefault(uri[1..]) is not { } element)
                {
                    changed.Add($"The signature has no object {uri[1..]}, or more than one.");
                    return null;
                }
                if (transforms.Count > 1 || transforms.Exists(t => !CanonicalXml.Knows(t["Algorithm"])))
                {
                    unknown.Add($"The object {uri[1..]} is signed in a way that is not known.");
                    return null;
                }
                var bytes = transforms.Count == 0 ? CanonicalXml.Of(element) : CanonicalXml.Of(element, transforms[0]["Algorithm"]!, Listed(transforms[0]));
                if (!SignerCertificate.Hash(hash, bytes).AsSpan().SequenceEqual(digest))
                    changed.Add($"The object {uri[1..]} of the signature was changed.");
                return element;
            }

            var query = uri.IndexOf('?', StringComparison.Ordinal);
            var name = Uri.UnescapeDataString(query < 0 ? uri : uri[..query]);
            if (!name.StartsWith('/'))
            {
                unknown.Add($"The signature signs {uri}, which is no part of the file.");
                return null;
            }
            signed.Add(name);
            if (!package.Exists(name))
            {
                changed.Add($"{name} was signed and is gone.");
                return null;
            }
            if (query >= 0 && uri[(query + 1)..] is var asked && asked.StartsWith("ContentType=", StringComparison.Ordinal)
                && !string.Equals(Uri.UnescapeDataString(asked["ContentType=".Length..]), package.ContentType(name), StringComparison.OrdinalIgnoreCase))
            {
                changed.Add($"{name} is of another kind than when it was signed.");
                return null;
            }
            // Entries of the archive that are no parts, folders for one, cannot be signed (questions/signatures.tsv, folders).
            if (package.ContentType(name).Length == 0)
            {
                changed.Add($"{name} was signed and is no part of the file.");
                return null;
            }
            if (transforms.Find(t => t["Algorithm"] == RelationshipTransform) is { } selected)
            {
                var (ids, types) = Named(selected);
                links[name] = link => ids.Contains(link.Id) || types.Contains(link.Type);
            }
            else if (name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                links[name] = _ => true;
            var how = string.Join('\n', transforms.Select(t => t["Algorithm"] + string.Concat(t.Elements.Select(e => $"\t{e["SourceId"]}\t{e["SourceType"]}\t{e["PrefixList"]}"))));
            if (!digests.TryGetValue((name, how, hash), out var found))
            {
                if (Transformed(name, transforms) is not { } bytes)
                {
                    unknown.Add($"{name} is signed in a way that is not known.");
                    return null;
                }
                digests[(name, how, hash)] = found = SignerCertificate.Hash(hash, bytes);
            }
            if (!found.AsSpan().SequenceEqual(digest))
                changed.Add($"{name} was changed.");
            return null;
        }

        /// <summary>The bytes of a part that are digested: itself, of relationships those the signature names, or its canonical form. Null for a way that is not known.</summary>
        byte[]? Transformed(string name, List<SignedElement> transforms)
        {
            var bytes = package.ReadBytes(name);
            if (transforms.Count == 0)
                return bytes;
            try
            {
                SignedMarkup? markup = null;
                foreach (var transform in transforms)
                {
                    if (transform["Algorithm"] == RelationshipTransform)
                        markup = Selected(markup ?? SignedMarkup.Read(bytes), transform);
                    else if (CanonicalXml.Knows(transform["Algorithm"]))
                    {
                        bytes = CanonicalXml.Of(markup ?? SignedMarkup.Read(bytes), transform["Algorithm"]!, Listed(transform));
                        markup = null;
                    }
                    else
                        return null;
                }
                return markup == null ? bytes : CanonicalXml.Of(markup);
            }
            catch (InvalidDataException)
            {
                return [];
            }
        }

        /// <summary>
        /// The relationships a signature names, by their names or their types, in the order of their names; each says where its
        /// target is even where that is the package. Everything else of the part does not count: it may be changed.
        /// </summary>
        static SignedMarkup Selected(SignedMarkup part, SignedElement transform)
        {
            var (ids, types) = Named(transform);
            var text = new StringBuilder($"<Relationships xmlns=\"{Links}\">");
            foreach (var link in part.Root.Children("Relationship", Links).Where(r => ids.Contains(r["Id"]) || types.Contains(r["Type"])).OrderBy(r => r["Id"], StringComparer.Ordinal))
            {
                text.Append("<Relationship");
                foreach (var (_, name, space, value) in link.Attributes)
                {
                    if (space.Length == 0)
                        text.Append(' ').Append(name).Append("=\"").Append(System.Security.SecurityElement.Escape(value)!.Replace("\t", "&#9;", StringComparison.Ordinal).Replace("\n", "&#10;", StringComparison.Ordinal).Replace("\r", "&#13;", StringComparison.Ordinal)).Append('"');
                }
                if (link["TargetMode"] == null)
                    text.Append(" TargetMode=\"Internal\"");
                text.Append("/>");
            }
            return SignedMarkup.Read(Encoding.UTF8.GetBytes(text.Append("</Relationships>").ToString()));
        }

        static (HashSet<string?> Ids, HashSet<string?> Types) Named(SignedElement transform) =>
            (transform.Children("RelationshipReference", Digital).Select(r => r["SourceId"]).ToHashSet(StringComparer.Ordinal),
                transform.Children("RelationshipsGroupReference", Digital).Select(r => r["SourceType"]).ToHashSet(StringComparer.Ordinal));

        /// <summary>
        /// Whether all is signed that Excel wants signed (questions/signatures.tsv and signatures-links.tsv): from the package on
        /// every relationship of a kind Office knows, with the part it leads to. The properties of the document and its picture
        /// may stay unsigned, and so may data of its own (customXml), the history of a shared workbook and what Office does not
        /// know.
        /// </summary>
        void Coverage()
        {
            var parts = signed.ToHashSet(StringComparer.OrdinalIgnoreCase);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var waiting = new Queue<string>(["/"]);
            while (waiting.TryDequeue(out var source))
            {
                foreach (var link in package.Relationships(source))
                {
                    if (!Needed(link))
                        continue;
                    if (!links.TryGetValue(OpcPackage.RelationshipsPart(source), out var named) || !named(link))
                        changed.Add($"The relationship {link.Id} of {source} is not signed.");
                    if (link.External || !seen.Add(link.Target))
                        continue;
                    if (!parts.Contains(link.Target))
                        changed.Add($"{link.Target} is not signed.");
                    if (package.Exists(link.Target))
                        waiting.Enqueue(link.Target);
                }
            }
        }

        static bool Needed(Relationship link)
        {
            foreach (var standard in (ReadOnlySpan<string>)["http://schemas.openxmlformats.org/officeDocument/2006/relationships/", "http://purl.oclc.org/ooxml/officeDocument/relationships/"])
            {
                if (link.Type.StartsWith(standard, StringComparison.Ordinal))
                    return Kinds.Contains(link.Type[standard.Length..]);
            }
            return link.Type.StartsWith("http://schemas.microsoft.com/office/", StringComparison.Ordinal);
        }

        /// <summary>
        /// The kinds of relationships of ECMA-376 Part 1 (11.3, 12.3, 13.3, 14.2 and 15.2) and of Office beside it, without those
        /// that may stay unsigned. One of the standard's namespace that nobody defined may be added to a signed workbook (measured:
        /// officeDocument/2006/relationships/somethingElse); of Microsoft's own every one counts, those of later versions too.
        /// </summary>
        static readonly HashSet<string> Kinds =
        [
            "aFChunk", "attachedTemplate", "audio", "calcChain", "chart", "chartUserShapes", "chartsheet", "commentAuthors", "comments", "connections",
            "control", "ctrlProp", "customProperty", "customXmlProps", "diagramColors", "diagramData", "diagramLayout", "diagramQuickStyle", "dialogsheet",
            "drawing", "endnotes", "externalLink", "externalLinkPath", "font", "fontTable", "footer", "footnotes", "frame", "glossaryDocument", "handoutMaster",
            "header", "htmlPubSaveAs", "hyperlink", "image", "mailMergeHeaderSource", "mailMergeRecipientData", "mailMergeSource", "notesMaster", "notesSlide",
            "numbering", "officeDocument", "oleObject", "package", "pivotCacheDefinition", "pivotCacheRecords", "pivotTable", "powerPivotData", "presProps",
            "printerSettings", "queryTable", "recipientData", "revisionLog", "settings", "sharedStrings", "sheetMetadata", "slide", "slideLayout", "slideMaster",
            "slideUpdateInfo", "slideUpdateUrl", "styles", "subDocument", "table", "tableSingleCells", "tableStyles", "tags", "theme", "themeOverride", "transform",
            "video", "viewProps", "vmlDrawing", "volatileDependencies", "webSettings", "worksheet", "xmlMaps",
        ];

        /// <summary>
        /// What is to be said of the signer: the certificate has to be good at the time, and one the host trusts has to have given
        /// it, itself or through others that it gave theirs.
        /// </summary>
        SignatureState Vouched(SignerCertificate signer, List<SignerCertificate> others, List<string> findings)
        {
            var time = trust.Time ?? DateTimeOffset.UtcNow;
            if (!signer.Covers(time))
            {
                var end = time < signer.NotBefore ? signer.NotBefore : signer.NotAfter;
                findings.Add($"The certificate {(time < signer.NotBefore ? "is not good before" : "was good until")} {end.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)}.");
                return SignatureState.Expired;
            }
            // A key for something else says nothing about who agreed (RFC 5280, 4.2.1.3: digitalSignature or nonRepudiation). What
            // Excel makes of one that a trusted authority gave could not be measured.
            if (signer.Usage is { } usage && (usage & 0xC0) == 0)
            {
                findings.Add("The certificate is not meant for signing.");
                return SignatureState.Untrusted;
            }
            var issuers = trust.Roots.Concat(trust.Others).Concat(others).ToList();
            var waiting = new Stack<(SignerCertificate Certificate, int Between)>();
            var seen = new HashSet<SignerCertificate>();
            var tried = 0;
            waiting.Push((signer, 0));
            while (!signer.Unknown && waiting.TryPop(out var at))
            {
                if (trust.Roots.Any(r => r.Same(at.Certificate)))
                    return SignatureState.Valid;
                foreach (var issuer in issuers)
                {
                    // A file could bring certificates enough to keep a machine busy.
                    if (at.Between > 8 || tried > 200 || seen.Contains(issuer) || !issuer.Names(at.Certificate) || issuer.Unknown || !issuer.Covers(time))
                        continue;
                    tried++;
                    if (!issuer.Gave(at.Certificate, at.Between))
                        continue;
                    seen.Add(issuer);
                    waiting.Push((issuer, at.Between + 1));
                }
            }
            findings.Add("Nobody who is trusted gave the certificate.");
            return SignatureState.Untrusted;
        }

        /// <summary>What the signed objects tell of the signing.</summary>
        PackageSignature Told(SignerCertificate? certificate, SignatureState state, List<string> findings)
        {
            var said = objects.SelectMany(o => o.All()).ToList();
            var time = Said("SigningTime") ?? said.FirstOrDefault(e => e.Name == "SignatureTime" && e.Space == Digital)?.Child("Value")?.Text;
            var commitment = Said("CommitmentTypeId") is null ? null : said.First(e => e.Name == "CommitmentTypeId");
            var identifier = commitment?.Child("Identifier")?.Text.Trim();
            var place = said.FirstOrDefault(e => e.Name is "SignatureProductionPlace" or "SignatureProductionPlaceV2");
            return new PackageSignature
            {
                State = state, Part = part, Findings = findings, Certificate = certificate, SignedParts = signed,
                Time = DateTimeOffset.TryParse(time, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var when) ? when : null,
                Comment = Known("SignatureComments"), Text = Known("SignatureText"), Picture = Bytes(Known("SignatureImage")) ?? [],
                Line = Guid.TryParse(Known("SetupID"), out var line) ? line : null,
                Commitment = identifier == null ? SignatureCommitment.None : identifier[(identifier.LastIndexOf('#') + 1)..] switch
                {
                    "ProofOfOrigin" => SignatureCommitment.CreatedAndApproved, "ProofOfApproval" => SignatureCommitment.Approved, "ProofOfCreation" => SignatureCommitment.Created,
                    _ => SignatureCommitment.Other,
                },
                CommitmentText = Filled(commitment?.Child("Description")?.Text) ?? identifier,
                Role = Filled(Said("ClaimedRole")),
                Place = Filled(string.Join(", ", place?.Elements.Select(e => e.Text.Trim()).Where(t => t.Length > 0) ?? [])),
            };

            // The elements of XAdES have the namespace of its version, those of Office its own.
            string? Said(string name) => said.FirstOrDefault(e => e.Name == name && e.Space.StartsWith("http://uri.etsi.org/", StringComparison.Ordinal))?.Text;

            string? Known(string name) => Filled(said.FirstOrDefault(e => e.Name == name && e.Space == Office)?.Text);

            static string? Filled(string? text) => string.IsNullOrWhiteSpace(text) ? null : text;
        }

        static IReadOnlyList<string>? Listed(SignedElement? form) =>
            form?.Elements.FirstOrDefault(e => e.Name == "InclusiveNamespaces")?["PrefixList"] is { } list ? [.. list.Split(' ', 65, StringSplitOptions.RemoveEmptyEntries).Take(64).Select(p => p == "#default" ? "" : p)] : null;
    }

    /// <summary>The name of a digest its address stands for; null for one that is not known.</summary>
    static string? Hash(string? method) => method switch
    {
        Dsig + "sha1" => "SHA1",
        "http://www.w3.org/2001/04/xmlenc#sha256" => "SHA256",
        "http://www.w3.org/2001/04/xmldsig-more#sha384" => "SHA384",
        "http://www.w3.org/2001/04/xmlenc#sha512" => "SHA512",
        _ => null,
    };

    /// <summary>The kind of key and the digest a signature's method stands for.</summary>
    static (string Family, string Hash)? Method(string? method) => method switch
    {
        Dsig + "rsa-sha1" => ("rsa", "SHA1"),
        "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256" => ("rsa", "SHA256"),
        "http://www.w3.org/2001/04/xmldsig-more#rsa-sha384" => ("rsa", "SHA384"),
        "http://www.w3.org/2001/04/xmldsig-more#rsa-sha512" => ("rsa", "SHA512"),
        "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha1" => ("ecdsa", "SHA1"),
        "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256" => ("ecdsa", "SHA256"),
        "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha384" => ("ecdsa", "SHA384"),
        "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha512" => ("ecdsa", "SHA512"),
        _ => null,
    };

    static byte[]? Bytes(string? text)
    {
        if (text == null)
            return null;
        try { return Convert.FromBase64String(text); }
        catch (FormatException) { return null; }
    }
}
