using System.Globalization;
using System.Net;
using System.Numerics;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace FreeSlate.Opc;

/// <summary>
/// The digital signatures of an Office file (ISO/IEC 29500-2, digital signatures; [MS-OFFCRYPTO] 2.5; W3C XML Signature;
/// ETSI XAdES): what they say, whether they hold, and how a file that is saved changed loses them. A signature is XML
/// that signs objects of its own; one of them lists the parts of the file with their content types and digests, of the
/// relationships those that count, another tells what the signer wrote.
/// </summary>
static partial class PackageSignatures
{
    const string Digital = "http://schemas.openxmlformats.org/package/2006/digital-signature";
    const string Office = "http://schemas.microsoft.com/office/2006/digsig";
    internal const string RelationshipTransform = "http://schemas.openxmlformats.org/package/2006/RelationshipTransform";
    const string Links = "http://schemas.openxmlformats.org/package/2006/relationships";
    internal const string Origin = Links + "/digital-signature/origin", Signature = Links + "/digital-signature/signature";

    /// <summary>What the content types of the parts of signatures begin with.</summary>
    internal const string Kinds = "application/vnd.openxmlformats-package.digital-signature-";

    /// <summary>
    /// The parts of the signatures the package had when it was opened, in the order of their relationships, as far as Office sees them: to
    /// Word, Excel and PowerPoint a file has none that says of two parts that the signatures begin there, or of one it does not have, and
    /// none whose list of them is damaged. Word and Excel want the parts to have the content types of signatures as well, PowerPoint takes
    /// them without (all measured). What is damaged of a signature itself does not hide it.
    /// </summary>
    static List<string> Parts(OpcPackage opened)
    {
        var parts = new List<string>();
        if (opened.Relationships("/").Where(r => r.Type == Origin && !r.External).ToList() is not [{ Target: var origin }] || !opened.Exists(origin))
            return parts;
        var main = opened.FirstRelationship("/", "officeDocument") is { External: false, Target: var target } && opened.Exists(target) ? opened.ContentType(target) : "";
        var lenient = main.Contains("presentationml", StringComparison.OrdinalIgnoreCase) || main.Contains("ms-powerpoint", StringComparison.OrdinalIgnoreCase);
        if (!Is(origin, "origin"))
            return parts;
        foreach (var signature in Named(opened, origin))
        {
            if (signature.Type == Signature && !signature.External && opened.Exists(signature.Target) && Is(signature.Target, "xmlsignature+xml")
                && !parts.Contains(signature.Target, StringComparer.OrdinalIgnoreCase) && parts.Count < SignatureReader.Most)
                parts.Add(signature.Target);
        }
        return parts;

        bool Is(string part, string kind) => lenient || opened.ContentType(part).Equals(Kinds + kind, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The relationships of a part; none where they are damaged.</summary>
    static IReadOnlyList<Relationship> Named(OpcPackage package, string part)
    {
        try
        {
            return package.Relationships(part);
        }
        catch (XmlException)
        {
            return [];
        }
    }

    /// <summary>
    /// Whether the file had signatures when it was opened, which it loses when it is changed: a file of OpenDocument one of the
    /// document, not of its macros alone.
    /// </summary>
    public static bool Any(OpcPackage package) => package.Signed?.Document ?? Own(package);

    /// <summary>Whether the package itself had signatures when it was opened.</summary>
    static bool Own(OpcPackage package) => Traces(package) && Parts(package.Opened()).Count > 0;

    /// <summary>Whether the package says that signatures begin somewhere, be there any or not. Most do not.</summary>
    static bool Traces(OpcPackage package) => package.OriginalRelationships("/").Any(r => r.Type == Origin);

    /// <summary>
    /// The parts a package is saved with (see <see cref="OpcPackage.Save"/>), without its signatures where the file will say
    /// something else than the one that was opened: they would not hold. What is left of some nobody can see goes as well.
    /// </summary>
    public static Dictionary<string, byte[]?>? Settled(OpcPackage package, Dictionary<string, byte[]?>? parts = null)
    {
        if (!Traces(package) || Unchanged(package, parts))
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
            foreach (var signature in Named(package, origin.Target).Where(r => !r.External).ToList())
                Remove(package, parts, origin.Target, signature);
            if (package.Exists(OpcPackage.RelationshipsPart(origin.Target)))
                parts[OpcPackage.RelationshipsPart(origin.Target)] = null;
            Xlsx.PackageParts.Remove(package, parts, "/", origin);
        }
        // A signature no relationship names is one of a list that was damaged.
        foreach (var part in package.PartNames.Where(n => !n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && package.ContentType(n).StartsWith(Kinds, StringComparison.OrdinalIgnoreCase)
            && !(parts.TryGetValue(n, out var bytes) && bytes == null)).ToList())
            Xlsx.PackageParts.Remove(package, parts, part);
        Xlsx.PackageParts.Forget(package, parts, "sigs");
    }

    /// <summary>Takes one signature off, with the certificates it keeps in parts of their own.</summary>
    static void Remove(OpcPackage package, Dictionary<string, byte[]?> parts, string origin, Relationship signature)
    {
        foreach (var certificate in Named(package, signature.Target).Where(r => !r.External).ToList())
            Xlsx.PackageParts.Remove(package, parts, signature.Target, certificate);
        if (package.Exists(OpcPackage.RelationshipsPart(signature.Target)))
            parts[OpcPackage.RelationshipsPart(signature.Target)] = null;
        Xlsx.PackageParts.Remove(package, parts, origin, signature);
    }

    /// <summary>What a file is saved with to be without its signatures, or without the one that is a part; null where it has none.</summary>
    /// <exception cref="ArgumentException">The part is no signature of the file.</exception>
    public static Dictionary<string, byte[]?>? Without(OpcPackage package, string? part)
    {
        var all = Parts(package);
        var parts = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        if (part != null && !all.Contains(part, StringComparer.OrdinalIgnoreCase))
            throw new ArgumentException("The file has no such signature.", nameof(part));
        if (part == null || all.Count == 1)
        {
            if (!package.Relationships("/").Any(r => r.Type == Origin && !r.External))
                return null;
            Remove(package, parts);
            return parts;
        }
        foreach (var origin in package.Relationships("/").Where(r => r.Type == Origin && !r.External))
        {
            foreach (var signature in package.Relationships(origin.Target).Where(r => !r.External && string.Equals(r.Target, part, StringComparison.OrdinalIgnoreCase)))
                Remove(package, parts, origin.Target, signature);
        }
        return parts;
    }

    /// <summary>
    /// The signature lines a part draws: the element signatureline of a VML drawing (ECMA-376 Part 4, 19.2.2.30), or
    /// signatureLine of a DrawingML one ([MS-ODRAWXML] 2.12.1.4), which say the same. Old drawings are not always XML,
    /// and are read as text.
    /// </summary>
    public static IEnumerable<SignatureLine> Lines(OpcPackage package, string part) => Lines(package.ReadBytes(part), part);

    /// <summary>The signature lines in the bytes of a part.</summary>
    public static IEnumerable<SignatureLine> Lines(byte[] bytes, string part)
    {
        // Most parts have none, and need not be looked at as text.
        if (bytes.AsSpan().IndexOf("ignature"u8) < 0)
            yield break;
        foreach (Match element in LineElement().Matches(Encoding.UTF8.GetString(bytes)))
        {
            var said = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (Match attribute in LineAttribute().Matches(element.Value))
                said[attribute.Groups[1].Value] = WebUtility.HtmlDecode(attribute.Groups[2].Value + attribute.Groups[3].Value);
            if (!Set("issignatureline", false) || !Guid.TryParse(said.GetValueOrDefault("id"), out var id))
                continue;
            yield return new SignatureLine
            {
                Id = id, Part = part, Signer = Filled("suggestedsigner"), Title = Filled("suggestedsigner2"), Address = Filled("suggestedsigneremail"), Instructions = Filled("signinginstructions"),
                AllowsComments = Set("allowcomments", false), ShowsDate = Set("showsigndate", true), Provider = Guid.TryParse(said.GetValueOrDefault("provid"), out var provider) ? provider : default,
            };

            bool Set(string name, bool otherwise) => said.TryGetValue(name, out var value) ? value is "t" or "true" or "1" : otherwise;

            string? Filled(string name) => said.GetValueOrDefault(name) is { Length: > 0 } value ? value : null;
        }
    }

    /// <summary>The signature lines of a file, each once: those of its main part, then those of the parts behind it.</summary>
    public static List<SignatureLine> Lines(OpcPackage package)
    {
        var (lines, known) = (new List<SignatureLine>(), new HashSet<Guid>());
        var (waiting, seen) = (new Queue<string>(["/"]), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        while (waiting.TryDequeue(out var source))
        {
            foreach (var link in source == "/" ? package.Relationships(source) : Named(package, source))
            {
                if (link.External || !package.Exists(link.Target) || !seen.Add(link.Target))
                    continue;
                waiting.Enqueue(link.Target);
                var type = package.ContentType(link.Target);
                if (type.Contains("wordprocessingml", StringComparison.OrdinalIgnoreCase) || type.Contains("ms-word", StringComparison.OrdinalIgnoreCase) || type.Contains("drawing", StringComparison.OrdinalIgnoreCase))
                    lines.AddRange(Lines(package, link.Target).Where(l => known.Add(l.Id)));
            }
        }
        return lines;
    }

    /// <summary>The signatures made on lines, by the lines' ids: of several on one the last, which Word and Excel show (measured).</summary>
    public static Dictionary<Guid, PackageSignature> OnLines(OpcPackage package, SignatureTrust? trust)
    {
        var made = new Dictionary<Guid, PackageSignature>();
        // LibreOffice draws a line of its own, which is in the file.
        foreach (var signature in package.Signed == null && Any(package) ? Read(package, trust) : [])
        {
            if (signature.Line is { } line && signature.Scope == SignatureScope.Document)
                made[line] = signature;
        }
        return made;
    }

    [GeneratedRegex("<(?:[\\w.-]+:)?signatureline\\b(?:[^<>\"']|\"[^<\"]*\"|'[^<']*')*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex LineElement();

    [GeneratedRegex("(?<![\\w.-])(?:[\\w.-]+:)?([\\w.-]+)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')", RegexOptions.CultureInvariant)]
    private static partial Regex LineAttribute();

    /// <summary>What the signatures of the package say, as it was when it was opened.</summary>
    public static IReadOnlyList<PackageSignature> Read(OpcPackage package, SignatureTrust? trust)
    {
        if (package.Signed is { } file)
            return file.Read(trust);
        var opened = package.Opened();
        var (digests, tries, stale) = (new Dictionary<(string, string, string), byte[]>(), new SignatureTries(), new Lazy<string?>(() => Docx.BoundTexts.Stale(opened)));
        return Parts(opened).ConvertAll(part => new Reader(opened, part, trust ?? new SignatureTrust(), tries, digests, stale).Judge());
    }

    /// <summary>
    /// Some of the relationships of a part as they are signed (ISO/IEC 29500-2, relationships transform): in the order of their names;
    /// each says where its target is even where that is the package. Everything else of the part does not count: it may be changed.
    /// </summary>
    internal static SignedMarkup Selected(SignedMarkup part, Func<SignedElement, bool> chosen)
    {
        var text = new StringBuilder($"<Relationships xmlns=\"{Links}\">");
        foreach (var link in part.Root.Children("Relationship", Links).Where(chosen).OrderBy(r => r["Id"], StringComparer.Ordinal))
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

    /// <summary>Reads one signature.</summary>
    /// <param name="digests">What was digested for the file's other signatures.</param>
    /// <param name="stale">The story of a document with a control Word fills anew, where there is one.</param>
    sealed class Reader(OpcPackage package, string part, SignatureTrust trust, SignatureTries tries, Dictionary<(string Part, string How, string Hash), byte[]> digests, Lazy<string?> stale) : SignatureReader(trust, tries)
    {
        /// <summary>The parts that are signed as Office wants it: with their names and kinds exactly as it writes them.</summary>
        readonly HashSet<string> covered = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>The ids of the relationships that are signed, by the part that holds them.</summary>
        readonly Dictionary<string, HashSet<string?>> links = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Whether the list of the file's parts is gone through, and the signature itself.</summary>
        bool listed;
        SignedElement? signature;

        protected override string Part => part;

        public PackageSignature Judge()
        {
            try
            {
                var bytes = package.ReadBytes(part);
                if (bytes.Length > Largest)
                    throw new InvalidDataException("The signature is larger than signatures are.");
                if (!Room(bytes.Length))
                    return Unread(unknown[0]);
                signature = SignedMarkup.Read(bytes).Root;
                if (signature.Name != "Signature" || signature.Space != Dsig)
                    throw new InvalidDataException("The part is no signature.");
            }
            catch (InvalidDataException e)
            {
                return Unread(e.Message);
            }
            return Judge(signature);
        }

        /// <summary>
        /// The certificate, where the signature has one and no other. With two of them Office finds none, and it looks for none in a part of its own,
        /// where the standard lets it be and .NET (System.IO.Packaging) puts it (measured).
        /// </summary>
        protected override SignerCertificate? Own(SignedElement root, List<SignerCertificate> all) =>
            root.Children("KeyInfo").SelectMany(static k => k.Children("X509Data")).SelectMany(static d => d.Children("X509Certificate")).Count() == 1 ? all[0] : null;

        protected override string Nobody => "The signature has no certificate in it, or more than one.";

        /// <summary>
        /// Of the parts only what a signed list says is signed. Office reads the first list in the object "idPackageObject" and no other. It does
        /// not ask whether that list is signed itself, nor for the rest the signature says of the file (measured); here both counts: else who has
        /// any signature of somebody could put the list of any file beside it.
        /// </summary>
        protected override void Rest(SignerCertificate? certificate, KeySignature? key)
        {
            var list = Object("idPackageObject")?.Child("Manifest");
            var lists = objects.SelectMany(o => o.All()).Where(e => e.Name == "Manifest" && e.Space == Dsig).Distinct().ToList();
            if (list == null || !lists.Contains(list))
                changed.Add("The signature does not sign which parts the file has.");
            foreach (var manifest in lists)
            {
                listed = manifest == list;
                foreach (var reference in manifest.Children("Reference"))
                {
                    if (listed && reference["URI"]?.StartsWith('/') != true)
                        changed.Add($"The signature lists {reference["URI"] ?? "something"}, which is no part of a file.");
                    Check(reference);
                }
            }
            listed = false;
            if (certificate != null)
                Named(certificate);
            Coverage();
            if (stale.Value is { } story)
                changed.Add($"Word fills a content control of {story} anew from the data it is bound to, which are not signed.");
            if (package.Ambiguous)
                changed.Add("The file has two parts of one name: another program may read the other one.");
        }

        /// <summary>
        /// Whether the signed properties, where there are any (XAdES), name the certificate the signature has: else another of the same key could
        /// stand there. Office wants its digest and its number, the number written as it writes it, and that an issuer is named, though not which one. Without
        /// such properties it takes the certificate as it is (measured).
        /// </summary>
        void Named(SignerCertificate certificate)
        {
            const string xades = "http://uri.etsi.org/01903/v1.3.2#";
            var all = signature!.All().Where(static e => e is { Name: "QualifyingProperties", Space: xades }).ToList();
            if (all.Count == 0)
                return;
            var properties = all.Count == 1 ? all[0].Child("SignedProperties") : null;
            var isSigned = properties != null && signature.Child("SignedInfo")!.Children("Reference").Any(r => r["Type"] == "http://uri.etsi.org/01903#SignedProperties" && r["URI"] is ['#', .. var id] && Object(id) == properties);
            var named = isSigned ? properties!.Child("SignedSignatureProperties")?.Child("SigningCertificate") : null;
            var number = named?.Child("Cert")?.Child("IssuerSerial") is { } issuer && issuer.Child("X509IssuerName", Dsig) != null ? issuer.Child("X509SerialNumber", Dsig)?.Text : null;
            if (named == null || number == null || Digested([named]) is not { } said || !Is(certificate, said)
                || certificate.SerialNumber.Length > 200 || number != new BigInteger(Convert.FromHexString(certificate.SerialNumber), isUnsigned: false, isBigEndian: true).ToString(CultureInfo.InvariantCulture))
                changed.Add("The signer did not sign with the certificate the signature has, or does not say so.");
        }

        protected override void Check(string uri, string hash, byte[] digest, List<SignedElement> transforms)
        {
            var query = uri.IndexOf('?', StringComparison.Ordinal);
            var (address, kind) = query < 0 ? (uri, null) : (uri[..query], uri[(query + 1)..]);
            var name = Uri.UnescapeDataString(address);
            if (!name.StartsWith('/'))
            {
                unknown.Add($"The signature signs {uri}, which is no part of the file.");
                return;
            }
            signed.Add(name);
            // Office looks for the name as it is written, in letters of either case, and not for what its numbers stand for.
            if (!package.Exists(name) || !string.Equals(address, package.Address(name), StringComparison.OrdinalIgnoreCase))
            {
                changed.Add($"{address} was signed and is gone.");
                return;
            }
            if (kind?.StartsWith("ContentType=", StringComparison.Ordinal) != true)
            {
                changed.Add($"The signature does not say of what kind {name} was.");
                return;
            }
            if (!string.Equals(kind["ContentType=".Length..], SignedKinds.Spelled(package.ContentType(name)), StringComparison.OrdinalIgnoreCase))
            {
                changed.Add($"{name} is of another kind than when it was signed.");
                return;
            }
            // Entries of the archive that are no parts, folders for one, cannot be signed (questions/signatures.tsv, folders).
            if (!package.HasContentType(name))
            {
                changed.Add($"{name} was signed and is no part of the file.");
                return;
            }
            // Office wants the parts as they are, and of relationships those that are named by their ids, in canonical form.
            var exact = listed && string.Equals(uri, Said(name), StringComparison.Ordinal);
            if (transforms.Find(t => t["Algorithm"] == RelationshipTransform) is { } selected)
            {
                var (ids, _) = Named(selected);
                // A list that names none is an error to Office, and no way to say that none of them is signed.
                if (ids.Count == 0)
                {
                    changed.Add($"{name} is signed, but none of its relationships is.");
                    return;
                }
                if (exact && transforms is [_, var form] && transforms[0] == selected && form["Algorithm"] == CanonicalXml.Inclusive)
                    links[name] = ids;
            }
            else if (exact && transforms.Count == 0)
                covered.Add(name);
            if (transforms.Count > Forms)
            {
                unknown.Add($"{name} is signed in a way that is not known.");
                return;
            }
            var how = string.Join('\n', transforms.Select(t => t["Algorithm"] + string.Concat(t.Elements.Select(e => $"\t{e["SourceId"]}\t{e["SourceType"]}\t{e["PrefixList"]}"))));
            if (!digests.TryGetValue((name, how, hash), out var found))
            {
                var plain = package.ReadBytes(name);
                if (!Room(plain.Length, name, transforms.Count == 0))
                    return;
                if (Transformed(plain, transforms) is not { } bytes)
                {
                    unknown.Add($"{name} is signed in a way that is not known.");
                    return;
                }
                digests[(name, how, hash)] = found = SignerCertificate.Hash(hash, bytes);
            }
            if (!found.AsSpan().SequenceEqual(digest))
                changed.Add($"{name} was changed.");
        }

        /// <summary>The bytes of a part that are digested: its own, of relationships those the signature names, or its canonical form. Null for a way that is not known.</summary>
        static byte[]? Transformed(byte[] bytes, List<SignedElement> transforms)
        {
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

        /// <summary>The relationships a signature names, by their names or their types.</summary>
        static SignedMarkup Selected(SignedMarkup part, SignedElement transform)
        {
            var (ids, types) = Named(transform);
            return PackageSignatures.Selected(part, r => ids.Contains(r["Id"]) || types.Contains(r["Type"]));
        }

        static (HashSet<string?> Ids, HashSet<string?> Types) Named(SignedElement transform) =>
            (transform.Children("RelationshipReference", Digital).Select(r => r["SourceId"]).ToHashSet(StringComparer.Ordinal),
                transform.Children("RelationshipsGroupReference", Digital).Select(r => r["SourceType"]).ToHashSet(StringComparer.Ordinal));

        /// <summary>A part as Office writes it into the list: its name as the archive has it, and its kind in the letters Office has for it.</summary>
        string Said(string name) => package.Address(name) + "?ContentType=" + SignedKinds.Spelled(package.ContentType(name));

        /// <summary>
        /// Whether all is signed that Office wants signed: from the package on every relationship that counts (see
        /// <see cref="SignedKinds"/>), with the part it leads to. What is behind one that does not count may be anything, and so
        /// may parts nothing leads to (measured in all three programs), unless the engine would read it all the same.
        /// </summary>
        void Coverage()
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var waiting = new Queue<string>(["/"]);
            while (waiting.TryDequeue(out var source))
            {
                var filled = SignedKinds.Filled(package, source);
                foreach (var link in package.Relationships(source))
                {
                    if (!SignedKinds.Counts(package, link) && !SignedKinds.Resembles(package, link) && !filled(link))
                        continue;
                    if (links.GetValueOrDefault(OpcPackage.RelationshipsPart(source))?.Contains(link.Id) != true)
                        changed.Add($"The relationship {link.Id} of {source} is not signed.");
                    if (link.External || !seen.Add(link.Target))
                        continue;
                    // An error to Office too, whatever is signed: also the link from a shape to a cell, which Excel writes this way ("#Sheet2!A1").
                    if (!package.Exists(link.Target))
                    {
                        changed.Add($"The relationship {link.Id} of {source} leads to {link.Target}, which the file does not have.");
                        continue;
                    }
                    if (!covered.Contains(link.Target))
                        changed.Add($"{link.Target} is not signed.");
                    // Whichever way a signature writes an apostrophe, Word, Excel and PowerPoint find no part by it, and an error in the signature (measured).
                    else if (link.Target.Contains('\''))
                        changed.Add($"{link.Target} has an apostrophe in its name: to Office it is not signed.");
                    waiting.Enqueue(link.Target);
                }
            }
        }

        /// <summary>What Office's own object says, and the time in that of the package.</summary>
        protected override Words Own(List<SignedElement> said)
        {
            return new Words(said.FirstOrDefault(e => e.Name == "SignatureTime" && e.Space == Digital)?.Child("Value")?.Text, Known("SignatureComments"), Known("SignatureText"), Bytes(Known("SignatureImage")), Known("SetupID"),
                [Known("Address1"), Known("Address2")], Known("SignatureProviderId"));

            string? Known(string name) => said.FirstOrDefault(e => e.Name == name && e.Space == Office)?.Text;
        }
    }
}
