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
    const string Digital = "http://schemas.openxmlformats.org/package/2006/digital-signature";
    const string Office = "http://schemas.microsoft.com/office/2006/digsig";
    internal const string RelationshipTransform = "http://schemas.openxmlformats.org/package/2006/RelationshipTransform";
    const string Links = "http://schemas.openxmlformats.org/package/2006/relationships";
    internal const string Origin = Links + "/digital-signature/origin", Signature = Links + "/digital-signature/signature";
    const string Certificates = Links + "/digital-signature/certificate";

    /// <summary>The parts of the signatures the package had when it was opened, in the order of their relationships.</summary>
    static List<string> Parts(OpcPackage opened)
    {
        var parts = new List<string>();
        foreach (var origin in opened.Relationships("/").Where(r => r.Type == Origin && !r.External))
        {
            foreach (var signature in opened.Relationships(origin.Target))
            {
                if (signature.Type == Signature && !signature.External && opened.Exists(signature.Target) && !parts.Contains(signature.Target, StringComparer.OrdinalIgnoreCase) && parts.Count < SignatureReader.Most)
                    parts.Add(signature.Target);
            }
        }
        return parts;
    }

    /// <summary>
    /// Whether the file had signatures when it was opened, which it loses when it is changed: a file of OpenDocument one of the
    /// document, not of its macros alone.
    /// </summary>
    public static bool Any(OpcPackage package) => package.Signed?.Document ?? Own(package);

    /// <summary>Whether the package itself had signatures when it was opened.</summary>
    static bool Own(OpcPackage package)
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
        if (!Own(package) || Unchanged(package, parts))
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
            foreach (var signature in package.Relationships(origin.Target).Where(r => !r.External).ToList())
                Remove(package, parts, origin.Target, signature);
            if (package.Exists(OpcPackage.RelationshipsPart(origin.Target)))
                parts[OpcPackage.RelationshipsPart(origin.Target)] = null;
            Xlsx.PackageParts.Remove(package, parts, "/", origin);
        }
        Xlsx.PackageParts.Forget(package, parts, "sigs");
    }

    /// <summary>Takes one signature off, with the certificates it keeps in parts of their own.</summary>
    static void Remove(OpcPackage package, Dictionary<string, byte[]?> parts, string origin, Relationship signature)
    {
        foreach (var certificate in package.Relationships(signature.Target).Where(r => !r.External).ToList())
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
                said[attribute.Groups[1].Value] = WebUtility.HtmlDecode(attribute.Groups[2].Value);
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
            foreach (var link in package.Relationships(source))
            {
                if (link.External || !package.Exists(link.Target) || !seen.Add(link.Target))
                    continue;
                waiting.Enqueue(link.Target);
                var type = package.ContentType(link.Target);
                if (type.Contains("wordprocessingml", StringComparison.Ordinal) || type.Contains("ms-word", StringComparison.Ordinal) || type.Contains("drawing", StringComparison.OrdinalIgnoreCase))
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

    [GeneratedRegex("<(?:[\\w.-]+:)?signatureline\\b[^<>]*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex LineElement();

    [GeneratedRegex("(?<![\\w.-])(?:[\\w.-]+:)?([\\w.-]+)\\s*=\\s*\"([^\"]*)\"", RegexOptions.CultureInvariant)]
    private static partial Regex LineAttribute();

    /// <summary>What the signatures of the package say, as it was when it was opened.</summary>
    public static IReadOnlyList<PackageSignature> Read(OpcPackage package, SignatureTrust? trust)
    {
        if (package.Signed is { } file)
            return file.Read(trust);
        var opened = package.Opened();
        var (digests, tries) = (new Dictionary<(string, string, string), byte[]>(), new SignatureTries());
        return Parts(opened).ConvertAll(part => new Reader(opened, part, trust ?? new SignatureTrust(), tries, digests).Judge());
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
    sealed class Reader(OpcPackage package, string part, SignatureTrust trust, SignatureTries tries, Dictionary<(string Part, string How, string Hash), byte[]> digests) : SignatureReader(trust, tries)
    {
        /// <summary>The relationships that are signed, by the part that holds them.</summary>
        readonly Dictionary<string, Func<Relationship, bool>> links = new(StringComparer.OrdinalIgnoreCase);

        protected override string Part => part;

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
                return Unread(e.Message);
            }
            return Judge(root);
        }

        /// <summary>A package may keep the certificate in a part of its own.</summary>
        protected override IEnumerable<byte[]> Kept() =>
            package.Relationships(part).Where(r => r.Type == Certificates && !r.External && package.Exists(r.Target)).Take(10).Select(r => package.ReadBytes(r.Target));

        /// <summary>Of the parts only what a signed object lists is signed.</summary>
        protected override void Rest(SignerCertificate? certificate, KeySignature? key)
        {
            foreach (var manifest in objects.SelectMany(o => o.All()).Where(e => e.Name == "Manifest" && e.Space == Dsig).Distinct().ToList())
            {
                foreach (var reference in manifest.Children("Reference"))
                    Check(reference);
            }
            Coverage();
            if (Docx.BoundTexts.Stale(package) is { } story)
                changed.Add($"Word fills a content control of {story} anew from the data it is bound to, which are not signed.");
            if (package.Ambiguous)
                changed.Add("The file has two parts of one name: another program may read the other one.");
        }

        protected override void Check(string uri, string hash, byte[] digest, List<SignedElement> transforms)
        {
            var query = uri.IndexOf('?', StringComparison.Ordinal);
            var name = Uri.UnescapeDataString(query < 0 ? uri : uri[..query]);
            if (!name.StartsWith('/'))
            {
                unknown.Add($"The signature signs {uri}, which is no part of the file.");
                return;
            }
            signed.Add(name);
            if (!package.Exists(name))
            {
                changed.Add($"{name} was signed and is gone.");
                return;
            }
            if (query >= 0 && uri[(query + 1)..] is var asked && asked.StartsWith("ContentType=", StringComparison.Ordinal)
                && !string.Equals(Uri.UnescapeDataString(asked["ContentType=".Length..]), package.ContentType(name), StringComparison.OrdinalIgnoreCase))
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
            if (transforms.Find(t => t["Algorithm"] == RelationshipTransform) is { } selected)
            {
                var (ids, types) = Named(selected);
                // One that names none is an error to Office, and no way to say that none of them is signed.
                if (ids.Count + types.Count == 0)
                {
                    changed.Add($"{name} is signed, but none of its relationships is.");
                    return;
                }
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
                    return;
                }
                digests[(name, how, hash)] = found = SignerCertificate.Hash(hash, bytes);
            }
            if (!found.AsSpan().SequenceEqual(digest))
                changed.Add($"{name} was changed.");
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

        /// <summary>The relationships a signature names, by their names or their types.</summary>
        static SignedMarkup Selected(SignedMarkup part, SignedElement transform)
        {
            var (ids, types) = Named(transform);
            return PackageSignatures.Selected(part, r => ids.Contains(r["Id"]) || types.Contains(r["Type"]));
        }

        static (HashSet<string?> Ids, HashSet<string?> Types) Named(SignedElement transform) =>
            (transform.Children("RelationshipReference", Digital).Select(r => r["SourceId"]).ToHashSet(StringComparer.Ordinal),
                transform.Children("RelationshipsGroupReference", Digital).Select(r => r["SourceType"]).ToHashSet(StringComparer.Ordinal));

        /// <summary>
        /// Whether all is signed that Office wants signed: from the package on every relationship that counts (see
        /// <see cref="SignedKinds"/>), with the part it leads to. What is behind one that does not count may be anything, and so
        /// may parts nothing leads to (measured in all three programs).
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
                    if (!SignedKinds.Counts(package, link))
                        continue;
                    if (!links.TryGetValue(OpcPackage.RelationshipsPart(source), out var named) || !named(link))
                        changed.Add($"The relationship {link.Id} of {source} is not signed.");
                    if (link.External || !seen.Add(link.Target))
                        continue;
                    // An error to Office too, whatever is signed: also the link from a shape to a cell, which Excel writes this way ("#Sheet2!A1").
                    if (!package.Exists(link.Target))
                    {
                        changed.Add($"The relationship {link.Id} of {source} leads to {link.Target}, which the file does not have.");
                        continue;
                    }
                    if (!parts.Contains(link.Target))
                        changed.Add($"{link.Target} is not signed.");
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
