using System.Globalization;
using System.Numerics;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>
/// The digital signatures of OpenDocument packages (ODF 1.3 part 2, chapter 5; W3C XML Signature; ETSI XAdES): those of the
/// document, which sign every entry of the archive, and those of its macros, which sign these alone. The standard leaves it
/// to the reader what has to be signed; it is what LibreOffice 26.8 wants (measured with copies of signed files in which one
/// thing was added, taken away or changed). In place of a certificate a signature may have an OpenPGP key, which LibreOffice
/// alone writes.
/// </summary>
static class OdfSignatures
{
    /// <summary>The entries the signatures of a document stand in, and those of its macros.</summary>
    public const string OfDocument = "META-INF/documentsignatures.xml", OfMacros = "META-INF/macrosignatures.xml";

    /// <summary>The namespace of what holds the signatures, and the one OpenOffice.org had for it before it was in the standard.</summary>
    public const string Space = "urn:oasis:names:tc:opendocument:xmlns:digitalsignature:1.0", Older = "http://openoffice.org/2004/documentsignatures";

    /// <summary>The signatures in the bytes of their entry; what holds none, or is no such entry, has none.</summary>
    /// <exception cref="InvalidDataException">The entry is no XML, or more of it than signatures are.</exception>
    public static List<SignedElement> In(byte[] bytes)
    {
        if (bytes.Length > SignatureReader.Largest)
            throw new InvalidDataException("The signatures are larger than signatures are.");
        var root = SignedMarkup.Read(bytes).Root;
        return root.Name == "document-signatures" && root.Space is Space or Older ? [.. root.Children("Signature", SignatureReader.Dsig).Take(SignatureReader.Most)] : [];
    }

    /// <summary>What the signatures of an entry say of a package.</summary>
    /// <param name="names">The names of the archive's entries.</param>
    /// <param name="read">Gives the bytes of one of them.</param>
    /// <param name="ambiguous">Whether the archive has two of one name.</param>
    public static IReadOnlyList<PackageSignature> Read(string entry, IReadOnlyCollection<string> names, Func<string, byte[]> read, bool ambiguous, SignatureTrust? trust)
    {
        List<SignedElement> all;
        try
        {
            all = In(read(entry));
        }
        catch (InvalidDataException e)
        {
            return [new PackageSignature { State = SignatureState.Unreadable, Part = entry, Scope = ScopeOf(entry), Findings = [e.Message] }];
        }
        var (known, digests, tries) = (names.ToHashSet(StringComparer.Ordinal), new Dictionary<(string, string, string), byte[]>(), new SignatureTries());
        return all.ConvertAll(signature => new Reader(entry, known, read, ambiguous, trust ?? new SignatureTrust(), tries, digests).Judge(signature));
    }

    /// <summary>Whether the signatures of the macros are right for a package with these entries, one of them at least.</summary>
    public static bool Hold(IReadOnlyCollection<string> names, Func<string, byte[]> read) => Read(OfMacros, names, read, false, null).Any(s => s.Holds);

    static SignatureScope ScopeOf(string entry) => entry == OfMacros ? SignatureScope.Macros : SignatureScope.Document;

    /// <summary>
    /// Whether a signature has to sign an entry of the archive. One of the document has to sign all of them, those that nothing
    /// names too and the signatures of the macros; only folders and its own entry it leaves out. One of the macros has to sign
    /// what lies in the folders of these at the root of the package, not those of the documents within.
    /// </summary>
    public static bool Counts(string name, SignatureScope scope) => !name.EndsWith('/') && (scope == SignatureScope.Macros
        ? name.StartsWith("Basic/", StringComparison.Ordinal) || name.StartsWith("Dialogs/", StringComparison.Ordinal) || name.StartsWith("Scripts/", StringComparison.Ordinal)
        : name != OfDocument);

    /// <summary>Reads one signature. Several in a file may call their objects the same, so that each is looked through by itself.</summary>
    sealed class Reader(string entry, HashSet<string> names, Func<string, byte[]> read, bool ambiguous, SignatureTrust trust, SignatureTries tries, Dictionary<(string Name, string How, string Hash), byte[]> digests) : SignatureReader(trust, tries)
    {
        protected override string Part => entry;

        protected override SignatureScope Scope => ScopeOf(entry);

        public new PackageSignature Judge(SignedElement signature) => base.Judge(signature);

        /// <summary>
        /// Among several certificates the signer's is the one the signature names by its digest, or the one whose number stands beside
        /// them, or else one that gave none of the others: these are those of the authorities (ODF 1.3 part 2, 5.3).
        /// </summary>
        protected override SignerCertificate Own(SignedElement root, List<SignerCertificate> own)
        {
            if (Digested(root.All()) is { } named && own.Find(c => Is(c, named)) is { } meant)
                return meant;
            var number = root.All().FirstOrDefault(e => e.Name == "X509SerialNumber" && e.Space == Dsig && e.Parent?.Parent?.Name == "X509Data")?.Text.Trim();
            // A number of a thousand digits is none a certificate has, and takes its time to be read.
            return own.Find(c => number is { Length: < 100 } && BigInteger.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var said) && said == new BigInteger(Convert.FromHexString(c.SerialNumber), isBigEndian: true))
                ?? own.Find(c => !own.Exists(o => !o.Same(c) && c.Names(o))) ?? own[0];
        }

        protected override void Check(string uri, string hash, byte[] digest, List<SignedElement> transforms)
        {
            // The names of entries are written as addresses, though a name with signs of its own could stand there as it is.
            var name = Uri.UnescapeDataString(uri) is var plain && names.Contains(plain) || !names.Contains(uri) ? plain : uri;
            signed.Add(name);
            if (!names.Contains(name) || name.EndsWith('/'))
            {
                changed.Add($"{name} was signed and is gone.");
                return;
            }
            // Beside a canonical form nothing may be done to an entry before it is signed (ODF 1.3 part 2, 5.3).
            if (transforms.Count > 1 || transforms.Exists(t => !CanonicalXml.Knows(t["Algorithm"])))
            {
                unknown.Add($"{name} is signed in a way that is not known.");
                return;
            }
            var (form, listed) = transforms.Count == 0 ? (null, null) : (transforms[0]["Algorithm"], Listed(transforms[0]));
            var how = form == null ? "" : form + "\t" + string.Join(' ', listed ?? []);
            if (!digests.TryGetValue((name, how, hash), out var found))
            {
                try
                {
                    var bytes = read(name);
                    if (!Room(bytes.Length, name, form == null))
                        return;
                    found = form == null ? SignerCertificate.Hash(hash, bytes) : CanonicalXml.Digest(bytes, hash, form, listed);
                }
                catch (InvalidDataException)
                {
                    // It cannot be unpacked, or is no XML: that was not signed.
                    found = [];
                }
                digests[(name, how, hash)] = found;
            }
            if (!found.AsSpan().SequenceEqual(digest))
                changed.Add($"{name} was changed.");
        }

        /// <summary>What stands where a certificate would, where the signature has none.</summary>
        protected override KeySignature? Key(SignedElement root) =>
            root.Children("KeyInfo").SelectMany(k => k.Children("PGPData")).FirstOrDefault() is { } data && !root.Children("KeyInfo").Any(k => k.Child("X509Data") != null) ? new KeySignature(data, Trust, Tries) : null;

        protected override void Rest(SignerCertificate? certificate, KeySignature? key)
        {
            // Else somebody could put another certificate with the same key beside the signature (XAdES; measured).
            if (Digested(objects.SelectMany(o => o.All())) is { } said && (key?.Key != null ? !key.Is(said.Digest) : certificate != null && !Is(certificate, said)))
                changed.Add(key == null ? "The signature says that it was made with another certificate." : "The signature says that it was made with another key.");
            var all = signed.ToHashSet(StringComparer.Ordinal);
            // The first ones say it: an archive may have a hundred thousand.
            foreach (var name in names.Where(n => Counts(n, Scope) && !all.Contains(n)).Take(100))
                changed.Add($"{name} is not signed.");
            if (ambiguous)
                changed.Add("The file has two entries of one name: another program may read the other one.");
        }

        /// <summary>What stands in the signature's own properties, and what LibreOffice says of the signature line that was signed.</summary>
        protected override Words Own(List<SignedElement> said)
        {
            var line = said.FirstOrDefault(e => e.Name == "SignatureLine" && e.Space == OdfNs.Loext.NamespaceName);
            return new Words(Property("date"), Property("description"), Picture: Bytes(line?.Child("SignatureLineValidImage")?.Text), Line: line?.Child("SignatureLineId")?.Text);

            string? Property(string name) => said.FirstOrDefault(e => e.Name == name && e.Space == OdfNs.Dc.NamespaceName && e.Parent?.Name == "SignatureProperty")?.Text;
        }
    }
}

/// <summary>The signatures of a file of OpenDocument, held against it as it was opened, whatever became of it since.</summary>
/// <param name="file">The file they were made of.</param>
/// <param name="locked">The file as it was opened, where it is enciphered.</param>
sealed class OdfSigned(byte[] file, byte[]? locked)
{
    bool? document;

    /// <summary>The signatures of a package; null where it has none.</summary>
    public static OdfSigned? Of(OdfPackage package) => package.Signed() is { } file ? new OdfSigned(file, package.Locked) : null;

    /// <summary>The file as it was opened, where this password opens it, or null: enciphered anew it would not be what was signed.</summary>
    public byte[]? With(string password)
    {
        if (locked == null)
            return null;
        try
        {
            using var package = OdfPackage.Open(locked, password);
            package.Read("content.xml");
            return locked;
        }
        catch (PasswordException)
        {
            return null;
        }
    }

    /// <summary>The same for a file that is encrypted for the holders of keys, where it is for these and no others.</summary>
    public byte[]? For(IReadOnlyCollection<OpenPgpKey> recipients)
    {
        if (locked == null)
            return null;
        using var package = OdfPackage.Closed(locked);
        return package.Sent?.AreFor(recipients) == true ? locked : null;
    }

    /// <summary>Whether the document is signed, not only its macros.</summary>
    public bool Document => document ??= Entry(OdfSignatures.OfDocument);

    bool Entry(string name)
    {
        using var package = OdfPackage.Closed(file);
        try
        {
            // An entry without a signature in it is what is left where the last one was taken away.
            return package.TryRead(name) is { } bytes && OdfSignatures.In(bytes).Count > 0;
        }
        catch (InvalidDataException)
        {
            return true;
        }
    }

    /// <summary>What the signatures say: first those of the document, then those of its macros.</summary>
    public IReadOnlyList<PackageSignature> Read(SignatureTrust? trust)
    {
        using var package = OdfPackage.Closed(file);
        var names = package.Names.ToList();
        var all = new List<PackageSignature>();
        foreach (var entry in new[] { OdfSignatures.OfDocument, OdfSignatures.OfMacros }.Where(package.Exists))
            all.AddRange(OdfSignatures.Read(entry, names, package.Read, package.Ambiguous, trust));
        return all;
    }
}
