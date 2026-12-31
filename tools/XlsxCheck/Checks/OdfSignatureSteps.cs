using System.IO.Compression;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using FreeSlate;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using XlsxCheck.Signed;

namespace XlsxCheck.Checks;

/// <summary>
/// The digital signatures of OpenDocument files: those LibreOffice makes and those the engine makes, what of a file they have to
/// sign, what saving does to them, passwords, macros, and damaged and hostile ones. What is wanted here was measured with
/// LibreOffice 26.8, which was asked about such files whether their signatures hold. The other file has the OpenPGP keys, with which
/// such files are signed and encrypted, too.
/// </summary>
public sealed partial class OdfSignatureSteps : SmallSteps
{
    public override string Name => "odfsignatures";

    const string Document = OdfSignatures.OfDocument, Macros = OdfSignatures.OfMacros;

    static readonly Lazy<X509Certificate2> ann = new(() => SigningKit.Certificate("CN=Ann Example, O=Test, C=DE")), ben = new(() => SigningKit.Certificate("CN=Ben Example, O=Test, C=DE", "p256"));

    static X509Certificate2 Ann => ann.Value;
    static X509Certificate2 Ben => ben.Value;

    static readonly DateTimeOffset Noon = new(2026, 3, 4, 12, 0, 0, TimeSpan.Zero);

    public override void Run(string folder)
    {
        AsLibreOffice();
        Covered();
        OfMacros();
        Enciphered();
        Saved();
        Signed(folder);
        Refusals();
        Names();
        Hostile();
        Keys();
        Uses();
        Recipients(folder);
        SignedWithKeys();
        HostileKeys();
    }

    static byte[] Bytes(string text) => Encoding.UTF8.GetBytes(text);

    const string Start = "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" "
        + "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" office:version=\"1.3\"><office:body>";

    const string Lines = "<office:document-styles xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" office:version=\"1.3\"><office:styles/></office:document-styles>";

    /// <summary>A small file of a kind ("text", "spreadsheet", "presentation"), with macros or without.</summary>
    static byte[] Plain(string kind = "text", bool macros = false, params (string Name, string Type, byte[] Bytes)[] more)
    {
        var writer = new OdfPackageWriter("application/vnd.oasis.opendocument." + kind);
        writer.Add("content.xml", "text/xml", Bytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n{Start}" + kind switch
        {
            "spreadsheet" => "<office:spreadsheet><table:table table:name=\"One\"><table:table-row><table:table-cell office:value-type=\"float\" office:value=\"7\"><text:p>7</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet>",
            "presentation" => "<office:presentation><draw:page draw:name=\"One\"><draw:frame svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"9cm\" svg:height=\"3cm\"><draw:text-box><text:p>Words</text:p></draw:text-box></draw:frame></draw:page></office:presentation>",
            _ => "<office:text><text:p>Words to sign.</text:p></office:text>",
        } + "</office:body></office:document-content>"));
        writer.Add("styles.xml", "text/xml", Bytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n{Lines}"));
        writer.Add("Pictures/one.bin", "application/octet-stream", [1, 2, 3, 4, 5]);
        if (macros)
        {
            // LibreOffice names a document type in the files of its macros.
            const string type = "<!DOCTYPE script:module PUBLIC \"-//OpenOffice.org//DTD OfficeDocument 1.0//EN\" \"module.dtd\">\n";
            writer.Add("Basic/Standard/Module1.xml", "text/xml", Bytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n{type}<script:module xmlns:script=\"http://openoffice.org/2000/script\" script:name=\"Module1\" script:language=\"StarBasic\">Sub Main\nEnd Sub</script:module>"));
            writer.Add("Basic/Standard/script-lb.xml", "text/xml", Bytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<library:library xmlns:library=\"http://openoffice.org/2000/library\" library:name=\"Standard\"><library:element library:name=\"Module1\"/></library:library>"));
            writer.Add("Basic/script-lc.xml", "text/xml", Bytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<library:libraries xmlns:library=\"http://openoffice.org/2000/library\"><library:library library:name=\"Standard\" library:link=\"false\"/></library:libraries>"));
        }
        foreach (var (name, type, bytes) in more)
            writer.Add(name, type, bytes);
        return writer.ToArray();
    }

    static IReadOnlyList<PackageSignature> Read(byte[] file, string? password = null, SignatureTrust? trust = null)
    {
        using var document = WordDocument.Open(file, password);
        return document.VerifySignatures(trust);
    }

    /// <summary>What a file's signatures say, in short: "Ann: Untrusted, Ben of the macros: Changed".</summary>
    static string Said(IReadOnlyList<PackageSignature> signatures) => string.Join(", ", signatures.Select(s => $"{s.Signer?.Split(' ')[0]}{(s.Scope == SignatureScope.Macros ? " of the macros" : "")}: {s.State}"));

    static string Said(byte[] file, string? password = null) => Said(Read(file, password));

    static SignatureTrust Trusting(params X509Certificate2[] roots) => new() { Roots = [.. roots.Select(r => new SignerCertificate(r.RawData))] };

    static byte[] Changed(byte[] file, params (string, Func<byte[]?, byte[]?>)[] changes) => OdfSigningKit.Change(file, changes);

    static (string, Func<byte[]?, byte[]?>) Text(string entry, string from, string to) => OdfSigningKit.Text(entry, from, to);

    static byte[] Entry(byte[] file, string name)
    {
        using var package = OdfPackage.Closed(file);
        return package.TryRead(name) ?? [];
    }

    static bool Has(byte[] file, string name)
    {
        using var package = OdfPackage.Closed(file);
        return package.Exists(name);
    }

    /// <summary>Signatures as LibreOffice makes them.</summary>
    void AsLibreOffice()
    {
        var plain = Plain();
        using (var document = WordDocument.Open(plain))
            Is("an unsigned text", "False 0", $"{document.IsSigned} {document.VerifySignatures().Count}");
        var line = Guid.Parse("{8C0D5F3E-1A2B-4C3D-9E8F-001122334455}");
        var file = OdfSigningKit.Sign(plain, new OdfSigning { Signer = Ann, Comment = "seen", Line = line });
        using (var document = WordDocument.Open(file))
        {
            Is("a signed text", true, document.IsSigned);
            var one = document.VerifySignatures().Single();
            Is("its signer", "Ann Example, CN=Ann Example, O=Test, C=DE", $"{one.Signer}, {one.Certificate!.Subject}");
            Is("nobody vouches for them", "Untrusted: Nobody who is trusted gave the certificate.", $"{one.State}: {string.Join(' ', one.Findings)}");
            Is("the part of the file", Document, one.Part);
            Is("what is signed", "META-INF/manifest.xml Pictures/one.bin content.xml mimetype styles.xml", string.Join(' ', one.SignedParts.Order(StringComparer.Ordinal)));
            Is("the time", new DateTimeOffset(2026, 3, 4, 5, 6, 7, 123, 456, TimeSpan.Zero).AddTicks(7), one.Time!.Value);
            Is("the comment", "seen", one.Comment);
            Is("the line", line, one.Line ?? Guid.Empty);
            Is("the picture on the line", "<svg/>", Encoding.UTF8.GetString(one.Picture.Span));
            Is("who trusts the signer", SignatureState.Valid, document.VerifySignatures(Trusting(Ann)).Single().State);
            Is("who trusts another", SignatureState.Untrusted, document.VerifySignatures(Trusting(Ben)).Single().State);
            Is("later", SignatureState.Expired, document.VerifySignatures(Trusting(Ann) with { Time = new DateTimeOffset(2050, 1, 1, 0, 0, 0, TimeSpan.Zero) }).Single().State);
        }
        Is("the time behind a comma, as older versions wrote it", new DateTimeOffset(2016, 11, 30, 10, 51, 10, 490, TimeSpan.Zero), Read(OdfSigningKit.Sign(plain, new OdfSigning { Signer = Ann, Properties = false, Time = "2016-11-30T10:51:10,49" })).Single().Time!.Value);
        Is("in the namespace of OpenOffice.org", "Ann: Untrusted", Said(OdfSigningKit.Sign(plain, new OdfSigning { Signer = Ann, Space = OdfSignatures.Older })));
        foreach (var hash in new[] { "sha1", "sha384", "sha512" })
            Is("in " + hash, "Ann: Untrusted", Said(OdfSigningKit.Sign(plain, new OdfSigning { Signer = Ann, Hash = hash })));
        Is("with a curve", "Ben: Untrusted", Said(OdfSigningKit.Sign(plain, new OdfSigning { Signer = Ben })));
        Is("in the exclusive form", "Ann: Untrusted", Said(OdfSigningKit.Sign(plain, new OdfSigning { Signer = Ann, Form = "http://www.w3.org/2001/10/xml-exc-c14n#" })));
        Is("by two", "Ann: Untrusted, Ben: Untrusted", Said(OdfSigningKit.Sign(file, new OdfSigning { Signer = Ben })));

        // The signer's certificate among several, whichever comes first: the one that gave none of the others.
        using var root = SigningKit.Certificate("CN=Root", authority: true);
        using var cat = SigningKit.Certificate("CN=Cat Example", issuer: root);
        var turned = OdfSigningKit.Sign(plain, new OdfSigning { Signer = cat, Others = [root], Properties = false, After = Turned });
        Is("with the authority's certificate before the signer's", "Cat: Valid", Said(Read(turned, trust: Trusting(root))));
        Is("with no number beside them", "Cat: Valid", Said(Read(OdfSigningKit.Sign(plain, new OdfSigning { Signer = cat, Others = [root], Properties = false, After = s => Turned(s).Replace("X509SerialNumber", "X509Other", StringComparison.Ordinal) }), trust: Trusting(root))));

        static string Turned(string signature)
        {
            var (first, end) = (signature.IndexOf("<X509Data>", StringComparison.Ordinal), signature.IndexOf("</KeyInfo>", StringComparison.Ordinal));
            var second = signature.IndexOf("<X509Data>", first + 1, StringComparison.Ordinal);
            return signature[..first] + signature[second..end] + signature[first..second] + signature[end..];
        }
    }

    /// <summary>What a signature of the document has to sign: every entry of the archive but folders and its own.</summary>
    void Covered()
    {
        var file = OdfSigningKit.Sign(Plain(), new OdfSigning { Signer = Ann });
        void Judged(string what, string wanted, params (string, Func<byte[]?, byte[]?>)[] changes)
        {
            var one = Read(Changed(file, changes)).Single();
            Is(what, wanted, one.State == SignatureState.Untrusted ? "holds" : $"{one.State}: {string.Join(' ', one.Findings)}");
        }
        Judged("nothing changed", "holds");
        Judged("a word", "Changed: content.xml was changed.", Text("content.xml", "Words", "Wards"));
        Judged("a comment, which the canonical form leaves out", "holds", Text("content.xml", "<text:p>", "<!-- x --><text:p>"));
        Judged("other quotes, which it makes the same", "holds", Text("content.xml", "office:version=\"1.3\"", "office:version='1.3'"));
        Judged("a blank between elements", "Changed: styles.xml was changed.", Text("styles.xml", "<office:styles/>", " <office:styles/>"));
        Judged("a byte of a picture", "Changed: Pictures/one.bin was changed.", ("Pictures/one.bin", b => [.. b!, 6]));
        Judged("an entry more", "Changed: extra.txt is not signed.", ("extra.txt", _ => [1]));
        Judged("an entry more that says nothing of the document", "Changed: META-INF/other.xml is not signed.", ("META-INF/other.xml", _ => Bytes("<a/>")));
        Judged("a folder more", "holds", ("Empty/", _ => []));
        Judged("an entry less", "Changed: styles.xml was signed and is gone.", ("styles.xml", _ => null));
        Judged("the manifest", "Changed: META-INF/manifest.xml was changed.", Text("META-INF/manifest.xml", "application/octet-stream", "image/png"));
        Judged("the kind of document", "Changed: mimetype was changed.", ("mimetype", b => [.. b!, .. "-template"u8]));
        Judged("another name of the picture", "Changed: Pictures/one.bin was signed and is gone. Pictures/two.bin is not signed.", ("Pictures/two.bin", _ => [1, 2, 3, 4, 5]), ("Pictures/one.bin", _ => null));
        Judged("the time in the signature", "Changed: The object ID_date of the signature was changed.", Text(Document, "Id=\"ID_date\" Target=\"#", "Id=\"ID_date\" Target=\""));
        Judged("the value of the signature", "Changed: The signature was not made with the certificate it has, or it was changed.", Text(Document, "<SignatureValue>", "<SignatureValue>AAAA"));
        Judged("no signature at all in the signature", "Unreadable: The signature signs nothing.", Text(Document, "SignatureValue", "Other"));
        Judged("no certificate", "Unreadable: The signature has no certificate.", Text(Document, "X509Certificate>", "X509Other>"));
        foreach (var name in new[] { "mimetype", "META-INF/manifest.xml", "styles.xml", "Pictures/one.bin" })
            Is($"signed without {name}", $"Changed: {name} is not signed.", Read(OdfSigningKit.Sign(Plain(), new OdfSigning { Signer = Ann, Signs = n => n != name })).Single() is var one ? $"{one.State}: {string.Join(' ', one.Findings)}" : "");

        // Whoever has the key can have another certificate for it: that one did not sign.
        using var key = Ann.GetRSAPrivateKey()!;
        using var other = new CertificateRequest("CN=Someone Else", key, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1).CreateSelfSigned(Noon.AddYears(-1), Noon.AddYears(9));
        var one_ = Read(Changed(file, Text(Document, $"<X509Certificate>{Convert.ToBase64String(Ann.RawData)}", $"<X509Certificate>{Convert.ToBase64String(other.RawData)}"))).Single();
        Is("another certificate of the same key", "Changed: The signature says that it was made with another certificate.", $"{one_.State}: {string.Join(' ', one_.Findings)}");

        // The first signature is as it was when the second one was made.
        var both = OdfSigningKit.Sign(file, new OdfSigning { Signer = Ben });
        Is("the date of the second of two", "Ann: Untrusted, Ben: Changed", Said(Changed(both, (Document, b => Bytes(Encoding.UTF8.GetString(b!) is var text && text.LastIndexOf("05:06:07", StringComparison.Ordinal) is var at ? text[..at] + "06:06:07" + text[(at + 8)..] : "")))));
        Is("a word changed under two", "Ann: Changed, Ben: Changed", Said(Changed(both, Text("content.xml", "Words", "Wards"))));

        // Another program may read the other one of two entries that have one name.
        using var buffer = new MemoryStream();
        using (var source = new ZipArchive(new MemoryStream(file)))
        using (var target = new ZipArchive(buffer, ZipArchiveMode.Create, true))
        {
            foreach (var entry in source.Entries.Append(source.GetEntry("content.xml")!))
            {
                using var from = entry.Open();
                using var to = target.CreateEntry(entry.FullName, entry.FullName == "mimetype" ? CompressionLevel.NoCompression : CompressionLevel.Optimal).Open();
                from.CopyTo(to);
            }
        }
        Is("two entries of one name", "Ann: Changed", Said(buffer.ToArray()));

        foreach (var (kind, open) in new (string, Func<byte[], (bool, IReadOnlyList<PackageSignature>)>)[]
        {
            ("spreadsheet", b => { using var book = Workbook.Open(b); return (book.IsSigned, book.VerifySignatures()); }),
            ("presentation", b => { using var deck = PresentationDocument.Open(b); return (deck.IsSigned, deck.VerifySignatures()); }),
        })
        {
            var (signed, all) = open(OdfSigningKit.Sign(Plain(kind), new OdfSigning { Signer = Ann }));
            Is($"a {kind}", "True Ann: Untrusted", $"{signed} {Said(all)}");
            Is($"a {kind} that was changed", "Ann: Changed", Said(open(Changed(OdfSigningKit.Sign(Plain(kind), new OdfSigning { Signer = Ann }), Text("content.xml", "One", "Two"))).Item2));
        }
    }

    /// <summary>Signatures of the macros alone.</summary>
    void OfMacros()
    {
        var plain = Plain(macros: true);
        var file = OdfSigningKit.Sign(plain, new OdfSigning { Signer = Ben, Macros = true });
        using (var document = WordDocument.Open(file))
            Is("macros that are signed make no signed document", "False Ben of the macros: Untrusted", $"{document.IsSigned} {Said(document.VerifySignatures())}");
        Is("what they sign", "Basic/Standard/Module1.xml Basic/Standard/script-lb.xml Basic/script-lc.xml", string.Join(' ', Read(file).Single().SignedParts));
        Is("a word of the text", "Ben of the macros: Untrusted", Said(Changed(file, Text("content.xml", "Words", "Wards"))));
        Is("an entry more beside them", "Ben of the macros: Untrusted", Said(Changed(file, ("extra.txt", _ => [1]))));
        Is("a macro of a document within", "Ben of the macros: Untrusted", Said(Changed(file, ("Object 1/Basic/Standard/Module1.xml", _ => Bytes("<a/>")))));
        Is("a word of a macro", "Ben of the macros: Changed", Said(Changed(file, Text("Basic/Standard/Module1.xml", "End Sub", "Beep: End Sub"))));
        foreach (var folder in new[] { "Basic/Other/", "Dialogs/Standard/", "Scripts/python/" })
            Is($"another one in {folder}", "Ben of the macros: Changed", Said(Changed(file, (folder + "x.xml", _ => Bytes("<a/>")))));
        Is("one less", "Ben of the macros: Changed", Said(Changed(file, ("Basic/script-lc.xml", _ => null))));

        // The document's signature is of that of its macros too.
        var both = OdfSigningKit.Sign(file, new OdfSigning { Signer = Ann });
        Is("the document and its macros", "Ann: Untrusted, Ben of the macros: Untrusted", Said(both));
        Is("without the signature of the macros", "Ann: Changed", Said(Changed(both, (Macros, _ => null))));
        Is("the document without that of the macros", "Ann: Changed, Ben of the macros: Untrusted", Said(OdfSigningKit.Sign(file, new OdfSigning { Signer = Ann, Signs = n => n != Macros })));
    }

    /// <summary>Files with a password: signed is what is in the archive, enciphered.</summary>
    void Enciphered()
    {
        byte[] each, whole;
        using (var document = WordDocument.Open(Plain(macros: true)))
            each = document.ToArray(WordFormat.OpenDocument, "secret");
        each = OdfSigningKit.Sign(OdfSigningKit.Sign(each, new OdfSigning { Signer = Ben, Macros = true }), new OdfSigning { Signer = Ann });
        Is("each entry enciphered", "Ann: Untrusted, Ben of the macros: Untrusted", Said(each, "secret"));
        Refused<PasswordException>("without the password", () => Read(each));
        Is("an entry more beside those enciphered", "Ann: Changed, Ben of the macros: Untrusted", Said(Changed(each, ("extra.txt", _ => [1])), "secret"));
        Refused<PasswordException>("a wrong password", () => Read(each, "other"));
        Refused<InvalidDataException>("an enciphered picture that is damaged, though the password is right", () => Read(Changed(each, ("Pictures/one.bin", b => [.. b![..^1], (byte)(b[^1] ^ 1)])), "secret"));

        // Kept as it was opened with the same password, not with another one, nor without.
        using (var document = WordDocument.Open(each, "secret"))
        {
            Is("saved unchanged with its password", true, document.ToArray(WordFormat.OpenDocument, "secret").AsSpan().SequenceEqual(each));
            Is("saved unchanged with another", "", Said(document.ToArray(WordFormat.OpenDocument, "other"), "other"));
            Is("saved unchanged without one", "", Said(document.ToArray(WordFormat.OpenDocument)));
        }

        // Enciphered as a whole the file within is what was signed.
        whole = OdfCrypto.Whole(OdfSigningKit.Sign(OdfSigningKit.Sign(Plain(macros: true), new OdfSigning { Signer = Ben, Macros = true }), new OdfSigning { Signer = Ann }), "application/vnd.oasis.opendocument.text", "1.3", OdfLock.Of("secret")!);
        Is("the whole enciphered", "Ann: Untrusted, Ben of the macros: Untrusted", Said(whole, "secret"));
        Refused<PasswordException>("the whole without the password", () => Read(whole));
        using (var document = WordDocument.Open(whole, "secret"))
        {
            Is("the whole saved unchanged with its password", true, document.ToArray(WordFormat.OpenDocument, "secret").AsSpan().SequenceEqual(whole));
            Is("the whole saved unchanged without one", "Ann: Untrusted, Ben of the macros: Untrusted", Said(document.ToArray(WordFormat.OpenDocument)));
        }

        // Signatures that are enciphered themselves are of the file as it was before (ODF 1.3 part 2, 5.2).
        using (var package = OdfPackage.Closed(OdfSigningKit.Sign(Plain(macros: true), new OdfSigning { Signer = Ben, Macros = true })))
        {
            var writer = new OdfPackageWriter(package.MediaType!);
            foreach (var name in package.Names.Where(n => n is not ("mimetype" or "META-INF/manifest.xml")).ToList())
                writer.Add(name, package.TypeOf(name), package.Read(name));
            Is("a signature that is enciphered", "Ben of the macros: Untrusted", Said(writer.ToArray("secret"), "secret"));
        }
    }

    /// <summary>What saving does to signatures: unchanged a file stays as it is; changed it loses those of the document, not those of macros that are as they were.</summary>
    void Saved()
    {
        var both = OdfSigningKit.Sign(OdfSigningKit.Sign(Plain(macros: true), new OdfSigning { Signer = Ben, Macros = true }), new OdfSigning { Signer = Ann });
        using (var document = WordDocument.Open(both))
        {
            Is("saved unchanged", true, document.ToArray(WordFormat.OpenDocument).AsSpan().SequenceEqual(both));
            document.Insert(document.Beginning!.Value, 0, "New. ");
            Is("changed it is judged as it was opened", "True Ann: Untrusted, Ben of the macros: Untrusted", $"{document.IsSigned} {Said(document.VerifySignatures())}");
            var saved = document.ToArray(WordFormat.OpenDocument);
            Is("saved changed", "Ben of the macros: Untrusted", Said(saved));
            Is("the words are there", true, Encoding.UTF8.GetString(Entry(saved, "content.xml")).Contains("New. Words", StringComparison.Ordinal));
            Is("no entry of the signature is left", false, Has(saved, Document));
            Is("the macros' own one is as it was", true, Entry(saved, Macros).AsSpan().SequenceEqual(Entry(both, Macros)));
            var locked = document.ToArray(WordFormat.OpenDocument, "secret");
            Is("saved changed with a password", "Ben of the macros: Untrusted", Said(locked, "secret"));
            Refused<PasswordException>("which it has to be opened with", () => Read(locked, "other"));
            Is("in Office's format there are none", "", Said(document.ToArray(WordFormat.OpenXml)));
        }
        using (var package = OdfPackage.Open(both))
        {
            Is("a changed macro has no signature", false, Has(package.Again(new Dictionary<string, byte[]?> { ["Basic/Standard/Module1.xml"] = Bytes("<a/>") }, []), Macros));
            Is("nor do macros of which one is gone", false, Has(package.Again(new Dictionary<string, byte[]?> { ["Basic/Standard/Module1.xml"] = null }, []), Macros));
            Is("nor with one more", false, Has(package.Again(new Dictionary<string, byte[]?>(), [("Scripts/x.py", "", [1])]), Macros));
        }

        // One that did not hold when the file was opened does not stay either.
        var broken = Changed(both, Text("Basic/Standard/Module1.xml", "End Sub", "Beep: End Sub"));
        using (var document = WordDocument.Open(broken))
        {
            document.Insert(document.Beginning!.Value, 0, "New. ");
            Is("a signature that was wrong before", "", Said(document.ToArray(WordFormat.OpenDocument)));
        }
        var signed = OdfSigningKit.Sign(OdfSigningKit.Sign(Plain("spreadsheet", macros: true), new OdfSigning { Signer = Ben, Macros = true }), new OdfSigning { Signer = Ann });
        using (var book = Workbook.Open(signed))
        {
            Is("a workbook saved unchanged", true, book.ToArray(WorkbookFormat.OpenDocument).AsSpan().SequenceEqual(signed));
            book.Sheets[0].SetValue(0, 0, 8);
            using var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenDocument));
            Is("a workbook saved changed", "Ben of the macros: Untrusted", Said(again.VerifySignatures()));
        }
        signed = OdfSigningKit.Sign(Plain("presentation"), new OdfSigning { Signer = Ann });
        using (var deck = PresentationDocument.Open(signed))
        {
            Is("slides saved unchanged", true, deck.ToArray(PresentationFormat.OpenDocument).AsSpan().SequenceEqual(signed));
            deck.Insert(deck.Slides[0].Bodies[0].Paragraphs[0], 0, "New ");
            using var again = PresentationDocument.Open(deck.ToArray(PresentationFormat.OpenDocument));
            Is("slides saved changed", "", Said(again.VerifySignatures()));
        }
    }

    /// <summary>What the engine signs itself.</summary>
    void Signed(string folder)
    {
        DocumentSigner By(X509Certificate2 certificate, SignatureScope scope = SignatureScope.Document) => new(certificate) { Time = Noon, Scope = scope };
        const string comment = "Seen & <found> \"right\" 'so'\r\nä\t\U0001F600";
        using var document = WordDocument.Open(Plain(macros: true));
        var file = document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [By(Ann), new DocumentSigner(Ben) { Comment = comment, Time = new DateTimeOffset(2026, 3, 4, 12, 0, 0, TimeSpan.FromHours(5)) }] });
        var both = Read(file);
        Is("signed by two", "Ann: Untrusted, Ben: Untrusted", Said(both));
        Is("trusted by their certificates", "Ann: Valid, Ben: Valid", Said(Read(file, trust: Trusting(Ann, Ben))));
        Is("all is signed", "Basic/Standard/Module1.xml Basic/Standard/script-lb.xml Basic/script-lc.xml META-INF/manifest.xml Pictures/one.bin content.xml mimetype styles.xml", string.Join(' ', both[0].SignedParts.Order(StringComparer.Ordinal)));
        Is("the times", $"{Noon:u} {Noon.AddHours(-5):u}", $"{both[0].Time:u} {both[1].Time:u}");
        Is("the comments", $"- {comment}", $"{both[0].Comment ?? "-"} {both[1].Comment}");
        Is("the markup names the version, as the standard wants it", true, Encoding.UTF8.GetString(Entry(file, Document)).Contains(" dsig:version=\"1.3\"", StringComparison.Ordinal));
        Is("the manifest does not name the signatures, as LibreOffice's does not", false, Encoding.UTF8.GetString(Entry(file, "META-INF/manifest.xml")).Contains("documentsignatures", StringComparison.Ordinal));
        Is("a changed copy", "Ann: Changed, Ben: Changed", Said(Changed(file, Text("content.xml", "Words", "Wards"))));

        // The document and its macros, and one more signature beside those that are there.
        file = document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [By(Ann), By(Ben, SignatureScope.Macros)] });
        Is("the document and its macros", "Ann: Untrusted, Ben of the macros: Untrusted", Said(file));
        using (var again = WordDocument.Open(file))
        {
            Is("signed once more", "Ann: Untrusted, Ben: Untrusted, Ben of the macros: Untrusted", Said(again.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [By(Ben)] })));
            Is("the macros signed once more, which the document's signature did not sign", "Ben of the macros: Untrusted, Ann of the macros: Untrusted", Said(again.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [By(Ann, SignatureScope.Macros)] })));
            again.Insert(again.Beginning!.Value, 0, "New. ");
            Is("signed when changed", "Ann: Untrusted, Ben of the macros: Untrusted", Said(again.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [By(Ann)] })));
        }
        using (var theirs = WordDocument.Open(OdfSigningKit.Sign(Plain(), new OdfSigning { Signer = Ann, Space = OdfSignatures.Older })))
            Is("beside LibreOffice's own", "Ann: Untrusted, Ben: Untrusted", Said(theirs.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [By(Ben)] })));

        // With a password.
        file = document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Password = "secret", Signers = [By(Ann)] });
        Is("with a password", "Ann: Untrusted", Said(file, "secret"));
        Is("each entry is enciphered then", true, Has(file, "content.xml") && Entry(file, "content.xml")[0] != '<');
        file = document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Password = "secret", Signers = [By(Ann), By(Ben, SignatureScope.Macros)] });
        Is("the document and its macros, with a password", "Ann: Untrusted, Ben of the macros: Untrusted", Said(file, "secret"));

        // Workbooks and slides, by the names of files too.
        using (var book = Workbook.Open(Plain("spreadsheet")))
        {
            foreach (var (name, password) in new[] { ("a.ods", ""), ("b.ods", "secret"), ("c.ots", "") })
            {
                book.Save(Path.Combine(folder, name), new OpenDocumentSecurity { Password = password, Signers = [By(Ann), By(Ben)] });
                using var again = Workbook.Open(File.ReadAllBytes(Path.Combine(folder, name)), password);
                Is($"{name} {password}", "7 Ann: Untrusted, Ben: Untrusted", $"{again.Sheets[0].Text(0, 0)} {Said(again.VerifySignatures())}");
            }
            using var array = Workbook.Open(book.ToArray(WorkbookFormat.OpenDocument, new OpenDocumentSecurity { Password = "secret", Signers = [By(Ann)] }), "secret");
            Is("a workbook's bytes", "Ann: Untrusted", Said(array.VerifySignatures()));
        }
        using (var deck = PresentationDocument.Open(Plain("presentation")))
        {
            foreach (var (name, password) in new[] { ("a.odp", ""), ("b.odp", "secret"), ("c.odg", ""), ("d.otp", "") })
            {
                deck.Save(Path.Combine(folder, name), new OpenDocumentSecurity { Password = password, Signers = [By(Ann)] });
                using var again = PresentationDocument.Open(File.ReadAllBytes(Path.Combine(folder, name)), password);
                Is($"{name} {password}", "Ann: Untrusted", Said(again.VerifySignatures()));
            }
            using var array = PresentationDocument.Open(deck.ToArray(PresentationFormat.OpenDocumentDrawing, new OpenDocumentSecurity { Signers = [By(Ann)] }));
            Is("a drawing's bytes", "Ann: Untrusted", Said(array.VerifySignatures()));
        }
        foreach (var (name, password) in new[] { ("a.odt", ""), ("b.odt", "secret"), ("c.ott", "") })
        {
            document.Save(Path.Combine(folder, name), new OpenDocumentSecurity { Password = password, Signers = [By(Ann)] });
            Is($"{name} {password}", "Ann: Untrusted", Said(File.ReadAllBytes(Path.Combine(folder, name)), password));
        }
        document.Save(Path.Combine(folder, "d.docx"), new OpenDocumentSecurity { Password = "secret" });
        Is("a password alone, for Office too", "", Said(File.ReadAllBytes(Path.Combine(folder, "d.docx")), "secret"));

        // Every kind of key; the certificates of the authorities that go with the signature.
        foreach (var key in new[] { "p256", "p384", "p521" })
        {
            using var root = SigningKit.Certificate("CN=Root", key, authority: true);
            using var middle = SigningKit.Certificate("CN=Middle", key, root, authority: true);
            using var own = SigningKit.Certificate("CN=Cat Example", key, middle);
            using var plain = WordDocument.Open(Plain());
            var signed = plain.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [new DocumentSigner(own) { Authorities = [new SignerCertificate(middle.RawData)] }] });
            Is($"{key}: with the authorities between", "Cat: Valid", Said(Read(signed, trust: Trusting(root))));
            Is($"{key}: without them", "Cat: Untrusted", Said(Read(plain.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [new DocumentSigner(own)] }), trust: Trusting(root))));
        }

        // A key that .NET does not have.
        using var elsewhere = Ben.GetECDsaPrivateKey()!;
        Is("signed by a function", "Ben: Untrusted", Said(document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [new DocumentSigner(new SignerCertificate(Ben.RawData), b => elsewhere.SignData(b, HashAlgorithmName.SHA256))] })));

        // A database, whose tables read as sheets.
        using (var data = Workbook.Open(Database()))
        {
            Is("a database is not signed", false, data.IsSigned);
            using var again = Workbook.Open(data.ToArray(WorkbookFormat.Database, new OpenDocumentSecurity { Signers = [By(Ann)] }));
            Is("a signed one", "True Ann: Untrusted", $"{again.IsSigned} {Said(again.VerifySignatures())}");
        }
    }

    /// <summary>A database without tables.</summary>
    static byte[] Database()
    {
        var writer = new OdfPackageWriter("application/vnd.oasis.opendocument.base");
        writer.Add("content.xml", "text/xml", Bytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:db=\"urn:oasis:names:tc:opendocument:xmlns:database:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" office:version=\"1.3\"><office:body><office:database>"
            + "<db:data-source><db:connection-data><db:connection-resource xlink:type=\"simple\" xlink:href=\"sdbc:embedded:hsqldb\"/></db:connection-data></db:data-source></office:database></office:body></office:document-content>"));
        return writer.ToArray();
    }

    /// <summary>What cannot be signed.</summary>
    void Refusals()
    {
        using var document = WordDocument.Open(Plain());
        var security = new OpenDocumentSecurity { Signers = [new DocumentSigner(Ann)] };
        using (var office = WordDocument.Open(document.ToArray(WordFormat.OpenXml, security)))
            Is("a file of Office is signed as Office does it", (true, true), (office.IsSigned, office.VerifySignatures().Single().Holds));
        Refused<NotSupportedException>("one XML document", () => document.Save("a.fodt", security));
        Is("nothing was written of it", false, File.Exists("a.fodt"));
        Refused<InvalidOperationException>("macros where there are none", () => document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [new DocumentSigner(Ann) { Scope = SignatureScope.Macros }] }));
        using (var alone = X509CertificateLoader.LoadCertificate(Ann.RawData))
            Refused<ArgumentException>("a certificate without its key", () => _ = new DocumentSigner(alone));
        using var wrong = RSA.Create(2048);
        Refused<CryptographicException>("a key of another certificate", () => document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [new DocumentSigner(new SignerCertificate(Ann.RawData), b => wrong.SignData(b, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1))] }));
        using var flat = WordDocument.Open(Bytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?>{Start.Replace("document-content", "document", StringComparison.Ordinal).Replace("office:version", "office:mimetype=\"application/vnd.oasis.opendocument.text\" office:version", StringComparison.Ordinal)}<office:text><text:p>Words</text:p></office:text></office:body></office:document>"));
        Is("a file that is one XML document has no signatures", "False 0", $"{flat.IsSigned} {flat.VerifySignatures().Count}");
    }

    /// <summary>The names of entries in a signature: LibreOffice holds them against the entries' as they are written.</summary>
    void Names()
    {
        string Written(string name)
        {
            using var document = WordDocument.Open(Plain(more: ($"Pictures/{name}", "application/octet-stream", [1])));
            var file = document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [new DocumentSigner(Ann)] });
            Is($"signed with {name}", "Ann: Untrusted", Said(file));
            var text = Encoding.UTF8.GetString(Entry(file, Document));
            var at = text.IndexOf("Pictures/", text.IndexOf("Pictures/one.bin", StringComparison.Ordinal) + 1, StringComparison.Ordinal) + 9;
            return text[at..text.IndexOf('"', at)];
        }
        Is("a blank", "a%20b", Written("a b"));
        Is("what an address may hold", "a+b;c@d=e$f,g!h~i*j(k)l", Written("a+b;c@d=e$f,g!h~i*j(k)l"));
        Is("what it may not", "a%23b%25c%5Bd%5D", Written("a#b%c[d]"));
        Is("other letters", "%C3%A4%E6%97%A5", Written("ä日"));

        // Whatever a signature writes, it is the entry of that name.
        var file = Plain(more: ("Pictures/a b%20.bin", "application/octet-stream", [1]));
        Is("written as it is", "Ann: Untrusted", Said(OdfSigningKit.Sign(file, new OdfSigning { Signer = Ann, Address = n => n })));
        Is("written as an address", "Ann: Untrusted", Said(OdfSigningKit.Sign(file, new OdfSigning { Signer = Ann, Address = n => string.Join('/', n.Split('/').Select(Uri.EscapeDataString)) })));
    }

    /// <summary>Signatures made to mislead or to keep a reader busy, and damaged ones: judged or passed over, never good, and never an exception on opening.</summary>
    void Hostile()
    {
        var file = OdfSigningKit.Sign(Plain(), new OdfSigning { Signer = Ann });
        string Judged(Func<string, string> change) => Changed(file, (Document, b => Bytes(change(Encoding.UTF8.GetString(b!))))) is var changed && Read(changed) is var all ? all.Count == 0 ? "none" : string.Join(' ', all.Select(s => s.State).Distinct()) : "";
        string After(string more) => Judged(x => x.Replace("</SignedInfo>", more + "</SignedInfo>", StringComparison.Ordinal));
        string Reference(string address, string transform = "", string hash = "http://www.w3.org/2001/04/xmlenc#sha256") => $"<Reference URI=\"{address}\">{transform}<DigestMethod Algorithm=\"{hash}\"/><DigestValue>AAAA</DigestValue></Reference>";
        Is("nothing in the entry", "Unreadable", Judged(_ => ""));
        Is("no XML", "Unreadable", Judged(_ => "no XML"));
        Is("another root", "none", Judged(_ => "<a/>"));
        Is("an empty root, which is left where the last signature was taken away", "none", Judged(_ => $"<document-signatures xmlns=\"{OdfSignatures.Space}\"/>"));
        using (var document = WordDocument.Open(Changed(file, (Document, _ => Bytes($"<document-signatures xmlns=\"{OdfSignatures.Space}\"/>")))))
        {
            Is("which is no signature", false, document.IsSigned);
            Is("signed all the same", "Ben: Untrusted", Said(document.ToArray(WordFormat.OpenDocument, new OpenDocumentSecurity { Signers = [new DocumentSigner(Ben)] })));
        }
        Is("cut short", "Unreadable", Judged(x => x[..^40]));
        Is("entities", "Unreadable", Judged(x => x.Replace("<document-signatures", "<!DOCTYPE x [<!ENTITY a \"b\"><!ENTITY c \"&a;&a;&a;&a;\">]><document-signatures", StringComparison.Ordinal)));
        Is("elements deep in each other", "Unreadable", Judged(x => x.Replace("</Signature>", string.Concat(Enumerable.Repeat("<a>", 100_000)) + string.Concat(Enumerable.Repeat("</a>", 100_000)) + "</Signature>", StringComparison.Ordinal)));
        Is("larger than signatures are", "Unreadable", Judged(x => x + new string(' ', SignatureReader.Largest)));
        Is("references beyond number", "Unreadable", After(string.Concat(Enumerable.Repeat(Reference("content.xml"), SignatureReader.References + 1))));
        Is("one entry in ten thousand ways", "Changed", After(string.Concat(Enumerable.Range(0, 10_000).Select(i => Reference("content.xml",
            $"<Transforms><Transform Algorithm=\"http://www.w3.org/2001/10/xml-exc-c14n#\"><InclusiveNamespaces xmlns=\"http://www.w3.org/2001/10/xml-exc-c14n#\" PrefixList=\"p{i}\"/></Transform></Transforms>")))));
        Is("signatures beyond number", SignatureReader.Most, Read(Changed(file, (Document, b => Bytes(Encoding.UTF8.GetString(b!) is var text && text.IndexOf("<Signature ", StringComparison.Ordinal) is var at && text.LastIndexOf("</document", StringComparison.Ordinal) is var end
            ? text[..at] + string.Concat(Enumerable.Repeat("<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"/>", 5000)) + text[end..] : "")))).Count);
        Is("places outside of the file", "Changed", After(Reference("../../other.txt")));
        Is("an address of the web", "Changed", After(Reference("http://example.com/x")));
        Is("an address that is none", "Changed", After(Reference("%ZZ%")));
        Is("an object that is not there", "Changed", After(Reference("#nothing")));
        Is("an empty name", "Changed", After(Reference("")));
        Is("another transformation", "Unreadable", After(Reference("content.xml", "<Transforms><Transform Algorithm=\"http://www.w3.org/TR/1999/REC-xslt-19991116\"/></Transforms>")));
        Is("another kind of digest", "Unreadable", After(Reference("content.xml", hash: "http://www.w3.org/2001/04/xmldsig-more#md5")));
        Is("an object twice", "Changed", Judged(x => x.Replace("</Signature>", "<Object Id=\"ID_date\"/></Signature>", StringComparison.Ordinal)));
        Is("no certificate, but bytes", "Unreadable", Judged(x => x.Replace("<X509Certificate>MII", "<X509Certificate>AAA", StringComparison.Ordinal)));
        Is("a number of a million digits beside two certificates", "Untrusted", string.Join(' ', Read(OdfSigningKit.Sign(Plain(), new OdfSigning { Signer = Ann, Others = [Ben], Properties = false, After = s =>
            s.Insert(s.IndexOf("<X509SerialNumber>", StringComparison.Ordinal) + 18, new string('9', 1_000_000)) })).Select(s => s.State)));
        Is("XML that is none", "Changed", string.Join(' ', Read(Changed(file, ("styles.xml", _ => Bytes("<a>")))).Select(s => s.State)));

        // A signature that cannot be read keeps nobody from saving, and goes with a change.
        using var broken = WordDocument.Open(Changed(file, (Document, _ => Bytes("no XML"))));
        Is("a broken one says that the document is signed", true, broken.IsSigned);
        broken.Insert(broken.Beginning!.Value, 0, "New. ");
        Is("and goes when the document is changed", "", Said(broken.ToArray(WordFormat.OpenDocument)));
    }
}
