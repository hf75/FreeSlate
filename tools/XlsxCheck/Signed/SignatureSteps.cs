using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;

namespace XlsxCheck.Signed;

/// <summary>
/// The digital signatures of files: that the engine judges the signed workbooks Excel was asked about as Excel does
/// (questions/signatures.tsv), who is trusted, what saving does to signatures, and damaged and hostile ones.
/// </summary>
sealed partial class SignatureSteps : SmallSteps
{
    public override string Name => "signatures";

    const string Sheet = "/xl/worksheets/sheet1.xml", First = "/_xmlsignatures/sig1.xml";

    public override void Run(string folder)
    {
        AsExcel();
        Stricter();
        Kinds();
        Said();
        Trust();
        Making();
        Lines();
        Saving(folder);
        Hostile();
        Forms();
    }

    static IReadOnlyList<PackageSignature> Read(byte[] file, SignatureTrust? trust = null)
    {
        using var book = Workbook.Open(file);
        return book.VerifySignatures(trust);
    }

    /// <summary>Each case of <see cref="SignatureCases"/> by the lines of Excel's answers.</summary>
    void AsExcel()
    {
        var answers = File.ReadAllLines(SignatureTruth.PathOf).Where(l => l.Length > 0 && l[0] != '#').Select(l => l.Split('\t')).ToLookup(f => f[0]);
        foreach (var (name, file) in SignatureCases.All)
        {
            var wanted = answers[name].ToList();
            if (wanted is [[_, "not opened", ..]])
                continue;
            var got = Read(file());
            Is($"{name}: signatures", wanted.Count(f => f[1] != "unsigned"), got.Count);
            // Excel names the signatures in an order of its own.
            foreach (var (answer, signature) in wanted.Where(f => f[1] != "unsigned").OrderBy(f => f.ElementAtOrDefault(3) ?? "", StringComparer.Ordinal).Zip(got.OrderBy(s => s.Certificate?.Name ?? "", StringComparer.Ordinal)))
            {
                string At(int field) => answer.ElementAtOrDefault(field) ?? "";
                // Excel has two words for a signature that does not hold: one that leaves out something it has to cover it calls an error,
                // mostly. One whose certificate cannot be told it calls changed, and an error the certificate.
                var said = signature.State switch { SignatureState.Unreadable => "broken error", SignatureState.Changed => "broken untrusted", _ => "valid untrusted" };
                Is($"{name}: verdict ({string.Join(" ", signature.Findings)})", $"{(At(1) is "modified" or "error" ? "broken" : At(1))} {At(2)}", said);
                if (signature.Certificate == null)
                    continue;
                Is($"{name}: signer", At(3), signature.Signer);
                Is($"{name}: issuer", At(4), signature.Certificate.IssuerName);
                Is($"{name}: comment", At(6), signature.Comment ?? "");
                if (signature.Holds)
                    Is($"{name}: time", At(7).Contains("expired", StringComparison.Ordinal), signature.State == SignatureState.Expired);
            }
        }
    }

    /// <summary>What Excel lets pass and the engine does not.</summary>
    void Stricter()
    {
        var answers = File.ReadAllLines(SignatureTruth.PathOf).Select(l => l.Split('\t')).ToLookup(f => f[0]);
        foreach (var (name, file) in SignatureCases.Lenient)
        {
            var got = Read(file())[0];
            Is($"{name}: Excel", "valid", answers[name].Single()[1]);
            Is($"{name}: the engine", false, got.Holds);
            Is($"{name}: says why", true, got.Findings.Count > 0);
        }
        Is("a comment nobody signed, which Excel shows", "Untrusted ", $"{States(SignatureCases.Commented())} {Read(SignatureCases.Commented())[0].Comment}");

        // A whole workbook beside the signed one, by a relationship Office does not know: the engine would open it.
        using var other = Workbook.Create("Other");
        other.Sheets[0]["A1"] = "nobody signed this";
        using var package = OpcPackage.Open(other.ToArray());
        var changes = new List<(string, Func<byte[]?, byte[]?>)>
        {
            SigningKit.Text("/_rels/.rels", t => new System.Text.RegularExpressions.Regex("<Relationship ").Replace(t, "<Relationship Id=\"rIdOther\" Type=\"http://example.com/officeDocument\" Target=\"other/workbook.xml\"/><Relationship ", 1)),
            SigningKit.Text(OpcPackage.ContentTypesPart, t => t.Replace("</Types>", "<Override PartName=\"/other/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/></Types>", StringComparison.Ordinal)),
        };
        foreach (var name in package.PartNames.Where(n => n.StartsWith("/xl/", StringComparison.Ordinal)))
        {
            var bytes = package.ReadBytes(name);
            changes.Add(("/other/" + name["/xl/".Length..], _ => bytes));
        }
        var masked = SigningKit.Change(SignatureCases.All[0].File(), [.. changes]);
        using var book = Workbook.Open(masked);
        Is("another workbook in a signed one", "Other Changed", $"{book.Sheets[0].Name} {States(masked)}");
    }

    /// <summary>
    /// Which relationships may be put into a signed file without its signature noticing: as Word, PowerPoint and Excel have it, but for those of types they do not
    /// know that end in the word of one that counts: by that word the engine would read them.
    /// </summary>
    void Kinds()
    {
        var answers = SignatureTruth.KindsAnswered().ToList();
        static string Word(string type) => type[(type.LastIndexOf('/') + 1)..];
        var words = answers.Where(a => a.Verdict != "valid").Select(a => Word(a.Type)).Append("officeDocument").ToHashSet();
        foreach (var (type, kind, external, verdict) in answers)
        {
            var alike = words.Contains(Word(type)) && !(Word(type) == "customXml" && (external || kind.Equals("application/xml", StringComparison.OrdinalIgnoreCase)));
            Is($"a link of {type} to {(external ? "somewhere else" : kind)}", alike ? "error" : verdict, Read(SignatureCases.Linked(type, kind, external))[0].Holds ? "valid" : "error");
        }
        // The letters of a kind: of each that Office knows its own, of any other those of the file.
        foreach (var (kind, alone, both) in SignatureTruth.LettersAnswered())
        {
            var other = string.Concat(kind.Select(c => char.IsAsciiLetterLower(c) ? char.ToUpperInvariant(c) : char.ToLowerInvariant(c)));
            var wanted = alone.StartsWith("valid", StringComparison.Ordinal) ? "known" : both switch { "valid" => "unknown", "error" => "known in other letters", _ => "another's old name" };
            Is($"the letters of {kind}", wanted, SignedKinds.Spelled(kind) is var said && said == kind ? SignedKinds.Spelled(other) == kind ? "known" : SignedKinds.Spelled(other) == other ? "unknown" : "?"
                : said.Equals(kind, StringComparison.OrdinalIgnoreCase) ? "known in other letters" : "another's old name");
        }
        Is("kinds alike", 41, answers.Count(a => a.Verdict == "valid" && words.Contains(Word(a.Type)) && !(Word(a.Type) == "customXml" && (a.External || a.Kind.Equals("application/xml", StringComparison.OrdinalIgnoreCase)))));
    }

    void Said()
    {
        var second = Read(SignatureCases.All.First(c => c.Name == "twice").File())[1];
        Is("said: comment", "seen", second.Comment);
        Is("said: commitment", SignatureCommitment.Approved, second.Commitment);
        Is("said: commitment in words", "A commitment", second.CommitmentText);
        Is("said: role", "reviewer", second.Role);
        Is("said: time", new DateTimeOffset(2026, 3, 4, 5, 6, 7, TimeSpan.Zero), second.Time!.Value);
        Is("said: subject", "CN=Ben Example, O=Example", second.Certificate!.Subject);
        Is("said: parts", true, second.SignedParts.Contains(Sheet) && second.SignedParts.Contains("/_rels/.rels") && !second.SignedParts.Contains("/docProps/core.xml"));
        var line = Guid.Parse("{8C0D5F3E-1A2B-4C3D-9E8F-001122334455}");
        var signed = Read(SigningKit.Sign(SignatureCases.Plain(), new Signing { Signer = SignatureCases.Ann, Line = line, Text = "Ann E." }))[0];
        Is("said: line", line, signed.Line ?? Guid.Empty);
        Is("said: text on the line", "Ann E.", signed.Text);

        using var lined = Workbook.Open(SignatureCases.Lined());
        var place = lined.SignatureLines.Single();
        Is("line: id", SignatureCases.Line, place.Id);
        Is("line: signer", "Ann & Example, Chair, ann@example.com", $"{place.Signer}, {place.Title}, {place.Address}");
        Is("line: instructions", "Read it first.", place.Instructions);
        Is("line: comments", true, place.AllowsComments);
    }

    void Trust()
    {
        static DateTime Day(int year) => new(year, 1, 1, 0, 0, 0, DateTimeKind.Utc);

        foreach (var (key, hash) in new[] { ("rsa", "sha256"), ("rsa", "sha512"), ("p256", "sha256"), ("p384", "sha384"), ("p521", "sha512") })
        {
            var root = SigningKit.Certificate("CN=Root", key, authority: true, hash: hash);
            var middle = SigningKit.Certificate("CN=Middle", key, root, authority: true, hash: hash);
            var signer = SigningKit.Certificate("CN=Ann", key, middle, usage: X509KeyUsageFlags.DigitalSignature, hash: hash);
            var file = SigningKit.Sign(SignatureCases.Plain(), new Signing { Signer = signer, Others = [middle] });
            var alone = SigningKit.Sign(SignatureCases.Plain(), new Signing { Signer = signer });
            SignatureState State(byte[] signed, SignatureTrust? trust) => Read(signed, trust)[0].State;
            Is($"{key} {hash}: the root is trusted", SignatureState.Valid, State(file, new SignatureTrust { Roots = [Of(root)] }));
            Is($"{key} {hash}: the signer is trusted", SignatureState.Valid, State(file, new SignatureTrust { Roots = [Of(signer)] }));
            Is($"{key} {hash}: nobody is trusted", SignatureState.Untrusted, State(file, null));
            Is($"{key} {hash}: another of the root's name", SignatureState.Untrusted, State(file, new SignatureTrust { Roots = [Of(SigningKit.Certificate("CN=Root", key, authority: true))] }));
            Is($"{key} {hash}: one between is missing", SignatureState.Untrusted, State(alone, new SignatureTrust { Roots = [Of(root)] }));
            Is($"{key} {hash}: the host brings it", SignatureState.Valid, State(alone, new SignatureTrust { Roots = [Of(root)], Others = [Of(middle)] }));
            Is($"{key} {hash}: later", SignatureState.Expired, State(file, new SignatureTrust { Roots = [Of(root)], Time = Day(2046) }));
            Is($"{key} {hash}: before", SignatureState.Expired, State(file, new SignatureTrust { Roots = [Of(root)], Time = Day(2019) }));
        }
        var trusted = SigningKit.Certificate("CN=Root", authority: true);
        SignatureState By(X509Certificate2 between, SignatureTrust? trust = null) =>
            Read(SigningKit.Sign(SignatureCases.Plain(), new Signing { Signer = SigningKit.Certificate("CN=Ann", issuer: between), Others = [between] }), trust ?? new SignatureTrust { Roots = [Of(trusted)] })[0].State;
        Is("one between that is no authority", SignatureState.Untrusted, By(SigningKit.Certificate("CN=Middle", issuer: trusted)));
        Is("one between that may not give certificates", SignatureState.Untrusted, By(SigningKit.Certificate("CN=Middle", issuer: trusted, authority: true, usage: X509KeyUsageFlags.DigitalSignature)));
        Is("one between that is past its time", SignatureState.Untrusted, By(SigningKit.Certificate("CN=Middle", issuer: trusted, authority: true, from: Day(2020), to: Day(2021))));
        Is("a key that may not sign", SignatureState.Untrusted,
            Read(SigningKit.Sign(SignatureCases.Plain(), new Signing { Signer = SigningKit.Certificate("CN=Ann", issuer: trusted, usage: X509KeyUsageFlags.KeyEncipherment) }), new SignatureTrust { Roots = [Of(trusted)] })[0].State);
    }

    void Saving(string folder)
    {
        var signed = SignatureCases.All.First(c => c.Name == "twice").File();
        using (var book = Workbook.Open(signed))
        {
            Is("a signed workbook says so", true, book.IsSigned);
            using var same = new MemoryStream();
            book.Save(same);
            Is("saved unchanged it stays signed", "Untrusted Untrusted", States(same.ToArray()));
            book.Save(Path.Combine(folder, "kept.xlsx"), "secret");
            using (var locked = Workbook.Open(File.ReadAllBytes(Path.Combine(folder, "kept.xlsx")), "secret"))
                Is("with a password too", 2, locked.VerifySignatures().Count);
            book.Save(Path.Combine(folder, "kind.xltx"));
            Is("not as a template, which is another kind of file", "", States(File.ReadAllBytes(Path.Combine(folder, "kind.xltx"))));
            book.History.Begin("a change");
            book.Sheets[0].SetValue(0, 0, 100);
            Is("changed it is judged as it was opened", "Untrusted Untrusted", string.Join(' ', book.VerifySignatures().Select(s => s.State)));
            var changed = book.ToArray();
            Is("saved changed it is not signed", "", States(changed));
            using (var package = OpcPackage.Open(changed))
            {
                Is("nothing of the signatures is left", "", string.Join(' ', package.PartNames.Where(n => n.Contains("signature", StringComparison.OrdinalIgnoreCase))));
                Is("nor of their relationship and types", false, new[] { "/_rels/.rels", OpcPackage.ContentTypesPart }.Any(p => Encoding.UTF8.GetString(package.ReadBytes(p)).Contains("sig1.xml", StringComparison.Ordinal)
                    || Encoding.UTF8.GetString(package.ReadBytes(p)).Contains("digital-signature/", StringComparison.Ordinal)));
            }
            book.History.Undo();
            Is("undone it is signed again", "Untrusted Untrusted", States(book.ToArray()));
            book.SetProperties(new DocumentProperties { Title = "Another" });
            Is("other properties are a change", "", States(book.ToArray()));
        }
        using (var plain = Workbook.Open(SignatureCases.Plain()))
            Is("an unsigned workbook says so", false, plain.IsSigned);

        // Documents and presentations: as they were, byte for byte, or without a trace of a signature.
        var word = SigningKit.Sign(Document(), new Signing { Signer = SignatureCases.Ann });
        using (var document = WordDocument.Open(word))
        {
            Saved("a document", word, document.IsSigned, () => document.ToArray(WordFormat.OpenXml), password => document.ToArray(WordFormat.OpenXml, password), path => document.Save(path), () => document.Insert(document.Beginning!.Value, 0, "New"), () => document.Undo(), () => document.Redo());
            using var other = WordDocument.Open(document.ToArray(WordFormat.OpenDocument));
            Is("a document as one of OpenDocument is not signed", false, other.IsSigned);
        }
        var deck = SigningKit.Sign(Deck(), new Signing { Signer = SignatureCases.Ann });
        using (var show = PresentationDocument.Open(deck))
        {
            Saved("a presentation", deck, show.IsSigned, () => show.ToArray(), password => show.ToArray(password: password), path => show.Save(path), () => show.DuplicateSlide(show.Slides[0].Id), () => show.Undo(), () => show.Redo());
            using var other = PresentationDocument.Open(show.ToArray(PresentationFormat.OpenDocument));
            Is("a presentation as one of OpenDocument is not signed", false, other.IsSigned);
        }

        void Saved(string what, byte[] file, bool isSigned, Func<byte[]> bytes, Func<string, byte[]> locked, Action<string> save, Action change, Func<bool> undo, Func<bool> redo)
        {
            Is($"{what} that is signed says so", true, isSigned);
            Is($"{what} saved unchanged", true, Alike(file, bytes()));
            save(Path.Combine(folder, "same.file"));
            Is($"{what} saved unchanged as a file", true, Alike(file, File.ReadAllBytes(Path.Combine(folder, "same.file"))));
            Is($"{what} saved with a password", "Untrusted", States(locked("secret"), password: "secret"));
            change();
            var changed = bytes();
            Is($"{what} saved changed", "", States(changed));
            using (var package = OpcPackage.Open(changed))
                Is($"{what} has nothing left of the signature", false, package.PartNames.Any(n => n.Contains("signature", StringComparison.OrdinalIgnoreCase)) || new[] { "/_rels/.rels", OpcPackage.ContentTypesPart }.Any(p => Encoding.UTF8.GetString(package.ReadBytes(p)).Contains("signature", StringComparison.OrdinalIgnoreCase)));
            Is($"{what} whose change was undone", true, undo() && Alike(file, bytes()));
            Is($"{what} changed again", "", redo() ? States(bytes()) : "not done");
        }
    }

    /// <summary>Whether two packages have the same parts with the same bytes.</summary>
    static bool Alike(byte[] file, byte[] saved)
    {
        using var one = OpcPackage.Open(file);
        using var other = OpcPackage.Open(saved);
        return one.PartNames.Order(StringComparer.Ordinal).SequenceEqual(other.PartNames.Order(StringComparer.Ordinal)) && one.PartNames.All(n => one.ReadBytes(n).AsSpan().SequenceEqual(other.ReadBytes(n)));
    }

    /// <summary>Files made to mislead or to keep a reader busy: judged at once, and never as good.</summary>
    void Hostile()
    {
        var plain = SignatureCases.All.First(c => c.Name == "plain").File();
        PackageSignature Judged(Func<string, string> change) => Read(SigningKit.Change(plain, SigningKit.Text(First, change)))[0];
        var clock = Stopwatch.StartNew();
        Is("a document type", SignatureState.Unreadable, Judged(x => x.Replace("<Signature ", "<!DOCTYPE x [<!ENTITY a \"b\">]><Signature ", StringComparison.Ordinal)).State);
        Is("elements deep in each other", SignatureState.Unreadable, Judged(x => x.Replace("</Signature>", string.Concat(Enumerable.Repeat("<a>", 100_000)) + string.Concat(Enumerable.Repeat("</a>", 100_000)) + "</Signature>", StringComparison.Ordinal)).State);
        Is("an object twice", SignatureState.Changed, Judged(x => x.Replace("</Signature>", "<Object Id=\"idPackageObject\"><Manifest/></Object></Signature>", StringComparison.Ordinal)).State);
        Is("parts beyond number", SignatureState.Unreadable, Judged(x => x.Replace("</Manifest>", string.Concat(Enumerable.Repeat("<Reference URI=\"/xl/workbook.xml\"><DigestMethod Algorithm=\"http://www.w3.org/2000/09/xmldsig#sha1\"/><DigestValue>AAAA</DigestValue></Reference>", 120_000)) + "</Manifest>", StringComparison.Ordinal)).State);
        Is("another kind of digest", SignatureState.Unreadable, Judged(x => x.Replace("http://www.w3.org/2001/04/xmlenc#sha256", "http://www.w3.org/2001/04/xmldsig-more#md5", StringComparison.Ordinal)).State);
        Is("another transformation", SignatureState.Unreadable, Judged(x => x.Replace("http://schemas.openxmlformats.org/package/2006/RelationshipTransform", "http://www.w3.org/TR/1999/REC-xslt-19991116", StringComparison.Ordinal)).State);
        Is("no certificate, but bytes", SignatureState.Unreadable, Judged(x => x.Replace("<X509Certificate>MII", "<X509Certificate>AAA", StringComparison.Ordinal)).State);
        Is("all that at once", true, clock.Elapsed < TimeSpan.FromSeconds(20));

        // Before a signature: links without ids, and links that lead to nothing, beyond number.
        clock.Restart();
        const string link = "<Relationship Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"";
        var many = SigningKit.Change(SignatureCases.Plain(), SigningKit.Text("/xl/_rels/workbook.xml.rels", x => x.Replace("</Relationships>",
            string.Concat(Enumerable.Repeat(link + "theme/theme1.xml\"/>", 40_000)) + string.Concat(Enumerable.Range(1, 40_000).Select(i => $"{link}gone{i}.xml\" Id=\"gone{i}\"/>")) + "</Relationships>", StringComparison.Ordinal)));
        Is("signed with links beyond number", "Untrusted", States(OfficeSignatures.Sign(many, new DocumentSigner(SignatureCases.Ann))));
        Is("and that at once", true, clock.Elapsed < TimeSpan.FromSeconds(20));

        // A document whose elements lie within each other without end, changed: what is read again of it is read only so deep as all of it was.
        const int deep = 20_000;
        var nested = SigningKit.Change(Document(), SigningKit.Text("/word/document.xml", x => x.Replace("<w:body>",
            "<w:body><w:p>" + string.Concat(Enumerable.Repeat("<w:smartTag w:uri=\"u\" w:element=\"e\">", deep)) + "<w:r><w:t>in</w:t></w:r>" + string.Concat(Enumerable.Repeat("</w:smartTag>", deep)) + "</w:p>", StringComparison.Ordinal)));
        using var changed = WordDocument.Open(nested);
        changed.Insert(changed.Beginning!.Value, 0, "New ");
        Is("nested without end, changed and signed", "Untrusted", States(changed.ToArray(WordFormat.OpenXml, new OpenDocumentSecurity { Signers = [new DocumentSigner(SignatureCases.Ann)] })));

        // A control of plain text, a list or a date holds one paragraph: another goes beside it, as Word puts it, which takes two within for damage, and it is not
        // split; one of rich text holds as many as there are.
        foreach (var (kind, wanted) in new[] { ("<w:text/>", "p{p}p refused"), ("<w:dropDownList/>", "p{p}p refused"), ("<w:date/>", "p{p}p refused"), ("", "{ppp}psectPr {pppp}psectPr") })
        {
            var held = SigningKit.Change(Document(), SigningKit.Text("/word/document.xml", x => x.Replace("<w:body>",
                $"<w:body><w:sdt><w:sdtPr>{kind}</w:sdtPr><w:sdtContent><w:p><w:r><w:t>one</w:t></w:r></w:p></w:sdtContent></w:sdt>", StringComparison.Ordinal)));
            using var document = WordDocument.Open(held);
            var one = document.Beginning!.Value;
            document.InsertBlocks(one, "<w:p><w:r><w:t>before</w:t></w:r></w:p>", before: true);
            document.InsertBlocks(one, "<w:p><w:r><w:t>behind</w:t></w:r></w:p>");
            string Blocks() => string.Concat(XDocument.Parse(Text(document.ToArray(), "/word/document.xml")).Root!.Elements().First().Elements().Take(3)
                .Select(e => e.Name.LocalName == "sdt" ? "{" + new string('p', e.Elements().Last().Elements().Count()) + "}" : e.Name.LocalName));
            var beside = Blocks();
            string split;
            try
            {
                document.Split(one, 1);
                split = Blocks();
            }
            catch (NotSupportedException)
            {
                split = "refused";
            }
            Is($"a paragraph beside one in a control {kind}", wanted, $"{beside} {split}");
        }

        // An archive with two parts of one name: the engine reads the last, another program perhaps the first.
        using var buffer = new MemoryStream();
        buffer.Write(plain);
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, true))
        {
            using var entry = zip.CreateEntry(Sheet[1..]).Open();
            using var package = OpcPackage.Open(plain);
            entry.Write(package.ReadBytes(Sheet));
        }
        Is("two parts of one name", SignatureState.Changed, Read(buffer.ToArray())[0].State);
    }

    /// <summary>The canonical forms of a document that has something of everything, as another program (libxml2) makes them.</summary>
    void Forms()
    {
        const string source = "<?xml version=\"1.0\"?>\n<!-- before -->\n<?pi  one ?>\n<a xmlns=\"u:a\" xmlns:b=\"u:b\" xmlns:c=\"u:c\" z=\"1\" b:y=\"2\" c:y=\"3\" y=\" a&#9;&#10;&quot;&lt;&gt;&amp;\" >"
            + "<b:x xmlns:b=\"u:b2\" xmlns=\"\"><q/></b:x><!-- in --><c xmlns=\"u:a\" xml:lang=\"de\"> t&#13;<![CDATA[<&>]]>&gt;</c><d xmlns=\"\"/></a>\n<!-- after -->\n";
        const string head = "<a xmlns=\"u:a\" xmlns:b=\"u:b\" xmlns:c=\"u:c\" y=\" a&#x9;&#xA;&quot;&lt;>&amp;\" z=\"1\" b:y=\"2\" c:y=\"3\">", tail = "<c xml:lang=\"de\"> t&#xD;&lt;&amp;&gt;&gt;</c><d xmlns=\"\"></d></a>";
        var document = SignedMarkup.Read(Encoding.UTF8.GetBytes(source));
        string Form(string method) => Encoding.UTF8.GetString(CanonicalXml.Of(document, method));
        Is("inclusive", "<?pi one ?>\n" + head + "<b:x xmlns=\"\" xmlns:b=\"u:b2\"><q></q></b:x>" + tail, Form(CanonicalXml.Inclusive));
        Is("inclusive with comments", "<!-- before -->\n<?pi one ?>\n" + head + "<b:x xmlns=\"\" xmlns:b=\"u:b2\"><q></q></b:x><!-- in -->" + tail + "\n<!-- after -->", Form(CanonicalXml.Inclusive + "#WithComments"));
        Is("exclusive", "<?pi one ?>\n" + head + "<b:x xmlns:b=\"u:b2\"><q xmlns=\"\"></q></b:x>" + tail, Form("http://www.w3.org/2001/10/xml-exc-c14n#"));
        var part = document.Root.Elements.First();
        Is("a part, inclusive", "<b:x xmlns:b=\"u:b2\" xmlns:c=\"u:c\"><q></q></b:x>", Encoding.UTF8.GetString(CanonicalXml.Of(part)));
        Is("a part, exclusive", "<b:x xmlns:b=\"u:b2\"><q></q></b:x>", Encoding.UTF8.GetString(CanonicalXml.Of(part, "http://www.w3.org/2001/10/xml-exc-c14n#")));
        Is("a part, exclusive with a prefix listed", "<b:x xmlns:b=\"u:b2\" xmlns:c=\"u:c\"><q></q></b:x>", Encoding.UTF8.GetString(CanonicalXml.Of(part, "http://www.w3.org/2001/10/xml-exc-c14n#", ["c"])));
    }
}
