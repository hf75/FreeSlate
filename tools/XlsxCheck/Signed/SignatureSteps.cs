using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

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
        Filled();
        Kinds();
        Said();
        Trust();
        Making();
        Lines();
        Saving(folder);
        Hostile();
        Endless();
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
    /// A document that was signed with a picture that led nowhere, or a binary sheet: somebody adds the picture, by a relationship of a type Office does not know and
    /// does not ask about. The engine would find it by its id, in whatever signs the signed part writes that.
    /// </summary>
    void Filled()
    {
        static byte[] Wide(byte[] part) => [0xFF, 0xFE, .. Encoding.Unicode.GetBytes(Encoding.UTF8.GetString(part).TrimStart('\uFEFF').Replace("encoding=\"UTF-8\"", "encoding=\"utf-16\"", StringComparison.OrdinalIgnoreCase))];
        using var book = Workbook.Open(SignatureCases.Plain());
        var binary = book.ToArray(WorkbookFormat.Binary);
        foreach (var (what, id, wide) in new[] { ("its id", "\"rId99\"", false), ("its id in other marks", "'rId99'", false), ("its id by numbers", "\"rId&#57;&#x39;\"", false), ("its id in two bytes for each sign", "\"rId99\"", true), ("another id", "\"rId98\"", false) })
        {
            var document = SigningKit.Change(Document(), ("/word/document.xml", part => Encoding.UTF8.GetString(part!).Replace("<w:body>",
                $"<w:body><w:p><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:9pt;height:9pt\"><v:imagedata xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id={id}/></v:shape></w:pict></w:r></w:p>",
                StringComparison.Ordinal) is var text && wide ? Wide(Encoding.UTF8.GetBytes(text)) : Encoding.UTF8.GetBytes(text)));
            Added($"a picture by {what}", document, "/word/document.xml", id.Contains("98", StringComparison.Ordinal));
        }
        Added("a picture of a binary sheet", SigningKit.Change(binary, ("/xl/worksheets/sheet1.bin", part => [.. part!, 5, 0, 0, 0, .. Encoding.Unicode.GetBytes("rId99")])), "/xl/worksheets/sheet1.bin", false);
        Added("a picture a binary sheet does not name", binary, "/xl/worksheets/sheet1.bin", true);

        void Added(string what, byte[] file, string part, bool holds)
        {
            var signed = SigningKit.Sign(file, new Signing { Signer = SignatureCases.Ann });
            Is($"{what}: as it was signed", "Untrusted", States(signed));
            const string head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";
            var changed = SigningKit.Change(signed, (OpcPackage.RelationshipsPart(part), links => Encoding.UTF8.GetBytes((links == null ? head : Encoding.UTF8.GetString(links)).Replace("</Relationships>",
                    "<Relationship Id=\"rId99\" Type=\"http://example.com/picture\" Target=\"media/other.png\"/></Relationships>", StringComparison.Ordinal))),
                (part[..part.LastIndexOf('/')] + "/media/other.png", _ => [1, 2, 3]),
                SigningKit.Text(OpcPackage.ContentTypesPart, t => t.Replace("<Default Extension=\"xml\"", "<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"xml\"", StringComparison.Ordinal)));
            Is($"{what}: with the picture", holds ? "Untrusted" : "Changed", States(changed));
        }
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

        // One around a cell goes into the cell, whatever kind it is, where a paragraph is put beside the one it holds, also where that shows the data it is bound to.
        const string bound = "<w:dataBinding w:prefixMappings=\"xmlns:p='urn:probe'\" w:xpath=\"/p:root[1]/p:name[1]\" w:storeItemID=\"{11111111-2222-3333-4444-555555555555}\"/>";
        static string Shape(XElement e) => e.Name.LocalName == "t" ? e.Value : string.Concat(e.Elements().Where(c => !c.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal) && c.Name.LocalName is not ("tblGrid" or "fldChar" or "instrText"))
            .Select(c => c.Name.LocalName switch { "tc" or "p" or "sdt" => $"{c.Name.LocalName}({Shape(c)})", _ => Shape(c) }));
        foreach (var kind in new[] { "<w:text/>", "<w:date/>", "", bound + "<w:text/>" })
        {
            var held = SigningKit.Change(Bound("<w:text/>", "Value", "Value"), SigningKit.Text("/word/document.xml", x => x.Replace("<w:body>",
                $"<w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2400\"/></w:tblGrid><w:tr><w:sdt><w:sdtPr>{kind}</w:sdtPr><w:sdtContent><w:tc><w:tcPr/><w:p><w:r><w:t>stored</w:t></w:r></w:p></w:tc></w:sdtContent></w:sdt></w:tr></w:tbl>",
                StringComparison.Ordinal)));
            foreach (var before in new[] { true, false })
            {
                using var document = WordDocument.Open(held);
                document.InsertBlocks(document.Beginning!.Value, "<w:p><w:r><w:t>new</w:t></w:r></w:p>", before);
                Is($"a paragraph {(before ? "before" : "behind")} one in a cell in a control {kind}", before ? "tc(p(new)sdt(p(stored)))" : "tc(sdt(p(stored))p(new))",
                    Shape(XDocument.Parse(Text(document.ToArray(), "/word/document.xml")).Root!.Elements().First().Elements().First()));
                Is("undone", true, document.Undo() && Alike(held, document.ToArray()));
            }
        }
        // A field that begins in one paragraph and ends in the next, which the engine shows as one: what is put before it or behind it leaves both as they are.
        const string begins = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> IF </w:instrText></w:r></w:p>",
            ends = "<w:p><w:r><w:instrText>1 = 1 yes no </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        foreach (var (what, wanted, change) in new (string, string, Action<WordDocument>)[]
        {
            ("text", "p(New )p(yes)", d => d.Insert(d.Beginning!.Value, 0, "New ")), ("a paragraph before", "p(new)p()p(yes)", d => d.InsertBlocks(d.Beginning!.Value, "<w:p><w:r><w:t>new</w:t></w:r></w:p>", before: true)),
            ("a paragraph behind", "p()p(yes)p(new)", d => d.InsertBlocks(d.Beginning!.Value, "<w:p><w:r><w:t>new</w:t></w:r></w:p>")),
        })
        {
            using var document = WordDocument.Open(SigningKit.Change(Document(), SigningKit.Text("/word/document.xml", x => x.Replace("<w:body>", "<w:body>" + begins + ends, StringComparison.Ordinal))));
            change(document);
            Is($"{what} and a field over two paragraphs", wanted, Shape(XDocument.Parse(Text(document.ToArray(), "/word/document.xml")).Root!.Elements().First())[..wanted.Length]);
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

    /// <summary>Small files whose signatures ask for work without end: as much of it is done as there is room for.</summary>
    void Endless()
    {
        const string exclusive = "http://www.w3.org/2001/10/xml-exc-c14n#", digest = "<DigestMethod Algorithm=\"http://www.w3.org/2000/09/xmldsig#sha1\"/><DigestValue>AAAA</DigestValue></Reference>";
        var plain = SignatureCases.All.First(c => c.Name == "plain").File();
        static string Many(int count, Func<int, string> one) => string.Concat(Enumerable.Range(0, count).Select(one));
        void Judged(string what, SignatureState wanted, Func<string, string> change, byte[]? file = null)
        {
            var made = SigningKit.Change(file ?? plain, SigningKit.Text(First, change));
            var clock = Stopwatch.StartNew();
            var said = OfficeSignatures.Verify(made)[0];
            Is(what, wanted, said.State);
            Is($"{what}: soon", "soon", clock.Elapsed < TimeSpan.FromSeconds(20) ? "soon" : $"after {clock.Elapsed.TotalSeconds:0} s");
        }

        var large = SigningKit.Change(plain, SigningKit.Text(Sheet, x => x.Replace("</worksheet>", new string(' ', 5_000_000) + "</worksheet>", StringComparison.Ordinal)));
        Judged("a large part signed in many ways", SignatureState.Unreadable, x => x.Replace("</Manifest>", Many(20_000, i =>
            $"<Reference URI=\"{Sheet}?ContentType=application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"><Transforms><Transform Algorithm=\"{exclusive}\"><InclusiveNamespaces PrefixList=\"p{i}\"/></Transform></Transforms>{digest}") + "</Manifest>", StringComparison.Ordinal), large);
        Judged("a part changed from form to form", SignatureState.Unreadable, x => x.Replace("</Manifest>",
            $"<Reference URI=\"{Sheet}?ContentType=application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"><Transforms>{Many(50_000, _ => $"<Transform Algorithm=\"{exclusive}\"/>")}</Transforms>{digest}</Manifest>", StringComparison.Ordinal), large);
        Judged("one object named many times", SignatureState.Unreadable, x => x.Replace("</SignedInfo>", Many(60_000, _ => $"<Reference URI=\"#idMany\">{digest}") + "</SignedInfo>", StringComparison.Ordinal)
            .Replace("</Signature>", $"<Object Id=\"idMany\">{Many(5_000, _ => "<a/>")}</Object></Signature>", StringComparison.Ordinal));
        Judged("many objects", SignatureState.Changed, x => x.Replace("</SignedInfo>", Many(90_000, i => $"<Reference URI=\"#o{i}\">{digest}") + "</SignedInfo>", StringComparison.Ordinal)
            .Replace("</Signature>", $"{Many(90_000, i => $"<Object Id=\"o{i}\"/>")}</Signature>", StringComparison.Ordinal));
        Judged("objects among very many declarations", SignatureState.Unreadable, x => x.Replace("</SignedInfo>", Many(60_000, i => $"<Reference URI=\"#o{i}\"><Transforms><Transform Algorithm=\"{exclusive}\"/></Transforms>{digest}") + "</SignedInfo>", StringComparison.Ordinal)
            .Replace("</Signature>", $"<Object{Many(60_000, i => $" xmlns:p{i}=\"u\"")}>{Many(60_000, i => $"<a Id=\"o{i}\"/>")}</Object></Signature>", StringComparison.Ordinal));

        // Fields that lie in each other by the thousand, in the instructions or in the results: every run of theirs asks what those around it say.
        const string begins = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> QUOTE x </w:instrText></w:r>", shows = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>",
            ends = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        foreach (var (what, fields) in new[]
        {
            ("the instructions of each other", Many(8_000, _ => begins) + Many(8_000, _ => shows + ends)),
            ("the results of each other", Many(8_000, _ => begins + shows) + "<w:r><w:t>in</w:t></w:r>" + Many(8_000, _ => ends)),
        })
        {
            var clock = Stopwatch.StartNew();
            using var document = WordDocument.Open(SigningKit.Change(Bound("<w:text/>", "Value", "Value"), SigningKit.Text("/word/document.xml", x => x.Replace("<w:body>",
                $"<w:body><w:p><w:r><w:t>one</w:t></w:r>{fields}<w:r><w:t>two</w:t></w:r></w:p>", StringComparison.Ordinal))));
            var (first, text) = (document.Beginning!.Value, document.Text(document.Beginning!.Value));
            for (var i = 0; i < 5; i++)
                document.Insert(first, 0, "a");
            Is($"fields in {what}", ("aaaaa" + text, true), (document.Text(first), document.Scenes().Count == 1 && document.ToArray(WordFormat.OpenDocument).Length > 0));
            Is($"fields in {what}: soon", "soon", clock.Elapsed < TimeSpan.FromSeconds(60) ? "soon" : $"after {clock.Elapsed.TotalSeconds:0} s");
        }

        // Tables that lie in each other, cut by the ends of pages: each cut lays out the cells it goes through again, and the tables in them.
        foreach (var depth in new[] { 10, 80 })
        {
            var tables = Many(depth, _ => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2400\"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>x</w:t></w:r></w:p>")
                + Many(300, i => $"<w:p><w:r><w:t>line {i}</w:t></w:r></w:p>") + Many(depth, _ => "<w:p/></w:tc></w:tr></w:tbl>");
            var clock = Stopwatch.StartNew();
            using var document = WordDocument.Open(SigningKit.Change(Bound("<w:text/>", "Value", "Value"), SigningKit.Text("/word/document.xml", x => x.Replace("<w:body>", "<w:body>" + tables, StringComparison.Ordinal))));
            Is($"{depth} tables in each other over pages", true, document.Scenes().Count > 4);
            Is($"{depth} tables in each other over pages: soon", "soon", clock.Elapsed < TimeSpan.FromSeconds(20) ? "soon" : $"after {clock.Elapsed.TotalSeconds:0} s");
        }

        // Documents whose controls look for their data without end: one path that goes through them again for each element, and very many paths.
        const string held = "<w:r><w:t>Value</w:t></w:r>";
        static string Control(string path) => $"<w:p><w:sdt><w:sdtPr><w:dataBinding w:xpath=\"{path}\" w:storeItemID=\"{{11111111-2222-3333-4444-555555555555}}\"/><w:text/></w:sdtPr><w:sdtContent>{held}</w:sdtContent></w:sdt></w:p>";
        foreach (var (what, wanted, controls) in new[]
        {
            ("a control that finds its data", "Untrusted", Control("/ns0:root[1]/ns0:name[1]")), ("a path through all for each", "Changed", Control("//*[//*[//*[//*[. = 'x']]]]")),
            ("very many paths", "Changed", Many(20_000, i => Control($"//ns0:name[. = 'Value' and {i} = {i}]"))), ("a path by a name", "Untrusted", Control("id('x')")),
        })
        {
            var made = SigningKit.Sign(SigningKit.Change(Bound("<w:text/>", "Value", "Value"), SigningKit.Text("/word/document.xml", x => x.Replace("<w:body>", "<w:body>" + controls, StringComparison.Ordinal)),
                SigningKit.Text("/customXml/item1.xml", x => x.Replace("</root>", Many(3_000, _ => "<other/>") + "</root>", StringComparison.Ordinal))), new Signing { Signer = SignatureCases.Ann });
            var clock = Stopwatch.StartNew();
            Is(what, wanted, States(made));
            Is($"{what}: soon", "soon", clock.Elapsed < TimeSpan.FromSeconds(20) ? "soon" : $"after {clock.Elapsed.TotalSeconds:0} s");
        }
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
