using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Vba.Storage;
using FreeSlate.Xlsx;
using XlsxCheck.Vba;

namespace XlsxCheck.Signed;

// The signatures of macros the engine makes, and what it says of others. No program of Office tells a script whether it takes one for valid (VBASigned is true for every
// one there is, and Excel keeps one that does not hold when it saves), but Word gives a notice over macros that were "manipulated" when it opens a document: the verdicts
// here are those of Word 365, asked about 200 documents, the projects of 30 real files among them, each generation alone and all three. Whether the signature is that of
// the key, Word does not say there; the cryptography of Windows took all messages the engine made for good.
sealed partial class SignatureSteps
{
    static X509Certificate2 Programmer(string name = "CN=Ann Example, O=Example", string key = "rsa", X509Certificate2? issuer = null, DateTime? from = null, DateTime? to = null) =>
        SigningKit.Certificate(name, key, issuer, from, to, purpose: "1.3.6.1.5.5.7.3.3");

    static DocumentSigner OfMacros(X509Certificate2 certificate) => new(certificate) { Scope = SignatureScope.Macros };

    static string Said(byte[] file, SignatureTrust? trust = null) => string.Join(' ', OfficeSignatures.VerifyMacros(file).Select(s => $"{s.Kind}:{s.Signer}:{s.Judge(trust)}"));

    /// <summary>A project with a module behind the document, one of code and a dialog, whose descriptions the signatures of the third generation cover alone.</summary>
    static VbaProject Program(string? document)
    {
        var project = new VbaProject();
        if (document != null)
            project.Add(VbaModuleKind.Document, document);
        project.Add(VbaModuleKind.Standard, "Module1", "Sub A()\r\nEnd Sub\r\n").Member("A").Description = "does nothing";
        project.Add(VbaModuleKind.Form, "Dialog").Form!.Add(VbaControlKind.TextBox);
        return project;
    }

    /// <summary>A document or a deck with macros.</summary>
    static byte[] WithMacros(byte[] file, string main, VbaProject project)
    {
        const string links = "http://schemas.openxmlformats.org/package/2006/relationships", word = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            show = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
        var project1 = main[..(main.LastIndexOf('/') + 1)] + "vbaProject.bin";
        return SigningKit.Change(file, (project1, _ => project.ToArray()),
            SigningKit.Text(OpcPackage.RelationshipsPart(main), t => t.Replace("</Relationships>", "<Relationship Id=\"rIdMacros\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/></Relationships>", StringComparison.Ordinal)),
            SigningKit.Text(OpcPackage.ContentTypesPart, t => t.Replace(word, "application/vnd.ms-word.document.macroEnabled.main+xml", StringComparison.Ordinal).Replace(show, "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml", StringComparison.Ordinal)
                .Replace("</Types>", $"<Override PartName=\"{project1}\" ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>", StringComparison.Ordinal)));
    }

    static byte[] Book()
    {
        using var book = Workbook.Create();
        var project = book.AddMacros();
        foreach (var module in Program(null).Modules)
            project.Add(module.Kind, module.Name, module.Code);
        return book.ToArray();
    }

    void Macros()
    {
        const string three = "Legacy:Ann Example:Untrusted Agile:Ann Example:Untrusted V3:Ann Example:Untrusted";
        var ann = Programmer();
        (string Kind, byte[] File, string Main, string Project)[] kinds =
        [
            (".xlsm", Book(), "/xl/workbook.xml", "/xl/vbaProject.bin"),
            (".docm", WithMacros(Document(), "/word/document.xml", Program("ThisDocument")), "/word/document.xml", "/word/vbaProject.bin"),
            (".pptm", WithMacros(Deck(), "/ppt/presentation.xml", Program(null)), "/ppt/presentation.xml", "/ppt/vbaProject.bin"),
        ];
        foreach (var (kind, file, main, project) in kinds)
        {
            Is($"macros of a {kind}: nobody signed them", "", Said(file));
            var signed = OfficeSignatures.Sign(file, OfMacros(ann));
            Is($"macros of a {kind}: signed three times", three, Said(signed));
            Is($"macros of a {kind}: by one who is trusted", three.Replace("Untrusted", "Valid", StringComparison.Ordinal), Said(signed, new SignatureTrust { Roots = [Of(ann)] }));
            var names = new[] { "", "Agile", "V3" }.Select(n => $"{project[..(project.LastIndexOf('/') + 1)]}vbaProjectSignature{n}.bin").ToList();
            Is($"macros of a {kind}: the parts", string.Join(' ', names.Append(OpcPackage.RelationshipsPart(project)).Order(StringComparer.Ordinal)), string.Join(' ', Differing(file, signed).Split(' ').Order(StringComparer.Ordinal)));
            using (var package = OpcPackage.Open(signed))
                Is($"macros of a {kind}: their types", string.Join(' ', names.Select(n => "application/vnd.ms-office." + Path.GetFileNameWithoutExtension(n))), string.Join(' ', names.Select(package.ContentType)));

            // The document's signature covers the macros, but not who signed them: either may come first.
            var after = OfficeSignatures.Sign(signed, new DocumentSigner(SignatureCases.Ann));
            Is($"{kind}: the document signed after its macros", "Untrusted " + three, $"{States(after)} {Said(after)}");
            var before = OfficeSignatures.Sign(OfficeSignatures.Sign(file, new DocumentSigner(SignatureCases.Ann)), OfMacros(ann));
            Is($"{kind}: and before", "Untrusted " + three, $"{States(before)} {Said(before)}");
            var both = OfficeSignatures.Sign(file, OfMacros(ann), new DocumentSigner(SignatureCases.Ann));
            Is($"{kind}: and with them", "Untrusted " + three, $"{States(both)} {Said(both)}");
            Is($"{kind}: the macros' taken off, the document's stay", "Untrusted ", $"{States(OfficeSignatures.Remove(both, scope: SignatureScope.Macros))} {Said(OfficeSignatures.Remove(both, scope: SignatureScope.Macros))}");
            Is($"{kind}: the document's taken off, the macros' stay", " " + three, $"{States(OfficeSignatures.Remove(both))} {Said(OfficeSignatures.Remove(both))}");
            var bare = OfficeSignatures.Remove(signed, scope: SignatureScope.Macros);
            using (var package = OpcPackage.Open(bare))
                Is($"macros of a {kind}: nothing left of the signatures", " False", $"{Said(bare)} {package.PartNames.Any(n => n.Contains("vbaProjectSignature", StringComparison.Ordinal))}");
            Is($"macros of a {kind}: which are as they were", true, Bytes(file, project).AsSpan().SequenceEqual(Bytes(bare, project)));

            // Another signer takes the place of the first: a project has one.
            Is($"macros of a {kind}: signed by another", three.Replace("Ann", "Ben", StringComparison.Ordinal), Said(OfficeSignatures.Sign(signed, OfMacros(Programmer("CN=Ben Example")))));

            // Changed after it was signed: every generation sees more of the project.
            Is($"macros of a {kind}: a line changed", three.Replace("Untrusted", "Changed", StringComparison.Ordinal), Said(Changed(p => p["Module1"]!.Code = "Sub B()\r\nEnd Sub\r\n")));
            Is($"macros of a {kind}: a dialog changed", "Untrusted Changed Changed", string.Join(' ', OfficeSignatures.VerifyMacros(Changed(p => p["Dialog"]!.Form!.Add(VbaControlKind.Label))).Select(s => s.Judge())));
            Is($"macros of a {kind}: a description changed", "Untrusted Untrusted Changed", string.Join(' ', OfficeSignatures.VerifyMacros(Changed(p => p["Module1"]!.Member("A").Description = "does much")).Select(s => s.Judge())));

            byte[] Changed(Action<VbaProject> change)
            {
                var read = VbaProject.Read(Bytes(signed, project));
                change(read);
                return SigningKit.Change(signed, (project, _ => read.ToArray()));
            }
        }

        // Keys of every kind, an authority between, one that somebody else keeps.
        var book = kinds[0].File;
        foreach (var key in new[] { "p256", "p384", "p521" })
        {
            var signer = Programmer("CN=Ann Example", key);
            Is($"macros signed with {key}", three.Replace("Untrusted", "Valid", StringComparison.Ordinal), Said(OfficeSignatures.Sign(book, OfMacros(signer)), new SignatureTrust { Roots = [Of(signer)] }));
        }
        var root = SigningKit.Certificate("CN=Root", authority: true);
        var middle = SigningKit.Certificate("CN=Middle", issuer: root, authority: true);
        var given = Programmer(issuer: middle);
        Is("macros: with the authority between", "Valid Valid Valid", Judged(OfficeSignatures.Sign(book, new DocumentSigner(given) { Scope = SignatureScope.Macros, Authorities = [Of(middle)] }), new SignatureTrust { Roots = [Of(root)] }));
        Is("macros: without it", "Untrusted Untrusted Untrusted", Judged(OfficeSignatures.Sign(book, OfMacros(given)), new SignatureTrust { Roots = [Of(root)] }));
        using (var away = ann.GetRSAPrivateKey()!)
            Is("macros: a key kept elsewhere", three, Said(OfficeSignatures.Sign(book, new DocumentSigner(Of(ann), b => away.SignData(b, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1)) { Scope = SignatureScope.Macros })));

        // A stamp says when they were signed, and keeps a certificate good that has run out since. The older kind of stamp is judged alike.
        static DateTime Day(int year) => new(year, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        var (clock, old) = (StampKit.Certificate(), Programmer(from: Day(2020), to: Day(2022)));
        byte[] Stamped(DateTime at) => OfficeSignatures.Sign(book, new DocumentSigner(old) { Scope = SignatureScope.Macros, TimeStamp = b => new StampKit(clock, at).Stamp(b) });
        Is("macros: a stamp", new DateTimeOffset(Day(2021)), OfficeSignatures.VerifyMacros(Stamped(Day(2021)))[2].Time);
        Is("macros: none", null, OfficeSignatures.VerifyMacros(OfficeSignatures.Sign(book, OfMacros(ann)))[0].Time);
        var trusted = new SignatureTrust { Roots = [Of(old), Of(clock)] };
        Is("macros: a certificate that has run out", "Expired Expired Expired", Judged(Stamped(Day(2021)), new SignatureTrust { Roots = [Of(old)] }));
        Is("macros: but was good when a trusted authority saw it", "Valid Valid Valid", Judged(Stamped(Day(2021)), trusted));
        Is("macros: and not when it had run out by then", "Expired Expired Expired", Judged(Stamped(Day(2023)), trusted));
        var counter = new ProjectSigner(old) { Service = clock, Time = new DateTimeOffset(Day(2021)) };
        using (var opened = OpcPackage.Open(ProjectSigner.Attach(book, (VbaSignatureKind.Legacy, counter.Sign(VbaSignatureKind.Legacy, Bytes(book, "/xl/vbaProject.bin"))))))
            Is("macros: the older kind of stamp", "Valid Expired", $"{VbaProject.Read(opened)!.Signatures[0].Judge(trusted)} {VbaProject.Read(opened)!.Signatures[0].Judge(new SignatureTrust { Roots = [Of(old)] })}");

        // What Windows' cryptography read of these messages: the numbers of the content, the digest and the attributes.
        var message = SignedMessage.Read(Message(OfficeSignatures.Sign(book, OfMacros(ann)), "/xl/vbaProjectSignatureV3.bin"));
        Is("macros: what is signed", "1.3.6.1.4.1.311.2.1.4 1", $"{message.ContentType} {message.All.Count}");

        // Changed and saved: other cells leave the signatures of the macros, other macros take them. Only the document's go with every change.
        using (var open = Workbook.Open(OfficeSignatures.Sign(book, OfMacros(ann), new DocumentSigner(SignatureCases.Ann))))
        {
            open.Sheets[0].SetValue(0, 0, 5);
            Is("macros: a cell changed", " " + three, $"{States(open.ToArray())} {Said(open.ToArray())}");
            open.Macros!["Module1"]!.Code = "Sub B()\r\nEnd Sub\r\n";
            Is("macros: and then the macros", " ", $"{States(open.ToArray())} {Said(open.ToArray())}");
            Is("macros: signed anew when saved", "Untrusted " + three, $"{States(open.ToArray(WorkbookFormat.OpenXml, Security()))} {Said(open.ToArray(WorkbookFormat.OpenXml, Security()))}");
        }
        using (var open = WordDocument.Open(OfficeSignatures.Sign(kinds[1].File, OfMacros(ann), new DocumentSigner(SignatureCases.Ann))))
        {
            open.Insert(open.Beginning!.Value, 0, "More");
            Is("macros: a document changed", " " + three, $"{States(open.ToArray())} {Said(open.ToArray())}");
        }

        Forms(book);

        Refused<InvalidOperationException>("macros: a certificate for something else", () => OfficeSignatures.Sign(book, OfMacros(SigningKit.Certificate("CN=Clock", purpose: StampKit.Purpose))));
        Refused<InvalidOperationException>("macros: a comment", () => OfficeSignatures.Sign(book, new DocumentSigner(ann) { Scope = SignatureScope.Macros, Comment = "mine" }));
        Refused<InvalidOperationException>("macros: a line", () => OfficeSignatures.Sign(book, new DocumentSigner(ann) { Scope = SignatureScope.Macros, Line = Guid.NewGuid() }));
        Refused<InvalidOperationException>("macros: two signers", () => OfficeSignatures.Sign(book, OfMacros(ann), OfMacros(ann)));
        Refused<InvalidDataException>("macros: a project that is damaged", () => OfficeSignatures.Sign(SigningKit.Change(book, ("/xl/vbaProject.bin", b => b![..600])), OfMacros(ann)));

        OpenDocumentSecurity Security() => new() { Signers = [OfMacros(ann), new DocumentSigner(SignatureCases.Ann)] };

        static string Judged(byte[] file, SignatureTrust trust) => string.Join(' ', OfficeSignatures.VerifyMacros(file).Select(s => s.Judge(trust)));

        // The form the digest of the later generations stands in, laid out otherwise than Office does: what Word takes, and what it calls manipulated.
        void Forms(byte[] file)
        {
            var (signer, bytes) = (new ProjectSigner(ann), Bytes(file, "/xl/vbaProject.bin"));
            (string Name, ProjectSigner Signer, bool Holds)[] forms =
            [
                ("as Office has it", signer, true), ("with a digest of compiled code", signer with { Compiled = new byte[32] }, true), ("the digest of compiled code nowhere", signer with { Numbers = b => Set(b, 16, 0) }, false),
                ("at the place of the name", signer with { Numbers = b => Set(b, 16, 24) }, false), ("within the name", signer with { Numbers = b => Set(b, 16, 46) }, false), ("behind the source's", signer with { Numbers = b => Set(b, 16, 48) }, false),
                ("far away", signer with { Numbers = b => Set(b, 16, 1000) }, false), ("a name without a zero", signer with { Numbers = b => Laid(b, 0, 0, 0, 46) }, false), ("room before the name", signer with { Numbers = b => Laid(b, 4, 0, 0) }, true),
                ("room behind it", signer with { Numbers = b => Laid(b, 0, 4, 0) }, true), ("room at the end", signer with { Numbers = b => Laid(b, 0, 0, 4) }, true), ("in a tag of its own", signer with { Tagged = true }, false),
                ("no word of the form", signer with { Form = [] }, false), ("version 2", signer with { Form = [12, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0] }, false), ("form 2", signer with { Form = [12, 0, 0, 0, 1, 0, 0, 0, 2, 0, 0, 0] }, false),
                ("another size of that", signer with { Form = [13, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0] }, true), ("less of it", signer with { Form = [12, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0] }, false), ("more of it", signer with { Form = [12, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0] }, true),
                ("the digest cut", signer with { Numbers = b => Set(b, 8, 31) }, false), ("SHA-512", signer with { Hash = HashAlgorithmName.SHA512 }, true), ("SHA-1", signer with { Hash = HashAlgorithmName.SHA1 }, true), ("MD5", signer with { Hash = HashAlgorithmName.MD5 }, true),
            ];
            foreach (var kind in new[] { VbaSignatureKind.Agile, VbaSignatureKind.V3 })
            {
                foreach (var (name, how, holds) in forms)
                    Is($"{kind}, {name}", holds, Alone(kind, how).Holds);
            }
            Is("Legacy, in a tag of its own", true, Alone(VbaSignatureKind.Legacy, signer with { Tagged = true }).Holds);
            Is("a form Word does not take", "The digest of the macros does not stand in the form Office wants it in.", Alone(VbaSignatureKind.V3, signer with { Tagged = true }).Findings.Single());

            VbaSignature Alone(VbaSignatureKind kind, ProjectSigner how)
            {
                using var package = OpcPackage.Open(ProjectSigner.Attach(file, (kind, how.Sign(kind, bytes))));
                return VbaProject.Read(package)!.Signatures.Single();
            }

            static byte[] Set(byte[] numbers, int at, int value)
            {
                BitConverter.GetBytes(value).CopyTo(numbers, at);
                return numbers;
            }

            // The name and the digest of the source with room around them; no digest of compiled code between them.
            static byte[] Laid(byte[] numbers, int before, int between, int after, int end = 47)
            {
                var (name, digest) = (numbers[24..end], numbers[47..]);
                var source = 24 + before + name.Length + between;
                return [.. Set(Set(Set(Set(Set(new byte[24], 0, name.Length), 8, digest.Length), 12, 24 + before), 16, source), 20, source), .. new byte[before], .. name, .. new byte[between], .. digest, .. new byte[after]];
            }
        }

        static byte[] Message(byte[] file, string part) => Bytes(file, part) is var bytes ? bytes[36..(36 + BitConverter.ToInt32(bytes, 0))] : [];
    }
}
