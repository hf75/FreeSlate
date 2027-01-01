using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

namespace XlsxCheck.Signed;

// The signatures the engine makes. That Word, PowerPoint and Excel call them valid was asked on the machine (some 1,700 real files and one of each kind
// here); the steps hold what was learned from that: what is signed, what a file gets before, and what cannot be signed.
sealed partial class SignatureSteps
{
    static SignerCertificate Of(X509Certificate2 certificate) => new(certificate.RawData);

    static string States(byte[] file, SignatureTrust? trust = null, string? password = null) => string.Join(' ', OfficeSignatures.Verify(file, trust, password).Select(s => s.State));

    static byte[] Bytes(byte[] file, string part)
    {
        using var package = OpcPackage.Open(file);
        return package.ReadBytes(part);
    }

    static string Text(byte[] file, string part) => Encoding.UTF8.GetString(Bytes(file, part));

    static byte[] Document()
    {
        using var document = WordDocument.New("Calibri");
        return document.ToArray(WordFormat.OpenXml);
    }

    static byte[] Deck() => File.ReadAllBytes(Path.Combine(Repo.Root, "tests", "corpus", "pptx", "generated", "text-basic.pptx"));

    /// <summary>A file as one of another kind: a template, or one with macros.</summary>
    static byte[] As(byte[] file, string from, string to) => SigningKit.Change(file, SigningKit.Text(OpcPackage.ContentTypesPart, text => text.Contains(from, StringComparison.Ordinal) ? text.Replace(from, to, StringComparison.Ordinal)
        : throw new InvalidOperationException("no " + from)));

    void Making()
    {
        const string word = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", sheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            show = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
        byte[] binary;
        using (var book = Workbook.Open(SignatureCases.Plain()))
            binary = book.ToArray(WorkbookFormat.Binary);
        (string Kind, byte[] File, string Main)[] kinds =
        [
            (".docx", Document(), "/word/document.xml"),
            (".docm", As(Document(), word, "application/vnd.ms-word.document.macroEnabled.main+xml"), "/word/document.xml"),
            (".dotx", As(Document(), word, "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"), "/word/document.xml"),
            (".xlsx", SignatureCases.Plain(), Sheet),
            (".xlsm", As(SignatureCases.Plain(), sheet, "application/vnd.ms-excel.sheet.macroEnabled.main+xml"), Sheet),
            (".xltx", As(SignatureCases.Plain(), sheet, "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"), Sheet),
            (".xlsb", binary, "/xl/worksheets/sheet1.bin"),
            (".pptx", Deck(), "/ppt/slides/slide1.xml"),
            (".pptm", As(Deck(), show, "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"), "/ppt/slides/slide1.xml"),
            (".potx", As(Deck(), show, "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"), "/ppt/slides/slide1.xml"),
            (".ppsx", As(Deck(), show, "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml"), "/ppt/slides/slide1.xml"),
        ];
        // The engine writes the kinds of its own parts in the letters Office has for them, also those the specifications write otherwise.
        using (var book = Workbook.Create("Data"))
        {
            var data = book.Sheets[0];
            foreach (var (place, value) in new (string, CellValue)[] { ("A1", "Kind"), ("B1", "Sum"), ("A2", "one"), ("B2", 1), ("A3", "two"), ("B3", 2) })
                data[place] = value;
            data.InsertPictureInCell("D1", Make.DrawingsExcel.Picture(4, 4, 96), "A dot");
            book.AddSheet("Pivot").AddPivotTable("A3", "Data!A1:B3");
            foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary })
            {
                using var package = OpcPackage.Open(book.ToArray(format));
                var said = package.PartNames.Where(package.HasContentType).Select(package.ContentType).ToList();
                Is($"{format}: parts of a pivot table and of a picture in a cell", true, said.Count(k => k.Contains("pivot", StringComparison.OrdinalIgnoreCase)) >= 3 && said.Any(k => k.Contains("rdrichvalue", StringComparison.OrdinalIgnoreCase)));
                Is($"{format}: the letters of their kinds", "", string.Join(" ", said.Where(k => SignedKinds.Spelled(k) != k)));
            }
        }
        var ann = new DocumentSigner(SignatureCases.Ann);
        var trust = new SignatureTrust { Roots = [ann.Certificate!] };
        foreach (var (kind, file, main) in kinds)
        {
            var signed = OfficeSignatures.Sign(file, ann);
            Is($"{kind}: signed", "Valid", States(signed, trust));
            var signature = OfficeSignatures.Verify(signed)[0];
            Is($"{kind}: what it covers", true, signature.SignedParts.Contains(main) && signature.SignedParts.Contains("/_rels/.rels") && !signature.SignedParts.Any(p => p.StartsWith("/docProps", StringComparison.Ordinal)));
            Is($"{kind}: what else is in the file", "", Differing(file, signed));
            Is($"{kind}: changed", SignatureState.Changed, OfficeSignatures.Verify(SigningKit.Change(signed, (main, b => [.. b!, (byte)' '])))[0].State);
            Is($"{kind}: signed by another as well", "Valid Untrusted", States(OfficeSignatures.Sign(signed, new DocumentSigner(SigningKit.Certificate("CN=Ben Example"))), trust));
            var bare = OfficeSignatures.Remove(signed);
            Is($"{kind}: taken off", " ", States(bare) + " " + Differing(file, bare));
            using var package = OpcPackage.Open(bare);
            Is($"{kind}: and nothing left", false, package.PartNames.Any(n => n.Contains("signature", StringComparison.OrdinalIgnoreCase)) || Text(bare, OpcPackage.ContentTypesPart).Contains("digital-signature", StringComparison.Ordinal)
                || Text(bare, "/_rels/.rels").Contains("digital-signature", StringComparison.Ordinal));
        }
        Is("one that has none", true, ReferenceEquals(kinds[0].File, OfficeSignatures.Remove(kinds[0].File)));

        // The document classes sign when they save.
        var security = new OpenDocumentSecurity { Signers = [ann] };
        using (var book = Workbook.Open(SignatureCases.Plain()))
        {
            Is("a workbook saved signed", "Valid", States(book.ToArray(WorkbookFormat.OpenXml, security), trust));
            Is("a binary one", "Valid", States(book.ToArray(WorkbookFormat.Binary, security), trust));
            Refused<NotSupportedException>("one of Excel 97", () => book.ToArray(WorkbookFormat.Excel97, security));
        }
        using (var document = WordDocument.Open(Document()))
        {
            var signed = document.ToArray(WordFormat.OpenXml, security);
            using var again = WordDocument.Open(signed);
            Is("a document saved signed", "True Valid", $"{again.IsSigned} {again.VerifySignatures(trust).Single().State}");
        }
        using (var deck = PresentationDocument.Open(Deck()))
        {
            using var again = PresentationDocument.Open(deck.ToArray(PresentationFormat.OpenXml, security));
            Is("a presentation saved signed", "True Valid", $"{again.IsSigned} {again.VerifySignatures(trust).Single().State}");
        }

        Keys();
        Words();
        Stamps();
        Ready();
        Refusals();
        Macros();
    }

    /// <summary>The parts two files have differently, but for what a signature needs: its own, the relationship to it and their types.</summary>
    static string Differing(byte[] one, byte[] other)
    {
        using var first = OpcPackage.Open(one);
        using var second = OpcPackage.Open(other);
        static bool Own(string name) => name.StartsWith("/_xmlsignatures/", StringComparison.Ordinal) || name is "/_rels/.rels" or OpcPackage.ContentTypesPart;
        return string.Join(' ', first.PartNames.Union(second.PartNames).Where(n => !Own(n) && !(first.Exists(n) && second.Exists(n) && first.ReadBytes(n).AsSpan().SequenceEqual(second.ReadBytes(n)))));
    }

    /// <summary>Every kind of key, with authorities in between, and one that somebody else keeps.</summary>
    void Keys()
    {
        foreach (var key in new[] { "rsa", "p256", "p384", "p521" })
        {
            var root = SigningKit.Certificate("CN=Root", key, authority: true);
            var middle = SigningKit.Certificate("CN=Middle", key, root, authority: true);
            var signer = SigningKit.Certificate("CN=Ann", key, middle);
            var trust = new SignatureTrust { Roots = [Of(root)] };
            Is($"{key}: with the authority between", "Valid", States(OfficeSignatures.Sign(SignatureCases.Plain(), new DocumentSigner(signer) { Authorities = [Of(middle)] }), trust));
            Is($"{key}: without it", "Untrusted", States(OfficeSignatures.Sign(SignatureCases.Plain(), new DocumentSigner(signer)), trust));
        }
        using var away = SignatureCases.Ann.GetRSAPrivateKey()!;
        Is("a key kept elsewhere", "Untrusted", States(OfficeSignatures.Sign(SignatureCases.Plain(), new DocumentSigner(Of(SignatureCases.Ann), b => away.SignData(b, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1)))));
        using var wrong = RSA.Create(2048);
        Refused<CryptographicException>("one of another certificate", () => OfficeSignatures.Sign(SignatureCases.Plain(), new DocumentSigner(Of(SignatureCases.Ann), b => wrong.SignData(b, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1))));
    }

    /// <summary>What a signer says, read back.</summary>
    void Words()
    {
        var picture = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==");
        using var book = Workbook.Open(SignatureCases.Plain());
        var line = book.Sheets[0].AddSignatureLine("Bea Example", 20, 20).Signature!.Id;
        var file = book.ToArray();
        PackageSignature By(DocumentSigner signer) => OfficeSignatures.Verify(OfficeSignatures.Sign(file, signer))[0];
        var said = By(new DocumentSigner(SignatureCases.Ann)
        {
            Comment = "Read & <approved>\r\non the second day\t\u00FC", Commitment = SignatureCommitment.Approved, Role = "Chair", Time = new DateTimeOffset(2026, 3, 4, 5, 6, 7, TimeSpan.FromHours(2)),
            Place = new SigningPlace { Address = "1 High Street", Address2 = "Back door", City = "Town", State = "Region", PostalCode = "12345", Country = "Land" }, Line = line, Text = "Ann E.", Picture = picture,
        });
        // Office reads a carriage return in what is signed as a change of it, however it is written: the ends of lines are single signs.
        Is("a comment of two lines", "Read & <approved>\non the second day\t\u00FC", said.Comment);
        Is("a commitment", "Approved, Approved this document", $"{said.Commitment}, {said.CommitmentText}");
        Is("a title", "Chair", said.Role);
        Is("the time", new DateTimeOffset(2026, 3, 4, 3, 6, 7, TimeSpan.Zero), said.Time!.Value);
        foreach (var word in new[] { "1 High Street", "Back door", "Town", "Region", "12345", "Land" })
            Is($"the place: {word}", true, said.Place?.Contains(word, StringComparison.Ordinal));
        Is("a line", $"{line} Ann E.", $"{said.Line} {said.Text}");
        Is("a picture on it", true, said.Picture.Span.SequenceEqual(picture));
        var silent = By(new DocumentSigner(SignatureCases.Ann));
        Is("nothing said", "  None    0", $"{silent.Comment} {silent.Role} {silent.Commitment} {silent.Place} {silent.Line} {silent.Text} {silent.Picture.Length}");
        foreach (var commitment in new[] { SignatureCommitment.Created, SignatureCommitment.CreatedAndApproved })
            Is($"commitment: {commitment}", commitment, By(new DocumentSigner(SignatureCases.Ann) { Commitment = commitment }).Commitment);
        Is("the longest comment", 255, By(new DocumentSigner(SignatureCases.Ann) { Comment = new string('x', 255) }).Comment!.Length);
        // Longer ones, which the schema of [MS-OFFCRYPTO] has no room for, end Word, Excel and PowerPoint when they open the file.
        Refused<InvalidOperationException>("a longer one", () => By(new DocumentSigner(SignatureCases.Ann) { Comment = new string('x', 256) }));
        Refused<InvalidOperationException>("a longer name on a line than there is room for", () => By(new DocumentSigner(SignatureCases.Ann) { Text = new string('x', 101) }));
        Refused<InvalidOperationException>("a commitment of other words", () => By(new DocumentSigner(SignatureCases.Ann) { Commitment = SignatureCommitment.Other }));
    }

    /// <summary>Time stamps of an authority: held against the signature, and good for a certificate that has run out since.</summary>
    void Stamps()
    {
        static DateTime Day(int year) => new(year, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        var (clock, old) = (StampKit.Certificate(), SigningKit.Certificate("CN=Ann Example", from: Day(2020), to: Day(2022)));
        byte[] Signed(DateTime at, bool alone = false) => OfficeSignatures.Sign(SignatureCases.Plain(), new DocumentSigner(old) { Time = at, TimeStamp = b => new StampKit(clock, at).Stamp(b, alone) });
        var signature = OfficeSignatures.Verify(Signed(Day(2021)))[0];
        Is("a stamp", $"{new DateTimeOffset(Day(2021)):O} Clock Example", $"{signature.Stamped:O} {signature.StampedBy?.Name}");
        Is("a token without the answer around it", true, OfficeSignatures.Verify(Signed(Day(2021), true))[0].Stamped != null);
        var both = new SignatureTrust { Roots = [Of(old), Of(clock)] };
        Is("a certificate that has run out", "Expired", States(Signed(Day(2021)), new SignatureTrust { Roots = [Of(old)] }));
        Is("but was good when a trusted authority saw it", "Valid", States(Signed(Day(2021)), both));
        Is("and not when it had run out by then", "Expired", States(Signed(Day(2023)), both));
        Refused<CryptographicException>("a stamp of something else", () => OfficeSignatures.Sign(SignatureCases.Plain(), new DocumentSigner(old) { TimeStamp = _ => new StampKit(clock, Day(2021)).Stamp([1, 2, 3]) }));
        Refused<CryptographicException>("no stamp", () => OfficeSignatures.Sign(SignatureCases.Plain(), new DocumentSigner(old) { TimeStamp = _ => [1, 2, 3] }));
    }

    /// <summary>What a file gets before its first signature, since Office would change it on opening and call the signature broken (measured).</summary>
    void Ready()
    {
        var ann = new DocumentSigner(SignatureCases.Ann);
        const string show = "/ppt/_rels/presentation.xml.rels", links = "/xl/worksheets/_rels/sheet1.xml.rels", office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

        // PowerPoint shows no signature of a presentation without the properties of its view.
        var blind = SigningKit.Change(Deck(), SigningKit.Text(show, t => Regex.Replace(t, "<Relationship [^>]*relationships/viewProps\"[^>]*/>", "")), ("/ppt/viewProps.xml", _ => null),
            SigningKit.Text(OpcPackage.ContentTypesPart, t => Regex.Replace(t, "<Override [^>]*viewProps\\+xml\"[^>]*/>", "")));
        var signed = OfficeSignatures.Sign(blind, ann);
        Is("a presentation without a view", "/ppt/_rels/presentation.xml.rels /ppt/viewProps.xml Untrusted", $"{Differing(blind, signed)} {States(signed)}");
        Is("which signed again stays as it is", "", Differing(signed, OfficeSignatures.Sign(signed, new DocumentSigner(SigningKit.Certificate("CN=Ben Example")))));

        // A link to a place in the file: Office looks for a part of that name.
        var placed = SigningKit.Change(SignatureCases.Plain(), (links, _ => Encoding.UTF8.GetBytes("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + $"<Relationship Id=\"rId1\" Type=\"{office}hyperlink\" Target=\"#More!A1\"/></Relationships>")));
        Is("a link to a place", SignatureState.Changed, Read(SigningKit.Sign(placed, new Signing { Signer = SignatureCases.Ann }))[0].State);
        signed = OfficeSignatures.Sign(placed, ann);
        Is("which is written as others write it", "Untrusted True", $"{States(signed)} {Text(signed, links).Contains("TargetMode=\"External\"", StringComparison.Ordinal)}");

        // A relationship to a part that is not there: gone where nothing names it, else there is nothing to sign.
        const string book = "/xl/_rels/workbook.xml.rels";
        byte[] Astray(string type, string id) => SigningKit.Change(SignatureCases.Plain(), SigningKit.Text(book, t => t.Replace("</Relationships>", $"<Relationship Id=\"{id}\" Type=\"{office}{type}\" Target=\"gone.xml\"/></Relationships>", StringComparison.Ordinal)));
        signed = OfficeSignatures.Sign(Astray("calcChain", "rIdGone"), ann);
        Is("a chain of formulas that is not there", "Untrusted False", $"{States(signed)} {Text(signed, book).Contains("rIdGone", StringComparison.Ordinal)}");
        Refused<InvalidOperationException>("a sheet that is not there", () => OfficeSignatures.Sign(SigningKit.Change(SignatureCases.Plain(), ("/xl/worksheets/sheet2.xml", _ => null)), ann));

        // Relationships that do not say where they lead go, one without an id gets one: a signature names them by it. Excel opens the first, and nothing opens the second.
        signed = OfficeSignatures.Sign(SigningKit.Change(SignatureCases.Plain(), SigningKit.Text(book, t => Regex.Replace(t, "Id=\"[^\"]*\" (Type=\"[^\"]*/theme\")", "$1")
            .Replace("</Relationships>", $"<Relationship Type=\"{office}externalLinkPath\" TargetMode=\"External\"/><Relationship Id=\"rIdBare\" Type=\"{office}externalLinkPath\" TargetMode=\"External\"/></Relationships>", StringComparison.Ordinal))), ann);
        using (var package = OpcPackage.Open(signed))
        {
            var theme = package.Relationships("/xl/workbook.xml").Single(r => r.Is("theme"));
            Is("relationships without an id and a target", "Untrusted rId /xl/theme/theme1.xml False", $"{States(signed)} {theme.Id[..3]} {theme.Target} {Text(signed, book).Contains("externalLinkPath", StringComparison.Ordinal)}");
            Is("no id is there twice", true, package.Relationships("/xl/workbook.xml").GroupBy(r => r.Id).All(g => g.Count() == 1));
        }

        // Excel takes a workbook for changed whose XML data are bound to a file by a number, as Dynamics NAV writes it.
        signed = OfficeSignatures.Sign(SigningKit.Change(SignatureCases.Plain(), ("/xl/xmlMaps.xml", _ => Encoding.UTF8.GetBytes("<x:MapInfo SelectionNamespaces=\"\" xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            + "<Schema ID=\"Schema1\"/><Map ID=\"1\" Name=\"a\" RootElement=\"a\" SchemaID=\"Schema1\" AutoFit=\"1\"><DataBinding FileBinding=\"1\" ConnectionID=\"1\" DataBindingLoadMode=\"1\"/></Map></x:MapInfo>")),
            SigningKit.Text(book, t => t.Replace("</Relationships>", $"<Relationship Id=\"rIdMaps\" Type=\"{office}xmlMaps\" Target=\"xmlMaps.xml\"/></Relationships>", StringComparison.Ordinal))), ann);
        Is("XML data bound to a file", "Untrusted <DataBinding FileBinding=\"true\" ConnectionID=\"1\" DataBindingLoadMode=\"1\"", $"{States(signed)} {Regex.Match(Text(signed, "/xl/xmlMaps.xml"), "<DataBinding[^/]*[^/ ]").Value}");

        // Excel gives a sheet without an identity that of its place, and takes the workbook for changed where another sheet has it already, or two say the same.
        const string one = "{5B8A1C34-6D1F-4E0A-9C55-0A1B2C3D4E5F}", second = "{00000000-0001-0000-0100-000000000000}", first = "{00000000-0001-0000-0000-000000000000}";
        static (string, Func<byte[]?, byte[]?>) Called(int sheet, string id) => SigningKit.Text($"/xl/worksheets/sheet{sheet}.xml", t => new Regex("<worksheet ").Replace(t,
            $"<worksheet xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"xr\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" xr:uid=\"{id}\" ", 1));
        foreach (var (name, sheets, wanted) in new (string, (string, Func<byte[]?, byte[]?>)[], string)[]
        {
            ("a sheet with the identity of the place of another", [Called(1, second)], "/xl/worksheets/sheet1.xml"),
            ("two sheets with one identity", [Called(1, one), Called(2, one)], "/xl/worksheets/sheet2.xml"),
            ("sheets whose identities are their own", [Called(1, one)], ""),
            ("sheets with the identities of their places", [Called(1, first), Called(2, second)], ""),
            ("a sheet with the identity of its own place", [Called(2, second)], ""),
        })
        {
            var made = SigningKit.Change(SignatureCases.Plain(), sheets);
            signed = OfficeSignatures.Sign(made, ann);
            var given = new[] { 1, 2 }.Select(n => Regex.Match(Text(signed, $"/xl/worksheets/sheet{n}.xml"), "xr:uid=\"([^\"]*)\"") is { Success: true } match ? match.Groups[1].Value : $"{{00000000-0001-0000-0{n - 1}00-000000000000}}").ToList();
            Is(name, $"Untrusted {wanted} True True", $"{States(signed)} {Differing(made, signed)} {given[0] != given[1]} {given.All(g => Guid.TryParseExact(g, "B", out _))}");
        }

        // What is left of signatures Excel does not see goes, and the new one is seen; what a relationship of another type names is none, and stays.
        foreach (var name in File.ReadAllLines(SignatureTruth.PathOf).Select(l => l.Split('\t')).Where(f => f.Length > 1 && f[1] == "unsigned").Select(f => f[0]))
        {
            signed = OfficeSignatures.Sign(SignatureCases.All.Single(c => c.Name == name).File(), ann);
            using var package = OpcPackage.Open(signed);
            Is($"signed again after {name}", name == "origin-by-another-link" ? "Untrusted 4" : "Untrusted 2", $"{States(signed)} {package.PartNames.Count(n => package.ContentType(n).Contains("digital-signature", StringComparison.OrdinalIgnoreCase))}");
        }

        // Files that are damaged.
        foreach (var (name, file) in new (string, byte[])[]
        {
            ("no archive", [0x50, 0x4B, 1, 2, 3]),
            ("damaged types", SigningKit.Change(SignatureCases.Plain(), (OpcPackage.ContentTypesPart, _ => Encoding.UTF8.GetBytes("<Types")))),
            ("damaged relationships", SigningKit.Change(SignatureCases.Plain(), ("/_rels/.rels", _ => Encoding.UTF8.GetBytes("<Relationships")))),
        })
        {
            Refused<InvalidDataException>($"{name}: checked", () => OfficeSignatures.Verify(file));
            Refused<InvalidDataException>($"{name}: signed", () => OfficeSignatures.Sign(file, ann));
            Refused<InvalidDataException>($"{name}: taken off", () => OfficeSignatures.Remove(file));
            Refused<InvalidDataException>($"{name}: lines", () => OfficeSignatures.Lines(file));
            Refused<InvalidDataException>($"{name}: macros", () => OfficeSignatures.VerifyMacros(file));
        }

        Refused<InvalidDataException>("a damaged list of sheets", () => OfficeSignatures.Sign(SigningKit.Change(SignatureCases.Plain(), ("/xl/workbook.xml", _ => Encoding.UTF8.GetBytes("<workbook"))), ann));

        // Excel opens no file with a part that counts and has no type; one without a type for relationships gets it.
        Is("no type for relationships", "Untrusted", States(OfficeSignatures.Sign(SigningKit.Change(SignatureCases.Plain(), SigningKit.Text(OpcPackage.ContentTypesPart, t => Regex.Replace(t, "<Default [^>]*Extension=\"rels\"[^>]*/>", ""))), ann)));
        Refused<InvalidOperationException>("a part without a type", () => OfficeSignatures.Sign(SigningKit.Change(SignatureCases.Plain(), ("/xl/theme/theme1.xml", _ => null), ("/xl/theme/theme1.thm", _ => [60]),
            SigningKit.Text(book, t => t.Replace("theme1.xml", "theme1.thm", StringComparison.Ordinal))), ann));

        // Old files of LibreOffice give each part of relationships its type by itself: a new one needs one too.
        var typed = SigningKit.Change(SignatureCases.Plain(), SigningKit.Text(OpcPackage.ContentTypesPart, t => Regex.Replace(t, "<Default [^>]*Extension=\"rels\"[^>]*/>", "")
            .Replace("</Types>", "<Override PartName=\"/_rels/.rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Override PartName=\"/xl/_rels/workbook.xml.rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/></Types>", StringComparison.Ordinal)));
        Is("the types of relationships one by one", false, Text(typed, OpcPackage.ContentTypesPart).Contains("Extension=\"rels\"", StringComparison.Ordinal));
        signed = OfficeSignatures.Sign(typed, ann);
        Is("get one for the new", "Untrusted True", $"{States(signed)} {Text(signed, OpcPackage.ContentTypesPart).Contains("Extension=\"rels\"", StringComparison.Ordinal)}");

        // An apostrophe in the name of a part, which Office finds in no signature, and a space in a link, which only Excel opens.
        const string drawing = "application/vnd.openxmlformats-officedocument.drawing+xml", empty = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
        var named = SigningKit.Change(SignatureCases.Plain(), (links, _ => Encoding.UTF8.GetBytes($"{empty}<Relationship Id=\"rId1\" Type=\"{office}drawing\" Target=\"../drawings/it's.xml\"/></Relationships>")),
            ("/xl/drawings/it's.xml", _ => Encoding.UTF8.GetBytes("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"/>")), ("/xl/drawings/it_s.xml", _ => [60]),
            ("/xl/drawings/_rels/it's.xml.rels", _ => Encoding.UTF8.GetBytes($"{empty}<Relationship Id=\"rId1\" Type=\"{office}image\" Target=\"../media/a b.png\"/><Relationship Id=\"rId2\" Type=\"{office}hyperlink\" Target=\"it's.htm\" TargetMode=\"External\"/></Relationships>")),
            ("/xl/media/a%20b.png", _ => [1, 2, 3]),
            SigningKit.Text(OpcPackage.ContentTypesPart, t => t.Replace("</Types>", $"<Default Extension=\"png\" ContentType=\"image/png\"/><Override PartName=\"/xl/drawings/it's.xml\" ContentType=\"{drawing}\"/></Types>", StringComparison.Ordinal)));
        signed = OfficeSignatures.Sign(named, ann);
        Is("names of parts Office does not find", "Untrusted", States(signed));
        using (var package = OpcPackage.Open(signed))
        {
            Is("the part has another name", "/xl/drawings/it_s2.xml /xl/media/a b.png it's.htm", $"{package.Relationships(links.Replace("_rels/", "", StringComparison.Ordinal)[..^5]).Single().Target} {string.Join(' ', package.Relationships("/xl/drawings/it_s2.xml").Select(r => r.Target))}");
            Is("its type has gone with it", $"{drawing} False", $"{package.ContentType("/xl/drawings/it_s2.xml")} {Text(signed, OpcPackage.ContentTypesPart).Contains('\'')}");
            Is("no name is left that Office does not find", false, package.PartNames.Any(n => n.Contains('\'')));
        }
        Is("a link with a space is written by its number", true, Text(signed, "/xl/drawings/_rels/it_s2.xml.rels").Contains("a%20b.png", StringComparison.Ordinal));

        // A new part is written with the signs Office does not open by their numbers, and without those it does not open as they are.
        using (var package = OpcPackage.Open(SignatureCases.Plain()))
        using (var buffer = new MemoryStream())
        {
            package.Save(buffer, new Dictionary<string, byte[]?> { ["/xl/media/a!b'c(1)*~ %&.png"] = [1] });
            using var zip = new System.IO.Compression.ZipArchive(buffer);
            Is("the name of a new part", "xl/media/a!b'c(1)*~%20%25%26.png", zip.Entries.Single(e => e.FullName.EndsWith(".png", StringComparison.Ordinal)).FullName);
        }

        Controls();
    }

    /// <summary>
    /// Content controls and the data they are bound to: Word fills them anew where they do not fit, and calls the signature broken. The verdicts are those
    /// of Word 365 for documents of one control each.
    /// </summary>
    void Controls()
    {
        const string bound = "<w:dataBinding w:prefixMappings=\"xmlns:p='urn:probe'\" w:xpath=\"/p:root[1]/p:name[1]\" w:storeItemID=\"{11111111-2222-3333-4444-555555555555}\"/>";
        var rich = bound.Replace("<w:", "<w15:", StringComparison.Ordinal);
        string Summed(string sum) => rich.Replace("/>", $" w16sdtdh:storeItemChecksum=\"{sum}\"/>", StringComparison.Ordinal);
        (string Name, string Properties, string Said, string Data, bool Broken, string Shown)[] cases =
        [
            ("the text of the data", bound + "<w:text/>", "Value", "Value", false, "Value"),
            ("another text", bound + "<w:text/>", "Other", "Value", true, "Value"),
            ("a text with a mark that says it is no placeholder", "<w:showingPlcHdr w:val=\"0\"/>" + bound + "<w:text/>", "Other", "Value", true, "Value"),
            ("a placeholder although there are data", "<w:showingPlcHdr/>" + bound + "<w:text/>", "Click here", "Value", true, "Value"),
            ("a placeholder without data", "<w:showingPlcHdr/>" + bound + "<w:text/>", "Click here", "", false, "Click here"),
            ("a placeholder that says what the data say", "<w:showingPlcHdr/>" + bound + "<w:text/>", "Value", "Value", true, "Value"),
            ("a placeholder of an entry the data name", "<w:showingPlcHdr/>" + bound + "<w:dropDownList><w:listItem w:displayText=\"Alpha\" w:value=\"a\"/><w:listItem w:displayText=\"Beta\" w:value=\"b\"/></w:dropDownList>", "Beta", "b", true, "Beta"),
            ("a placeholder that is the day of the data", "<w:showingPlcHdr/>" + bound + Date("dateTime"), "05.03.2024", "2024-03-05", true, "05.03.2024"),
            ("a formatted placeholder with the sum of its data", "<w:showingPlcHdr/>" + Summed("1qERNA=="), "Click here", "Value", true, "Value"),
            ("a text without data", bound + "<w:text/>", "Other", "", true, "     "),
            ("another item's id", bound.Replace("11111111", "99999999", StringComparison.Ordinal) + "<w:text/>", "Other", "Value", true, "Value"),
            ("no item's id", bound.Replace(" w:storeItemID=\"{11111111-2222-3333-4444-555555555555}\"", "", StringComparison.Ordinal) + "<w:text/>", "Other", "Value", true, "Value"),
            ("a node that is not there", bound.Replace("p:name", "p:none", StringComparison.Ordinal) + "<w:text/>", "Other", "Value", false, "Other"),
            ("a prefix nobody declares", bound.Replace("/p:root[1]/p:name[1]", "/ns0:root[1]/ns0:name[1]", StringComparison.Ordinal) + "<w:text/>", "Other", "Value", false, "Other"),
            ("prefixes by number where none is declared", bound.Replace("/p:root[1]/p:name[1]", "/ns0:root[1]/ns0:name[1]", StringComparison.Ordinal).Replace("w:prefixMappings=\"xmlns:p='urn:probe'\" ", "", StringComparison.Ordinal) + "<w:text/>", "Other", "Value", true, "Value"),
            ("a check box", bound + "<w14:checkbox><w14:checked w14:val=\"0\"/></w14:checkbox>", "\u2610", "true", false, "\u2610"),
            ("an entry of a list", bound + "<w:dropDownList w:lastValue=\"b\"><w:listItem w:displayText=\"Alpha\" w:value=\"a\"/><w:listItem w:displayText=\"Beta\" w:value=\"b\"/></w:dropDownList>", "Beta", "b", false, "Beta"),
            ("another entry", bound + "<w:dropDownList w:lastValue=\"b\"><w:listItem w:displayText=\"Alpha\" w:value=\"a\"/><w:listItem w:displayText=\"Beta\" w:value=\"b\"/></w:dropDownList>", "Beta", "a", true, "Alpha"),
            ("a day", bound + Date("dateTime"), "05.03.2024", "2024-03-05", false, "05.03.2024"),
            ("another day", bound + Date("dateTime"), "05.03.2024", "2025-04-06", true, "06.04.2025"),
            ("a day whose data are its text", bound + Date("text"), "2024-03-05", "2024-03-05", false, "2024-03-05"),
            ("formatted text with the sum of its data", Summed("1qERNA=="), "Value", "Value", false, "Value"),
            ("formatted text of its own with that sum", Summed("1qERNA=="), "Other", "Value", false, "Other"),
            ("formatted text with another sum", Summed("AAAAAA=="), "Value", "Value", true, "Value"),
            ("formatted text without a sum", rich, "Value", "Value", true, "Value"),
            ("other formatted text without a sum", rich, "Other", "Value", true, "Value"),
            ("a section that repeats", rich + "<w15:repeatingSection/>", "Other", "Value", false, "Other"),
        ];
        foreach (var (name, properties, said, data, broken, shown) in cases)
        {
            var file = Bound(properties, said, data);
            var judged = OfficeSignatures.Verify(SigningKit.Sign(file, new Signing { Signer = SignatureCases.Ann }))[0];
            Is($"control with {name}", broken ? SignatureState.Changed : SignatureState.Untrusted, judged.State);
            var signed = OfficeSignatures.Sign(file, new DocumentSigner(SignatureCases.Ann));
            Is($"control with {name}: signed", "Untrusted " + shown, $"{States(signed)} {Shown(signed)}");
            Is($"control with {name}: left alone where it fits", !broken, Differing(file, signed).Length == 0);
        }
        var changed = SigningKit.Change(OfficeSignatures.Sign(Bound(bound + "<w:text/>", "Value", "Value"), new DocumentSigner(SignatureCases.Ann)), SigningKit.Text("/customXml/item1.xml", t => t.Replace("Value", "Other", StringComparison.Ordinal)));
        Is("the data changed later, which nobody signed", "Changed", States(changed));

        // A control that does not say which data it is bound to, where several have such a node: Word takes now these, now those, so it gets the id of the first.
        var unsure = bound.Replace(" w:storeItemID=\"{11111111-2222-3333-4444-555555555555}\"", "", StringComparison.Ordinal) + "<w:text/>";
        byte[] Two(string properties) => SigningKit.Change(Bound(properties, "Value", "Value"), ("/customXml/item2.xml", _ => Encoding.UTF8.GetBytes("<root xmlns=\"urn:probe\"><name>Second</name></root>")),
            ("/customXml/itemProps2.xml", _ => Encoding.UTF8.GetBytes("<ds:datastoreItem ds:itemID=\"{22222222-2222-3333-4444-555555555555}\" xmlns:ds=\"http://schemas.openxmlformats.org/officeDocument/2006/customXml\"/>")),
            ("/customXml/_rels/item2.xml.rels", _ => Encoding.UTF8.GetBytes("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps\" Target=\"itemProps2.xml\"/></Relationships>")),
            SigningKit.Text("/word/_rels/document.xml.rels", t => t.Replace("</Relationships>", "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml\" Target=\"../customXml/item2.xml\"/></Relationships>", StringComparison.Ordinal)),
            SigningKit.Text(OpcPackage.ContentTypesPart, t => t.Replace("</Types>", "<Override PartName=\"/customXml/itemProps2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.customXmlProperties+xml\"/></Types>", StringComparison.Ordinal)));
        foreach (var (name, file, wanted) in new[] { ("one of two it does not say which", Two(unsure), "{11111111-2222-3333-4444-555555555555}"), ("the second of two", Two(bound.Replace("11111111", "22222222", StringComparison.Ordinal) + "<w:text/>"), "{22222222-2222-3333-4444-555555555555}"), ("the only one, which it does not say", Bound(unsure, "Value", "Value"), "") })
        {
            var signed = OfficeSignatures.Sign(file, new DocumentSigner(SignatureCases.Ann));
            Is($"a control bound to {name}", $"Untrusted {wanted}", $"{States(signed)} {Regex.Match(Text(signed, "/word/document.xml"), "storeItemID=\"([^\"]*)").Groups[1].Value}");
        }

        // A check box shows what its data say all the same, in the font of its sign; what its data say as well stays as it is stored.
        const string wings = "<w14:checkedState w14:val=\"00FE\" w14:font=\"Wingdings\"/><w14:uncheckedState w14:val=\"00A8\" w14:font=\"Wingdings\"/>";
        foreach (var (stored, said, data, states, wanted) in new[] { (0, "\u2610", "true", "", "\u2612"), (0, "\u2610", "1", "", "\u2612"), (0, "\u2610", "TRUE", "", "\u2610"), (0, "\u2610", "on", "", "\u2610"), (1, "\u2612", "false", "", "\u2610"), (1, "\u2612", "", "", "\u2610"), (1, "X", "true", "", "X"), (0, "\uF0A8", "true", wings, "\uF0FE") })
        {
            var file = Bound($"{bound}<w14:checkbox><w14:checked w14:val=\"{stored}\"/>{states}</w14:checkbox>", said, data);
            using var document = WordDocument.Open(file);
            Is($"a check box stored as {stored} whose data say \"{data}\"", $"Before {wanted}", document.Text(document.Beginning!.Value));
            Is($"a check box stored as {stored} whose data say \"{data}\": its signature", "Untrusted", States(OfficeSignatures.Sign(file, new DocumentSigner(SignatureCases.Ann))));
        }

        static string Date(string kept) => $"<w:date w:fullDate=\"2024-03-05T00:00:00Z\"><w:dateFormat w:val=\"dd.MM.yyyy\"/><w:lid w:val=\"de-DE\"/><w:storeMappedDataAs w:val=\"{kept}\"/><w:calendar w:val=\"gregorian\"/></w:date>";

        static string Shown(byte[] file) => string.Concat(XDocument.Parse(Text(file, "/word/document.xml")).Descendants().Where(e => e.Name.LocalName == "sdtContent").Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value));
    }

    /// <summary>A document of one content control, with data of its own beside it.</summary>
    static byte[] Bound(string properties, string said, string data)
    {
        const string head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", types = "http://schemas.openxmlformats.org/package/2006/content-types",
            links = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
        return SigningKit.Pack(new Dictionary<string, byte[]>
        {
            [OpcPackage.ContentTypesPart] = Utf8($"{head}<Types xmlns=\"{types}\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                + "<Override PartName=\"/customXml/itemProps1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.customXmlProperties+xml\"/></Types>"),
            ["/_rels/.rels"] = Utf8($"{head}{links}<Relationship Id=\"rId1\" Type=\"{office}/officeDocument\" Target=\"word/document.xml\"/></Relationships>"),
            ["/word/document.xml"] = Utf8($"{head}<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" "
                + "xmlns:w16sdtdh=\"http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14 w15 w16sdtdh\"><w:body><w:p><w:r><w:t xml:space=\"preserve\">Before </w:t></w:r>"
                + $"<w:sdt><w:sdtPr>{properties}</w:sdtPr><w:sdtContent><w:r><w:t xml:space=\"preserve\">{said}</w:t></w:r></w:sdtContent></w:sdt></w:p></w:body></w:document>"),
            ["/word/_rels/document.xml.rels"] = Utf8($"{head}{links}<Relationship Id=\"rId1\" Type=\"{office}/customXml\" Target=\"../customXml/item1.xml\"/></Relationships>"),
            ["/customXml/item1.xml"] = Utf8($"{head}<root xmlns=\"urn:probe\"><name>{data}</name></root>"),
            ["/customXml/itemProps1.xml"] = Utf8($"{head}<ds:datastoreItem ds:itemID=\"{{11111111-2222-3333-4444-555555555555}}\" xmlns:ds=\"http://schemas.openxmlformats.org/officeDocument/2006/customXml\"/>"),
            ["/customXml/_rels/item1.xml.rels"] = Utf8($"{head}{links}<Relationship Id=\"rId1\" Type=\"{office}/customXmlProps\" Target=\"itemProps1.xml\"/></Relationships>"),
        });

        static byte[] Utf8(string text) => Encoding.UTF8.GetBytes(text);
    }

    /// <summary>What is not signed, each with its reason, and files that are encrypted.</summary>
    void Refusals()
    {
        var ann = new DocumentSigner(SignatureCases.Ann);
        var plain = SignatureCases.Plain();
        var locked = OfficeCrypto.Encrypt(plain, "secret");
        Refused<PasswordException>("an encrypted file without its password", () => OfficeSignatures.Sign(locked, ann));
        var signed = OfficeSignatures.Sign(locked, "secret", ann);
        Is("with it", "True Untrusted", $"{OpcPackage.IsEncrypted(signed)} {States(signed, password: "secret")}");
        Is("and taken off", "True ", $"{OpcPackage.IsEncrypted(OfficeSignatures.Remove(signed, "secret"))} {States(OfficeSignatures.Remove(signed, "secret"), password: "secret")}");
        Is("one with none is given back", true, ReferenceEquals(locked, OfficeSignatures.Remove(locked, "secret")));

        var twice = OfficeSignatures.Sign(plain, ann, new DocumentSigner(SigningKit.Certificate("CN=Ben Example")) { Comment = "second" });
        Is("two signers at once", "Ann Example, Ben Example", string.Join(", ", OfficeSignatures.Verify(twice).Select(s => s.Signer)));
        var one = OfficeSignatures.Remove(twice, OfficeSignatures.Verify(twice)[0]);
        Is("one of two taken off", "Ben Example Untrusted", $"{OfficeSignatures.Verify(one).Single().Signer} {States(one)}");
        Refused<ArgumentException>("one that is not there", () => OfficeSignatures.Remove(one, OfficeSignatures.Verify(twice)[0]));
        Is("nobody signs", true, ReferenceEquals(plain, OfficeSignatures.Sign(plain)));

        Refused<InvalidOperationException>("macros where there are none", () => OfficeSignatures.Sign(plain, new DocumentSigner(SignatureCases.Ann) { Scope = SignatureScope.Macros }));
        Refused<NotSupportedException>("a file of OpenDocument", () => { using var document = WordDocument.New("Calibri"); OfficeSignatures.Sign(document.ToArray(WordFormat.OpenDocument), ann); });
        Refused<NotSupportedException>("an old workbook", () => { using var book = Workbook.Open(plain); OfficeSignatures.Sign(book.ToArray(WorkbookFormat.Excel97), ann); });
        Refused<NotSupportedException>("something else", () => OfficeSignatures.Sign([1, 2, 3], ann));
        Refused<InvalidDataException>("an archive that is damaged", () => OfficeSignatures.Sign(plain[..(plain.Length / 2)], ann));
    }
}
