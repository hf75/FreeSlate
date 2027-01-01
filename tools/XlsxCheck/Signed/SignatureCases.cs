using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

namespace XlsxCheck.Signed;

/// <summary>The signed workbooks both Excel and the engine judge, by name. Their certificates are made anew each time; what is said of them does not depend on that.</summary>
static class SignatureCases
{
    const string Sheet1 = "/xl/worksheets/sheet1.xml", Sheet2 = "/xl/worksheets/sheet2.xml", Book = "/xl/workbook.xml", Links = "/xl/_rels/workbook.xml.rels", Theme = "/xl/theme/theme1.xml";

    const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    static X509Certificate2? ann;

    /// <summary>The signer of most cases: a certificate of its own authority, which nobody trusts.</summary>
    public static X509Certificate2 Ann => ann ??= SigningKit.Certificate("CN=Ann Example, O=Example, C=DE");

    /// <summary>A workbook of two sheets with a few cells and properties, unsigned.</summary>
    public static byte[] Plain()
    {
        using var book = Workbook.Create("Data", "More");
        var sheet = book.Sheets[0];
        for (var r = 0; r < 5; r++)
        {
            sheet.SetValue(r, 0, r + 1);
            sheet.SetValue(r, 1, "text " + (r + 1));
        }
        sheet.SetFormula("C1", "SUM(A1:A5)");
        book.Sheets[1].SetValue(0, 0, "more");
        book.SetProperties(new DocumentProperties { Title = "A title", Author = "Ann" });
        return book.ToArray();
    }

    static byte[] Signed(Func<Signing, Signing>? how = null) => SigningKit.Sign(Plain(), (how ?? (static s => s))(new Signing { Signer = Ann }));

    static (string, Func<byte[]?, byte[]?>) Edit(string part, string from, string to) => SigningKit.Text(part, text => text.Contains(from, StringComparison.Ordinal) ? text.Replace(from, to, StringComparison.Ordinal)
        : throw new InvalidOperationException($"{part} has no {from}"));

    static string Swap(string text, string from, string to) => text.Contains(from, StringComparison.Ordinal) ? text.Replace(from, to, StringComparison.Ordinal) : throw new InvalidOperationException("no " + from);

    static DateTime Day(int year) => new(year, 1, 1, 0, 0, 0, DateTimeKind.Utc);

    /// <summary>A part put in later: one no other names, or one the workbook or the first sheet names by a relationship of a type.</summary>
    static byte[] Added(byte[] file, string? type = null, bool sheet = false)
    {
        List<(string, Func<byte[]?, byte[]?>)> changes =
        [
            ("/xl/extra.xml", _ => Encoding.UTF8.GetBytes("<extra xmlns=\"urn:example\"/>")),
        ];
        if (sheet)
            changes.Add(("/xl/worksheets/_rels/sheet1.xml.rels", _ => Encoding.UTF8.GetBytes($"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rIdExtra\" Type=\"{type}\" Target=\"../extra.xml\"/></Relationships>")));
        else if (type != null)
            changes.Add(Edit(Links, "</Relationships>", $"<Relationship Id=\"rIdExtra\" Type=\"{type}\" Target=\"extra.xml\"/></Relationships>"));
        return SigningKit.Change(file, [.. changes]);
    }

    /// <summary>What the signature line of <see cref="Lined"/> is named by.</summary>
    public static readonly Guid Line = Guid.Parse("{8C0D5F3E-1A2B-4C3D-9E8F-001122334455}");

    /// <summary>A workbook with a signature line over B8:D13 of its first sheet, as Excel keeps one: a picture of the sheet's older drawing.</summary>
    public static byte[] Lined()
    {
        var shape = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">"
            + "<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>"
            + "<v:shapetype id=\"_x0000_t75\" coordsize=\"21600,21600\" o:spt=\"75\" o:preferrelative=\"t\" path=\"m@4@5l@4@11@9@11@9@5xe\" filled=\"f\" stroked=\"f\"><v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/><o:lock v:ext=\"edit\" aspectratio=\"t\"/></v:shapetype>"
            + "<v:shape id=\"_x0000_s1025\" type=\"#_x0000_t75\" style=\"position:absolute;margin-left:48pt;margin-top:105pt;width:192pt;height:96pt;z-index:1\"><v:imagedata o:relid=\"rId1\" o:title=\"\"/>"
            + "<o:lock v:ext=\"edit\" ungrouping=\"t\" rotation=\"t\" cropping=\"t\" verticies=\"t\" text=\"t\" grouping=\"t\"/>"
            + $"<o:signatureline v:ext=\"edit\" id=\"{Line:B}\" provid=\"{{00000000-0000-0000-0000-000000000000}}\" o:suggestedsigner=\"Ann &amp; Example\" o:suggestedsigner2=\"Chair\" o:suggestedsigneremail=\"ann@example.com\" signinginstructionsset=\"t\" signinginstructions=\"Read it first.\" allowcomments=\"t\" issignatureline=\"t\"/>"
            + "<x:ClientData ObjectType=\"Pict\"><x:SizeWithCells/><x:Anchor>1, 0, 7, 0, 4, 0, 13, 0</x:Anchor><x:CF>Pict</x:CF><x:AutoPict/></x:ClientData></v:shape></xml>";
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", links = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
        return SigningKit.Change(Plain(),
            ("/xl/media/image1.png", _ => Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==")),
            ("/xl/drawings/vmlDrawing1.vml", _ => Encoding.UTF8.GetBytes(shape)),
            ("/xl/drawings/_rels/vmlDrawing1.vml.rels", _ => Encoding.UTF8.GetBytes($"{links}<Relationship Id=\"rId1\" Type=\"{relationships}/image\" Target=\"../media/image1.png\"/></Relationships>")),
            ("/xl/worksheets/_rels/sheet1.xml.rels", _ => Encoding.UTF8.GetBytes($"{links}<Relationship Id=\"rId1\" Type=\"{relationships}/vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\"/></Relationships>")),
            Edit(Sheet1, "</worksheet>", $"<legacyDrawing xmlns:r=\"{relationships}\" r:id=\"rId1\"/></worksheet>"),
            Edit(OpcPackage.ContentTypesPart, "<Default Extension=\"xml\"", "<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/><Default Extension=\"xml\""));
    }

    /// <summary>A signed workbook given a relationship of a type afterwards, from its theme: to a part of a kind, or to somewhere outside.</summary>
    public static byte[] Linked(string type, string kind, bool external)
    {
        const string part = "/extra/item.xml", none = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";
        var link = $"<Relationship Id=\"rIdExtra\" Type=\"{type}\" Target=\"{(external ? "http://example.com/x\" TargetMode=\"External" : part)}\"/></Relationships>";
        List<(string, Func<byte[]?, byte[]?>)> changes = [(OpcPackage.RelationshipsPart(Theme), _ => Encoding.UTF8.GetBytes(none.Replace("</Relationships>", link, StringComparison.Ordinal)))];
        if (!external)
        {
            changes.Add((part, _ => Encoding.UTF8.GetBytes("<extra xmlns=\"urn:example\"/>")));
            changes.Add(Edit(OpcPackage.ContentTypesPart, "</Types>", $"<Override PartName=\"{part}\" ContentType=\"{kind}\"/></Types>"));
        }
        return SigningKit.Change(linkable ??= Signed(), [.. changes]);
    }

    static byte[]? linkable;

    const string Known = "application/vnd.openxmlformats-officedocument.drawing+xml";

    /// <summary>A signed workbook with one more part, whose kind stands in the file, and in the signature as it says or as in the file.</summary>
    static byte[] OfKind(string kind, string? said)
    {
        const string part = "/extra/item.xml";
        return SigningKit.Sign(SigningKit.Change(Plain(),
            Edit(OpcPackage.RelationshipsPart("/xl/workbook.xml"), "</Relationships>", $"<Relationship Id=\"rIdExtra\" Type=\"{Office}image\" Target=\"{part}\"/></Relationships>"),
            (part, _ => Encoding.UTF8.GetBytes("<extra xmlns=\"urn:example\"/>")),
            Edit(OpcPackage.ContentTypesPart, "</Types>", $"<Override PartName=\"{part}\" ContentType=\"{kind}\"/></Types>")),
            new Signing { Signer = Ann, Before = text => Swap(text, $"{part}?ContentType={kind}", $"{part}?ContentType={said ?? kind}") });
    }

    const string Origin = "/_xmlsignatures/origin.sigs", OfOrigin = "/_xmlsignatures/_rels/origin.sigs.rels", First = "/_xmlsignatures/sig1.xml", Types = OpcPackage.ContentTypesPart;
    const string SignatureKind = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml", OriginKind = "application/vnd.openxmlformats-package.digital-signature-origin";

    /// <summary>What may have become of the parts a signature hangs on: where the signatures begin, the list of them, and a signature itself. Word and PowerPoint were asked about the same.</summary>
    public static readonly (string Name, (string, Func<byte[]?, byte[]?>)[] Changes)[] Damaged =
    [
        ("origin-gone", [(Origin, _ => null)]),
        ("origin-kind", [Edit(Types, OriginKind, "application/xml")]),
        ("origin-filled", [(Origin, _ => [1, 2, 3])]),
        ("origin-by-another-link", [Edit("/_rels/.rels", "digital-signature/origin", "digital-signature/other")]),
        ("origins-two", [("/_xmlsignatures/origin2.sigs", _ => []), Edit("/_rels/.rels", "</Relationships>", "<Relationship Id=\"rIdTwo\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin\" Target=\"_xmlsignatures/origin2.sigs\"/></Relationships>"),
            Edit(Types, "</Types>", $"<Override PartName=\"/_xmlsignatures/origin2.sigs\" ContentType=\"{OriginKind}\"/></Types>")]),
        ("list-gone", [(OfOrigin, _ => null)]),
        ("list-empty", [(OfOrigin, _ => [])]),
        ("list-cut", [(OfOrigin, bytes => bytes![..^20])]),
        ("list-twice", [Edit(OfOrigin, "</Relationships>", Another("sig1.xml"))]),
        ("list-by-another-link", [Edit(OfOrigin, "digital-signature/signature", "digital-signature/other")]),
        ("signature-gone", [(First, _ => null)]),
        ("signature-empty", [(First, _ => [])]),
        ("signature-other", [(First, _ => Encoding.UTF8.GetBytes("<extra xmlns=\"urn:example\"/>"))]),
        ("signature-kind", [Edit(Types, SignatureKind, "application/xml")]),
        ("signature-kind-in-capitals", [Edit(Types, SignatureKind, SignatureKind.ToUpperInvariant())]),
        ("signatures-two-one-cut", [("/_xmlsignatures/sig2.xml", _ => Encoding.UTF8.GetBytes("<Signature")), Edit(OfOrigin, "</Relationships>", Another("sig2.xml")), Edit(Types, "</Types>", $"<Override PartName=\"/_xmlsignatures/sig2.xml\" ContentType=\"{SignatureKind}\"/></Types>")]),
    ];

    static string Another(string signature) => $"<Relationship Id=\"rIdAnother\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature\" Target=\"{signature}\"/></Relationships>";

    public static readonly (string Name, Func<byte[]> File)[] All =
    [
        ("plain", () => Signed()),
        ("sha1", () => Signed(s => s with { Hash = "sha1" })),
        ("sha384", () => Signed(s => s with { Hash = "sha384" })),
        ("sha512", () => Signed(s => s with { Hash = "sha512" })),
        ("parts-sha1", () => Signed(s => s with { PartHash = "sha1" })),
        ("p256", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ben Example", "p256") })),
        ("p384", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ben Example", "p384"), Hash = "sha384" })),
        ("p521", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ben Example", "p521"), Hash = "sha512" })),
        ("form-comments", () => Signed(s => s with { Form = CanonicalXml.Inclusive + "#WithComments" })),
        ("form-exclusive", () => Signed(s => s with { Form = "http://www.w3.org/2001/10/xml-exc-c14n#" })),
        ("form-exclusive-comments", () => Signed(s => s with { Form = "http://www.w3.org/2001/10/xml-exc-c14n#WithComments" })),
        ("form-11", () => Signed(s => s with { Form = "http://www.w3.org/2006/12/xml-c14n11" })),
        ("comment-gone", () => Signed(s => s with { Before = x => Swap(x, "<Manifest>", "<Manifest><!-- a comment -->"), After = x => Swap(x, "<!-- a comment -->", "") })),
        ("changed-sheet", () => SigningKit.Change(Signed(), Edit(Sheet1, "<v>3</v>", "<v>4</v>"))),
        ("changed-theme", () => SigningKit.Change(Signed(), Edit(Theme, "</a:theme>", " </a:theme>"))),
        ("changed-properties", () => SigningKit.Change(Signed(), Edit("/docProps/core.xml", "A title", "Another"))),
        ("changed-link", () => SigningKit.Change(Signed(), Edit(Links, "worksheets/sheet2.xml", "/xl/worksheets/sheet2.xml"))),
        ("changed-type", () => SigningKit.Change(Signed(), Edit(OpcPackage.ContentTypesPart, "application/vnd.openxmlformats-officedocument.theme+xml", "application/xml"))),
        ("changed-kind", () => SigningKit.Change(Signed(), Edit(OpcPackage.ContentTypesPart, "spreadsheetml.sheet.main+xml", "spreadsheetml.template.main+xml"))),
        ("added-part", () => Added(Signed())),
        ("added-link", () => Added(Signed(), Office + "customXml")),
        ("added-unknown", () => Added(Signed(), "urn:example:link")),
        ("added-other", () => Added(Signed(), Office + "somethingElse")),
        ("added-settings", () => Added(Signed(), Office + "printerSettings", true)),
        ("added-sheet-xml", () => Added(Signed(), Office + "customXml", true)),
        ("added-properties", () => Added(Signed(), Office + "customProperty", true)),
        ("unsigned-theme", () => Signed(s => s with { Signs = n => n != Theme })),
        ("unsigned-sheet", () => Signed(s => s with { Signs = n => n != Sheet2 })),
        ("unsigned-book", () => Signed(s => s with { Signs = n => n != Book })),
        ("unsigned-links", () => Signed(s => s with { Signs = n => n != Links })),
        ("unsigned-root", () => Signed(s => s with { Signs = n => n != "/_rels/.rels" })),
        ("unsigned-link", () => Signed(s => s with { SignsLink = (n, r) => !r.Is("theme") })),
        ("only-book", () => Signed(s => s with { Signs = n => n == Book })),
        ("nothing", () => Signed(s => s with { Signs = n => false })),
        ("no-office", () => Signed(s => s with { Office = false })),
        ("no-properties", () => Signed(s => s with { Properties = false })),
        ("no-stamp", () => Signed(s => s with { Stamp = false })),
        ("bare", () => Signed(s => s with { Office = false, Properties = false, Stamp = false })),
        ("broken-value", () => Signed(s => s with { After = x => x.IndexOf("<SignatureValue>", StringComparison.Ordinal) is var at ? x[..(at + 20)] + (x[at + 20] == 'A' ? 'B' : 'A') + x[(at + 21)..] : x })),
        ("broken-comment", () => Signed(s => s with { After = x => Swap(x, "for a check", "for something else") })),
        ("broken-time", () => Signed(s => s with { After = x => Swap(x, "<mdssi:Value>2026", "<mdssi:Value>2025") })),
        ("broken-properties", () => Signed(s => s with { After = x => Swap(x, "<xd:SigningTime>2026", "<xd:SigningTime>2025") })),
        ("broken-info", () => Signed(s => s with { After = x => Swap(x, "<SignedInfo>", "<SignedInfo> ") })),
        ("expired", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ann Example", from: Day(2020), to: Day(2021)), Time = Day(2020).AddMonths(3) })),
        ("expired-before", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ann Example", from: Day(2020), to: Day(2021)) })),
        ("not-yet", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ann Example", from: Day(2040), to: Day(2041)) })),
        ("no-certificate", () => Signed(s => s with { Certificate = false })),
        ("other-certificate", () => Signed(s => s with { After = x => Swap(x, Convert.ToBase64String(s.Signer.RawData), Convert.ToBase64String(SigningKit.Certificate("CN=Ben Example").RawData)) })),
        ("for-keys", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ann Example", usage: X509KeyUsageFlags.KeyEncipherment) })),
        ("for-code", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ann Example", usage: X509KeyUsageFlags.DigitalSignature, purpose: "1.3.6.1.5.5.7.3.3") })),
        ("for-mail", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ann Example", usage: X509KeyUsageFlags.DigitalSignature, purpose: "1.3.6.1.5.5.7.3.4") })),
        ("for-servers", () => Signed(s => s with { Signer = SigningKit.Certificate("CN=Ann Example", usage: X509KeyUsageFlags.DigitalSignature, purpose: "1.3.6.1.5.5.7.3.1") })),
        ("chain", Chain),
        ("twice", () => SigningKit.Sign(Signed(), new Signing { Signer = SigningKit.Certificate("CN=Ben Example, O=Example"), Comment = "seen", Commitment = "Approval", Role = "reviewer" })),
        ("twice-changed", () => SigningKit.Change(SigningKit.Sign(Signed(), new Signing { Signer = SigningKit.Certificate("CN=Ben Example, O=Example"), Comment = "seen" }), Edit(Sheet1, "<v>3</v>", "<v>4</v>"))),
        ("twice-between", () => SigningKit.Sign(SigningKit.Change(Signed(), Edit(Sheet1, "<v>3</v>", "<v>4</v>")), new Signing { Signer = SigningKit.Certificate("CN=Ben Example, O=Example"), Comment = "seen" })),
        ("no-signature", () => SigningKit.Change(Signed(), ("/_xmlsignatures/sig1.xml", _ => null), Edit("/_xmlsignatures/_rels/origin.sigs.rels", "sig1.xml", "sig9.xml"), Edit(OpcPackage.ContentTypesPart, "/_xmlsignatures/sig1.xml", "/_xmlsignatures/sig9.xml"))),
        ("no-xml", () => SigningKit.Change(Signed(), ("/_xmlsignatures/sig1.xml", _ => Encoding.UTF8.GetBytes("<Signature")))),
        ("comments", () => Signed(s => s with { Comment = "Zustimmung & <Freigabe>", Commitment = "Origin", Role = "Chair" })),
        // Files as other programs make them.
        ("folders", () => SigningKit.Sign(SigningKit.Change(Plain(), ("/xl/", _ => []), ("/xl/worksheets/", _ => [])), new Signing { Signer = Ann })),
        ("no-type", () => SigningKit.Change(SigningKit.Sign(SigningKit.Change(Plain(), ("/xl/extra.dat", _ => [1, 2, 3])), new Signing { Signer = Ann, Before = x => Swap(x, "</Manifest>", Untyped("/xl/extra.dat", [1, 2, 3]) + "</Manifest>") }))),
        ("marked-links", () => SigningKit.Sign(SigningKit.Change(Plain(), (Links, Marked), ("/_rels/.rels", Marked)), new Signing { Signer = Ann })),
        ("absolute-links", () => SigningKit.Sign(SigningKit.Change(Plain(), Edit("/_rels/.rels", "Target=\"xl/", "Target=\"/xl/"), Edit(Links, "Target=\"", "Target=\"/xl/")), new Signing { Signer = Ann })),
        ("main-by-default", () => SigningKit.Sign(MainByDefault(Plain()), new Signing { Signer = Ann })),
        ("links-by-number", () => SigningKit.Sign(Numbered(Plain()), new Signing { Signer = Ann })),
        ("line", Lined),
        ("line-signed", () => SigningKit.Sign(Lined(), new Signing { Signer = Ann, Line = Line, Text = "Ann E." })),
        ("line-of-none", () => Signed(s => s with { Line = Line, Text = "Ann E." })),
        .. Damaged.Select(d => (d.Name, (Func<byte[]>)(() => SigningKit.Change(Signed(), d.Changes)))),

        // Whose certificate it is: one alone stands in the signature, and the signer signs which one.
        ("certificate-twice", () => Signed(s => s with { After = x => Swap(x, SigningKit.Key(Ann), SigningKit.Key(Ann, Ann)) })),
        ("certificate-after-another", () => Signed(s => s with { After = x => Swap(x, SigningKit.Key(Ann), SigningKit.Key(Twin, Ann)) })),
        ("certificate-before-another", () => Signed(s => s with { After = x => Swap(x, SigningKit.Key(Ann), SigningKit.Key(Ann, Twin)) })),
        ("certificate-in-a-part", () => SigningKit.Change(Signed(s => s with { Certificate = false }), ("/_xmlsignatures/ann.cer", _ => Ann.RawData), Edit(Types, "</Types>", "<Default Extension=\"cer\" ContentType=\"application/vnd.openxmlformats-package.digital-signature-certificate\"/></Types>"),
            ("/_xmlsignatures/_rels/sig1.xml.rels", _ => Encoding.UTF8.GetBytes("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/certificate\" Target=\"ann.cer\"/></Relationships>")))),
        ("certificate-of-the-same-key", () => Signed(s => s with { After = x => Swap(x, SigningKit.Key(Ann), SigningKit.Key(Twin)) })),
        ("certificate-of-the-same-key-not-named", () => Signed(s => s with { Properties = false, After = x => Swap(x, SigningKit.Key(Ann), SigningKit.Key(Twin)) })),
        ("named-by-another-digest", () => Signed(s => s with { Before = x => Swap(x, Digest(Ann), Digest(Twin)) })),
        ("named-by-another-number", () => Signed(s => s with { Before = x => Swap(x, $"<X509SerialNumber>{Number(Ann)}", $"<X509SerialNumber>{Number(Twin)}") })),
        ("named-by-a-number-with-zeros", () => Signed(s => s with { Before = x => Swap(x, "<X509SerialNumber>", "<X509SerialNumber>00") })),
        ("named-by-another-issuer", () => Signed(s => s with { Before = x => Swap(x, "<X509IssuerName>", "<X509IssuerName>OU=Else, ") })),
        ("named-nowhere", () => Signed(s => s with { Before = x => Cut(x, "<xd:SigningCertificate>", "</xd:SigningCertificate>") })),
        ("named-before-another", () => Signed(s => s with { Before = x => Swap(x, "</xd:SigningCertificate>", OtherNamed() + "</xd:SigningCertificate>") })),
        ("named-after-another", () => Signed(s => s with { Before = x => Swap(x, "<xd:SigningCertificate>", "<xd:SigningCertificate>" + OtherNamed()) })),
        ("named-in-the-second-form", () => Signed(s => s with { Before = x => Swap(x, "xd:SigningCertificate>", "xd:SigningCertificateV2>") })),
        ("named-but-not-signed", () => Signed(s => s with { Info = x => Cut(x, "<Reference Type=\"http://uri.etsi.org/01903#SignedProperties\"", "</Reference>") })),
        ("named-by-another-kind-of-reference", () => Signed(s => s with { Info = x => Swap(x, "http://uri.etsi.org/01903#SignedProperties", "http://uri.etsi.org/01903/v1.3.2#SignedProperties") })),

        // The list of the parts, in other forms than Excel's.
        ("prefixed", () => Signed(s => s with { Prefix = "ds" })),
        ("list-by-another-name", () => Signed(s => s with { Before = x => Swap(x, "idPackageObject", "idMore") })),
        ("list-in-halves", () => Signed(s => s with { Before = x => OfTheme(x, t => "</Manifest><Manifest>" + t) })),
        ("list-within", () => Signed(s => s with { Before = x => Swap(Swap(x, "<Manifest>", "<extra xmlns=\"urn:example\"><Manifest xmlns=\"http://www.w3.org/2000/09/xmldsig#\">"), "</Manifest>", "</Manifest></extra>") })),
        ("listed-without-kind", () => Signed(s => s with { Before = x => OfTheme(x, t => Swap(t, ThemeKind, "")) })),
        ("listed-with-kind-in-capitals", () => Signed(s => s with { Before = x => OfTheme(x, t => Swap(t, "application/", "APPLICATION/")) })),
        ("listed-in-capitals", () => Signed(s => s with { Before = x => OfTheme(x, t => Swap(t, Theme, Theme.ToUpperInvariant())) })),
        ("kind-in-other-letters", () => OfKind(Known.Replace("drawing", "Drawing", StringComparison.Ordinal), Known)),
        ("kind-in-other-letters-in-both", () => OfKind(Known.Replace("drawing", "Drawing", StringComparison.Ordinal), null)),
        ("kind-of-somebody-else", () => OfKind("application/vnd.example.Kind+xml", null)),
        ("kind-of-somebody-else-in-other-letters", () => OfKind("application/vnd.example.Kind+xml", "application/vnd.example.kind+xml")),
        ("kind-by-its-old-name", () => OfKind("application/vnd.ms-office.legacyDrawing", "application/vnd.openxmlformats-officedocument.vmlDrawing")),
        ("kind-by-its-old-name-in-both", () => OfKind("application/vnd.ms-office.legacyDrawing", null)),
        ("listed-by-number", () => Signed(s => s with { Before = x => OfTheme(x, t => Swap(t, "/theme/", "/%74heme/")) })),
        ("listed-in-canonical-form", () => Signed(s => s with { Before = x => OfTheme(x, _ => OfForm()) })),
        ("listed-in-canonical-form-too", () => Signed(s => s with { Before = x => OfTheme(x, t => t + OfForm()) })),
        ("listed-twice-once-wrong", () => Signed(s => s with { Before = x => OfTheme(x, t => t + Regex.Replace(t, "<DigestValue>.", m => m.Value[^1] == 'A' ? "<DigestValue>B" : "<DigestValue>A")) })),
        ("links-by-kind", () => Signed(s => s with { Before = x => Regex.Replace(x, "<mdssi:RelationshipReference ([^>]*)SourceId=\"rId1\"/></Transform>", "<mdssi:RelationshipsGroupReference $1SourceType=\"" + Office + "officeDocument\"/></Transform>") })),
        ("links-without-form", () => Signed(s => s with { Before = x => Swap(x, $"<Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>", "</Transforms>") })),
        ("links-with-comments", () => Signed(s => s with { Before = x => Swap(x, $"<Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms>", $"<Transform Algorithm=\"{CanonicalXml.Inclusive}#WithComments\"/></Transforms>") })),
        ("object-added", () => Signed(s => s with { After = x => Swap(x, "</Signature>", "<Object Id=\"idExtra\"><extra xmlns=\"urn:example\"/></Object></Signature>") })),
        ("apostrophe", () => SigningKit.Sign(SigningKit.Change(Plain(), (Theme, _ => null), ("/xl/theme/ann's.xml", _ => Part(Theme)), Edit(Types, Theme, "/xl/theme/ann's.xml"), Edit(Links, "theme/theme1.xml", "theme/ann's.xml")), new Signing { Signer = Ann })),
        ("note-in-digest", () => Signed(s => s with { After = x => OfTheme(x, t => Regex.Replace(t, "<DigestValue>.{9}", m => m.Value + "<!-- a note -->")) })),
    ];

    /// <summary>A signature without Office's own object, beside which somebody put one with a comment. Excel shows it, though it is not signed.</summary>
    public static byte[] Commented() => Signed(s => s with { Office = false, After = x => Swap(x, "</Signature>", "<Object Id=\"idOfficeObject\"><SignatureProperties><SignatureProperty Id=\"idOfficeV1Details\" Target=\"#idPackageSignature\"><SignatureInfoV1 xmlns=\"http://schemas.microsoft.com/office/2006/digsig\">"
        + "<SignatureComments>nobody signed this</SignatureComments></SignatureInfoV1></SignatureProperty></SignatureProperties></Object></Signature>") });

    /// <summary>
    /// What Excel lets pass and the engine does not: signatures that do not sign the list of the parts, or sign something else of the file that is not so;
    /// digests that can be forged; and a theme by a relationship Excel does not know, which the engine would show.
    /// </summary>
    public static readonly (string Name, Func<byte[]> File)[] Lenient =
    [
        ("list-not-signed", () => Signed(s => s with { Info = x => Cut(x, "<Reference Type=\"http://www.w3.org/2000/09/xmldsig#Object\" URI=\"#idPackageObject\"", "</Reference>") })),
        ("list-more-and-wrong", () => Signed(s => s with { Before = x => x + "<Object Id=\"idMore\"><Manifest>" + Untyped("/xl/none.xml", [1]) + "</Manifest></Object>" })),
        ("signs-something-outside", () => Signed(s => s with { Info = x => Swap(x, "</SignedInfo>", Untyped("http://example.invalid/x", [1]) + "</SignedInfo>") })),
        ("listed-by-md5", () => Signed(s => s with { Before = x => OfTheme(x, t => Regex.Replace(Swap(t, "http://www.w3.org/2001/04/xmlenc#sha256", "http://www.w3.org/2001/04/xmldsig-more#md5"), "<DigestValue>[^<]*", "<DigestValue>" + Convert.ToBase64String(MD5.HashData(Part(Theme))))) })),
        ("another-theme", () => SigningKit.Change(Signed(), ("/xl/theme/other.xml", _ => Part(Theme)), Edit(Types, "</Types>", $"<Override PartName=\"/xl/theme/other.xml\"{ThemeKind.Replace("?ContentType=", " ContentType=\"", StringComparison.Ordinal)}\"/></Types>"),
            (Links, bytes => Encoding.UTF8.GetBytes(new Regex("<Relationship ").Replace(Encoding.UTF8.GetString(bytes!), "<Relationship Id=\"rIdOther\" Type=\"http://example.com/theme\" Target=\"theme/other.xml\"/><Relationship ", 1))))),
    ];

    const string ThemeKind = "?ContentType=application/vnd.openxmlformats-officedocument.theme+xml";

    /// <summary>Another certificate for Ann's key.</summary>
    static X509Certificate2 Twin => twin ??= SigningKit.Twin(Ann, "CN=Ben Example, O=Example");
    static X509Certificate2? twin;

    static string Digest(X509Certificate2 certificate) => Convert.ToBase64String(SHA256.HashData(certificate.RawData));

    static string Number(X509Certificate2 certificate) => new System.Numerics.BigInteger(certificate.SerialNumberBytes.Span, true, true).ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The other certificate as signed properties name one.</summary>
    static string OtherNamed() => $"<xd:Cert><xd:CertDigest><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\"/><DigestValue>{Digest(Twin)}</DigestValue></xd:CertDigest><xd:IssuerSerial><X509IssuerName>{Twin.Issuer}</X509IssuerName><X509SerialNumber>{Number(Twin)}</X509SerialNumber></xd:IssuerSerial></xd:Cert>";

    static string Cut(string text, string from, string to)
    {
        var at = text.IndexOf(from, StringComparison.Ordinal);
        return at < 0 ? throw new InvalidOperationException("no " + from) : text.Remove(at, text.IndexOf(to, at, StringComparison.Ordinal) + to.Length - at);
    }

    /// <summary>Changes what a list says of the theme.</summary>
    static string OfTheme(string text, Func<string, string> change) => Regex.Replace(text, "<Reference URI=\"" + Regex.Escape(Theme) + ".*?</Reference>", m => change(m.Value)) is var other && other != text ? other : throw new InvalidOperationException("no theme");

    static byte[] Part(string name)
    {
        using var package = OpcPackage.Open(Plain());
        return package.ReadBytes(name);
    }

    /// <summary>The theme in its canonical form, as the standard would let a list name it.</summary>
    static string OfForm() => $"<Reference URI=\"{Theme}{ThemeKind}\"><Transforms><Transform Algorithm=\"{CanonicalXml.Inclusive}\"/></Transforms><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\"/>"
        + $"<DigestValue>{Convert.ToBase64String(SHA256.HashData(CanonicalXml.Of(SignedMarkup.Read(Part(Theme)))))}</DigestValue></Reference>";

    /// <summary>What a manifest says of something without a content type.</summary>
    static string Untyped(string name, byte[] bytes) => $"<Reference URI=\"{name}?ContentType=\"><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\"/><DigestValue>{Convert.ToBase64String(System.Security.Cryptography.SHA256.HashData(bytes))}</DigestValue></Reference>";

    /// <summary>A part that begins with the mark of UTF-8.</summary>
    static byte[]? Marked(byte[]? bytes) => [0xEF, 0xBB, 0xBF, .. bytes!];

    /// <summary>A workbook whose list of content types gives every .xml the kind of a workbook, unless it says otherwise.</summary>
    static byte[] MainByDefault(byte[] file) => SigningKit.Change(file, SigningKit.Text(OpcPackage.ContentTypesPart, text =>
    {
        const string main = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        var types = XDocument.Parse(text);
        var space = types.Root!.Name.Namespace;
        types.Root.Elements(space + "Override").Single(o => (string?)o.Attribute("PartName") == Book).Remove();
        types.Root.Elements(space + "Default").Single(d => (string?)d.Attribute("Extension") == "xml").SetAttributeValue("ContentType", main);
        return types.ToString(SaveOptions.DisableFormatting);
    }));

    /// <summary>A workbook whose relationships have ids of letters and digits, as some programs give them, and not in their order.</summary>
    static byte[] Numbered(byte[] file) => SigningKit.Change(file,
        Edit("/_rels/.rels", "Id=\"rId", "Id=\"Rb966f36e09104e5"),
        SigningKit.Text(Links, text => Swap(Swap(Swap(text, "Id=\"rId1\"", "Id=\"Rdcc59981053448b0\""), "Id=\"rId2\"", "Id=\"R38c6a408d6994063\""), "Id=\"rId3\"", "Id=\"Re19d90c0d7c54dad\"")),
        SigningKit.Text(Book, text => Swap(Swap(text, "r:id=\"rId1\"", "r:id=\"Rdcc59981053448b0\""), "r:id=\"rId2\"", "r:id=\"R38c6a408d6994063\"")));

    /// <summary>A signer whose certificate an authority gave, whose own came from a root: both travel with the signature.</summary>
    static byte[] Chain()
    {
        var root = SigningKit.Certificate("CN=Example Root", authority: true);
        var middle = SigningKit.Certificate("CN=Example Office", issuer: root, authority: true);
        var signer = SigningKit.Certificate("CN=Ann Example", issuer: middle, usage: X509KeyUsageFlags.DigitalSignature);
        return Signed(s => s with { Signer = signer, Others = [middle, root] });
    }
}
