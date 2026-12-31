using System.Security.Cryptography.X509Certificates;
using System.Text;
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
    ];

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
