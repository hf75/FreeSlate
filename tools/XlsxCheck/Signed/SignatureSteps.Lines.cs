using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Opc;
using FreeSlate.Rendering;

namespace XlsxCheck.Signed;

// The lines documents and sheets have for signatures: put there, signed, and what they show then, as Word and Excel printed them
// (the words, where they stand, what is cut, how large a picture is). What they show of a signer they trust could not be asked.
sealed partial class SignatureSteps
{
    static readonly CultureInfo English = CultureInfo.GetCultureInfo("en-US"), German = CultureInfo.GetCultureInfo("de-DE");

    /// <summary>The texts of the drawings on a page, and the sizes of its other pictures.</summary>
    static string Shown(IEnumerable<PageScene> pages)
    {
        var said = new List<string>();
        foreach (Match picture in Regex.Matches(string.Concat(pages.Select(p => HtmlScene.Page(p))), "<image[^>]*? href=\"([^\"]+)\"([^>]*)>"))
        {
            if (Pictures.Get(picture.Groups[1].Value) is not var (type, bytes))
                continue;
            if (type == "image/svg+xml")
                said.AddRange(Regex.Matches(Encoding.UTF8.GetString(bytes), "<text[^>]*>([^<]*)</text>").Select(t => System.Net.WebUtility.HtmlDecode(t.Groups[1].Value)));
            else
            {
                string Of(string name) => Regex.Match(picture.Groups[2].Value, $"\\b{name}=\"([\\d.]+)").Groups[1].Value is { Length: > 0 } text ? Math.Round(double.Parse(text, CultureInfo.InvariantCulture)).ToString(CultureInfo.InvariantCulture) : "?";
                said.Add($"[{Of("width")} x {Of("height")}]");
            }
        }
        return string.Join("; ", said.Where(s => s.Length > 0));
    }

    static string Shown(byte[] file, CultureInfo? culture = null, SignatureTrust? trust = null)
    {
        using var document = WordDocument.Open(file, culture: culture ?? English);
        document.SignatureTrust = trust;
        return Shown(document);
    }

    static string Shown(WordDocument document)
    {
        _ = document.Scenes();
        return Shown([document.Scene(0)]);
    }

    static string Shown(Workbook book) => Shown(book.Pages());

    /// <summary>A picture of one color.</summary>
    static byte[] Plain(int width, int height) => Png.Encode(width, height, [.. Enumerable.Range(0, width * height).SelectMany(_ => new byte[] { 0, 0, 160, 255 })]);

    void Lines()
    {
        var (ann, ben) = (SignatureCases.Ann, SigningKit.Certificate("CN=Ben Example", "p256"));
        byte[] file;
        Guid first, second;
        using (var document = WordDocument.New("Calibri", culture: English))
        {
            var at = document.Beginning!.Value;
            document.Insert(at, 0, "Before  behind");
            first = document.InsertSignatureLine(at, 7, "Bea Example", "Head of \"Examples\" & <more>", "bea@example.org", "Read it\nfirst.", allowsComments: true, showsDate: false);
            second = document.InsertSignatureLine(at, 8, "Carl Example");
            Is("a line put into a document: what it says", "Bea Example|Head of \"Examples\" & <more>|bea@example.org|Read it\nfirst.|True|False; Carl Example|||| False|True".Replace(" False|True", "False|True", StringComparison.Ordinal),
                string.Join("; ", document.SignatureLines.Select(l => $"{l.Signer}|{l.Title}|{l.Address}|{l.Instructions}|{l.AllowsComments}|{l.ShowsDate}")));
            Is("lines put into a document: their ids", $"{first} {second}", string.Join(' ', document.SignatureLines.Select(l => l.Id)));
            file = document.ToArray(WordFormat.OpenXml);
            Is("a line put into a document and undone", 1, document.Undo() ? document.SignatureLines.Count : -1);
            Is("a line put into a document and done again", 2, document.Redo() ? document.SignatureLines.Count : -1);
            Is("the saved document is as before", true, Alike(file, document.ToArray(WordFormat.OpenXml)));
        }
        Is("the lines of a file", $"{first} {second}", string.Join(' ', OfficeSignatures.Lines(file).Select(l => l.Id)));
        var quoted = SigningKit.Change(file, SigningKit.Text("/word/document.xml", t => Regex.Replace(t, "<o:signatureline[^<]*>", m => m.Value.Replace("&gt;", ">", StringComparison.Ordinal).Replace('"', '\''))));
        Is("lines written with other quotes, and a > in them", $"{first} Head of \"Examples\" & <more> Read it\nfirst.; {second}  ", string.Join("; ", OfficeSignatures.Lines(quoted).Select(l => $"{l.Id} {l.Title} {l.Instructions}")));
        Is("the ids of their shapes", "1025 1026", string.Join(' ', Regex.Matches(Text(file, "/word/document.xml"), "_x0000_i(\\d+)").Select(m => m.Groups[1].Value)));
        Is("lines nobody signed have no words of a signature", "", Shown(file));

        // Signed: the name that was typed or the one on the certificate, or a picture as large as there is room.
        DocumentSigner By(Guid line, string? text = null, byte[]? picture = null, bool other = false) => new(other ? ben : ann) { Line = line, Text = text, Picture = picture ?? default(ReadOnlyMemory<byte>), Time = new DateTimeOffset(2026, 6, 15, 12, 0, 0, TimeSpan.Zero) };
        const string doubt = "Recoverable Signature", broken = "Invalid Signature";
        var signed = OfficeSignatures.Sign(file, By(first, "Ann E."), By(second, other: true));
        Is("signed lines: verdicts", "Untrusted Untrusted", States(signed));
        Is("signed lines: whose signature is whose", $"{first} Ann E.; {second} Ben Example", string.Join("; ", OfficeSignatures.Verify(signed).Select(s => $"{s.Line} {s.Text}")));
        Is("signed lines show who signed", $"X; Bea Example; Head of \"Examples\" & <more>; Signed by: Ann Example; {doubt}; Ann E.; X; Carl Example; Signed by: Ben Example; {doubt}; Ben Example", Shown(signed));
        Is("signed lines in German", "X; Bea Example; Head of \"Examples\" & <more>; Signiert von: Ann Example; Wiederherstellbare Signatur; Ann E.; X; Carl Example; Signiert von: Ben Example; Wiederherstellbare Signatur; Ben Example", Shown(signed, German));
        // The day stands only on the line that shows it.
        var known = new SignatureTrust { Roots = [Of(ann), Of(ben)] };
        Is("signed lines of signers the host trusts", "X; Bea Example; Head of \"Examples\" & <more>; Signed by: Ann Example; Ann E.; X; Carl Example; Signed by: Ben Example; 6/15/2026; Ben Example", Shown(signed, trust: known));
        var one = OfficeSignatures.Sign(file, By(second, "Ben", other: true));
        Is("one line of two signed", $"X; Carl Example; Signed by: Ben Example; {doubt}; Ben", Shown(one));
        Is("a second signature on another line", "Untrusted Untrusted", States(OfficeSignatures.Sign(one, By(first))));
        Refused("a line that is signed already", "signed already", () => OfficeSignatures.Sign(one, By(second)));
        Refused("a line the file does not have", "no signature line", () => OfficeSignatures.Sign(file, By(Guid.NewGuid())));
        Refused("one line for two", "signed already", () => OfficeSignatures.Sign(file, By(first), By(first, other: true)));
        Is("a line whose signature was taken off can be signed again", "Untrusted", States(OfficeSignatures.Sign(OfficeSignatures.Remove(one), By(second))));
        Is("the signed file has its lines", $"{first} {second}", string.Join(' ', OfficeSignatures.Lines(signed).Select(l => l.Id)));

        // What was changed since shows on the line.
        var changed = SigningKit.Change(signed, SigningKit.Text("/word/document.xml", t => t.Replace("Before", "Behind", StringComparison.Ordinal)));
        Is("lines of a file that was changed", 2, Regex.Count(Shown(changed), broken));
        var forged = SigningKit.Change(signed, SigningKit.Text(First, t => t.Replace("<SignatureText>Ann E.", "<SignatureText>Bea E.", StringComparison.Ordinal)));
        Is("a line whose signature was forged, and another", $"X; Bea Example; Head of \"Examples\" & <more>; Signed by: Ann Example; {broken}; Bea E.; X; Carl Example; Signed by: Ben Example; {doubt}; Ben Example", Shown(forged));

        // Cut and sized as Word does it: 205 pixels for the name, 236 for what is asked; 206 by 47 for a picture, in whole ones.
        foreach (var (name, got) in new[] { ("Anna-Magdalena Wilhelmine Example of the Examples at Example", "Anna-Magdalena Wilhelmin..."), ("A text of several words that goes on and on for as long as a text may be here", "A text of several words that ...") })
            Is($"the name {name}", got, Shown(OfficeSignatures.Sign(file, By(second, name))).Split("; ")[^1]);
        foreach (var (width, height, room) in new[] { (150, 60, "117 x 47"), (400, 20, "206 x 10"), (20, 400, "2 x 47"), (1, 1, "47 x 47"), (206, 47, "206 x 47") })
            Is($"a picture of {width} x {height}", $"[{room}]", Shown(OfficeSignatures.Sign(file, By(second, "not shown", Plain(width, height)))).Split("; ")[^1]);
        Is("a picture that is none", $"{doubt}", Shown(OfficeSignatures.Sign(file, By(second, picture: [1, 2, 3, 4]))).Split("; ")[^1]);
        Is("a name too long for the line makes it wider", "0 0 408 128.025", Regex.Replace(Scene(OfficeSignatures.Sign(file, new DocumentSigner(SigningKit.Certificate("CN=Anna-Magdalena Wilhelmine Example of the Examples at Exampl", "p256")) { Line = second })), "(?s).*viewBox=\"([^\"]+)\".*", "$1"));

        // The file has pictures of the line for programs that do not draw it, and they are signed.
        foreach (var (id, words) in new[] { ("idValidSigLnImg", "X; Carl Example; Signed by: Ben Example; 2026-06-15; Ben"), ("idInvalidSigLnImg", $"X; Carl Example; Signed by: Ben Example; {broken}; Ben") })
        {
            var text = Regex.Match(Text(one, First), $"<Object Id=\"{id}\">([^<]*)</Object>").Groups[1].Value;
            var drawn = MetafileConverter.ToSvg(Convert.FromBase64String(text)) ?? "";
            Is($"the picture {id}", words, string.Join("; ", Regex.Matches(drawn, "<text[^>]*>([^<]*)</text>").Select(t => t.Groups[1].Value)));
            Is($"another picture {id}", "Changed", States(SigningKit.Change(one, SigningKit.Text(First, t => t.Replace(text, text[..40] + (text[40] == 'A' ? 'B' : 'A') + text[41..], StringComparison.Ordinal)))));
        }
        Is("a signature that is on no line has no pictures", false, Text(OfficeSignatures.Sign(file, new DocumentSigner(ann)), First).Contains("SigLnImg", StringComparison.Ordinal));

        // A document that is changed is not signed any more, and says so; undone it is.
        using (var document = WordDocument.Open(signed, culture: English))
        {
            var before = Shown(document);
            Is("an open document shows its signed lines", true, before.Contains("Signed by: Ann Example", StringComparison.Ordinal));
            document.Insert(document.Beginning!.Value, 0, "Now: ");
            Is("lines of a document that was changed", "", Shown(document));
            document.Undo();
            Is("lines of a document whose change was undone", before, Shown(document));
            Is("which is saved as it was", true, Alike(signed, document.ToArray(WordFormat.OpenXml)));
            document.Redo();
            Is("lines of a document changed again", "", Shown(document));
            var saved = document.ToArray(WordFormat.OpenXml);
            Is("the changed document has lost the signatures", "", States(saved));
            Is("the changed document has kept the lines", $"{first} {second}", string.Join(' ', OfficeSignatures.Lines(saved).Select(l => l.Id)));
            document.Undo();
            document.SignatureTrust = known;
            Is("lines of an open document when the host trusts the signers", false, Shown(document).Contains("Signature", StringComparison.Ordinal));
            Is("its signatures, judged with those it trusts", "Valid Valid", string.Join(' ', document.VerifySignatures().Select(s => s.State)));
        }

        // Another program than Office: the picture the file has of the line.
        var strange = SigningKit.Change(file, SigningKit.Text("/word/document.xml", t => t.Replace("provid=\"{00000000-", "provid=\"{12345678-", StringComparison.Ordinal)));
        Is("lines another program is to sign show their pictures", "X; Bea Example; Head of \"Examples\" & <more>; X; Carl Example", Shown(strange));
        Is("which program it is", "12345678-0000-0000-0000-000000000000", OfficeSignatures.Lines(strange)[0].Provider.ToString());
        Is("lines another program is to sign, signed by the engine", $"X; Bea Example; Head of \"Examples\" & <more>; Signed by: Ann Example; {doubt}; Ann Example; X; Carl Example", Shown(OfficeSignatures.Sign(strange, By(first))));
        var theirs = SigningKit.Change(one, SigningKit.Text(First, t => t.Replace("<SignatureProviderId>{00000000-", "<SignatureProviderId>{12345678-", StringComparison.Ordinal)));
        Is("a line another program signed", "X; Carl Example", Shown(theirs));

        OnSheets(By, known);
    }

    static string Scene(byte[] file)
    {
        using var document = WordDocument.Open(file, culture: English);
        _ = document.Scenes();
        return string.Concat(Regex.Matches(HtmlScene.Page(document.Scene(0)), "href=\"([^\"]+)\"").Select(m => Pictures.Get(m.Groups[1].Value) is ("image/svg+xml", var bytes) ? Encoding.UTF8.GetString(bytes) : ""));
    }

    void OnSheets(Func<Guid, string?, byte[]?, bool, DocumentSigner> by, SignatureTrust known)
    {
        byte[] file;
        Guid first, second;
        using (var book = Workbook.Create())
        {
            var drawing = book.Sheets[0].AddSignatureLine("Bea Example", 20, 20);
            drawing.Signature!.SignerTitle = "Head of Examples";
            (first, second) = (drawing.Signature.Id, book.Sheets[0].AddSignatureLine("Carl Example", 20, 140).Signature!.Id);
            file = book.ToArray();
        }
        Is("the lines of a workbook's file", $"{first} {second}", string.Join(' ', OfficeSignatures.Lines(file).Select(l => l.Id)));
        var signed = OfficeSignatures.Sign(file, by(first, "Ann E.", null, false), by(second, null, Plain(150, 60), true));
        using var open = Workbook.Open(signed);
        const string before = "X; Bea Example; Head of Examples; Signed by: Ann Example; Recoverable Signature; Ann E.; X; Carl Example; Signed by: Ben Example; Recoverable Signature; [117 x 47]";
        Is("signed lines on a sheet", before, Shown(open));
        open.Culture = FreeSlate.Xlsx.Culture.Get("de-DE");
        Is("signed lines on a sheet in German", "X; Bea Example; Head of Examples; Signiert von: Ann Example; Wiederherstellbare Signatur; Ann E.; X; Carl Example; Signiert von: Ben Example; Wiederherstellbare Signatur; [117 x 47]", Shown(open));
        Is("another language is no change", true, open.Saved);
        open.SignatureTrust = known;
        Is("signed lines on a sheet of signers the host trusts", "X; Bea Example; Head of Examples; Signiert von: Ann Example; 15.06.2026; Ann E.; X; Carl Example; Signiert von: Ben Example; 15.06.2026; [117 x 47]", Shown(open));
        Is("a workbook saved as it is keeps its signatures", "Untrusted Untrusted", States(open.ToArray()));
        open.Sheets[0]["H1"] = 1;
        Is("lines of a workbook that was changed", "X; Bea Example; Head of Examples; X; Carl Example", Shown(open));
        Is("the changed workbook has lost the signatures", "", States(open.ToArray()));
        open.Saved = true;
        Is("lines of a workbook that was changed and saved", "X; Bea Example; Head of Examples; X; Carl Example", Shown(open));
    }

    void Refused(string name, string reason, Action action)
    {
        try
        {
            action();
            Is(name, "refused", "done");
        }
        catch (InvalidOperationException e)
        {
            Is(name, true, e.Message.Contains(reason, StringComparison.Ordinal));
        }
    }
}
