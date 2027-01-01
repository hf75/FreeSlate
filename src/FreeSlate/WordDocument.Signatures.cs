using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Docx;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate;

// The lines a document has for signatures.
public sealed partial class WordDocument
{
    /// <summary>
    /// Whom to trust when the document shows its lines for signatures, and where <see cref="VerifySignatures"/> is not told. Without
    /// anybody a signed line says what Word says of a signer it does not know: "Recoverable Signature".
    /// </summary>
    public SignatureTrust? SignatureTrust { get; set; }

    /// <summary>
    /// The lines the document has for signatures (Insert &gt; Signature Line), signed or not: a signature made on one names it
    /// (<see cref="PackageSignature.Line"/>).
    /// </summary>
    public IReadOnlyList<Opc.SignatureLine> SignatureLines
    {
        get
        {
            // The package has the other parts as they are now, and the text as it was read whole last.
            var main = context.MainPart;
            return [.. PackageSignatures.Lines(Spliced(whole, islands), main), .. PackageSignatures.Lines(package).Where(l => l.Part != main)];
        }
    }

    /// <summary>
    /// Puts a line into the text at a place of a paragraph for somebody to sign on (Insert &gt; Signature Line), one change: a large X
    /// on a line, beneath it who is to sign and what that person is. It is signed when the document is saved or later, by a signer that
    /// names it (<see cref="DocumentSigner.Line"/>).
    /// </summary>
    /// <param name="title">What the signer is, below the name.</param>
    /// <param name="address">The e-mail address the signer is asked at; the line does not show it.</param>
    /// <param name="instructions">What Office tells the signer before the line is signed; null for the words it has for everybody.</param>
    /// <param name="allowsComments">Whether the signer can say what the signature is for.</param>
    /// <param name="showsDate">Whether the signed line shows the day.</param>
    /// <returns>The line's id.</returns>
    /// <exception cref="NotSupportedException">The place is within what the document computes or keeps; nothing changes.</exception>
    public Guid InsertSignatureLine(int paragraph, int offset, string signer, string? title = null, string? address = null, string? instructions = null, bool allowsComments = false, bool showsDate = true)
    {
        ArgumentNullException.ThrowIfNull(signer);
        var id = Guid.NewGuid();
        var faces = BookFonts.Of(context.FontLocator);
        var picture = SignaturePicture.Draw(faces.Measurer, faces, culture, signer, title).Image;
        var number = islands.Select(i => i.Text).Prepend(wholeText.Text).SelectMany(text => InlineShape().Matches(text)).Select(m => int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture)).DefaultIfEmpty(1024).Max() + 1;
        // As Word writes one (measured through its object model), of its size.
        var markup = new StringBuilder("<w:r><w:pict><v:shapetype id=\"_x0000_t75\" coordsize=\"21600,21600\" o:spt=\"75\" o:preferrelative=\"t\" path=\"m@4@5l@4@11@9@11@9@5xe\" filled=\"f\" stroked=\"f\"><v:stroke joinstyle=\"miter\"/><v:formulas>")
            .Append("<v:f eqn=\"if lineDrawn pixelLineWidth 0\"/><v:f eqn=\"sum @0 1 0\"/><v:f eqn=\"sum 0 0 @1\"/><v:f eqn=\"prod @2 1 2\"/><v:f eqn=\"prod @3 21600 pixelWidth\"/><v:f eqn=\"prod @3 21600 pixelHeight\"/>")
            .Append("<v:f eqn=\"sum @0 0 1\"/><v:f eqn=\"prod @6 1 2\"/><v:f eqn=\"prod @7 21600 pixelWidth\"/><v:f eqn=\"sum @8 21600 0\"/><v:f eqn=\"prod @7 21600 pixelHeight\"/><v:f eqn=\"sum @10 21600 0\"/></v:formulas>")
            .Append("<v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/><o:lock v:ext=\"edit\" aspectratio=\"t\"/></v:shapetype>")
            .Append(CultureInfo.InvariantCulture, $"<v:shape id=\"_x0000_i{number}\" type=\"#_x0000_t75\" alt=\"{(culture.TwoLetterISOLanguageName == "de" ? "Signaturzeile, nicht signiert" : "Signature line, not signed")}\" style=\"width:191.85pt;height:96.15pt\">")
            .Append("<v:imagedata r:id=\"{picture}\" o:title=\"\"/><o:lock v:ext=\"edit\" ungrouping=\"t\" rotation=\"t\" cropping=\"t\" verticies=\"t\" text=\"t\" grouping=\"t\"/>")
            .Append("<o:signatureline v:ext=\"edit\" id=\"").Append(id.ToString("B").ToUpperInvariant()).Append("\" provid=\"{00000000-0000-0000-0000-000000000000}\"");
        Say("o:suggestedsigner", signer);
        Say("o:suggestedsigner2", title);
        Say("o:suggestedsigneremail", address);
        Say("o:signinginstructions", instructions);
        markup.Append(string.IsNullOrEmpty(instructions) ? "" : " signinginstructionsset=\"t\"").Append(allowsComments ? " allowcomments=\"t\"" : "").Append(showsDate ? "" : " showsigndate=\"f\"")
            .Append(" issignatureline=\"t\"/></v:shape></w:pict></w:r>");
        InsertMarkup(paragraph, offset, markup.ToString(), [new NewPart("picture", "/word/media/image1.emf", "image/x-emf", ImageRelationship, picture)]);
        return id;

        void Say(string name, string? text)
        {
            if (!string.IsNullOrEmpty(text))
                markup.Append(' ').Append(name).Append("=\"").Append(Odf.OdfSigner.Escaped(text).Replace("\n", "&#xA;", StringComparison.Ordinal)).Append('"');
        }
    }

    [GeneratedRegex("id=\"_x0000_i(\\d{1,8})\"")]
    private static partial Regex InlineShape();

    /// <summary>
    /// Has the lines for signatures show what they have to: who signed them as long as the document is as it was opened, and nobody
    /// as soon as it was changed, since it loses its signatures when it is saved then. Where they show something else, it is read again.
    /// </summary>
    void Resign()
    {
        if (!context.HasSigned || context.ShowsSigned == (version == 0) && ReferenceEquals(context.Trust, SignatureTrust))
            return;
        var (was, previous, changed) = (blocks, wholeText, islands);
        package.Replace(context.MainPart, Spliced(whole, changed));
        ReadWhole();
        Rebase(previous, changed);
        ModelReader.Keep(was, blocks);
        Index();
        versions[version] = new Version(whole, islands, kept, partBytes);
    }
}
