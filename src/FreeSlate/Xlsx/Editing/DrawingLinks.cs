using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.IO;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// The cells objects on a sheet show: a shape the text of a cell (textlink), a picture the one in a cell
/// (aif:imageFormula, what Excel calls placing a picture over cells as a reference). Their references follow edits as
/// formulas do.
/// </summary>
static class DrawingLinks
{
    /// <summary>The extension of a picture that shows the one in a cell.</summary>
    public const string PictureUri = "{53484399-7A02-498B-ADA4-41CD10E50FAC}", PictureNamespace = "http://schemas.microsoft.com/office/drawing/2022/imageformula";

    /// <summary>Rewrites the references of the objects of all sheets, or of the drawings given; <paramref name="rewrite"/> says null for one that stays.</summary>
    public static void Rewrite(Workbook book, Func<ParsedFormula, ParsedFormula?> rewrite, IEnumerable<string>? parts = null)
    {
        var package = book.Package;
        foreach (var part in (parts ?? package.PartNames).Where(n => n.StartsWith("/xl/drawings/drawing", StringComparison.OrdinalIgnoreCase) && n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            if (!Links(package.ReadBytes(part)))
                continue;
            var document = package.ReadXml(part);
            var changed = false;
            foreach (var element in document.Root!.Descendants())
            {
                var link = element.Name.LocalName switch { "sp" => element.Attribute("textlink"), "imageFormula" => element.Attribute("formula"), _ => null };
                if (link == null || link.Value.Trim() is not { Length: > 0 } text || FormulaParser.TryParse(text, 0, 0) is not { } parsed || rewrite(parsed) is not { } rewritten)
                    continue;
                link.Value = FormulaWriter.Write(rewritten, 0, 0);
                changed = true;
            }
            if (changed)
                package.Replace(part, PackageParts.Bytes(document));
        }
    }

    /// <summary>Whether a drawing's markup has a reference at all, which few have.</summary>
    static bool Links(ReadOnlySpan<byte> markup)
    {
        if (markup.IndexOf("imageFormula"u8) >= 0)
            return true;
        for (int at; (at = markup.IndexOf("textlink=\""u8)) >= 0; markup = markup[(at + 10)..])
        {
            if (at + 10 < markup.Length && markup[at + 10] != (byte)'"')
                return true;
        }
        return false;
    }
}
