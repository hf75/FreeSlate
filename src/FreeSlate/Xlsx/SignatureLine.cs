using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx;

/// <summary>
/// A line on a sheet for somebody to sign on (Insert, Signature Line; Signature.Setup in Excel's interface): whom it asks
/// for and what it says to that person. Whether and by whom it was signed stands in the file's signatures.
/// </summary>
public sealed class SignatureLine
{
    static readonly XNamespace O = LegacyDrawing.O;

    internal SignatureLine(SheetDrawing drawing) => Drawing = drawing;

    /// <summary>The line as an object of its sheet.</summary>
    public SheetDrawing Drawing { get; }

    KeptObject Kept => Drawing.Kept!;

    XElement Markup => Of(Kept)!;

    internal static XElement? Of(KeptObject? kept) => kept?.Shape?.Element?.Elements(O + "signatureline").FirstOrDefault();

    /// <summary>Who is to sign.</summary>
    public string Signer { get => Said(O + "suggestedsigner"); set => Say(O + "suggestedsigner", value, shown: true); }

    /// <summary>What that person is, below the name.</summary>
    public string SignerTitle { get => Said(O + "suggestedsigner2"); set => Say(O + "suggestedsigner2", value, shown: true); }

    /// <summary>The address the person is asked at.</summary>
    public string SignerEmail { get => Said(O + "suggestedsigneremail"); set => Say(O + "suggestedsigneremail", value); }

    /// <summary>What Office tells the person before the line is signed; empty for the words it has for everybody.</summary>
    public string Instructions
    {
        // Excel 16 writes it in the namespace the other texts have, the format's schema has it without.
        get => Said(O + "signinginstructions") is { Length: > 0 } text ? text : Said("signinginstructions");
        set => Change(markup =>
        {
            markup.SetAttributeValue("signinginstructions", null);
            markup.SetAttributeValue(O + "signinginstructions", string.IsNullOrEmpty(value) ? null : value);
            markup.SetAttributeValue("signinginstructionsset", string.IsNullOrEmpty(value) ? null : "t");
        });
    }

    /// <summary>Whether the person can say what the signature is for.</summary>
    public bool AllowsComments { get => Flag("allowcomments", false); set => Change(m => m.SetAttributeValue("allowcomments", value ? "t" : null)); }

    /// <summary>Whether a signed line shows the day it was signed.</summary>
    public bool ShowsDate { get => Flag("showsigndate", true); set => Change(m => m.SetAttributeValue("showsigndate", value ? null : "f")); }

    /// <summary>What a signature names the line by that it was made on.</summary>
    public Guid Id => Guid.TryParse(Said("id"), out var id) ? id : default;

    /// <summary>The program that signs, by an id of its own; all zeros for Office.</summary>
    public Guid Provider => Guid.TryParse(Said("provid"), out var id) ? id : default;

    string Said(XName name) => (string?)Markup.Attribute(name) ?? "";

    bool Flag(string name, bool usual) => Said(name) is { Length: > 0 } text ? text[0] is 't' or 'T' or '1' : usual;

    void Say(XName name, string value, bool shown = false)
    {
        ArgumentNullException.ThrowIfNull(value);
        Change(markup => markup.SetAttributeValue(name, value.Length > 0 ? value : null), shown);
    }

    void Change(Action<XElement> change, bool shown = false) => Drawing.EditKept(kept =>
    {
        change(Markup);
        kept.Shape!.Changed();
        if (shown)
            EmbeddedMarkup.Show(kept, SignaturePicture.Draw(Drawing.Sheet.Workbook, Signer, SignerTitle));
        kept.Changed("legacy");
    });
}

public sealed partial class SheetDrawing
{
    /// <summary>The line for a signature an object is; null for others.</summary>
    public SignatureLine? Signature => Kept is { Kind: KeptKind.Picture } kept && SignatureLine.Of(kept) != null ? new SignatureLine(this) : null;

    /// <summary>Changes the copies the sheet's parts have of an object.</summary>
    internal void EditKept(Action<KeptObject> change)
    {
        Sheet.Drawable();
        var kept = Kept!;
        change(kept);
        kept.Write();
        Sheet.Workbook.Parts.Renewed();
        Sheet.Touch();
    }
}

public sealed partial class Worksheet
{
    /// <summary>
    /// Puts a line on the sheet for somebody to sign on (Insert, Signature Line), at a place in points: a large X on a line,
    /// and beneath it who is to sign. What else it says is set afterwards (<see cref="SheetDrawing.Signature"/>).
    /// </summary>
    /// <exception cref="InvalidOperationException">A protected sheet.</exception>
    public SheetDrawing AddSignatureLine(string signer, double left, double top)
    {
        ArgumentNullException.ThrowIfNull(signer);
        Drawable();
        var package = Workbook.Package;
        var geometry = new DrawingEdits.Geometry(this);
        var box = Points(left, top, SignaturePicture.Width, SignaturePicture.Height);
        var (from, to) = (geometry.Marker(box.Item1, box.Item2), geometry.Marker(box.Item1 + box.Item3, box.Item2 + box.Item4));
        var legacy = LegacyDrawing.Make(this);
        var id = legacy.NextId();
        var image = DrawingMarkup.AddPicture(package, legacy.Part, SignaturePicture.Draw(Workbook, signer, ""));
        static string Int(long value) => value.ToString(CultureInfo.InvariantCulture);
        static string Of(double points) => points.ToString("0.##", CultureInfo.InvariantCulture);
        var anchor = string.Join(", ", new[] { from, to }.SelectMany(c => new[] { c.Item1, c.Item2 / 9525, c.Item3, c.Item4 / 9525 }).Select(Int));
        // As Office writes one (measured); the text for screen readers is in the language of the user.
        var description = Workbook.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Microsoft Office-Signaturzeile..." : "Microsoft Office Signature Line...";
        var said = new XAttribute("x", signer).ToString()[2..];
        legacy.Add($"<v:shape id=\"_x0000_s{Int(id)}\" type=\"#{EmbeddedMarkup.LegacyType}\" alt=\"{description}\"\r\n  style='position:absolute;margin-left:{Of(left)}pt;margin-top:{Of(top)}pt;width:{Of(SignaturePicture.Width)}pt;height:{Of(SignaturePicture.Height)}pt;z-index:{Int(legacy.Shapes.Count + 1)}'>\r\n"
            + $"  <v:imagedata o:relid=\"{image}\" o:title=\"\"/>\r\n  <o:lock v:ext=\"edit\" ungrouping=\"t\" rotation=\"t\" cropping=\"t\" verticies=\"t\"\r\n   text=\"t\" grouping=\"t\"/>\r\n"
            + $"  <o:signatureline v:ext=\"edit\" id=\"{Guid.NewGuid().ToString("B").ToUpperInvariant()}\"\r\n   provid=\"{{00000000-0000-0000-0000-000000000000}}\" o:suggestedsigner={said} issignatureline=\"t\"/>\r\n"
            + $"  <x:ClientData ObjectType=\"Pict\">\r\n   <x:SizeWithCells/>\r\n   <x:Anchor>{anchor}</x:Anchor>\r\n   <x:CF>Pict</x:CF>\r\n   <x:AutoPict/>\r\n  </x:ClientData>\r\n </v:shape>", EmbeddedMarkup.LegacyType, EmbeddedMarkup.LegacyTypeMarkup);
        legacy.Write();
        Workbook.Parts.Renewed();
        MarkupChanged();
        Touch();
        return new SheetDrawing(this, Objects.Find(id)!);
    }
}
