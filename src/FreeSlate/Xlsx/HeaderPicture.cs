using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

/// <summary>The six places for a text or a picture above and below the cells of printed pages.</summary>
public enum HeaderFooterPlace { LeftHeader, CenterHeader, RightHeader, LeftFooter, CenterFooter, RightFooter }

/// <summary>The pages a header or a footer is for: all of them, or those that have one of their own (<see cref="PageSetup.DifferentEvenPages"/>, <see cref="PageSetup.DifferentFirstPage"/>).</summary>
public enum HeaderFooterPages { All, Even, First }

/// <summary>How a picture is shown: with its own colors, in grays, in black and white, or washed out as behind a text.</summary>
public enum PictureColors { Own = 1, Grayscale, BlackAndWhite, Washout }

/// <summary>
/// The picture of a header or a footer (Page Layout, Header/Footer, Picture). It is printed where the text of its place has the code &amp;G
/// (<see cref="PageSetup.Header"/>), and stays with the sheet while there is none. Its size is in points and always a whole number of pixels, as in
/// Excel (measured).
/// </summary>
public sealed class HeaderPicture
{
    static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    static readonly XNamespace O = "urn:schemas-microsoft-com:office:office";
    static readonly XNamespace R = DrawingMarkup.OfficeRelationships;

    /// <summary>What VML counts a whole in.</summary>
    const double One = 65536;

    readonly Worksheet sheet;
    readonly string name;

    HeaderPicture(Worksheet sheet, string name) => (this.sheet, this.name) = (sheet, name);

    static string NameOf(HeaderFooterPlace place, HeaderFooterPages pages) => place switch
    {
        HeaderFooterPlace.LeftHeader => "LH",
        HeaderFooterPlace.CenterHeader => "CH",
        HeaderFooterPlace.RightHeader => "RH",
        HeaderFooterPlace.LeftFooter => "LF",
        HeaderFooterPlace.CenterFooter => "CF",
        HeaderFooterPlace.RightFooter => "RF",
        _ => throw new ArgumentOutOfRangeException(nameof(place)),
    } + pages switch { HeaderFooterPages.Even => "EVEN", HeaderFooterPages.First => "FIRST", _ => "" };

    // ---------------------------------------------------------------- the drawing of a sheet's headers and footers

    static Relationship? Link(Worksheet sheet) =>
        sheet.Part != null && SheetSections.Find(sheet, "legacyDrawingHF") is { } section && (string?)section.Attribute(R + "id") is { } id
        && sheet.Workbook.Package.Relationship(sheet.Part, id) is { External: false } link && sheet.Workbook.Package.Exists(link.Target) ? link : null;

    static XElement? Shape(XDocument drawing, string name) =>
        drawing.Descendants(V + "shape").FirstOrDefault(s => string.Equals((string?)s.Attribute("id"), name, StringComparison.OrdinalIgnoreCase) && s.Element(V + "imagedata") != null);

    internal static HeaderPicture? Of(Worksheet sheet, HeaderFooterPlace place, HeaderFooterPages pages) =>
        NameOf(place, pages) is var name && Link(sheet) is { } link && Shape(sheet.Workbook.Package.ReadXml(link.Target), name) != null ? new HeaderPicture(sheet, name) : null;

    internal static HeaderPicture Put(Worksheet sheet, HeaderFooterPlace place, HeaderFooterPages pages, byte[] picture, string title)
    {
        var (width, height) = Worksheet.PictureSize(picture);
        var name = NameOf(place, pages);
        RangeEditor.Ready(sheet);
        if (sheet.Part == null)
            throw new InvalidOperationException($"{sheet.Name} has no place in a file yet.");
        var package = sheet.Workbook.Package;
        if (Link(sheet) is not { } link)
        {
            var part = SheetParts.Free(package, "/xl/drawings/vmlDrawing", ".vml");
            // The shapes are known by their names here; their numbers are of the first block, as Excel gives them to the pictures of a sheet's headers.
            var markup = $"<xml xmlns:v=\"{V}\" xmlns:o=\"{O}\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>"
                + "<v:shapetype id=\"_x0000_t75\" coordsize=\"21600,21600\" o:spt=\"75\" o:preferrelative=\"t\" path=\"m@4@5l@4@11@9@11@9@5xe\" filled=\"f\" stroked=\"f\"><v:stroke joinstyle=\"miter\"/>"
                + "<v:formulas><v:f eqn=\"if lineDrawn pixelLineWidth 0\"/><v:f eqn=\"sum @0 1 0\"/><v:f eqn=\"sum 0 0 @1\"/><v:f eqn=\"prod @2 1 2\"/><v:f eqn=\"prod @3 21600 pixelWidth\"/>"
                + "<v:f eqn=\"prod @3 21600 pixelHeight\"/><v:f eqn=\"sum @0 0 1\"/><v:f eqn=\"prod @6 1 2\"/><v:f eqn=\"prod @7 21600 pixelWidth\"/><v:f eqn=\"sum @8 21600 0\"/>"
                + "<v:f eqn=\"prod @7 21600 pixelHeight\"/><v:f eqn=\"sum @10 21600 0\"/></v:formulas><v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/>"
                + "<o:lock v:ext=\"edit\" aspectratio=\"t\"/></v:shapetype></xml>";
            var id = SheetParts.Add(package, sheet.Part, part, Encoding.UTF8.GetBytes(markup), DrawingMarkup.OfficeRelationships + "/vmlDrawing", "application/vnd.openxmlformats-officedocument.vmlDrawing");
            SheetSections.Change(sheet, "legacyDrawingHF", element => element.SetAttributeValue(R + "id", id));
            link = package.Relationship(sheet.Part, id)!;
        }
        var made = new HeaderPicture(sheet, name);
        var image = DrawingMarkup.AddPicture(package, link.Target, picture);
        made.Edit((drawing, old) =>
        {
            var number = drawing.Descendants(V + "shape").Select(s => ((string?)s.Attribute(O + "spid"))?.Split('s')[^1]).Select(n => int.TryParse(n, out var at) ? at : 0).DefaultIfEmpty(1024).Max() + 1;
            var shape = new XElement(V + "shape", new XAttribute("id", name), new XAttribute(O + "spid", "_x0000_s" + Math.Max(number, 1025).ToString(CultureInfo.InvariantCulture)),
                new XAttribute("type", "#_x0000_t75"), new XAttribute("style", ""), new XElement(V + "imagedata", new XAttribute(O + "relid", image), new XAttribute(O + "title", title)),
                new XElement(O + "lock", new XAttribute(V + "ext", "edit"), new XAttribute("rotation", "t")));
            Size(shape, width, height);
            if (old != null)
                old.ReplaceWith(shape);
            else
                drawing.Root!.Add(shape);
        });
        return made;
    }

    void Edit(Action<XDocument, XElement?> change)
    {
        var package = sheet.Workbook.Package;
        if (Link(sheet) is not { } link)
            throw new InvalidOperationException("The picture is gone.");
        var drawing = package.ReadXml(link.Target);
        change(drawing, Shape(drawing, name));
        package.Replace(link.Target, PackageParts.Bytes(drawing));
        sheet.Touch();
    }

    void Edit(Action<XElement> change) => Edit((_, shape) => change(shape ?? throw new InvalidOperationException("The picture is gone.")));

    XElement Markup => Link(sheet) is { } link && Shape(sheet.Workbook.Package.ReadXml(link.Target), name) is { } shape ? shape : throw new InvalidOperationException("The picture is gone.");

    XElement Image => Markup.Element(V + "imagedata")!;

    // ---------------------------------------------------------------- what is said of it

    /// <summary>What it is called: the name of the file it came from, without its ending.</summary>
    public string Name => (string?)Image.Attribute(O + "title") ?? "";

    /// <summary>The bytes of its file.</summary>
    public byte[] ToArray() => Link(sheet) is { } link && ((string?)Image.Attribute(O + "relid") ?? (string?)Image.Attribute(R + "id")) is { } id
        && sheet.Workbook.Package.Relationship(link.Target, id) is { External: false } image && sheet.Workbook.Package.Exists(image.Target) ? sheet.Workbook.Package.ReadBytes(image.Target) : [];

    /// <summary>How wide it is, in points; where the proportions are kept the height goes along.</summary>
    public double Width
    {
        get => HeaderPictures.Size((string?)Markup.Attribute("style")).Width;
        set => Resize(value, null);
    }

    /// <summary>How high it is, in points; where the proportions are kept the width goes along.</summary>
    public double Height
    {
        get => HeaderPictures.Size((string?)Markup.Attribute("style")).Height;
        set => Resize(null, value);
    }

    /// <summary>Whether width and height keep their proportion, as they do until this says otherwise.</summary>
    public bool KeepsProportions
    {
        get => (string?)Markup.Element(O + "lock")?.Attribute("aspectratio") is not ("f" or "false");
        set => Edit(shape =>
        {
            if (shape.Element(O + "lock") is not { } locked)
                shape.Add(locked = new XElement(O + "lock", new XAttribute(V + "ext", "edit")));
            locked.SetAttributeValue("aspectratio", value ? null : "f");
        });
    }

    void Resize(double? width, double? height)
    {
        var given = width ?? height ?? 0;
        if (!double.IsFinite(given) || given is < 0 or > 169056)
            throw new ArgumentOutOfRangeException(width != null ? nameof(Width) : nameof(Height));
        var keeps = KeepsProportions;
        Edit(shape =>
        {
            var (w, h) = HeaderPictures.Size((string?)shape.Attribute("style"));
            if (width is { } wide)
                Size(shape, wide, keeps && w > 0 ? h * wide / w : h);
            else if (height is { } high)
                Size(shape, keeps && h > 0 ? w * high / h : w, high);
        });
    }

    static void Size(XElement shape, double width, double height)
    {
        static string Pixels(double points) => (Math.Round(points / 0.75, MidpointRounding.AwayFromZero) * 0.75).ToString(CultureInfo.InvariantCulture) + "pt";
        shape.SetAttributeValue("style", $"position:absolute;margin-left:0;margin-top:0;width:{Pixels(width)};height:{Pixels(height)};z-index:1");
    }

    /// <summary>How bright it is, from 0 (black) to 1 (white); 0.5 leaves it as it is.</summary>
    public double Brightness
    {
        get => 0.5 + Part(Image, "blacklevel");
        set => Edit(shape => shape.Element(V + "imagedata")!.SetAttributeValue("blacklevel", Part(Share(value) - 0.5)));
    }

    /// <summary>Its contrast, from 0 (gray) to 1; 0.5 leaves it as it is.</summary>
    public double Contrast
    {
        get => Image.Attribute("gain") == null ? 0.5 : Part(Image, "gain") is var gain && gain <= 1 ? gain / 2 : 1 - 1 / (2 * gain);
        set
        {
            var gain = Share(value) <= 0.5 ? value * 2 : 1 / (2 * (1 - Math.Min(value, 0.99999)));
            Edit(shape => shape.Element(V + "imagedata")!.SetAttributeValue("gain", Math.Abs(gain - 1) < 1e-9 ? null : ((long)(gain * One)).ToString(CultureInfo.InvariantCulture) + "f"));
        }
    }

    /// <summary>How its colors are shown. A brightness or contrast of its own goes when it is washed out or gets its own colors back.</summary>
    public PictureColors Colors
    {
        get => IsSaid(Image, "bilevel") ? PictureColors.BlackAndWhite : IsSaid(Image, "grayscale") ? PictureColors.Grayscale
            : Math.Abs(Brightness - 0.85) < 1e-3 && Math.Abs(Contrast - 0.15) < 1e-3 ? PictureColors.Washout : PictureColors.Own;
        set
        {
            if (!Enum.IsDefined(value))
                throw new ArgumentOutOfRangeException(nameof(value));
            Edit(shape =>
            {
                var image = shape.Element(V + "imagedata")!;
                image.SetAttributeValue("grayscale", value is PictureColors.Grayscale or PictureColors.BlackAndWhite ? "t" : null);
                image.SetAttributeValue("bilevel", value == PictureColors.BlackAndWhite ? "t" : null);
                if (value is PictureColors.Own or PictureColors.Washout)
                {
                    image.SetAttributeValue("gain", value == PictureColors.Washout ? "19661f" : null);
                    image.SetAttributeValue("blacklevel", value == PictureColors.Washout ? "22938f" : null);
                }
            });
        }
    }

    /// <summary>
    /// What is cut off at its sides, in points of the picture's own size; less than nothing leaves room there. The rest keeps its scale: the
    /// picture gets as much smaller.
    /// </summary>
    public (double Left, double Top, double Right, double Bottom) Crop
    {
        get
        {
            var (image, (width, height)) = (Image, Own());
            return (Part(image, "cropleft") * width, Part(image, "croptop") * height, Part(image, "cropright") * width, Part(image, "cropbottom") * height);
        }
        set
        {
            var (width, height) = Own();
            foreach (var (share, all) in new[] { (value.Left + value.Right, width), (value.Top + value.Bottom, height) })
            {
                if (!double.IsFinite(share) || share >= all)
                    throw new ArgumentOutOfRangeException(nameof(value), "Nothing would be left of the picture.");
            }
            Edit(shape =>
            {
                var image = shape.Element(V + "imagedata")!;
                double Left(string a, string b) => 1 - Part(image, a) - Part(image, b);
                var (across, down) = (Left("cropleft", "cropright"), Left("croptop", "cropbottom"));
                foreach (var (side, share) in new[] { ("cropleft", value.Left / width), ("croptop", value.Top / height), ("cropright", value.Right / width), ("cropbottom", value.Bottom / height) })
                    image.SetAttributeValue(side, Part(share, rounds: true));
                var (w, h) = HeaderPictures.Size((string?)shape.Attribute("style"));
                Size(shape, w * Left("cropleft", "cropright") / across, h * Left("croptop", "cropbottom") / down);
            });
        }
    }

    (double Width, double Height) Own() => ToArray() is { Length: > 0 } picture ? Worksheet.PictureSize(picture) : (Width, Height);

    /// <summary>Takes the picture away; the text of its place stays as it is.</summary>
    public void Delete()
    {
        if (Link(sheet) is not { } link)
            return;
        RangeEditor.Ready(sheet);
        var package = sheet.Workbook.Package;
        var drawing = package.ReadXml(link.Target);
        if (Shape(drawing, name) is not { } shape)
            return;
        var id = (string?)shape.Element(V + "imagedata")!.Attribute(O + "relid");
        shape.Remove();
        if (!drawing.Descendants(V + "shape").Any())
        {
            SheetSections.Change(sheet, "legacyDrawingHF", element => element.SetAttributeValue(R + "id", null));
            SheetParts.Remove(package, sheet.Part!, link);
        }
        else
        {
            package.Replace(link.Target, PackageParts.Bytes(drawing));
            if (id != null && !drawing.Descendants(V + "imagedata").Any(i => (string?)i.Attribute(O + "relid") == id) && package.Relationship(link.Target, id) is { } image)
                SheetParts.Remove(package, link.Target, image);
        }
        sheet.Touch();
    }

    // ---------------------------------------------------------------- how VML writes numbers

    static bool IsSaid(XElement element, string attribute) => (string?)element.Attribute(attribute) is "t" or "true" or "1";

    static double Share(double value) => value is >= 0 and <= 1 ? value : throw new ArgumentOutOfRangeException(nameof(value), "A share lies between 0 and 1.");

    /// <summary>A part of a whole: in 65536ths ("6554f"), or as a number.</summary>
    static double Part(XElement element, string attribute) =>
        (string?)element.Attribute(attribute) is not { } text ? 0
        : text.EndsWith('f') && double.TryParse(text[..^1], NumberStyles.Float, CultureInfo.InvariantCulture, out var parts) ? parts / One
        : double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;

    static string? Part(double share, bool rounds = false) =>
        Math.Abs(share) < 1e-9 ? null : ((long)(rounds ? Math.Round(share * One) : share * One)).ToString(CultureInfo.InvariantCulture) + "f";
}

public sealed partial class Worksheet
{
    /// <summary>The picture of a header or footer; null where there is none. The text of its place says with &amp;G that it is printed (<see cref="PageSetup"/>).</summary>
    public HeaderPicture? HeaderPicture(HeaderFooterPlace place, HeaderFooterPages pages = HeaderFooterPages.All) => Xlsx.HeaderPicture.Of(this, place, pages);

    /// <summary>
    /// Gives a header or footer a picture in place of the one it has, as large as the picture is at the resolution it says. It is printed where the
    /// text of the place has the code &amp;G.
    /// </summary>
    /// <param name="place">Where it stands.</param>
    /// <param name="picture">The bytes of a PNG, JPEG, GIF, BMP, TIFF, EMF or WMF file.</param>
    /// <param name="pages">The pages it is for.</param>
    /// <param name="name">What it is called.</param>
    public HeaderPicture SetHeaderPicture(HeaderFooterPlace place, byte[] picture, HeaderFooterPages pages = HeaderFooterPages.All, string name = "") =>
        Xlsx.HeaderPicture.Put(this, place, pages, picture, name);
}
