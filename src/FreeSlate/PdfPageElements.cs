using System.Globalization;

namespace FreeSlate;

/// <summary>A place on a page as it is displayed.</summary>
public enum PdfPagePlace { TopLeft, Top, TopRight, Left, Center, Right, BottomLeft, Bottom, BottomRight }

/// <summary>What can stand on pages in addition to their own content.</summary>
[Flags]
public enum PdfPageElements
{
    None = 0,
    /// <summary>Headers, footers and page numbers.</summary>
    HeadersAndFooters = 1,
    BatesNumbers = 2,
    Watermarks = 4,
    /// <summary>What covers a whole page behind its content.</summary>
    Backgrounds = 8,
    All = 15
}

/// <summary>How far away from the edges of a page something stands, in points.</summary>
public readonly record struct PdfMargins(double Left,double Top,double Right,double Bottom);

/// <summary>A text or a picture that stands over the content of pages or behind it, for example <c>new PdfWatermark { Text = "DRAFT",
/// Angle = 45, Opacity = .3 }</c>. It stands upright on turned pages as well.</summary>
public sealed record PdfWatermark
{
    /// <summary>The text, which can have several lines.</summary>
    public string Text { get; init; } = "";

    /// <summary>What the text looks like. A size of 0 fits it to the page, as it is without a format of its own.</summary>
    public PdfTextFormat Format { get; init; } = new() { Size = 0,Alignment = PdfTextAlignment.Center };

    /// <summary>A PNG, JPEG, GIF, BMP or TIFF file, or a PDF file of which a page is shown, instead of a text. Text and drawings of a
    /// PDF page stay what they are.</summary>
    public byte[]? Picture { get; init; }

    /// <summary>Which page of a PDF file it is.</summary>
    public int PicturePage { get; init; } = 1;

    /// <summary>From 0 for nothing to 1 for something that covers what is behind it.</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>By how many degrees it is turned, counterclockwise.</summary>
    public double Angle { get; init; }

    /// <summary>How much of the page it takes: 1 is as large as the page allows. Without it a picture has its natural size, and a
    /// text the size of its format, or .8 if that has none.</summary>
    public double? Scale { get; init; }

    public PdfPagePlace Place { get; init; } = PdfPagePlace.Center;

    /// <summary>How far it is moved from its place to the right, in points.</summary>
    public double OffsetX { get; init; }

    /// <summary>How far it is moved from its place down, in points.</summary>
    public double OffsetY { get; init; }

    /// <summary>Whether it stands behind the content of the page. A page that is a picture as a whole hides it.</summary>
    public bool Behind { get; init; }

    /// <summary>Whether it is seen on the screen. Where screen and paper differ, a layer says so.</summary>
    public bool OnScreen { get; init; } = true;

    /// <summary>Whether it is printed.</summary>
    public bool Printed { get; init; } = true;
}

/// <summary>What covers whole pages behind their content: a color, a picture, or a page of another PDF file such as the paper
/// of a letter.</summary>
public sealed record PdfPageBackground
{
    /// <summary>The color as 0xRRGGBB.</summary>
    public uint? Color { get; init; }

    /// <inheritdoc cref="PdfWatermark.Picture"/>
    public byte[]? Picture { get; init; }

    /// <inheritdoc cref="PdfWatermark.PicturePage"/>
    public int PicturePage { get; init; } = 1;

    /// <inheritdoc cref="PdfWatermark.Opacity"/>
    public double Opacity { get; init; } = 1;

    /// <summary>How much of the page the picture takes: 1 is as large as the page allows. Without it the picture has its natural size.</summary>
    public double? Scale { get; init; } = 1;

    public PdfPagePlace Place { get; init; } = PdfPagePlace.Center;

    /// <inheritdoc cref="PdfWatermark.OnScreen"/>
    public bool OnScreen { get; init; } = true;

    /// <inheritdoc cref="PdfWatermark.Printed"/>
    public bool Printed { get; init; } = true;
}

/// <summary>Texts at the upper and at the lower edge of pages. They can have several lines, and some words in braces stand for what
/// is different on every page:
/// <list type="bullet">
/// <item><c>{page}</c> is the number of the page, and <c>{page:000}</c> the same number with three digits.</item>
/// <item><c>{pages}</c> is the number of the last page.</item>
/// <item><c>{label}</c> is the label of the page, for example iv or A-3.</item>
/// <item><c>{date}</c> is the date, and <c>{date:d MMMM yyyy}</c> the date in another form.</item>
/// <item><c>{title}</c> is the title of the document.</item>
/// </list>
/// Braces that are meant themselves are doubled.</summary>
public sealed record PdfHeaderFooter
{
    public string HeaderLeft { get; init; } = "";
    public string HeaderCenter { get; init; } = "";
    public string HeaderRight { get; init; } = "";
    public string FooterLeft { get; init; } = "";
    public string FooterCenter { get; init; } = "";
    public string FooterRight { get; init; } = "";
    public PdfTextFormat Format { get; init; } = new() { Size = 10 };
    public PdfMargins Margins { get; init; } = new(72,36,72,36);

    /// <summary>The number of the first of these pages. The others are counted from there. Without it every page has the
    /// number that it has in the document.</summary>
    public int? FirstNumber { get; init; }

    /// <summary>The date, today without one.</summary>
    public DateTime? Date { get; init; }

    /// <summary>In which language dates and numbers are written, the one of the program without it.</summary>
    public CultureInfo? Culture { get; init; }
}

/// <summary>Numbers that go on from page to page and from one document to the next one, so that every page of a case can be named.</summary>
public sealed record PdfBatesNumbers
{
    /// <summary>The number of the first page.</summary>
    public long First { get; init; } = 1;

    /// <summary>How many digits a number has at least.</summary>
    public int Digits { get; init; } = 6;

    /// <summary>What stands before each number.</summary>
    public string Prefix { get; init; } = "";

    /// <summary>What stands behind each number.</summary>
    public string Suffix { get; init; } = "";

    /// <summary>Where it stands: at one of the corners, or in the middle of the upper or lower edge.</summary>
    public PdfPagePlace Place { get; init; } = PdfPagePlace.BottomRight;
    public PdfTextFormat Format { get; init; } = new() { Size = 10 };
    public PdfMargins Margins { get; init; } = new(36,36,36,36);
}
