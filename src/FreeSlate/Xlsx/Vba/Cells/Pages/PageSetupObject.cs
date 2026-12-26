using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>How a sheet prints.</summary>
sealed class PageSetupObject(Worksheet sheet) : SheetPart(sheet)
{
    static readonly Choices<bool> Orders = new((false, 1), (true, 2));
    static readonly Choices<PageOrientation> Orientations = new((PageOrientation.Portrait, 1), (PageOrientation.Landscape, 2));
    static readonly Choices<PrintedNotes> NoteKinds = new((PrintedNotes.None, -4142), (PrintedNotes.AtEnd, 1), (PrintedNotes.AsDisplayed, 16));
    static readonly Choices<PrintedErrors> ErrorKinds = new((PrintedErrors.Displayed, 0), (PrintedErrors.Blank, 1), (PrintedErrors.Dash, 2), (PrintedErrors.NotAvailable, 3));

    const int Automatic = -4105;

    public static readonly VbaType Described = VbaType.Of<PageSetupObject>("PageSetup", t =>
    {
        t.Property("Orientation As XlPageOrientation", o => Orientations.Of(o.Setup.Orientation), (o, value) => o.Setup = o.Setup with { Orientation = Orientations.Get(value, "Orientation", "PageSetup") });
        // A sheet that names no paper prints on the user's, which is A4 here.
        t.Property("PaperSize As XlPaperSize", o => o.Setup.PaperSize is > 0 and var paper ? paper : 9,
            (o, value) => o.Setup = o.Setup with { PaperSize = value.ToInt32() is >= 1 and <= 256 and var paper ? paper : throw Refused("PaperSize") });
        t.Property("Order As XlOrder", o => Orders.Of(o.Setup.OverThenDown), (o, value) => o.Setup = o.Setup with { OverThenDown = Orders.Get(value, "Order", "PageSetup") });
        t.Property("FirstPageNumber As Long", o => o.Setup.FirstPageNumber ?? Automatic, (o, value) => o.Setup = o.Setup with { FirstPageNumber = value.ToInt32() is not Automatic and var number ? number : null });
        t.Property("PrintQuality([Index])", (o, a) => o.Quality(a), (o, a, value) => o.Improve(a, value));

        // A number is the scale; False has the sheet fit the pages told, which are kept while the scale counts.
        t.Property("Zoom", o => o.Setup is { Fit: null, Scale: var scale } ? scale : false, (o, value) =>
        {
            if (value.Kind == VbaKind.Boolean)
                o.Setup = !value.ToBoolean() ? o.Setup with { Fit = o.Setup.Fit ?? o.Setup.FitPages } : throw Refused("Zoom");
            else
                o.Setup = o.Setup with { Fit = null, FitPages = o.Setup.Fit ?? o.Setup.FitPages, Scale = value.ToInt32() is >= 10 and <= 400 and var scale ? scale : throw Refused("Zoom") };
        });
        t.Property("FitToPagesWide", o => Pages(o.Fits.Wide), (o, value) => o.Fits = o.Fits with { Wide = Pages(value, "FitToPagesWide") });
        t.Property("FitToPagesTall", o => Pages(o.Fits.High), (o, value) => o.Fits = o.Fits with { High = Pages(value, "FitToPagesTall") });

        Margin("LeftMargin", m => m.Left, (m, to) => m with { Left = to });
        Margin("RightMargin", m => m.Right, (m, to) => m with { Right = to });
        Margin("TopMargin", m => m.Top, (m, to) => m with { Top = to });
        Margin("BottomMargin", m => m.Bottom, (m, to) => m with { Bottom = to });
        Margin("HeaderMargin", m => m.Header, (m, to) => m with { Header = to });
        Margin("FooterMargin", m => m.Footer, (m, to) => m with { Footer = to });

        Flag("CenterHorizontally", s => s.CenterHorizontally, (s, to) => s with { CenterHorizontally = to });
        Flag("CenterVertically", s => s.CenterVertically, (s, to) => s with { CenterVertically = to });
        Flag("PrintGridlines", s => s.GridLines, (s, to) => s with { GridLines = to });
        Flag("PrintHeadings", s => s.Headings, (s, to) => s with { Headings = to });
        Flag("BlackAndWhite", s => s.BlackAndWhite, (s, to) => s with { BlackAndWhite = to });
        Flag("Draft", s => s.Draft, (s, to) => s with { Draft = to });
        Flag("PrintNotes", s => s.Notes != PrintedNotes.None, (s, to) => s with { Notes = !to ? PrintedNotes.None : s.Notes == PrintedNotes.None ? PrintedNotes.AtEnd : s.Notes });
        Flag("OddAndEvenPagesHeaderFooter", s => s.DifferentEvenPages, (s, to) => s with { DifferentEvenPages = to });
        Flag("DifferentFirstPageHeaderFooter", s => s.DifferentFirstPage, (s, to) => s with { DifferentFirstPage = to });
        Flag("ScaleWithDocHeaderFooter", s => s.HeadersScale, (s, to) => s with { HeadersScale = to });
        Flag("AlignMarginsHeaderFooter", s => s.HeadersAlign, (s, to) => s with { HeadersAlign = to });
        t.Property("PrintComments As XlPrintLocation", o => NoteKinds.Of(o.Setup.Notes), (o, value) => o.Setup = o.Setup with { Notes = NoteKinds.Get(value, "PrintComments", "PageSetup") });
        t.Property("PrintErrors As XlPrintErrors", o => ErrorKinds.Of(o.Setup.Errors), (o, value) => o.Setup = o.Setup with { Errors = ErrorKinds.TryGet(value, out var kind) ? kind : throw ExcelErrors.Invalid() });

        // Areas are read with the sign between them that the user's Excel has, and written with it or a comma.
        t.Property("PrintArea As String", o => string.Join(o.Book.Culture.ListSeparator, o.WithCells("PrintArea").PrintArea.Select(area => new RangeObject(o.Sheet, area).Address())), (o, value) => o.PrintsAsync(value.ToText()));
        t.Property("PrintTitleRows As String", o => o.WithCells("PrintTitleRows").PrintTitleRows is { } rows ? new RangeObject(o.Sheet, rows).Address() : "", (o, value) => o.RepeatsAsync(value.ToText(), true));
        t.Property("PrintTitleColumns As String", o => o.WithCells("PrintTitleColumns").PrintTitleColumns is { } columns ? new RangeObject(o.Sheet, columns).Address() : "", (o, value) => o.RepeatsAsync(value.ToText(), false));

        foreach (var place in HeaderPlace.All)
        {
            t.Property(place.Name + " As String", o => place.Read(o.Setup, HeadedPages.Others), (o, value) => o.Setup = place.Write(o.Setup, HeadedPages.Others, Written(value)));
            t.Get(place.Name + "Picture As Graphic", o => new GraphicObject(new HeaderFooterObject(o, HeadedPages.Others, place)));
        }
        t.Get("EvenPage As Page", o => new PageObject(o, HeadedPages.Even));
        t.Get("FirstPage As Page", o => new PageObject(o, HeadedPages.First));
        t.Get("Pages As Pages", o => new PagesObject(o));
        // Only a chart sheet's page has a size of its chart, which stays that of the window whatever is asked for (measured).
        t.Property("ChartSize As XlObjectSize", o => o.Sheet.Kind == SheetKind.Chart ? 1 : throw ExcelErrors.Mismatch(), (o, _) =>
        {
            if (o.Sheet.Kind != SheetKind.Chart)
                throw Refused("ChartSize");
        });
        t.Inherits(Shared);

        // In points; the paper is no wider than the largest one Excel has.
        void Margin(string name, Func<PageMargins, double> read, Func<PageMargins, double, PageMargins> write) => t.Property(name + " As Double", o => read(o.Setup.Margins) * 72,
            (o, value) => o.Setup = o.Setup with { Margins = write(o.Setup.Margins, value.ToDouble() is >= 0 and < 72 * 49 and var points ? points / 72 : throw Refused(name)) });

        void Flag(string name, Func<PageSetup, bool> read, Func<PageSetup, bool, PageSetup> write) => t.Property(name + " As Boolean", o => read(o.Setup), (o, value) => o.Setup = write(o.Setup, value.ToBoolean()));
    });

    static VbaException Refused(string property) => ExcelErrors.CannotSet(property, "PageSetup");

    /// <summary>A text of a header or footer; a character Excel has no place for ends no line there.</summary>
    /// <exception cref="VbaException">Error 1004: it is longer than 255 characters.</exception>
    public static string Written(VbaValue value) => value.ToText() is { Length: <= 255 } text ? text : throw ExcelErrors.Failed("A header or footer has no more than 255 characters.");

    public PageSetup Setup
    {
        get => Sheet.PageSetup;
        set
        {
            foreach (var text in new[] { value.Header, value.Footer, value.EvenHeader, value.EvenFooter, value.FirstHeader, value.FirstFooter })
            {
                if (text.ToString().Length > 255)
                    throw ExcelErrors.Failed("A header or footer has no more than 255 characters.");
            }
            // What only cells have is refused on a chart sheet, or goes for nothing (its scale, its place on the page).
            if (Sheet.Kind == SheetKind.Chart && Setup is var had)
            {
                if ((value.GridLines, value.Headings, value.OverThenDown, value.Quality) != (had.GridLines, had.Headings, had.OverThenDown, had.Quality))
                    throw Refused(value.OverThenDown != had.OverThenDown ? "Order" : value.Headings != had.Headings ? "PrintHeadings" : value.GridLines != had.GridLines ? "PrintGridlines" : "PrintQuality");
                if ((value.Errors, value.Notes) != (had.Errors, had.Notes))
                    throw ExcelErrors.Invalid();
            }
            if (value != Setup)
                Sheet.PageSetup = value;
        }
    }

    /// <summary>The sheet, where it has cells to print.</summary>
    Worksheet WithCells(string property) => Sheet.HasCells ? Sheet : throw ExcelErrors.CannotGet(property, "PageSetup");

    /// <summary>The pages the sheet fits on where it is made to, or would where it were.</summary>
    PageFit Fits
    {
        get => Setup is { } setup ? setup.Fit ?? setup.FitPages : default;
        set => Setup = Setup.Fit == null ? Setup with { FitPages = value } : Setup with { Fit = value };
    }

    /// <summary>A number of pages as macros have it: False for as many as are needed.</summary>
    static VbaValue Pages(int count) => count == 0 ? (VbaValue)false : count;

    static int Pages(VbaValue value, string property) => value.Kind == VbaKind.Boolean && !value.ToBoolean() ? 0 : value.Kind != VbaKind.Boolean && value.ToInt32() is >= 0 and <= 32767 and var count ? count : throw Refused(property);

    /// <summary>The points an inch of paper has across and down, both where none is asked for.</summary>
    VbaValue Quality(VbaArguments a)
    {
        var quality = Setup.Quality;
        return !a.Has(0) ? CellValues.List([quality.Across, quality.Down]) : a[0].ToInt32() switch { 1 => quality.Across, 2 => quality.Down, _ => throw ExcelErrors.OutOfRange() };
    }

    void Improve(VbaArguments a, VbaValue value)
    {
        var quality = Setup.Quality;
        if (value.AsArray is { Rank: 1, Length: 2 } both && !a.Has(0))
            quality = new(Points(both.ElementAt(0)), Points(both.ElementAt(1)));
        else
        {
            var points = Points(value);
            quality = !a.Has(0) ? new(points, points) : a[0].ToInt32() switch { 1 => quality with { Across = points }, 2 => quality with { Down = points }, _ => throw ExcelErrors.OutOfRange() };
        }
        Setup = Setup with { Quality = quality };

        static int Points(VbaValue value) => value.ToInt32() is >= 1 and <= 65535 and var points ? points : throw Refused("PrintQuality");
    }

    /// <summary>The cells a text names, in A1 notation or by a defined name (measured: R1C1:R2C2 is refused).</summary>
    RangeObject Named(string text, string property)
    {
        var cells = Excel.CellsOf(Sheet, text) ?? (text.Contains(Book.Culture.ListSeparator) ? Excel.CellsOf(Sheet, text.Replace(Book.Culture.ListSeparator, ',')) : null);
        return cells != null && ReferenceEquals(cells.Sheet, Sheet) ? cells : throw Refused(property);
    }

    ValueTask PrintsAsync(string text)
    {
        Sheet.SetPrintArea(text.Trim().Length == 0 ? null : string.Join(",", Named(text, "PrintArea").Areas.Select(area => area.ToMarkup())));
        return Excel.Affected(Book);
    }

    /// <summary>Repeats the rows or the columns of some cells on every page.</summary>
    ValueTask RepeatsAsync(string text, bool rows)
    {
        var (across, down) = (Sheet.PrintTitleRows, Sheet.PrintTitleColumns);
        var property = rows ? "PrintTitleRows" : "PrintTitleColumns";
        RangeRef? given = text.Trim().Length == 0 ? null : Named(text, property) is { Areas: [var one] } ? one : throw Refused(property);
        if (rows)
            across = given;
        else
            down = given;
        Sheet.SetPrintTitles(across is { } r ? new RangeRef(r.Row, 0, r.LastRow, Grid.Columns - 1).ToMarkup() : null, down is { } c ? new RangeRef(0, c.Column, Grid.Rows - 1, c.LastColumn).ToMarkup() : null);
        return Excel.Affected(Book);
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "PageSetup");
}

/// <summary>Pages with headers and footers of their own.</summary>
enum HeadedPages
{
    /// <summary>All, or the odd ones.</summary>
    Others,
    Even,
    First,
}

/// <summary>One of the six places for a text above and below the cells.</summary>
sealed record HeaderPlace(string Name, bool IsFooter, int Part)
{
    public static readonly HeaderPlace[] All =
        [new("LeftHeader", false, 0), new("CenterHeader", false, 1), new("RightHeader", false, 2), new("LeftFooter", true, 0), new("CenterFooter", true, 1), new("RightFooter", true, 2)];

    PageText Of(PageSetup setup, HeadedPages pages) => (pages, IsFooter) switch
    {
        (HeadedPages.Even, false) => setup.EvenHeader,
        (HeadedPages.Even, true) => setup.EvenFooter,
        (HeadedPages.First, false) => setup.FirstHeader,
        (HeadedPages.First, true) => setup.FirstFooter,
        (_, false) => setup.Header,
        _ => setup.Footer,
    };

    public string Read(PageSetup setup, HeadedPages pages) => Of(setup, pages) is var text && Part == 0 ? text.Left : Part == 1 ? text.Center : text.Right;

    /// <summary>The page with another text there. A text that names the other places by their codes is parted among them, as it is in files.</summary>
    public PageSetup Write(PageSetup setup, HeadedPages pages, string written)
    {
        var now = Of(setup, pages);
        var made = PageText.Parse((Part == 0 ? now with { Left = written } : Part == 1 ? now with { Center = written } : now with { Right = written }).ToString());
        return (pages, IsFooter) switch
        {
            (HeadedPages.Even, false) => setup with { EvenHeader = made },
            (HeadedPages.Even, true) => setup with { EvenFooter = made },
            (HeadedPages.First, false) => setup with { FirstHeader = made },
            (HeadedPages.First, true) => setup with { FirstFooter = made },
            (_, false) => setup with { Header = made },
            _ => setup with { Footer = made },
        };
    }
}

/// <summary>The headers and footers of the first page, of the even ones, or of one of the sheet's.</summary>
sealed class PageObject(PageSetupObject setup, HeadedPages pages) : SheetPart(setup.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<PageObject>("Page", t =>
    {
        foreach (var place in HeaderPlace.All)
            t.Get(place.Name + " As HeaderFooter", o => new HeaderFooterObject(o.Setup, o.Pages, place));
    });

    PageSetupObject Setup => setup;

    HeadedPages Pages => pages;

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "Page", pages);

    public override VbaObject? Parent => setup;
}

/// <summary>The pages the sheet prints on.</summary>
sealed class PagesObject(PageSetupObject setup) : SheetPart(setup.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<PagesObject>("Pages", t =>
        t.Collection("Page", o => o.Sheet.PageRanges().Count, (o, index) => ArgumentReading.Place(index, o.Sheet.PageRanges().Count) is >= 0 and var place ? new PageObject(o.Setup, o.Of(place)) : throw ExcelErrors.OutOfRange()));

    PageSetupObject Setup => setup;

    HeadedPages Of(int place) => setup.Setup is var now && place == 0 && now.DifferentFirstPage ? HeadedPages.First
        : now.DifferentEvenPages && (place + (now.FirstPageNumber ?? 1)) % 2 == 0 ? HeadedPages.Even : HeadedPages.Others;

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "Pages");

    public override VbaObject? Parent => setup;
}

/// <summary>One text above or below the cells.</summary>
sealed class HeaderFooterObject(PageSetupObject setup, HeadedPages pages, HeaderPlace place) : SheetPart(setup.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<HeaderFooterObject>("HeaderFooter", t =>
    {
        t.Property("Text As String", o => o.Place.Read(o.Setup.Setup, o.Pages), (o, value) => o.Setup.Setup = o.Place.Write(o.Setup.Setup, o.Pages, PageSetupObject.Written(value)));
        t.Get("Picture As Graphic", o => new GraphicObject(o));
    });

    PageSetupObject Setup => setup;

    HeadedPages Pages => pages;

    HeaderPlace Place => place;

    internal HeaderFooterPlace Section => (HeaderFooterPlace)(place.Part + (place.IsFooter ? 3 : 0));

    internal HeaderFooterPages PagesOf => pages switch { HeadedPages.Even => HeaderFooterPages.Even, HeadedPages.First => HeaderFooterPages.First, _ => HeaderFooterPages.All };

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "HeaderFooter", pages, place);

    public override VbaObject? Parent => setup;
}

/// <summary>The picture of a header or footer (&amp;G), see <see cref="HeaderPicture"/>.</summary>
sealed class GraphicObject(HeaderFooterObject text) : SheetPart(text.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<GraphicObject>("Graphic", t =>
    {
        // Where there is no picture Excel raises error 1004 for its file (measured), and falls over what else is asked of it; so 1004 for all of it here.
        t.Property("Filename As String", (o, _) => o.Excel.KeptOf(o.KeptBy).TryGetValue("Filename", out var file) && o.Picture("Filename") != null ? file : o.Picture("Filename").Name, (o, a, value) => o.Load(a, value.ToText()));
        t.Property("Width As Single", o => (float)o.Picture("Width").Width, (o, value) => o.Change("Width", p => p.Width = value.ToDouble()));
        t.Property("Height As Single", o => (float)o.Picture("Height").Height, (o, value) => o.Change("Height", p => p.Height = value.ToDouble()));
        t.Property("LockAspectRatio As MsoTriState", o => o.Picture("LockAspectRatio").KeepsProportions ? -1 : 0, (o, value) => o.Change("LockAspectRatio", p => p.KeepsProportions = value.ToInt32() != 0));
        t.Property("Brightness As Single", o => (float)o.Picture("Brightness").Brightness, (o, value) => o.Change("Brightness", p => p.Brightness = value.ToDouble()));
        t.Property("Contrast As Single", o => (float)o.Picture("Contrast").Contrast, (o, value) => o.Change("Contrast", p => p.Contrast = value.ToDouble()));
        // A picture with its own colors whose brightness or contrast was changed is of no kind (measured): msoPictureMixed.
        t.Property("ColorType As MsoPictureColorType", o => o.Picture("ColorType") is var p && p.Colors == PictureColors.Own && (p.Brightness != 0.5 || p.Contrast != 0.5) ? -2 : (int)p.Colors,
            (o, value) => o.Change("ColorType", p => p.Colors = (PictureColors)value.ToInt32()));
        t.Property("CropLeft As Single", o => (float)o.Picture("CropLeft").Crop.Left, (o, value) => o.Change("CropLeft", p => p.Crop = p.Crop with { Left = value.ToDouble() }));
        t.Property("CropTop As Single", o => (float)o.Picture("CropTop").Crop.Top, (o, value) => o.Change("CropTop", p => p.Crop = p.Crop with { Top = value.ToDouble() }));
        t.Property("CropRight As Single", o => (float)o.Picture("CropRight").Crop.Right, (o, value) => o.Change("CropRight", p => p.Crop = p.Crop with { Right = value.ToDouble() }));
        t.Property("CropBottom As Single", o => (float)o.Picture("CropBottom").Crop.Bottom, (o, value) => o.Change("CropBottom", p => p.Crop = p.Crop with { Bottom = value.ToDouble() }));
        t.Inherits(Shared);
    });

    HeaderPicture Picture(string member) => Sheet.HeaderPicture(text.Section, text.PagesOf) ?? throw ExcelErrors.CannotGet(member, "Graphic");

    void Change(string member, Action<HeaderPicture> change)
    {
        var picture = Sheet.HeaderPicture(text.Section, text.PagesOf) ?? throw ExcelErrors.CannotSet(member, "Graphic");
        try
        {
            change(picture);
        }
        catch (ArgumentOutOfRangeException)
        {
            throw DrawingErrors.Bad();
        }
    }

    /// <summary>Puts a picture of a file in; an empty name takes the picture away.</summary>
    void Load(VbaArguments a, string file)
    {
        var kept = Excel.KeptOf(KeptBy);
        if (file.Length == 0)
        {
            Sheet.HeaderPicture(text.Section, text.PagesOf)?.Delete();
            kept.Remove("Filename");
            return;
        }
        var path = ExcelApplication.PathOf(a, file);
        try
        {
            var name = path[(path.LastIndexOfAny(['\\', '/']) + 1)..];
            Sheet.SetHeaderPicture(text.Section, Excel.ReadFile(path), text.PagesOf, name.LastIndexOf('.') is > 0 and var dot ? name[..dot] : name);
        }
        catch (Exception e) when (e is ArgumentException or VbaException or IOException)
        {
            throw ExcelErrors.Failed("Application-defined or object-defined error");
        }
        kept["Filename"] = path;
    }

    public override VbaType Type => Described;

    public override object Identity => (text.Identity, "Graphic");

    public override VbaObject? Parent => text.Parent;
}
