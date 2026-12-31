using System.Globalization;
using FreeSlate.Fonts;
using FreeSlate.Opc;
using SkiaSharp;

namespace FreeSlate.Skia;

/// <summary>
/// Documents as PDF (catalog: engine.output): their pages drawn by Skia (see SkiaScene.Pdf), text in the fonts it is set
/// in with their subsets embedded, drawings as vectors and pictures; the document's title, author, subject, keywords
/// and dates from its core properties; its links lead on, headings, slides and sheets are bookmarks; for archiving as
/// PDF/A-2 where asked. The PDF is tagged with the document's structure (see DocumentTags, SlideTags and SheetTags): Skia
/// writes none, as SkiaSharp passes none to it, so PageMarks and PageStructure put it into the finished file. Where nothing
/// is missing the file says that it conforms to PDF/UA-1.
/// </summary>
public static class PdfExport
{
    /// <summary>A Word document's pages as a PDF, with the markup view's comments and changes where asked.</summary>
    /// <param name="archive">Whether the PDF is PDF/A-2 (see Metadata).</param>
    /// <param name="bookmarks">Whether the headings, the paragraphs with an outline level, are bookmarks of the PDF.</param>
    /// <exception cref="PasswordException">The document needs a password, or the password is wrong.</exception>
    public static void FromDocx(string docxPath, Stream output, FontLocator? fonts = null, string? password = null, CultureInfo? culture = null,
        bool markup = false, bool archive = false, bool bookmarks = true)
    {
        var scenes = DocxConverter.ToScenes(docxPath, fonts, password, culture, markup, null, tagged: true);
        SkiaScene.Pdf(scenes, output, metadata: Metadata(docxPath, password, archive), bookmarks: bookmarks);
    }

    /// <summary>A presentation's slides as a PDF, those the slide show leaves out only where asked.</summary>
    /// <param name="archive">Whether the PDF is PDF/A-2 (see Metadata).</param>
    /// <param name="bookmarks">Whether the slides are bookmarks of the PDF, by their titles.</param>
    /// <exception cref="PasswordException">The presentation needs a password, or the password is wrong.</exception>
    public static void FromPptx(string pptxPath, Stream output, FontLocator? fonts = null, string? password = null, CultureInfo? culture = null,
        bool hidden = false, bool archive = false, bool bookmarks = true)
    {
        var scenes = PptxConverter.ToScenes(pptxPath, fonts, password, embeddedFontsFirst: false, culture, hidden, null, tagged: true);
        SkiaScene.Pdf(scenes, output, metadata: Metadata(pptxPath, password, archive), bookmarks: bookmarks);
    }

    /// <summary>The pages an open workbook prints as a PDF, as it is now (see <see cref="Workbook.Pages"/>, whose parameters these are).</summary>
    /// <param name="archive">Whether the PDF is PDF/A-2 (see Metadata).</param>
    /// <param name="bookmarks">Whether the sheets, where there are several, are bookmarks of the PDF.</param>
    /// <exception cref="ArgumentException">The workbook prints no page: its sheets hold nothing.</exception>
    public static void FromWorkbook(Workbook book, Stream output, string? sheet = null, bool ignorePrintAreas = false, DateTime? printed = null, bool archive = false,
        bool bookmarks = true)
    {
        SkiaScene.Pdf(book.Pages(sheet, ignorePrintAreas, printed, tagged: true), output, metadata: Metadata(book, archive), bookmarks: bookmarks);
    }

    /// <summary>The PDF's information from a workbook's properties, of whatever format it was read.</summary>
    static SKDocumentPdfMetadata Metadata(Workbook book, bool archive)
    {
        var (metadata, properties) = (SkiaScene.PdfMetadata(), book.Properties);
        (metadata.Creator, metadata.PdfA) = ("FreeSlate", archive);
        (metadata.Title, metadata.Author, metadata.Subject, metadata.Keywords, metadata.Creation, metadata.Modified) =
            (properties.Title, properties.Author, properties.Subject, properties.Keywords, properties.Created, book.LastSaved);
        return metadata;
    }

    /// <summary>
    /// A workbook's printed pages as a PDF: its visible sheets laid out by their page setup the way Excel prints them
    /// (see XlsxConverter.ToScenes, whose parameters these are).
    /// </summary>
    /// <param name="archive">Whether the PDF is PDF/A-2 (see Metadata).</param>
    /// <param name="bookmarks">Whether the sheets, where there are several, are bookmarks of the PDF.</param>
    /// <exception cref="PasswordException">The workbook needs a password, or the password is wrong.</exception>
    /// <exception cref="ArgumentException">The workbook prints no page: its sheets hold nothing.</exception>
    public static void FromXlsx(string xlsxPath, Stream output, string? password = null, CultureInfo? culture = null, string? sheet = null,
        bool ignorePrintAreas = false, DateTime? printed = null, bool archive = false, FontLocator? fonts = null, bool bookmarks = true)
    {
        using var book = XlsxConverter.Opened(xlsxPath, password, culture, fonts);
        SkiaScene.Pdf(XlsxConverter.Scenes(book, xlsxPath, sheet, ignorePrintAreas, printed, tagged: true), output, metadata: Metadata(book, archive), bookmarks: bookmarks);
    }

    /// <summary>
    /// The PDF's information from the package's core properties (docProps/core.xml); with <paramref name="archive"/>
    /// PDF/A-2 as Skia writes it: XMP metadata matching the information, an sRGB output intent, the fonts embedded. Skia says
    /// that it is of level B; with the tags of an Office file, and where all letters mean something in Unicode, it is of level A.
    /// </summary>
    public static SKDocumentPdfMetadata Metadata(string path, string? password, bool archive = false)
    {
        var metadata = SkiaScene.PdfMetadata();
        metadata.Creator = "FreeSlate";
        metadata.PdfA = archive;
        var core = OpcPackage.CoreProperties(path, password);
        string? Value(string name) => core?.Elements().FirstOrDefault(e => e.Name.LocalName == name)?.Value is { Length: > 0 } value ? value : null;
        DateTime? Date(string name) => DateTime.TryParse(Value(name), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal,
            out var date) ? date : null;
        metadata.Title = Value("title");
        metadata.Author = Value("creator");
        metadata.Subject = Value("subject");
        metadata.Keywords = Value("keywords");
        metadata.Creation = Date("created");
        metadata.Modified = Date("modified");
        return metadata;
    }
}
