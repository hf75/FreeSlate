using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>
/// Where the words of texts, slides and drawings stand that LibreOffice wrote: small files made by hand, each for a rule of its own, and
/// the left edge and the baseline of some of their words in points as LibreOffice 26.8 prints them (<see cref="Measured"/>). Where the
/// environment variable FREESLATE_PLACES names a folder, the files are written into it instead, for LibreOffice to print and a script to
/// read.
/// </summary>
public sealed partial class OdfPlaceSteps : SmallSteps
{
    public override string Name => "odfplaces";

    /// <summary>How far a word may stand from its place, in points: prints round their places to tenths, and letters to pixels.</summary>
    const double Near = 0.75;

    readonly Dictionary<string, string> places = Measured.Split('\n').Select(l => l.TrimEnd('\r').Split(" | ")).ToDictionary(l => l[0], l => l[^1]);

    readonly List<string> changed = [];

    string at = "";
    int number;

    public override void Run(string folder)
    {
        at = Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 } other ? other : folder;
        Letters();
        Lines();
        Stops();
        Hyphens();
        Named();
        ByPlace();
        Lists();
        Pages();
        Notes();
        Frames();
        Tables();
        PageStyles();
        Beside();
        Hidden();
        Rows();
        Between();
        Ends();
        LetterBoxes();
        ParagraphBoxes();
        TurnedLetters();
        Apart();
        Grids();
        Cells();
        HeadsAndFeet();
        ListsInBoxes();
        BoxedApart();
        LinesBesideTables();
        LevelsUnsaid();
        PushedLines();
        ColumnWidths();
        References();
        WholeTables();
        CutRows();
        FramesAtParagraphs();
        FormerPrograms();
        Nested();
        Capitals();
        HeadingNumbers();
        NoteSigns();
        IndentsBesideFrames();
        IndentsInLetters();
        EmptyFrames();
        TablesInColumns();
        NotesInColumns();
        LevelColumns();
        ColumnsUnsaid();
        ColumnsTooWide();
        ShadowsOfFrames();
        ShadowsOfShapes();
        EndsOfCells();
        LabelsAndTheirRoom();
        BreaksWithoutColumns();
        Unsaid();
        ShapesOfTexts();
        Slides();
        Shrinking();
        Labels();
        LettersOfSlides();
        LinesOfLetters();
        ShapesOfUnknownStyles();
        TextBeyondShapes();
        ShrunkTexts();
        GrowingShapes();
        PlaceholdersOfUnknownStyles();
        CellsOfSlides();
        SizesOfPages();
        TopsOfPages();
        NumbersOfPages();
        NamesOfOthers();
        BreaksOfSections();
        HeightsOfRows();
        LastLines();
        LettersOfLabels();
        WordsOfCells();
        TurnedInLines();
        WordsOfLines();
        WordsOnPictures();
        DimensionLines();
        LettersOfScripts();
        LabelsFromTheRight();
        FramesFromTheRight();
        DirectionsOnSlides();
        DirectionsOfHolders();
        HeldByPages();
        Rubies();
        RoomBetweenScripts();
        FieldsAmongDirections();
        LettersAlignedInLines();
        DirectionsOfTables();
        PlacesByALetter();
        TextGrids();
        FramesThatStay();
        FramesThatStayInCells();
        FramesAboveTheirText();
        CutLines();
        SpacesAtLineEnds();
        NotPrinted();
        HeadsWithin();
        LinesOfPictures();
        EditedShapes();
        EditedMargins();
        EditedLetters();
        TabsOfShapes();
        LinksOfShapes();
        BreaksOfShapes();
        WidthsOfSlides();
        Colors();
        Offices();
        // Whatever the engine makes of a file, it stays as it is where nothing was changed.
        Is("files saved without a change that are others then", "", string.Join(", ", changed));
    }

    /// <summary>
    /// Compares the places of words in the engine's drawing of a file with those measured: words of the first page, or of the one that
    /// stands before them ("2:word"), and those with a star with their color too; a word behind an exclamation mark must stand on none.
    /// </summary>
    /// <param name="packed">Whether it is written as a package, not as one flat file.</param>
    void Stand(string what, string words, string file, bool packed = false)
    {
        var ending = (packed ? ".od" : ".fod") + (file.Contains("opendocument.text\"") ? "t" : file.Contains("opendocument.presentation\"") ? "p" : "g");
        var path = Path.Combine(at, $"place{++number:000}{ending}");
        System.IO.File.WriteAllBytes(path, packed ? Packed(file) : new UTF8Encoding(false).GetBytes(file));
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
        {
            System.IO.File.AppendAllText(Path.Combine(at, "places.txt"), $"{path}|{what}|{words}\n");
            return;
        }
        var again = Path.Combine(at, "again" + ending);
        var written = ending.EndsWith('t');
        if (written)
        {
            using var text = WordDocument.Open(path);
            text.Save(again);
        }
        else
        {
            using var slides = PresentationDocument.Open(path);
            slides.Save(again);
        }
        if (!System.IO.File.ReadAllBytes(again).AsSpan().SequenceEqual(System.IO.File.ReadAllBytes(path)))
            changed.Add(what);
        var measured = places.GetValueOrDefault(what) ?? words;
        var pieces = (written ? Pieces(DocxConverter.ToScenes(path), 1) : Pieces(PptxConverter.ToScenes(path), 72.0 / 96)).ToList();
        var got = new List<string>();
        foreach (var said in measured.Split(", "))
        {
            if (said[0] == '!')
            {
                got.Add(pieces.Any(p => Regex.IsMatch(p.Text, @"(?<!\w)" + Regex.Escape(said[1..]) + @"(?!\w)")) ? said[1..] + " seen" : said);
                continue;
            }
            var parts = said.Split(' ');
            var (page, word) = parts[0].Split(':') is [var number, var later] ? (int.Parse(number, CultureInfo.InvariantCulture), later) : (1, parts[0]);
            word = word.TrimEnd('*');
            string? best = null;
            var least = double.MaxValue;
            foreach (var piece in pieces.Where(p => p.Page == page))
            {
                foreach (Match match in Regex.Matches(piece.Text, @"(?<!\w)" + Regex.Escape(word) + @"(?!\w)"))
                {
                    var (x, y) = piece.At(match.Index);
                    var off = parts.Length < 3 ? 0 : Math.Max(Math.Abs(x - Number(parts[1])), Math.Abs(y - Number(parts[2])));
                    if (off >= least)
                        continue;
                    least = off;
                    best = off < Near && (parts.Length < 4 || piece.Color == parts[3]) ? said
                        : string.Create(CultureInfo.InvariantCulture, $"{parts[0]} {x:0.0} {y:0.0}{(parts.Length < 4 ? "" : " " + piece.Color)}");
                }
            }
            got.Add(best ?? parts[0] + " nowhere");
        }
        Is(what, measured, string.Join(", ", got));
    }

    static double Number(string text) => double.Parse(text, CultureInfo.InvariantCulture);

    /// <summary>A flat file as a package: each part holds the pieces of it that belong there.</summary>
    static byte[] Packed(string flat)
    {
        var root = XDocument.Parse(flat, LoadOptions.PreserveWhitespace).Root!;
        var office = root.Name.Namespace;
        var kind = root.Attribute(office + "mimetype")!.Value;
        XElement Part(string name, params string[] pieces) => new(office + ("document-" + name), root.Attributes().Where(a => a.Name.LocalName != "mimetype"), pieces.Select(p => root.Element(office + p)));
        var parts = new[]
        {
            ("content.xml", Part("content", "font-face-decls", "automatic-styles", "body")), ("styles.xml", Part("styles", "font-face-decls", "styles", "automatic-styles", "master-styles")),
            ("meta.xml", Part("meta", "meta")), ("settings.xml", Part("settings", "settings")),
        };
        using var bytes = new MemoryStream();
        using (var package = new ZipArchive(bytes, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Write(string name, string text, CompressionLevel level = CompressionLevel.Fastest)
            {
                using var into = package.CreateEntry(name, level).Open();
                into.Write(Encoding.UTF8.GetBytes(text));
            }
            Write("mimetype", kind, CompressionLevel.NoCompression);
            foreach (var (name, part) in parts)
                Write(name, "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + part.ToString(SaveOptions.DisableFormatting));
            Write("META-INF/manifest.xml", $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><m:manifest xmlns:m=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" m:version=\"1.3\"><m:file-entry m:full-path=\"/\" m:version=\"1.3\" m:media-type=\"{kind}\"/>"
                + string.Concat(parts.Select(p => $"<m:file-entry m:full-path=\"{p.Item1}\" m:media-type=\"text/xml\"/>")) + "</m:manifest>");
        }
        return bytes.ToArray();
    }

    /// <summary>The pieces of text on the pages: the page, the letters, their color and where each stands.</summary>
    internal static IEnumerable<(int Page, string Text, string Color, Func<int, (double X, double Y)> At)> Pieces(List<PageScene> pages, double unit)
    {
        for (var k = 0; k < pages.Count; k++)
        {
            foreach (var piece in Within(pages[k].Items, Matrix.Scale(unit, unit)))
                yield return (k + 1, piece.Text, piece.Color, piece.At);
        }

        // Where a character's left edge is within its piece; one set as a whole from the right says how far each is from there.
        static double Place(TextItem text, int k) => text is { RightToLeft: true, Placed: false } ? text.Width - (k + 1 < text.Positions.Length ? text.Positions[k + 1] : text.Width) : k < text.Positions.Length ? text.Positions[k] : 0;

        static IEnumerable<(string Text, string Color, Func<int, (double X, double Y)> At)> Within(IEnumerable<SceneItem> items, Matrix turned)
        {
            foreach (var item in items)
            {
                if (item is TextItem text)
                    yield return (text.Text, text.Color.ToHex().TrimStart('#').ToUpperInvariant(), k => turned.Map((text.X + Place(text, k), text.Y)));
                else if (item is SvgTextItem shown)
                    yield return (shown.Text, shown.Color.ToHex().TrimStart('#').ToUpperInvariant(), k => turned.Map((shown.Positions[Math.Min(k, shown.Positions.Length - 1)], shown.Y)));
                else if (item is LabelItem label)
                    yield return (label.Text, "", _ => turned.Map((label.X, label.Y)));
                if (item is not IHoldsItems holder)
                    continue;
                foreach (var piece in Within(holder.Items, turned.Then(Turned(item))))
                    yield return piece;
            }
        }
    }

    /// <summary>How an item places what it holds.</summary>
    static Matrix Turned(SceneItem holder) => holder switch
    {
        BoxItem { Transform: { } given } => given,
        TransformItem changed => changed.Transform,
        SvgGroupItem { Transform: { } flipped } => flipped,
        TurnedItem down => Matrix.Translate(down.Width, 0).Then(Matrix.Rotate(90)),
        AcrossItem across => Matrix.Translate(across.X, across.Y).Then(Matrix.Rotate(-90)),
        RotatedItem t => Matrix.Translate(t.PivotX, t.PivotY).Then(Matrix.Rotate(t.Angle)).Then(Matrix.Translate(-t.PivotX, -t.PivotY)),
        _ => Matrix.Identity,
    };
}
