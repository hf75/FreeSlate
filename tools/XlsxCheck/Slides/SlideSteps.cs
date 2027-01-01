using System.Globalization;
using System.IO.Compression;
using FreeSlate;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

/// <summary>What PowerPoint is asked of a presentation the steps made, by the path of its object model ("Slides[1].Shapes[2].Left"), and what it has to answer.</summary>
public sealed record SlideQuestion(string Path, object? Wanted);

/// <summary>A presentation the steps made, with what PowerPoint is asked of it.</summary>
public sealed record SlideDeck(string Name, byte[] File, IReadOnlyList<SlideQuestion> Questions);

/// <summary>
/// What a program changes in presentations, the way PowerPoint 365 does the same by its object model: each change is undone, done again, saved and read again. Beside it stands what PowerPoint has to answer of
/// the presentations made; `XlsxCheck slide-truth` opens them in PowerPoint and asks (see <see cref="SlideTruth"/>).
/// </summary>
public sealed partial class SlideSteps : SmallSteps
{
    public override string Name => "slides";

    /// <summary>The presentations made, for PowerPoint.</summary>
    public List<SlideDeck> Decks { get; } = [];

    /// <summary>Which steps to take, by the beginning of their names; none for all. While one works on some, the environment variable SLIDE_STEPS names them.</summary>
    public IReadOnlyList<string> Only { get; init; } = (Environment.GetEnvironmentVariable("SLIDE_STEPS") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries);

    static string Corpus(string name) => Path.Combine(Repo.Root, "tests", "corpus", "pptx", "generated", name + ".pptx");

    public override void Run(string folder)
    {
        (string Name, Action Steps)[] all =
        [
            ("shapes", Shapes),
            ("connectors", Connectors),
            ("groups", Groups),
            ("copies", Copies),
            ("looks", Looks),
            ("painter", Painter),
            ("wordart", WordArt),
            ("ids", Ids),
            ("solids", Solids),
            ("wording", Wording),
            ("workbooks", Workbooks),
            ("embedded", EmbeddedFiles),
            ("conversions", Conversions),
            ("rooms", Rooms),
            ("pictures", Pictures),
            ("media", Media),
            ("tables", Tables),
            ("charts", Charts),
            ("charts-bare", ChartsBare),
            ("charts-kinds", ChartsOfAllKinds),
            ("charts-theirs", ChartsTheirs),
            ("diagrams", Diagrams),
            ("diagrams-theirs", DiagramsTheirs),
            ("pages", Pages),
            ("backgrounds", Backgrounds),
            ("sections", SectionsAndSizes),
            ("sizes", Sizes),
            ("masters", Masters),
            ("themes", Themes),
            ("footers", Footers),
            ("notes", Notes),
            ("comments", Comments),
            ("links", Links),
            ("shows", CustomShowsAndSettings),
            ("finding", Finding),
            ("properties", Properties),
            ("transitions", Transitions),
            ("bullets", Bullets),
            ("letters-word", WordLetters),
            ("kinds", Kinds),
            ("insert", Inserting),
            ("insert-all", InsertingAll),
            ("new", News),
            ("effects", Animations),
            ("effects-theirs", EffectsTheirs),
        ];
        foreach (var (name, steps) in all.Where(a => Only.Count == 0 || Only.Any(o => a.Name.StartsWith(o, StringComparison.Ordinal))))
        {
            try
            {
                steps();
            }
            catch (Exception e) when (e is InvalidOperationException or ArgumentException or NotSupportedException or InvalidDataException or KeyNotFoundException or NullReferenceException)
            {
                Is(name, "no failure", $"{e.GetType().Name}: {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains(nameof(SlideSteps), StringComparison.Ordinal))?.Trim()}");
            }
        }
    }

    readonly List<SlideQuestion> questions = [];

    /// <summary>What PowerPoint has to answer once the presentation the steps are at is kept.</summary>
    void Asks(string path, object? wanted) => questions.Add(new SlideQuestion(path, wanted));

    /// <summary>Keeps a presentation as it reads now for PowerPoint, with what was to be asked since the last.</summary>
    void Keep(string name, PresentationDocument deck)
    {
        Decks.Add(new SlideDeck(name, deck.ToArray(), [.. questions]));
        questions.Clear();
    }

    /// <summary>Does a change and looks at the presentation once it is done, undone, done again, and read again from its file: undone it is byte for byte the file it was.</summary>
    void Does(string what, PresentationDocument deck, Action change, Func<PresentationDocument, string> look, string wanted)
    {
        string Look(PresentationDocument from)
        {
            try { return look(from); }
            catch (Exception e) when (e is InvalidOperationException or ArgumentException or NullReferenceException) { return e.Message; }
        }
        var (before, had, versions) = (deck.ToArray(), Look(deck), deck.Changes);
        change();
        Is(what, wanted, Look(deck));
        Is(what + ": changes to undo", 1, deck.Changes - versions);
        var after = deck.ToArray();
        while (deck.Changes > versions)
            deck.Undo();
        Is(what + ", undone", had, Look(deck));
        Is(what + ", the file undone", "", Other(before, deck.ToArray()));
        deck.Redo();
        Is(what + ", done again", wanted, Look(deck));
        Is(what + ", the file done again", "", Other(after, deck.ToArray()));
        using var again = PresentationDocument.Open(after);
        Is(what + ", read again", wanted, Look(again));
    }

    /// <summary>The parts that are not the same in two files, byte for byte.</summary>
    static string Other(byte[] first, byte[] second)
    {
        static Dictionary<string, byte[]> Parts(byte[] file)
        {
            using var archive = new ZipArchive(new MemoryStream(file));
            return archive.Entries.ToDictionary(e => e.FullName, e =>
            {
                using var from = e.Open();
                using var to = new MemoryStream();
                from.CopyTo(to);
                return to.ToArray();
            });
        }
        var (a, b) = (Parts(first), Parts(second));
        return string.Join(' ', a.Keys.Union(b.Keys).Where(k => !a.TryGetValue(k, out var x) || !b.TryGetValue(k, out var y) || !x.AsSpan().SequenceEqual(y)));
    }

    static string N(double value) => Math.Round(value, 2).ToString("0.##", CultureInfo.InvariantCulture);

    /// <summary>Where a shape is: its left and upper edge, its size, how it is turned and mirrored.</summary>
    static string Place(SlideShape shape) =>
        $"{N(shape.Left)},{N(shape.Top)} {N(shape.Width)}x{N(shape.Height)}" + (shape.Rotation != 0 ? $" turned {N(shape.Rotation)}" : "") + (shape.Flipped switch { (true, true) => " both ways", (true, _) => " across", (_, true) => " down", _ => "" });

    static string Color(StyleColor? color) => color is not { } c ? "none" : c.Kind == ColorKind.Theme ? $"theme {c.Index}{(c.Tint != 0 ? " " + N(c.Tint) : "")}" : (c.Argb & 0xFFFFFF).ToString("X6");

    static string Told(SlideShape shape) => $"{shape.Kind} '{shape.Name}' {Place(shape)}";

    /// <summary>The names of what is on a slide, from the lowest to the uppermost, a group's members in brackets.</summary>
    static string Tree(IEnumerable<SlideShape> shapes) => string.Join(", ", shapes.Select(s => s.Name + (s.Kind == SlideShapeKind.Group ? $" [{Tree(s.Members)}]" : "")));

    static SlideShape At(PresentationDocument deck, int slide, string name) => deck.Shape(deck.Slides[slide], name) ?? throw new InvalidOperationException($"No shape is called {name}.");
}
