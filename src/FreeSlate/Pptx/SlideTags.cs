using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Rendering;

namespace FreeSlate.Pptx;

/// <summary>
/// The structure of a presentation for the tags of its PDF (ISO 32000, 14.8), much as PowerPoint's own PDF has it (measured): a section for
/// each slide, in it its shapes from back to front, which is the order PowerPoint has them read in; a section for each text, its
/// paragraphs, those with bullets or numbers as lists within lists; tables, whose first row and column are heads where the table's look has
/// them so; pictures, diagrams, charts and shapes without a text with the words their authors have given them. The master's and the layout's
/// shapes, footers and what is marked as decorative only decorate the slide. Other than in PowerPoint a title is a heading of the first level, until
/// a title slide's has been one: below it those of the slides are of the second.
/// </summary>
sealed class SlideTags : ITagSource
{
    readonly List<(XElement Slide, int Page)> slides = [];
    readonly Dictionary<string, int> languages = new(StringComparer.OrdinalIgnoreCase);
    string? fallback;

    /// <summary>As deep as groups stand in each other here.</summary>
    const int Deepest = 60;

    /// <summary>A slide and the number of its page, from 0.</summary>
    public void Add(SlideContext slide, int page)
    {
        if (slide.Slide.Root?.Element(Ns.P + "cSld") is not { } content)
            return;
        slides.Add((content, page));
        fallback ??= slide.Presentation.Load(slide.Presentation.PresentationPart).Root?.Element(Ns.P + "defaultTextStyle")?.Descendants(Ns.A + "defRPr").Select(p => p.Str("lang")).FirstOrDefault(l => l != null);
        foreach (var run in content.Descendants(Ns.A + "r"))
        {
            if (run.Element(Ns.A + "rPr").Str("lang") is { Length: > 0 } language)
                languages[language] = languages.GetValueOrDefault(language) + (run.Element(Ns.A + "t")?.Value.Length ?? 0);
        }
    }

    /// <summary>The language most of the slides' text is in.</summary>
    public string? Language => languages.Count > 0 ? languages.MaxBy(l => l.Value).Key : fallback;

    public IEnumerable<TagNode> Structure(DrawnTags drawn)
    {
        var titled = false;
        foreach (var (slide, page) in slides)
        {
            var node = new TagNode("Sect") { Page = page };
            Shapes(slide.Element(Ns.P + "spTree"), node.Kids, 0);
            foreach (var preview in slide.Element(Ns.P + "controls")?.Elements(Ns.P + "control").Elements(Ns.P + "pic") ?? [])
                Shape(preview, node.Kids, 0);
            yield return node;
        }

        void Shapes(XElement? tree, List<object> into, int depth)
        {
            foreach (var shape in tree?.Elements() ?? [])
                Shape(shape, into, depth);
        }

        void Shape(XElement shape, List<object> into, int depth)
        {
            // What it draws itself, its words before those of its text.
            if (drawn.Take(shape) is { Count: > 0 } own)
                into.Add(new TagNode("Figure") { Alternative = own[0].Key.Says ?? Description(shape), Owner = shape }.With(own));
            if (shape.Name.LocalName == "grpSp" && depth < Deepest)
                Shapes(shape, into, depth + 1);
            else if (shape.Descendants(Ns.A + "tbl").FirstOrDefault() is { } table && shape.Name.LocalName == "graphicFrame")
                into.Add(Table(table, shape));
            else if (shape.Element(Ns.P + "txBody") is { } body)
            {
                var text = new TagNode("Sect") { Owner = shape };
                if (Placeholders.Ph(shape) is { } holder && Placeholders.Type(holder) is "title" or "ctrTitle")
                {
                    // All of a title is one heading.
                    var warped = drawn.Take(body);
                    var title = new TagNode(titled ? "H2" : "H1") { Language = LanguageOf(body), Actual = warped.Count > 0 ? Words(body) : null }
                        .With(TagNode.Pieces([.. warped, .. body.Elements(Ns.A + "p").SelectMany(p => drawn.Take(p))]));
                    titled |= title.Kids.Count > 0 && Placeholders.Type(Placeholders.Ph(shape)!) == "ctrTitle";
                    text.Kids.Add(title);
                }
                else
                    Text(body, text.Kids);
                into.Add(text);
            }
        }

        void Text(XElement body, List<object> into)
        {
            // Letters drawn as shapes belong to the text as a whole.
            if (drawn.Take(body) is { Count: > 0 } whole)
                into.Add(new TagNode("P") { Language = LanguageOf(body), Actual = Words(body) }.With(TagNode.Pieces(whole)));
            var flow = new TagFlow(into);
            foreach (var paragraph in body.Elements(Ns.A + "p"))
            {
                var pieces = drawn.Take(paragraph);
                if (pieces.Count == 0)
                    continue;
                var label = pieces.Where(p => p.Key.Part == TagPart.Label).ToList();
                var content = TagNode.Pieces(pieces.Where(p => p.Key.Part != TagPart.Label));
                var properties = paragraph.Element(Ns.A + "pPr");
                if (label.Count > 0)
                    flow.Item(Math.Clamp(properties.Int("lvl") ?? 0, 0, 8), null, Numbering(properties), label, content).Language = LanguageOf(paragraph);
                else
                    flow.Add(new TagNode("P") { Language = LanguageOf(paragraph) }.With(content));
            }
        }

        TagNode Table(XElement table, XElement frame)
        {
            var properties = table.Element(Ns.A + "tblPr");
            var rows = table.Elements(Ns.A + "tr").ToList();
            var columns = table.Element(Ns.A + "tblGrid")?.Elements(Ns.A + "gridCol").Count() ?? 0;
            var (heads, firstColumn) = (properties.Bool("firstRow") == true && rows.Count > 1, properties.Bool("firstCol") == true && columns > 1);
            var (node, head, main) = (new TagNode("Table") { Owner = frame, Summary = Description(frame) }, new TagNode("THead"), new TagNode("TBody"));
            for (var r = 0; r < rows.Count; r++)
            {
                var (line, column) = (new TagNode("TR"), 0);
                foreach (var cell in rows[r].Elements(Ns.A + "tc"))
                {
                    if (column >= columns)
                        break;
                    var at = column++;
                    if (cell.Bool("hMerge") == true || cell.Bool("vMerge") == true)
                        continue;
                    var scope = heads && r == 0 ? "Column" : firstColumn && at == 0 ? "Row" : null;
                    var made = new TagNode(scope != null ? "TH" : "TD")
                    {
                        ColumnSpan = Math.Clamp(cell.Int("gridSpan") ?? 1, 1, columns - at), RowSpan = Math.Clamp(cell.Int("rowSpan") ?? 1, 1, heads && r == 0 ? 1 : rows.Count - r), Scope = scope,
                    };
                    if (cell.Element(Ns.A + "txBody") is { } body)
                        Text(body, made.Kids);
                    line.Kids.Add(made);
                }
                for (; column < columns; column++)
                    line.Kids.Add(new TagNode(heads && r == 0 ? "TH" : "TD") { Scope = heads && r == 0 ? "Column" : null });
                (heads && r == 0 ? head : main).Kids.Add(line);
            }
            if (head.Kids.Count > 0)
                node.Kids.Add(head);
            node.Kids.Add(main);
            return node;
        }
    }

    /// <summary>How a list is numbered, where the paragraph says it itself; PowerPoint never says it.</summary>
    static string Numbering(XElement? properties) => properties?.Element(Ns.A + "buAutoNum").Str("type") switch
    {
        { } type when type.StartsWith("arabic", StringComparison.Ordinal) => "Decimal",
        { } type when type.StartsWith("romanUc", StringComparison.Ordinal) => "UpperRoman",
        { } type when type.StartsWith("romanLc", StringComparison.Ordinal) => "LowerRoman",
        { } type when type.StartsWith("alphaUc", StringComparison.Ordinal) => "UpperAlpha",
        { } type when type.StartsWith("alphaLc", StringComparison.Ordinal) => "LowerAlpha",
        _ => properties?.Element(Ns.A + "buChar").Str("char") switch { "•" => "Disc", "○" or "o" => "Circle", "■" or "▪" or "§" => "Square", _ => "None" },
    };

    /// <summary>The language of a paragraph or a text whose runs are all in one other than the document's.</summary>
    string? LanguageOf(XElement text)
    {
        string? found = null;
        foreach (var run in text.Descendants(Ns.A + "r"))
        {
            var language = run.Element(Ns.A + "rPr").Str("lang") ?? Language;
            if (string.IsNullOrWhiteSpace(run.Element(Ns.A + "t")?.Value))
                continue;
            if (found != null && !string.Equals(language, found, StringComparison.OrdinalIgnoreCase))
                return null;
            found = language;
        }
        return string.Equals(found, Language, StringComparison.OrdinalIgnoreCase) ? null : found;
    }

    static XElement? Properties(XElement shape) =>
        shape.Elements().FirstOrDefault(e => e.Name.LocalName.StartsWith("nv", StringComparison.Ordinal))?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr");

    /// <summary>What a shape shows, in its author's words: its title and its description, as PowerPoint puts them together (measured).</summary>
    public static string? Description(XElement shape)
    {
        var words = new[] { Properties(shape).Str("title"), Properties(shape).Str("descr") }.Where(w => !string.IsNullOrWhiteSpace(w)).Distinct().ToList();
        return words.Count > 0 ? string.Join("\n\n", words) : null;
    }

    /// <summary>Whether a shape only decorates the slide: its author says so, or it is a footer, a date or a number (measured: PowerPoint has no element for either).</summary>
    public static bool Decorates(XElement shape) =>
        Properties(shape)?.Descendants().Any(d => d.Name.LocalName == "decorative" && d.Bool("val") != false) == true
        || Placeholders.Ph(shape) is { } holder && Placeholders.Type(holder) is "dt" or "ftr" or "sldNum" or "hdr";

    /// <summary>What a text says, in one line.</summary>
    static string Words(XElement body) =>
        string.Join(' ', body.Elements(Ns.A + "p").Select(p => string.Concat(p.Elements().Select(r => r.Name.LocalName == "br" ? " " : r.Element(Ns.A + "t")?.Value))).Where(p => !string.IsNullOrWhiteSpace(p)));

    /// <summary>Whether a text says anything.</summary>
    public static bool Says(XElement body) => body.Descendants().Any(e => e.Name.LocalName == "t" && !string.IsNullOrWhiteSpace(e.Value));
}
