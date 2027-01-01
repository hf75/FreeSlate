using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Rendering;

namespace FreeSlate.Docx;

/// <summary>
/// The structure of a Word document for the tags of its PDF (ISO 32000, 14.8), as Word's own PDF has it (measured with a document of all
/// of it, exported by Word 365): paragraphs with an outline level are headings, those deeper than the sixth level of the sixth, the
/// title one of the first; captions, quotations and the lines of a table of contents are what their styles say; numbered paragraphs that
/// follow each other are lists within lists; a table's first row and first column are heads where its look has them so; notes stand
/// where they are referred to, drawings and the text of text boxes behind the paragraph they are anchored in. Other than Word, head
/// rows that are repeated on every page are heads, and what of them is repeated decorates its page.
/// </summary>
sealed class DocumentTags : ITagSource
{
    readonly DocumentContext context;
    readonly List<Block> body;
    readonly Dictionary<string, List<Block>> footnotes, endnotes;

    public DocumentTags(DocumentContext context, List<Block> body, Dictionary<string, List<Block>> footnotes, Dictionary<string, List<Block>> endnotes)
    {
        (this.context, this.body, this.footnotes, this.endnotes) = (context, body, footnotes, endnotes);
        Language = context.Styles.DefaultRun.Language is { Length: > 0 } language ? language : null;
    }

    public string? Language { get; }

    /// <summary>As deep as tables, text boxes and notes stand in each other here; what is deeper follows what it stands in.</summary>
    const int Deepest = 60;

    public IEnumerable<TagNode> Structure(DrawnTags drawn)
    {
        var nodes = new List<object>();
        Blocks(body, nodes, drawn, 0);
        return nodes.Cast<TagNode>();
    }

    void Blocks(List<Block> blocks, List<object> into, DrawnTags drawn, int depth)
    {
        if (depth > Deepest)
            return;
        var flow = new TagFlow(into);
        TagNode? contents = null;
        foreach (var block in blocks)
        {
            if (block is TableBlock { Table: var table })
            {
                contents = null;
                flow.Add(Table(table, drawn, depth));
                continue;
            }
            if (block is not ParagraphBlock paragraph)
                continue;
            var (label, content) = (new List<object>(), new List<TagContent>());
            foreach (var piece in drawn.Take(paragraph.Element))
            {
                if (piece.Key.Part == TagPart.Label)
                    label.Add(piece);
                else
                    content.Add(piece);
            }
            var said = Said(paragraph, content, drawn, depth);
            var name = context.Styles.Find(context.Styles.ParagraphStyleOf(paragraph.Format.Style))?.Name?.ToLowerInvariant() ?? "";
            var shown = label.Count > 0 || said.Count > 0;
            if (name.StartsWith("toc ", StringComparison.Ordinal) && name != "toc heading" || name == "table of figures")
            {
                if (shown)
                {
                    if (contents == null)
                        flow.Add(contents = new TagNode("TOC"));
                    contents.Kids.Add(new TagNode("TOCI") { Language = LanguageOf(paragraph) }.With(new TagNode("Reference").With(label, said)));
                }
            }
            else
            {
                if (shown)
                    contents = null;
                if (paragraph.Format.OutlineLevel is >= 0 and < 9 and var outline)
                    Add($"H{Math.Min(outline, 5) + 1}");
                else if (label.Count > 0 && paragraph.Label is { } number)
                    flow.Item(Math.Clamp(paragraph.Format.NumberingLevel ?? 0, 0, 8), number.List, Numbering(number), label, said).Language = LanguageOf(paragraph);
                else if (shown)
                    Add(name switch { "title" => "H1", "caption" => "Caption", "quote" or "intense quote" => "BlockQuote", _ => "P" });
            }
            foreach (var node in Beside(paragraph, drawn, depth))
                flow.Beside(node);

            void Add(string role)
            {
                if (!shown)
                    return;
                var node = new TagNode(role is "Caption" or "BlockQuote" ? "P" : role) { Language = LanguageOf(paragraph) }.With(label, said);
                // ISO 32000-1, 14.8.4.2: these hold elements, no text of their own.
                flow.Add(node.Role == role ? node : new TagNode(role).With(node));
            }
        }
    }

    /// <summary>What a paragraph says, its notes behind their marks.</summary>
    List<object> Said(ParagraphBlock paragraph, List<TagContent> content, DrawnTags drawn, int depth)
    {
        var kids = TagNode.Pieces(content);
        var notes = paragraph.Content.OfType<NoteReferenceInline>().Where(n => !n.Own).ToList();
        foreach (var note in notes)
        {
            var place = "#" + PageRenderer.NotePlace(note.Endnote, note.Id);
            var at = kids.FindIndex(k => k is TagNode { Role: "Link" } link && ((TagContent)link.Kids[0]).Key.Link?.Href == place);
            if (Note(note, drawn, depth) is { } node)
                kids.Insert(at < 0 ? kids.Count : at + 1, node);
        }
        return kids;
    }

    TagNode? Note(NoteReferenceInline reference, DrawnTags drawn, int depth)
    {
        if (!(reference.Endnote ? endnotes : footnotes).TryGetValue(reference.Id, out var blocks))
            return null;
        var note = new TagNode("Note");
        Blocks(blocks, note.Kids, drawn, depth + 1);
        return note.Kids.Count > 0 ? note : null;
    }

    /// <summary>The drawings in a paragraph and anchored to it, and the texts in them.</summary>
    IEnumerable<TagNode> Beside(ParagraphBlock paragraph, DrawnTags drawn, int depth)
    {
        foreach (var inline in paragraph.Content)
        {
            var (drawing, text, children) = inline switch
            {
                DrawingInline own => (own.Drawing, own.Text, own.ChildText),
                AnchorInline anchor => (anchor.Anchor, anchor.Text, anchor.ChildText),
                _ => default,
            };
            if (drawing == null)
                continue;
            if (drawn.Take(drawing) is { Count: > 0 } pieces)
                yield return new TagNode("Figure") { Alternative = pieces[0].Key.Says, Owner = drawing }.With(pieces);
            foreach (var box in (text is { Count: > 0 } ? [text] : (IEnumerable<List<Block>>)[]).Concat((children ?? []).Select(c => c.Text)))
            {
                var node = new TagNode("Sect");
                Blocks(box, node.Kids, drawn, depth + 1);
                if (node.Kids.Count > 0)
                    yield return node;
            }
        }
    }

    TagNode Table(TableModel table, DrawnTags drawn, int depth)
    {
        var words = new[] { table.Format.Caption, table.Format.Description }.Where(w => !string.IsNullOrWhiteSpace(w)).ToList();
        var (rows, node) = (table.Rows, new TagNode("Table") { Summary = words.Count > 0 ? string.Join("\n\n", words) : null });
        // The rows repeated on each page, and the first one where the table's look has it as a head.
        var heads = rows.TakeWhile(r => r.Format.Header).Count();
        if (heads == 0 && table.Format.FirstRow && rows.Count > 1)
            heads = 1;
        var (head, main) = (new TagNode("THead"), new TagNode("TBody"));
        var columns = Math.Max(table.Grid.Count, rows.Select(End).DefaultIfEmpty(0).Max());
        // How many rows each column's merged cell still takes.
        var taken = new int[columns + 1];
        for (var r = 0; r < rows.Count; r++)
        {
            var line = new TagNode("TR");
            var at = 0;
            foreach (var cell in rows[r].Cells)
            {
                var wide = Math.Max(1, cell.Format.GridSpan);
                // Room before a cell that no cell has keeps the columns below each other.
                if (!cell.MergedAbove)
                    Fill(cell.Column);
                at = Math.Max(at, cell.Column + wide);
                if (cell.MergedAbove && r > 0 && taken[Math.Min(cell.Column, columns)] > 0)
                    continue;
                var high = cell.Format.VerticalMerge == "restart" ? 1 + rows.Skip(r + 1).TakeWhile(below => below.Cells.Exists(c => c.MergedAbove && c.Column == cell.Column)).Count() : 1;
                if (r < heads)
                    high = Math.Min(high, heads - r);
                for (var c = cell.Column; c < Math.Min(columns, cell.Column + wide); c++)
                    taken[c] = high;
                var role = r < heads ? "Column" : table.Format.FirstColumn && cell.Column == 0 && columns > 1 ? "Row" : null;
                var made = new TagNode(role != null ? "TH" : "TD") { ColumnSpan = wide, RowSpan = high, Scope = role };
                Blocks(cell.Blocks, made.Kids, drawn, depth + 1);
                line.Kids.Add(made);
            }
            Fill(columns);
            (r < heads ? head : main).Kids.Add(line);
            for (var c = 0; c < taken.Length; c++)
                taken[c] = Math.Max(0, taken[c] - 1);

            void Fill(int until)
            {
                for (; at < until; at++)
                {
                    if (taken[Math.Min(at, columns)] == 0)
                        line.Kids.Add(new TagNode(r < heads ? "TH" : "TD") { Scope = r < heads ? "Column" : null });
                }
            }
        }
        if (heads > 0)
            node.Kids.Add(head);
        if (main.Kids.Count > 0)
            node.Kids.Add(main);
        return node;

        static int End(RowModel row) => row.Cells.Count == 0 ? 0 : row.Cells.Max(c => c.Column + Math.Max(1, c.Format.GridSpan));
    }

    /// <summary>The names ISO 32000 (table 347) has for the numbers and bullets of lists.</summary>
    static string Numbering(ListLabel label) => label.Level.Format switch
    {
        "bullet" => label.Text switch { "o" or "○" or "◦" => "Circle", "▪" or "■" or "\uF0A7" or "\uF06E" => "Square", _ => "Disc" },
        "upperRoman" => "UpperRoman",
        "lowerRoman" => "LowerRoman",
        "upperLetter" => "UpperAlpha",
        "lowerLetter" => "LowerAlpha",
        _ => "Decimal",
    };

    /// <summary>The language of a paragraph whose text is all in one other than the document's.</summary>
    string? LanguageOf(ParagraphBlock paragraph)
    {
        string? found = null;
        foreach (var inline in paragraph.Content)
        {
            if (inline is not TextInline { Text: var text, Format.Language: var language } || string.IsNullOrWhiteSpace(text))
                continue;
            language ??= Language;
            if (found != null && language != found)
                return null;
            found = language;
        }
        return found == Language || found is not { Length: > 0 } || found == "x-none" ? null : found;
    }

    static XElement? Properties(XElement drawing) => drawing.Element(Drawings.Wp + "docPr");

    /// <summary>What a drawing shows, in its author's words: its title and its description (measured in PowerPoint's PDF).</summary>
    internal static string? Description(XElement drawing)
    {
        var words = new[] { Properties(drawing)?.Attribute("title")?.Value, Properties(drawing)?.Attribute("descr")?.Value }.Where(w => !string.IsNullOrWhiteSpace(w)).Distinct().ToList();
        return words.Count > 0 ? string.Join("\n\n", words) : null;
    }

    /// <summary>What the letters of WordArt say, which are drawn as shapes; null for anything else.</summary>
    internal static string? Letters(XElement drawing)
    {
        var words = new List<string>();
        foreach (var warp in drawing.Descendants().Where(e => e.Name.LocalName == "prstTxWarp" && e.Attribute("prst")?.Value != "textNoShape"))
        {
            if (warp.Parent?.Parent?.Descendants().FirstOrDefault(e => e.Name.LocalName == "txbxContent") is { } text)
                words.Add(string.Join(' ', text.Elements().Select(p => string.Concat(p.Descendants().Where(t => t.Name.LocalName == "t").Select(t => t.Value)))));
        }
        words.AddRange(drawing.Descendants().Where(e => e.Name.LocalName == "textpath").Select(e => e.Attribute("string")?.Value ?? ""));
        var said = string.Join(' ', words.Where(w => !string.IsNullOrWhiteSpace(w)));
        return said.Length > 0 ? said : null;
    }

    /// <summary>Whether a drawing only decorates: its author says so, or it is the frame of a text and has no description.</summary>
    internal static bool Decorates(PlacedDrawing drawing)
    {
        var properties = Properties(drawing.Drawing);
        if (properties?.Descendants().Any(e => e.Name.LocalName == "decorative" && e.Attribute("val")?.Value is "1" or "true") == true)
            return true;
        if (Description(drawing.Drawing) != null)
            return false;
        if (drawing.Text is { Count: > 0 })
            return true;
        // A group whose shapes all have text of their own.
        return drawing.ChildText is { Count: > 0 } texts && texts.All(t => t.Text.Count > 0)
            && !drawing.Drawing.Descendants().Any(e => e.Name == Drawings.Pic + "pic" || e.Name == Drawings.Wps + "wsp" && !texts.Any(t => t.Shape == e));
    }
}
