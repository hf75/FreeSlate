using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Docx;

/// <summary>
/// The formula fields of a text ({ = SUM(ABOVE) }) with the tables and bookmarks they look up. They are calculated in the order of the
/// text, again where that changed what others read, so that a sum of sums is right whichever stands first.
/// </summary>
sealed class FormulaFields
{
    /// <summary>A formula field: its element (its beginning, or the simple field), what it shows, and what it comes to.</summary>
    public sealed record Field(XElement Element, string Instruction, string Shown, string? Language, Block Top)
    {
        public string Now { get; set; } = Shown;

        internal Position Position { get; init; } = Position.None;
    }

    /// <summary>Where a paragraph stands: the table round it, its row and its cell there.</summary>
    internal sealed record Position(Cells? Table, int Row, int Cell)
    {
        public static readonly Position None = new(null, 0, 0);
    }

    readonly CultureInfo culture;
    readonly List<Field> fields = [];

    /// <summary>The formulas in each paragraph, each with the stretch of its text it shows.</summary>
    readonly Dictionary<ParagraphBlock, List<(int Start, int End, Field Field)>> within = new(ReferenceEqualityComparer.Instance);

    /// <summary>The paragraphs of the text in their order, and where each bookmark begins and ends in them.</summary>
    readonly List<ParagraphBlock> order = [];
    readonly Dictionary<string, (int Paragraph, int Offset, string? Id)> begun = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, (int Paragraph, int Offset)> ended = new(StringComparer.Ordinal);

    /// <summary>The tables of the text itself, each with the first and the last of its paragraphs.</summary>
    readonly List<(Cells Table, int First, int Last)> tables = [];

    public FormulaFields(IReadOnlyList<Block> blocks, CultureInfo culture, Func<XElement, string?> instructionOf)
    {
        this.culture = culture;
        foreach (var block in blocks)
            Add(block, block, Position.None, instructionOf);
    }

    public IReadOnlyList<Field> Fields => fields;

    void Add(Block block, Block top, Position position, Func<XElement, string?> instructionOf)
    {
        if (block is ParagraphBlock paragraph)
        {
            Add(paragraph, top, position, instructionOf);
            // The text boxes of a paragraph hold texts of their own.
            foreach (var inner in ModelReader.Inner(block))
            {
                foreach (var own in inner)
                    Add(own, top, Position.None, instructionOf);
            }
        }
        else if (block is TableBlock { Table: var model })
        {
            var table = new Cells(this, model);
            var first = order.Count;
            for (var r = 0; r < model.Rows.Count; r++)
            {
                for (var c = 0; c < model.Rows[r].Cells.Count; c++)
                {
                    foreach (var inner in model.Rows[r].Cells[c].Blocks)
                        Add(inner, top, new Position(table, r, c), instructionOf);
                }
            }
            tables.Add((table, first, order.Count - 1));
        }
        else
        {
            foreach (var inner in ModelReader.Inner(block).SelectMany(list => list))
                Add(inner, top, position, instructionOf);
        }
    }

    void Add(ParagraphBlock paragraph, Block top, Position position, Func<XElement, string?> instructionOf)
    {
        var offset = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            if (inline is BookmarkInline bookmark)
                begun.TryAdd(bookmark.Name, (order.Count, offset, bookmark.Id));
            else if (inline is BookmarkEndInline end)
                ended.TryAdd(end.Id, (order.Count, offset));
            offset += ParagraphText.Length(inline);
        }
        order.Add(paragraph);
        if (!paragraph.Content.Any(i => i.Xml?.Ancestors().TakeWhile(a => a.Name.LocalName != "p").Any(a => a.Name.LocalName is "fldSimple" or "r") == true))
            return;
        foreach (var (start, stop, element) in TextEdits.Stretches(paragraph))
        {
            if (instructionOf(element) is not { } instruction || FieldFormula.Of(instruction) == null)
                continue;
            var text = Text(paragraph, start, stop);
            var language = Inlines(paragraph, start, stop).OfType<TextInline>().FirstOrDefault()?.Format.Language;
            var field = new Field(element, instruction, text, language, top) { Position = position };
            fields.Add(field);
            if (!within.TryGetValue(paragraph, out var list))
                within[paragraph] = list = [];
            list.Add((start, stop, field));
        }
    }

    static IEnumerable<Inline> Inlines(ParagraphBlock paragraph, int from, int to)
    {
        var offset = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var length = ParagraphText.Length(inline);
            if (length > 0 && offset >= from && offset < to)
                yield return inline;
            offset += length;
        }
    }

    /// <summary>What a stretch of a paragraph says, with what its formulas come to by now.</summary>
    string Text(ParagraphBlock paragraph, int from, int to)
    {
        var text = new StringBuilder();
        var formulas = within.GetValueOrDefault(paragraph);
        var offset = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var length = ParagraphText.Length(inline);
            var (start, end) = (offset, offset += length);
            if (length == 0 || end <= from || start >= to)
                continue;
            if (formulas?.Find(f => start >= f.Start && start < f.End) is { Field: { } field } found)
            {
                if (start == found.Start || start <= from)
                    text.Append(field.Now);
                continue;
            }
            switch (inline)
            {
                case TextInline said:
                    var (first, last) = (Math.Max(0, from - start), Math.Min(length, to - start));
                    text.Append(said.Text, first, last - first);
                    break;
                case FieldInline computed:
                    foreach (var part in computed.Cached.OfType<TextInline>())
                        text.Append(part.Text);
                    break;
                case TabInline or BreakInline:
                    text.Append(' ');
                    break;
            }
        }
        return text.ToString();
    }

    /// <summary>Calculates them all; returns those that show something else now.</summary>
    public List<Field> Calculate()
    {
        for (var (pass, changed) = (0, true); pass < 20 && changed; pass++)
        {
            changed = false;
            foreach (var field in fields)
            {
                if (FieldFormula.Result(field.Instruction, culture, field.Language, new Place(this, field.Position)) is not { } result || result == field.Now)
                    continue;
                field.Now = result;
                field.Position.Table?.Forget(field.Position.Row, field.Position.Cell);
                changed = true;
            }
        }
        return [.. fields.Where(f => f.Now != f.Shown)];
    }

    sealed class Place(FormulaFields fields, Position position) : FieldFormula.IPlace
    {
        public (int Row, int Cell) At => (position.Row, position.Cell);

        public string? Bookmark(string name)
        {
            if (!fields.begun.TryGetValue(name, out var from))
                return null;
            if (from.Id == null || !fields.ended.TryGetValue(from.Id, out var to) || (to.Paragraph, to.Offset).CompareTo((from.Paragraph, from.Offset)) < 0)
                return "";
            var text = new StringBuilder();
            for (var i = from.Paragraph; i <= to.Paragraph; i++)
                text.Append(i > from.Paragraph ? "\n" : "").Append(fields.Text(fields.order[i], i == from.Paragraph ? from.Offset : int.MinValue, i == to.Paragraph ? to.Offset : int.MaxValue));
            return text.ToString();
        }

        public FieldFormula.ICells? Table(string? bookmark)
        {
            if (bookmark == null)
                return position.Table;
            if (!fields.begun.TryGetValue(bookmark, out var from))
                return null;
            var to = from.Id != null && fields.ended.TryGetValue(from.Id, out var end) ? end.Paragraph : from.Paragraph;
            // The one it stands round or begins in, the outermost first.
            return fields.tables.Where(t => t.First >= from.Paragraph && t.First <= to || t.First <= from.Paragraph && from.Paragraph <= t.Last).OrderBy(t => t.First).ThenByDescending(t => t.Last).FirstOrDefault().Table;
        }
    }

    internal sealed class Cells(FormulaFields fields, TableModel table) : FieldFormula.ICells
    {
        readonly Dictionary<(int, int), string> texts = [];

        public int Rows => table.Rows.Count;

        public int Count(int row) => table.Rows[row].Cells.Count;

        public string Text(int row, int cell)
        {
            if (!texts.TryGetValue((row, cell), out var text))
                texts[(row, cell)] = text = string.Join('\n', table.Rows[row].Cells[cell].Blocks.OfType<ParagraphBlock>().Select(p => fields.Text(p, int.MinValue, int.MaxValue)));
            return text;
        }

        public void Forget(int row, int cell) => texts.Remove((row, cell));

        public int Across(int row, (int Row, int Cell) other)
        {
            var column = table.Rows[other.Row].Cells[other.Cell].Column;
            return table.Rows[row].Cells.FindIndex(c => c.Column <= column && column < c.Column + Math.Max(1, c.Format.GridSpan));
        }
    }
}
