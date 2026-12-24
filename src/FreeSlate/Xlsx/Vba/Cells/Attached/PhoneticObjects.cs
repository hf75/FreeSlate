using FreeSlate.Vba;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The phonetic guides of the text of a range's first cell, or one of them. An Excel that edits no East Asian language has none for macros (measured: Range.Phonetics is Nothing), as here a
/// workbook that does not draw them (<see cref="Workbook.DrawsPhonetics"/>); what they do in others is from the documentation.
/// </summary>
/// <param name="cells">The cells.</param>
/// <param name="only">The place of the guide that is meant, from 0; null for all.</param>
sealed class PhoneticsObject(RangeObject cells, int? only) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<PhoneticsObject>("Phonetics", t =>
    {
        t.Collection("Object", o => o.Runs.Count, (o, index) => index.ToInt32() is >= 1 and var place && place <= o.Runs.Count ? new PhoneticsObject(o.cells, o.only ?? place - 1) : throw ExcelErrors.Failed(), index: "Index As Long");
        t.Get("Start As Long", o => o.First.Start + 1);
        t.Get("Length As Long", o => o.First.Length);
        t.Property("Text As String", o => string.Concat(o.Runs.Select(r => r.Text)), (o, value) => o.Retell(value.ToText()));
        t.Method("Add(Start As Long, Length As Long, Text As String)", (o, a) => o.Add(a[0].ToInt32() - 1, a[1].ToInt32(), a[2].ToText()));
        t.Method("Delete", o => o.Put(o.only is { } one && o.Guide is { } guide ? guide with { Runs = [.. guide.Runs.Where((_, i) => i != one)] } : null));
        PhoneticLook.Describe(t, o => new PhoneticLook(o, o.cells));
        t.Inherits(Shared);
    });

    readonly RangeObject cells = cells;
    readonly int? only = only;

    CellRef Cell => cells.Area.First;

    PhoneticGuide? Guide => Sheet.Phonetic(Cell.Row, Cell.Column);

    IReadOnlyList<PhoneticRun> Runs => Guide is not { } guide ? [] : only is { } one ? one < guide.Runs.Count ? [guide.Runs[one]] : throw ExcelErrors.Deleted() : guide.Runs;

    PhoneticRun First => Runs is [var first, ..] ? first : throw ExcelErrors.Failed();

    void Put(PhoneticGuide? guide) => Sheet.SetPhonetic(Cell.Row, Cell.Column, guide is { Runs.Count: 0 } ? null : guide);

    /// <summary>Gives characters a guide, in place of those any of them had.</summary>
    void Add(int start, int length, string text)
    {
        if (start < 0 || length < 1 || text.Length == 0 || Sheet[Cell.Row, Cell.Column] is not { Kind: ValueKind.Text } value || start + length > value.Text.Length)
            throw ExcelErrors.Failed();
        var guide = Guide ?? new PhoneticGuide([]);
        Put(guide with { Runs = [.. guide.Runs.Where(r => r.Start + r.Length <= start || r.Start >= start + length).Append(new PhoneticRun(start, length, text)).OrderBy(r => r.Start)] });
    }

    void Retell(string text)
    {
        var place = only ?? 0;
        if (Guide is not { } guide || place >= guide.Runs.Count)
            throw ExcelErrors.Failed();
        Put(guide with { Runs = [.. guide.Runs.Select((run, i) => i == place ? run with { Text = text } : run)] });
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}

/// <summary>The phonetic guides of cells as Excel 97 had them: all together.</summary>
sealed class PhoneticObject(RangeObject cells) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<PhoneticObject>("Phonetic", t =>
    {
        t.Property("Text As String", o => o.Look.Guide?.Text ?? "", (o, value) =>
        {
            if (o.Look.Guide is not { } guide || !o.Book.DrawsPhonetics)
                throw ExcelErrors.Failed();
            o.Look.Put(guide with { Runs = [guide.Runs[0] with { Text = value.ToText() }, .. guide.Runs.Skip(1)] });
        });
        PhoneticLook.Describe(t, o => o.Look);
        t.Inherits(Shared);
    });

    PhoneticLook Look => new(this, cells);

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}

/// <summary>How the phonetic guides of cells look: their font, the letters they are shown in, and where they stand.</summary>
sealed class PhoneticLook(VbaObject owner, RangeObject cells) : LookTarget(cells.Book, owner)
{
    static readonly Choices<PhoneticCharacters> Letters = new((PhoneticCharacters.KatakanaHalf, 0), (PhoneticCharacters.Katakana, 1), (PhoneticCharacters.Hiragana, 2), (PhoneticCharacters.NoConversion, 3));
    static readonly Choices<PhoneticAlignment> Alignments = new((PhoneticAlignment.NoControl, 0), (PhoneticAlignment.Left, 1), (PhoneticAlignment.Center, 2), (PhoneticAlignment.Distributed, 3));

    public static void Describe<T>(VbaTypeBuilder<T> t, Func<T, PhoneticLook> look) where T : ExcelObject
    {
        t.Property("Visible As Boolean", o => look(o) is var l && l.Book.DrawsPhonetics && l.Cells.Sheet.ShowsPhonetic(l.Cells.Area.Row, l.Cells.Area.Column), (o, value) =>
        {
            var cells = look(o).Cells;
            foreach (var area in cells.Areas)
                cells.Sheet.ShowPhonetic(area, value.ToBoolean());
        });
        t.Property("CharacterType As Long", o => Letters.Of(look(o).Guide?.Characters ?? PhoneticCharacters.Katakana), (o, value) => look(o).Each(guide => guide with { Characters = Letters.Get(value, "CharacterType", "Phonetic") }));
        t.Property("Alignment As Long", o => Alignments.Of(look(o).Guide?.Alignment ?? PhoneticAlignment.Left), (o, value) => look(o).Each(guide => guide with { Alignment = Alignments.Get(value, "Alignment", "Phonetic") }));
        t.Get("Font As Font", o => new FontObject(look(o)));
    }

    RangeObject Cells => cells;

    /// <summary>The guides of the first cell.</summary>
    public PhoneticGuide? Guide => cells.Sheet.Phonetic(cells.Area.Row, cells.Area.Column);

    /// <summary>Gives the first cell other guides.</summary>
    public void Put(PhoneticGuide guide) => cells.Sheet.SetPhonetic(cells.Area.Row, cells.Area.Column, guide);

    CellFont FontOf(PhoneticGuide? guide) => guide?.Font ?? Book.Styles.Fonts[0];

    public override IEnumerable<Formatting> Looks => [new Formatting(FontOf(Guide))];

    public override void Change(Func<Formatting, FormatChange> change) => Each(guide => guide with { Font = Book.Styles.WithChange(FontOf(guide), change(new Formatting(FontOf(guide)))) });

    /// <summary>Changes the guides of all cells that have some.</summary>
    void Each(Func<PhoneticGuide, PhoneticGuide> change)
    {
        var sheet = cells.Sheet;
        foreach (var part in cells.Areas)
        {
            if (sheet.UsedRange?.Intersect(part) is not { } area)
                continue;
            for (var r = area.Row; r <= area.LastRow; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                {
                    if (sheet.Phonetic(r, c) is { } guide)
                        sheet.SetPhonetic(r, c, change(guide));
                }
            }
        }
    }
}
