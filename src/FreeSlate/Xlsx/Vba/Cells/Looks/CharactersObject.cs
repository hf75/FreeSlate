using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A text whose characters macros change one by one: that of a cell, or of a box with text on a sheet.</summary>
abstract class CharacterSource(VbaObject owner, Workbook book)
{
    /// <summary>The object the text belongs to: the Parent of its characters.</summary>
    public VbaObject Owner => owner;

    public Workbook Book => book;

    /// <summary>The text.</summary>
    /// <exception cref="VbaException">Error 1004: there is none whose characters could be told.</exception>
    public abstract string Text { get; }

    /// <summary>Puts characters in the place of others.</summary>
    public abstract ValueTask ReplaceAsync(int start, int length, string text);

    /// <summary>The look of some characters, of which only the font counts.</summary>
    public abstract LookTarget LookOf(VbaObject characters, int start, int length);
}

/// <summary>The text of cells. Several cells and values that are no text have no characters to tell or to change, but fonts: those of the cells (measured).</summary>
sealed class CellCharacters(RangeObject cells) : CharacterSource(cells, cells.Book)
{
    public override string Text
    {
        get
        {
            var (sheet, area) = (cells.Sheet, cells.Area);
            if (cells.HasSeveral || !area.IsSingleCell || sheet.HasFormula(area.Row, area.Column))
                throw ExcelErrors.CannotGet("Text", "Characters");
            var value = sheet[area.Row, area.Column];
            return value.Kind switch { ValueKind.Empty => "", ValueKind.Text => value.Text, _ => throw ExcelErrors.CannotGet("Text", "Characters") };
        }
    }

    public override ValueTask ReplaceAsync(int start, int length, string text)
    {
        _ = Text;
        var (sheet, area) = (cells.Sheet, cells.Area);
        // The letters of a cell that a protection holds stay, and nothing is raised (measured: vbaexcel3/18); those of a cell that is not locked change (not measured).
        if (!sheet.CanEdit(area))
            return default;
        sheet.ReplaceText(area.Row, area.Column, start, length, text);
        return cells.Excel.Changed(sheet, area);
    }

    public override LookTarget LookOf(VbaObject characters, int start, int length) => new CharactersLook(characters, cells, start, length);
}

/// <summary>The fonts of some characters of cells.</summary>
sealed class CharactersLook(VbaObject owner, RangeObject cells, int start, int length) : LookTarget(cells.Book, owner)
{
    public override IEnumerable<Formatting> Looks
    {
        get
        {
            var sheet = cells.Sheet;
            foreach (var area in cells.Areas)
            {
                for (var r = area.Row; r <= area.LastRow; r++)
                {
                    for (var c = area.Column; c <= area.LastColumn; c++)
                    {
                        var runs = sheet.HasFormula(r, c) ? [] : sheet.TextRuns(r, c);
                        if (runs.Count == 0)
                        {
                            yield return new Formatting(sheet.Style(r, c));
                            continue;
                        }
                        var (at, told) = (0, false);
                        foreach (var run in runs)
                        {
                            if (at < start + (long)length && at + run.Text.Length > start)
                            {
                                yield return new Formatting(run.Font);
                                told = true;
                            }
                            at += run.Text.Length;
                        }
                        if (!told)
                            yield return new Formatting(runs[^1].Font);
                    }
                }
            }
        }
    }

    public override void Change(Func<Formatting, FormatChange> change)
    {
        var made = change(Looks.First());
        foreach (var area in cells.Areas)
        {
            for (var r = area.Row; r <= area.LastRow; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                    cells.Sheet.FormatText(r, c, start, length, made);
            }
        }
    }
}

/// <summary>Some characters of a text: their text and their font.</summary>
sealed class CharactersObject(CharacterSource source, int start, int? length) : BookPart(source.Book)
{
    public static readonly VbaType Described = VbaType.Of<CharactersObject>("Characters", t =>
    {
        t.Property("Text As String", o => o.Text, (o, value) => o.ReplaceAsync(value.ToText()));
        t.Property("Caption As String", o => o.Text, (o, value) => o.ReplaceAsync(value.ToText()));
        // With a length given Excel tells the place of the first character in place of how many there are (measured).
        t.Get("Count As Long", o => o.length is > 0 ? Math.Max(o.start, 1) : o.source.Text.Length);
        t.Method("Insert(String As String) As Variant", async (o, a) =>
        {
            var text = a[0].ToText();
            await o.ReplaceAsync(text);
            return text;
        });
        t.Method("Delete As Variant", async (o, _) =>
        {
            await o.ReplaceAsync("");
            return VbaValue.Null;
        });
        t.Get("Font As Font", o => new FontObject(o.source.LookOf(o, Math.Max(o.start - 1, 0), o.length is >= 0 and var some ? some : int.MaxValue)));
        // The reading of characters is kept beside them only in the languages that have one; none is told.
        t.Property("PhoneticCharacters As String", _ => "", (_, _) => throw ExcelErrors.CannotSet("PhoneticCharacters", "Characters"));
        t.Inherits(Shared);
    });

    readonly CharacterSource source = source;

    /// <summary>The number of the first character as the macro gave it, from 1, and how many it wants; null or less than nothing for all that follow.</summary>
    readonly int start = start;
    readonly int? length = length;

    public override VbaType Type => Described;

    public override VbaObject? Parent => source.Owner;

    (int From, int Count) Place(int all)
    {
        var from = Math.Clamp(start - 1, 0, all);
        return (from, length is >= 0 and var some ? Math.Min(some, all - from) : all - from);
    }

    string Text => source.Text is var all && Place(all.Length) is var (from, count) ? all.Substring(from, count) : "";

    ValueTask ReplaceAsync(string text)
    {
        var (from, count) = Place(source.Text.Length);
        return source.ReplaceAsync(from, count, text);
    }
}
