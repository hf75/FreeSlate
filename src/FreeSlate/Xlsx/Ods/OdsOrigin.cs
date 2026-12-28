using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// Which table of an OpenDocument file a sheet was read from, and which rows and columns of that its own ones were: those put in since are
/// none of the file's. By it a workbook that is saved as such a file again finds the file's own rows (see <see cref="Odf.OdfMerge"/>).
/// </summary>
/// <param name="Table">The place of the table among all of the file.</param>
/// <param name="Copied">Whether the sheet is a copy of the one that was read.</param>
/// <param name="Rows">The rows in stretches, each up to the next: where it begins, and which row of the file that was; -1 for new ones.</param>
/// <param name="Columns">The columns likewise.</param>
sealed record OdsOrigin(int Table, bool Copied, (int First, int From)[] Rows, (int First, int From)[] Columns)
{
    /// <summary>What a sheet comes from that was just read.</summary>
    public static OdsOrigin Of(int table) => new(table, false, [(0, 0)], [(0, 0)]);

    /// <summary>What it comes from after whole rows or columns were put in or taken out.</summary>
    public OdsOrigin After(LineEdit edit) => !edit.Whole ? this : edit.Rows ? this with { Rows = After(Rows, edit) } : this with { Columns = After(Columns, edit) };

    static (int First, int From)[] After((int First, int From)[] lines, LineEdit edit)
    {
        var result = new List<(int First, int From)>(lines.Length + 2);
        void Add(int first, int from)
        {
            // A stretch that begins where another does takes its place; one that goes on where the one before it ends is none.
            if (result.Count > 0 && result[^1].First >= first)
                result.RemoveAt(result.Count - 1);
            if (result.Count == 0 || !(from < 0 ? result[^1].From < 0 : result[^1].From >= 0 && result[^1].From + first - result[^1].First == from))
                result.Add((first, from));
        }
        for (var i = 0; i < lines.Length; i++)
        {
            var (first, from) = lines[i];
            var end = i + 1 < lines.Length ? lines[i + 1].First : int.MaxValue;
            if (first < edit.At)
                Add(first, from);
            // What of the stretch stands behind the lines that come or go.
            var next = edit.Insert ? edit.At : edit.At + edit.Count;
            if (edit.Insert && first <= edit.At && edit.At < end)
                Add(edit.At, -1);
            if (end <= next)
                continue;
            var begin = Math.Max(first, next);
            Add(edit.Insert ? begin + edit.Count : begin - edit.Count, from < 0 ? -1 : from + begin - first);
        }
        return [.. result];
    }

    /// <summary>The stretches as a text: "0:0 5:-1 7:5".</summary>
    public static string Say((int First, int From)[] lines)
    {
        var text = new StringBuilder();
        foreach (var (first, from) in lines)
            text.Append(text.Length > 0 ? " " : "").Append(CultureInfo.InvariantCulture, $"{first}:{from}");
        return text.ToString();
    }

    /// <summary>The stretches a text says.</summary>
    public static (int First, int From)[] Read(string? text) => text is not { Length: > 0 } ? [(0, 0)]
        : [.. text.Split(' ').Select(s => s.Split(':')).Select(p => (int.Parse(p[0], CultureInfo.InvariantCulture), int.Parse(p[1], CultureInfo.InvariantCulture)))];
}
