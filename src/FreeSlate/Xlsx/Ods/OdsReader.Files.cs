using System.Text;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Ods;

// The other files the formulas refer to ('file:///C:/a.ods'#$Sheet1.A1), with the values this file keeps of their cells.
sealed partial class OdsReader
{
    /// <summary>The other files in the order of their numbers in formulas.</summary>
    readonly List<ExternalBook> files = [];

    /// <summary>The tables that hold what the file keeps of sheets of other files, by the addresses of these.</summary>
    readonly List<(string Address, string Sheet, OdsSheet Cells)> kept = [];

    /// <summary>The most cells kept of the other files.</summary>
    const int MaxKept = 1 << 20;

    int keptCells;

    /// <summary>The address and the sheet a table's name says that holds what is kept of another file: 'file:///C:/a.ods'#Sheet1.</summary>
    static (string Address, string Sheet)? Kept(string name) =>
        name.StartsWith('\'') && name.IndexOf("'#", StringComparison.Ordinal) is > 0 and var mark ? (LinkPath.Decoded(name[1..mark].Replace("''", "'", StringComparison.Ordinal)), name[(mark + 2)..].TrimStart('$')) : null;

    /// <summary>The number formulas have for another file, which has the sheets a reference names from now on.</summary>
    int FileOf(string address, IEnumerable<string> named)
    {
        address = LinkPath.Decoded(address);
        var at = files.FindIndex(f => f.Address == address);
        if (at < 0)
        {
            at = files.Count;
            files.Add(new ExternalBook { Ways = new(address) });
            var tables = kept.Where(k => k.Address == address).ToList();
            foreach (var (_, sheet, _) in tables)
                files[at].Ask(sheet);
            foreach (var (_, sheet, cells) in tables)
                Fill(files[at].Hold(files[at].Ask(sheet)), cells);
        }
        foreach (var sheet in named)
            files[at].Ask(sheet);
        return at + 1;
    }

    void Fill(Worksheet sheet, OdsSheet from)
    {
        foreach (var row in from.Rows)
        {
            foreach (var cell in row.Cells)
            {
                if (Value(cell) is not { IsEmpty: false } value)
                    continue;
                for (var r = row.First; r < Math.Min(row.First + row.Count, Grid.Rows); r++)
                {
                    for (var c = cell.First; c < Math.Min(cell.First + cell.Count, Grid.Columns) && keptCells < MaxKept; c++, keptCells++)
                        sheet.Cells.Ensure(r, c).SetValue(value);
                }
            }
        }
    }

    /// <summary>The parts for the other files, as Excel keeps them; their relationships begin with an id.</summary>
    void Files(StringBuilder relationships, int first)
    {
        for (var i = 0; i < files.Count; i++)
        {
            var name = $"externalLinks/externalLink{i + 1}.xml";
            parts.Add(("xl/" + name, Encoding.UTF8.GetBytes(XmlOut.Declaration + files[i].Markup(Main, RelationshipsNs, null, true).Root)));
            parts.Add(($"xl/externalLinks/_rels/externalLink{i + 1}.xml.rels", Encoding.UTF8.GetBytes(XmlOut.Declaration + files[i].Relationships(RelationshipsNs + "/").Root)));
            overrides.Add(("/xl/" + name, "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"));
            relationships.Append($"<Relationship Id=\"rId{first + i}\" Type=\"{RelationshipsNs}/externalLink\" Target=\"{name}\"/>");
        }
    }
}
