using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

public sealed partial class Workbook
{
    LegacyDrawings? legacy;

    /// <summary>The VML drawings of the sheets, which hold notes, controls and embedded objects.</summary>
    internal LegacyDrawings Legacy => legacy ??= new LegacyDrawings(this);

    bool picturesHeld;

    /// <summary>
    /// Before the workbook changes for the first time: how large the pictures of cells are, whose cells may be those of any
    /// sheet (see ObjectPlaces).
    /// </summary>
    internal void HoldPictures()
    {
        if (picturesHeld)
            return;
        picturesHeld = true;
        foreach (var sheet in sheets.ToList())
        {
            if (sheet.DrawingPart is { } drawing && Package.ReadBytes(drawing, keep: true).AsSpan().IndexOf("cameraTool"u8) >= 0)
            {
                sheet.Load();
                sheet.Hold();
            }
        }
    }

    /// <summary>Before the columns and rows of all sheets change at once, with the default font (see ObjectPlaces).</summary>
    internal void Hold()
    {
        foreach (var sheet in sheets.Where(s => s.HasCells))
        {
            sheet.Load();
            sheet.Hold();
        }
    }

    /// <summary>Brings the objects of all sheets in step with their cells, before the workbook's parts are kept or saved.</summary>
    internal void Settle()
    {
        foreach (var sheet in sheets)
            sheet.Settle();
        customXml?.Settle();
    }

    /// <summary>Whether the workbook holds macros, whose names the objects that call them are then given in Excel's way.</summary>
    internal bool HasProject => Package.FirstRelationship(part, "vbaProject") is { External: false };

    /// <summary>Another workbook whose macros objects call, by its number, as Excel writes it before their names: 'C:\Tools\My tools.xlsm'; null where the file does not say which.</summary>
    internal string? LinkedFile(string number) => Links.Book(number) is { Kind: LinkSourceKind.Workbook, Address.Length: > 0 } link ? LinkRewriter.Shown(PathOf(link), new SheetPrefix("", number, null, null)).Text : null;

    /// <summary>
    /// A macro of another workbook as files name it, by the number of a link to that: [1]!Go. The workbook gets a link where
    /// it has none. As Excel writes it (measured with a workbook that is not there), the link knows the macro among the
    /// names of the other workbook, and one sheet called like the file.
    /// </summary>
    internal string LinkedMacro(string file, string name)
    {
        var prefix = By(file, new SheetPrefix("", file, null, null));
        if (Links.Book(prefix.Book ?? "") is { } link)
        {
            if (link.Sheets.Count == 0)
            {
                // One without a folder that nobody could open is where Excel would look for it.
                if (link is { New: true, Missing: true } && file.AsSpan().IndexOfAny("\\/") < 0)
                    link.PathType = "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing";
                link.Ask(System.IO.Path.GetFileNameWithoutExtension(LinkPath.Split(PathOf(link)).File));
            }
            if (!link.Names.Exists(n => n.Sheet < 0 && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)))
                link.Names.Add((name, -1, null));
            link.Changed = link.Touched = Links.Changed = true;
            Links.Renewed();
        }
        return prefix.Text + "!" + name;
    }
}
