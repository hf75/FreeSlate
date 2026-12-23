using FreeSlate.Vba;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

// Pictures, check boxes and entities in cells.
sealed partial class RangeObject
{
    static partial void AddRichValues(VbaTypeBuilder<RangeObject> t)
    {
        t.Get("CellControl As CellControl", o => new CellControlObject(o));
        t.Method("RemoveControls", o => o.EachArea(o.sheet.RemoveCheckBoxes));

        // Null where some of the cells have one and others not (as the documentation says).
        t.Get("HasRichDataType", o => o.Rich(value => value != null) is { } rich ? rich : VbaValue.Null);
        // 1 of an entity a service of Excel's gave, 0 of any other cell.
        t.Get("LinkedDataTypeState", o => o.Rich(value => value?.Kind == RichKind.LinkedEntity) is { } linked ? linked ? 1 : 0 : VbaValue.Null);
        t.Method("DataTypeToText", async (o, _) =>
        {
            o.EachArea(o.Sheet.DataTypeToText);
            await o.Excel.Changed(o.Sheet, [.. o.Areas]);
        });

        // A file, or an address the program around the workbook knows a picture for: the engine fetches nothing. The first cell takes it.
        t.Method("InsertPictureInCell(PictureURI As String)", async (o, a) =>
        {
            var (address, cell) = (a.Text(0, "")!, o.Area.First);
            var picture = address.Contains("://", StringComparison.Ordinal) ? o.Book.PictureSource?.Invoke(address) : o.Excel.FileOf(address);
            o.Sheet.InsertPictureInCell(cell.Row, cell.Column, picture ?? throw ExcelErrors.MethodFailed("InsertPictureInCell", "Range"));
            await o.Excel.Changed(o.Sheet, new RangeRef(cell));
        });
        t.Method("UpdatePictureInCellAlternativeText(AlternativeText As String)", (o, a) => o.Sheet.SetPictureDescription(o.Area.Row, o.Area.Column, a.Text(0, "")!));
        t.Method("PlacePictureOverCells([AsReference])", async (o, a) =>
        {
            var kept = a.Flag(0, false);
            o.EachArea(area => o.Sheet.PlacePicturesOverCells(area, kept));
            await o.Excel.Changed(o.Sheet, [.. o.Areas]);
        });
        // The clipboard of macros holds cells and texts, never a picture.
        t.Method("PastePictureInCell", new Action<RangeObject>(_ => throw ExcelErrors.MethodFailed("PastePictureInCell", "Range")));
        t.Unsupported("""
            ConvertToLinkedDataType(ServiceID As Long, LanguageCulture As String)
            SetCellDataTypeFromCell(SourceCell As Range)
            RefreshLinkedDataType([DomainID])
            """, "It needs a service of Excel's");
    }

    void EachArea(Action<RangeRef> work)
    {
        foreach (var area in Areas)
            work(area);
    }

    /// <summary>What all cells show in the place of their values; null where they differ.</summary>
    internal CellControl? Control
    {
        get
        {
            CellControl? all = null;
            foreach (var area in Areas)
            {
                // The first row below those that hold anything stands for all behind it.
                for (var r = area.Row; r <= Math.Min(area.LastRow, Math.Max(area.Row, Sheet.Cells.RowCount)); r++)
                {
                    for (var c = area.Column; c <= area.LastColumn; c++)
                    {
                        var one = sheet.Style(r, c).Control;
                        if ((all ??= one) != one)
                            return null;
                    }
                }
            }
            return all;
        }
    }

    /// <summary>Whether something is so of the rich values of all cells, or of none; null where they differ.</summary>
    bool? Rich(Func<RichValue?, bool> asked)
    {
        bool? all = null;
        foreach (var area in Areas)
        {
            Excel.Settle(sheet, area);
            var last = Math.Min(area.LastRow, sheet.Cells.RowCount - 1);
            for (var r = area.Row; r <= last; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                {
                    var one = asked(sheet[r, c].Rich);
                    if ((all ??= one) != one)
                        return null;
                }
            }
            // Below the last row that holds anything there is none.
            if (area.LastRow > last && (all ??= false))
                return null;
        }
        return all;
    }
}

/// <summary>What stands in the place of the values of cells: check boxes.</summary>
sealed class CellControlObject(RangeObject cells) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<CellControlObject>("CellControl", t =>
    {
        // XlCellControlType: 0 none, 1 one of a newer Excel, 2 a check box. Empty where the cells differ (measured).
        t.Get("Type", o => o.Cells.Control switch { null => default(VbaValue), CellControl.CheckBox => 2, CellControl.Unknown => 1, _ => 0 });
        t.Method("SetCheckbox", async (o, _) =>
        {
            foreach (var area in o.Cells.Areas)
                o.Sheet.AddCheckBoxes(area);
            await o.Excel.Affected(o.Book);
        });
        t.Inherits(Shared);
    });

    RangeObject Cells => cells;

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}
