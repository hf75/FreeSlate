using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Vba;

// What Copy, Cut and CopyPicture of objects and of cells leave ready for Worksheet.Paste. The clipboard is the user's, so none of it was measured: written from the documentation, and where that
// says nothing decided: an object comes in at the cell that is active, is selected then, and gets the size and the look it had.

static partial class DrawingClips
{
    static partial void Keep(ExcelApplication excel, IReadOnlyList<SheetDrawing> drawings, bool cut, ref bool kept)
    {
        if (drawings.Count == 0)
            throw ExcelErrors.Failed();
        excel.Clip(new DrawingsClipping(excel, drawings, cut));
        if (cut)
            drawings[0].Sheet.CutDrawings = drawings;
        kept = true;
    }

    /// <summary>Where cells begin on their sheet, in points; in a chart, which has none, its corner.</summary>
    public static (double Left, double Top) PlaceOf(Worksheet sheet, RangeObject? to)
    {
        if (sheet.Canvas != null)
            return (0, 0);
        var cell = to?.Area.First ?? sheet.ActiveCell;
        var (x, y) = new DrawingEdits.Geometry(sheet).Place((cell.Column, 0, cell.Row, 0));
        return (x / 12700.0, y / 12700.0);
    }
}

/// <summary>Objects of a sheet that were copied or cut. Those cut leave their sheet when they are put in elsewhere, when something else is copied, or when the macro ends.</summary>
sealed class DrawingsClipping(ExcelApplication excel, IReadOnlyList<SheetDrawing> drawings, bool cut) : Clipping
{
    bool left;

    public override bool IsCut => cut;

    public override bool IsOfCells => false;

    public override IReadOnlyList<SheetDrawing> Drawings => drawings;

    public override byte[]? Picture => drawings is [var one] && Painting.ObjectPictures.File(one) is { } own ? own : Painting.ObjectPictures.Of(drawings[0].Sheet, drawings)?.Image;

    public override bool Stands => !left && drawings.All(IsThere);

    static bool IsThere(SheetDrawing drawing)
    {
        try
        {
            return drawing.Index >= 0;
        }
        catch (InvalidOperationException)
        {
            return false;
        }
    }

    public override async ValueTask<SheetDrawing> PastePictureAsync(Worksheet sheet, bool link)
    {
        if (drawings is [{ Kind: DrawingKind.Picture }])
            return (await PutAsync(sheet, null, link))[0];
        if (link || Painting.ObjectPictures.Of(drawings[0].Sheet, drawings) is not var (picture, width, height))
            throw ExcelErrors.MethodFailed("Paste", "Pictures");
        return await new PictureClipping(excel, picture, width, height).PastePictureAsync(sheet, false);
    }

    public override async ValueTask PasteAsync(Worksheet sheet, RangeObject? to, bool link) => await PutAsync(sheet, to, link);

    async ValueTask<List<SheetDrawing>> PutAsync(Worksheet sheet, RangeObject? to, bool link)
    {
        if (link || drawings[0].Sheet.Workbook != sheet.Workbook)
            throw ExcelErrors.NotDone(link ? "pasting an object as a link" : "pasting an object into another workbook");
        var (left, top) = DrawingClips.PlaceOf(sheet, to);
        // Several keep their places to each other.
        var (first, high) = (drawings.Min(d => d.Left), drawings.Min(d => d.Top));
        var made = drawings.Select(d => d.CopyTo(sheet, left + d.Left - first, top + d.Top - high)).ToList();
        Leave();
        await excel.SelectPastedAsync(sheet, made);
        return made;
    }

    public override void Leave()
    {
        if (!cut || left)
            return;
        left = true;
        drawings[0].Sheet.CutDrawings = null;
        foreach (var drawing in drawings.Where(IsThere))
            ShapeObject.Delete(excel, drawing);
    }
}

/// <summary>A picture of cells that Range.CopyPicture took: it shows them as they were then.</summary>
sealed class PictureClipping(ExcelApplication excel, byte[] picture, double width, double height) : Clipping
{
    public override byte[]? Picture => picture;

    public override bool IsOfCells => false;

    /// <summary>Takes a picture of cells, with the objects over them.</summary>
    /// <exception cref="VbaException">Error 1004: the cells are hidden or more than a picture shows.</exception>
    public static PictureClipping Of(RangeObject cells)
    {
        var (sheet, area) = (cells.Sheet, cells.HasSeveral ? throw ExcelErrors.MethodFailed("CopyPicture", "Range") : cells.Area);
        cells.Excel.Settle(sheet.Workbook);
        var picture = LivePictures.Image(sheet, Reference(cells)) ?? throw ExcelErrors.MethodFailed("CopyPicture", "Range");
        var geometry = new DrawingEdits.Geometry(sheet);
        var ((x, y), (right, bottom)) = (geometry.Place((area.Column, 0, area.Row, 0)), geometry.Place((area.LastColumn + 1, 0, area.LastRow + 1, 0)));
        return right > x && bottom > y ? new PictureClipping(cells.Excel, picture, (right - x) / 12700.0, (bottom - y) / 12700.0) : throw ExcelErrors.MethodFailed("CopyPicture", "Range");
    }

    /// <summary>The cells as a formula names them, with their sheet.</summary>
    public static string Reference(RangeObject cells) => Culture.EnUS.SheetName(cells.Sheet.Name) + "!" + cells.Area.Address(true, true);

    public override async ValueTask PasteAsync(Worksheet sheet, RangeObject? to, bool link)
    {
        if (link)
            throw ExcelErrors.MethodFailed("Paste", "Worksheet");
        await PutAsync(sheet, to);
    }

    public override ValueTask<SheetDrawing> PastePictureAsync(Worksheet sheet, bool link) => link ? throw ExcelErrors.MethodFailed("Paste", "Pictures") : PutAsync(sheet, null);

    async ValueTask<SheetDrawing> PutAsync(Worksheet sheet, RangeObject? to)
    {
        var (left, top) = DrawingClips.PlaceOf(sheet, to);
        var made = sheet.AddPicture(picture, left, top, width, height);
        await excel.SelectPastedAsync(sheet, [made]);
        return made;
    }
}

sealed partial class RangeObject
{
    static partial void AddDrawings(VbaTypeBuilder<RangeObject> t) => t.Method("CopyPicture([Appearance], [Format])", (o, _) =>
    {
        o.Excel.Clip(PictureClipping.Of(o));
        return (VbaValue)true;
    });
}
