using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

// What an object shows of cells: a shape and a button the text of one, a picture what a range looks like.
public sealed partial class SheetDrawing
{
    /// <summary>
    /// The cells the object shows, as its formula names them without the equals sign (Data!$A$1, or a defined name); empty
    /// for an object of its own. A shape, a text box and a button show the text of the cell, as it is shown there, and
    /// follow it; given a cell a shape takes the cell's font, which is its own from then on. A picture shows what its cells
    /// look like, with the objects over them (Excel's camera): it becomes as large as they are, without a fill and a line,
    /// and stays so while its cells get other sizes, unless it is sized by hand. Setting the formula empty leaves the text
    /// or the picture as it is now. A formula that names no cells is refused, and one that names more than one area.
    /// </summary>
    /// <exception cref="InvalidOperationException">No reference to cells of the workbook, an object that shows no cells, or a protected sheet.</exception>
    public string Formula
    {
        get => Control is { Kind: ControlKind.Button } button ? button.Kept.Shape?.Field("FmlaTxbx")?.TrimStart('=') ?? ""
            : Kept is { } kept ? kept.Shape?.Field("FmlaPict")?.TrimStart('=') ?? ""
            : Shape.Name.LocalName == "pic" ? Painting.LivePictures.Reference(Shape) ?? "" : ((string?)Shape.Attribute("textlink") ?? "").TrimStart('=');
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var reference = value.Trim().TrimStart('=').Trim();
            var cells = reference.Length == 0 ? null : Refer(Sheet, reference);
            if (Control is { Kind: ControlKind.Button } button)
            {
                var text = button.TextRuns;
                Change(() =>
                {
                    Kept!.Shape?.Set("FmlaTxbx", cells == null ? null : [reference]);
                    Kept.Shape?.Set("RecalcAlways", cells == null ? null : [""]);
                });
                button.SetTextRuns(cells is var (sheet, range) ? [new RichTextRun(LinkedTexts.Text(Sheet, reference)!, LinkedTexts.Font(sheet, range.Row, range.Column))] : text);
                return;
            }
            if (Kind == DrawingKind.Picture && Kept == null)
            {
                if (InChart != null)
                    throw new InvalidOperationException("A picture in a chart shows no cells here.");
                Change(() => ShowCells(reference));
                // From now on its size goes with that of its cells.
                Sheet.Hold();
                return;
            }
            if (Kind != DrawingKind.Shape)
                throw new InvalidOperationException("Only a shape, a button and a picture show cells.");
            Change(() =>
            {
                if (cells is { } given)
                    LinkedTexts.Link(Shape, Sheet, reference, given);
                else if (Formula.Length > 0)
                    LinkedTexts.Unlink(Shape, Sheet);
            });
        }
    }

    /// <summary>Makes a picture one of cells, or of its own again for no reference.</summary>
    void ShowCells(string reference)
    {
        var (had, size, sized) = (Now, ObjectPlaces.Size(Sheet, reference), ObjectPlaces.Size(Sheet, Formula));
        if (reference.Length == 0)
        {
            LinkedPictures.Unlink(Sheet, part, Shape);
            // What older versions of Excel have nothing for they may show now.
            var (one, whole) = parent != null ? (Shape, Alternative(Shape)) : (Anchor, DrawingAnchors.Whole(Anchor));
            if (whole != one && whole.Elements().Skip(1).All(b => !b.HasElements) && one.Parent!.Elements().Count() == 1 && !one.Descendants().Any(e => e.Name.LocalName == "compatExt"))
                whole.ReplaceWith(new XElement(one));
            return;
        }
        LinkedPictures.Link(Sheet, part, Shape, reference);
        // One that was sized by hand keeps that size with other cells (decided, not measured).
        if (size is { Width: > 0, Height: > 0 } given && (sized is not var (width, height) || Math.Abs(width - had.Width) < 9525 && Math.Abs(height - had.Height) < 9525))
            Move(had.X, had.Y, given.Width, given.Height, Rotation);
        Newer();
    }

    /// <summary>Puts an object that versions before 2010 do not know into an alternative that has nothing for those.</summary>
    internal void Newer()
    {
        var (one, whole) = parent != null ? (Shape, Alternative(Shape)) : (Anchor, DrawingAnchors.Whole(Anchor));
        if (whole == one)
            one.ReplaceWith(Newer(new XElement(one)));
    }

    /// <summary>The cells a formula of an object names: a reference to one area or a name of one.</summary>
    /// <exception cref="InvalidOperationException">Anything else.</exception>
    internal static (Worksheet Sheet, RangeRef Range)? Refer(Worksheet home, string reference)
    {
        // Excel takes a name whose formula works out to cells, but not such a formula itself (measured).
        if (FormulaParser.TryParse(reference, 0, 0) is { } parsed && parsed.Root is RefNode or NameNode && ControlCells.Find(home, reference) is { } cells)
            return cells;
        throw new InvalidOperationException($"'{reference}' names no cells an object could show.");
    }
}
