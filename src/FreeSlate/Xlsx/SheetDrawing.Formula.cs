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
    /// follow it; given a cell a shape takes the cell's font, which is its own from then on. Setting it empty leaves the
    /// text as it is. A formula that names no cells is refused, and one that names more than one area.
    /// </summary>
    /// <exception cref="InvalidOperationException">No reference to cells of the workbook, an object that shows no cells, or a protected sheet.</exception>
    public string Formula
    {
        get => Control is { Kind: ControlKind.Button } button ? button.Kept.Shape?.Field("FmlaTxbx")?.TrimStart('=') ?? "" : Kept != null ? "" : ((string?)Shape.Attribute("textlink") ?? "").TrimStart('=');
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var reference = value.Trim().TrimStart('=').Trim();
            var cells = reference.Length == 0 ? null : Refer(reference);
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

    /// <summary>The cells a formula of an object names: a reference to one area or a name of one.</summary>
    /// <exception cref="InvalidOperationException">Anything else.</exception>
    (Worksheet Sheet, RangeRef Range)? Refer(string reference)
    {
        // Excel takes a name whose formula works out to cells, but not such a formula itself (measured).
        if (FormulaParser.TryParse(reference, 0, 0) is { } parsed && parsed.Root is RefNode or NameNode && ControlCells.Find(Sheet, reference) is { } cells)
            return cells;
        throw new InvalidOperationException($"'{reference}' names no cells an object could show.");
    }
}
