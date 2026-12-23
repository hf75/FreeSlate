using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// Dialog sheets as Excel 16 writes them: a part of cells 7 pixels wide and high that hold nothing, and the dialog with its
/// controls as shapes of the VML drawing alone. The controls have edges as of plates and texts in Tahoma at 8 points.
/// </summary>
static class DialogMarkup
{
    public const string RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet";
    public const string ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml";

    static bool German(Workbook book) => book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);

    /// <summary>The word Excel names a new dialog sheet by; measured in German, in English as Excel 5 did.</summary>
    public static string Word(Workbook book) => German(book) ? "Dialogfeld" : "Dialog";

    public static byte[] Sheet(string main) => Encoding.UTF8.GetBytes(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
        + $"<dialogsheet xmlns=\"{main}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
        + "<sheetViews><sheetView showRowColHeaders=\"0\" showZeros=\"0\" showOutlineSymbols=\"0\" workbookViewId=\"0\"/></sheetViews><sheetFormatPr baseColWidth=\"10\" defaultColWidth=\"1\" defaultRowHeight=\"5.25\" customHeight=\"1\"/>"
        + "<sheetProtection sheet=\"1\"/><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></dialogsheet>");

    static CellFont Font => new() { Name = "Tahoma", Size = 8 };

    /// <summary>The dialog a new sheet has, 350 by 196 pixels, with the buttons that end it.</summary>
    public static void Begin(Worksheet sheet)
    {
        static Corner At(int column, int row) => new(column, 0, row, 0);
        var german = German(sheet.Workbook);
        var legacy = LegacyDrawing.Make(sheet);
        var geometry = new DrawingEdits.Geometry(sheet);
        foreach (var (kind, from, to, text, role) in new[]
                 {
                     (ControlKind.Dialog, At(13, 4), At(63, 32), german ? "Dialogfeldtitel" : "Dialog Caption", ""),
                     (ControlKind.Button, At(52, 8), At(62, 11), "OK", "<x:Default/>\r\n   <x:Dismiss/>"),
                     (ControlKind.Button, At(52, 12), At(62, 15), german ? "Abbrechen" : "Cancel", "<x:Cancel/>"),
                 })
        {
            var draft = new ObjectDraft(legacy.NextId(), "", from, to, kind == ControlKind.Dialog ? DrawingPlacement.Move : DrawingPlacement.MoveAndSize) { Kind = kind, InDialog = true, Role = role, Text = [new RichTextRun(text, Font)] };
            legacy.Add(ControlMarkup.Legacy(draft, geometry, legacy.Shapes.Count + 1), ControlMarkup.LegacyType, ControlMarkup.LegacyTypeMarkup);
        }
        legacy.Write();
    }

    /// <summary>Puts a control on a dialog sheet; its number.</summary>
    public static int Add(Worksheet sheet, ControlKind kind, Corner from, Corner to, DrawingEdits.Geometry geometry, bool horizontal)
    {
        var legacy = LegacyDrawing.Make(sheet);
        var id = legacy.NextId();
        IReadOnlyList<RichTextRun>? text = kind == ControlKind.EditBox ? [new RichTextRun("", ControlText.Font(sheet.Workbook, ControlKind.Button))]
            : ObjectNames.HasText(kind) ? [new RichTextRun($"{ObjectNames.ControlText(sheet.Workbook.Culture, kind)} {(id % 1024).ToString(CultureInfo.InvariantCulture)}", Font)] : null;
        var draft = new ObjectDraft(id, "", from, to, kind is ControlKind.Button or ControlKind.Spinner or ControlKind.Label or ControlKind.EditBox ? DrawingPlacement.MoveAndSize : DrawingPlacement.Move) { Kind = kind, InDialog = true, Horizontal = horizontal, Text = text };
        legacy.Add(ControlMarkup.Legacy(draft, geometry, legacy.Shapes.Count + 1), ControlMarkup.LegacyType, ControlMarkup.LegacyTypeMarkup);
        legacy.Write();
        sheet.Workbook.Parts.Renewed();
        sheet.MarkupChanged();
        sheet.Touch();
        return id;
    }
}
