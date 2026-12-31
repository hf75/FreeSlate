using System.Globalization;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>
/// What macros call the objects on a sheet. A file holds the name in the user's language; where that is the one the object got when it was made, the word for its kind and its number less one, macros
/// are told the English word of old ("Rechteck: abgerundete Ecken 7" is "Rounded Rectangle 7"), and otherwise the name as it stands (measured with a German Excel: questions/vba/vbaexcel3/01-shapes,
/// Names). An English Excel tells every name as it stands (decided without measuring).
/// </summary>
static class ShapeNames
{
    static bool IsGerman(Workbook book) => book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);

    /// <summary>The words for the kind of an object: the one files hold and the one macros are told.</summary>
    static (string Filed, string Told) Words(SheetDrawing drawing) => drawing.Kind switch
    {
        DrawingKind.Chart => ("Diagramm", "Chart"),
        DrawingKind.Picture => ("Grafik", "Picture"),
        DrawingKind.Model3D => ("3D-Modell", "3D Model"),
        DrawingKind.SmartArt => ("Diagramm", "Diagram"),
        DrawingKind.Group => ("Gruppieren", "Group"),
        DrawingKind.Connector => drawing.Preset switch
        {
            "line" or "lineInv" => ("Gerader Verbinder", "Straight Connector"),
            "straightConnector1" => ("Gerade Verbindung mit Pfeil", "Straight Arrow Connector"),
            { } bent when bent.StartsWith("bent", StringComparison.Ordinal) => ("Verbinder: gewinkelt", "Elbow Connector"),
            _ => ("Verbinder: gekrümmt", "Curved Connector"),
        },
        DrawingKind.Shape when drawing.IsTextBox => ("Textfeld", "TextBox"),
        DrawingKind.Shape when drawing.Preset == null => ("Freihandform: Form", "Freeform"),
        DrawingKind.Shape when drawing.Preset is "line" or "lineInv" => ("Gerader Verbinder", "Straight Connector"),
        DrawingKind.Shape when ShapeKinds.Of(drawing.Preset) is { } kind => (kind.German, kind.Name),
        _ => ("", ""),
    };

    /// <summary>The words of old for what commands of Excel 4 make, and for controls: the one a German Excel files and the one macros are told (measured: questions/vba/macrorest/13-objectcommands).</summary>
    static readonly (string Filed, string Told)[] olds =
    [
        ("Linie", "Line"), ("Bogen", "Arc"), ("Text", "Text"), ("Drawing", "Drawing"), ("Rechteck", "Rectangle"), ("Ellipse", "Oval"), ("Grafik", "Picture"), ("Diagramm", "Chart"), ("Schaltfläche", "Button"),
        ("Kontrollkästchen", "Check Box"), ("Optionsfeld", "Option Button"), ("Bearbeitungsfeld", "Edit Box"), ("Bezeichnung", "Label"), ("Drehfeld", "Spinner"), ("Bildlaufleiste", "Scroll Bar"),
        ("Listenfeld", "List Box"), ("Gruppenfeld", "Group Box"), ("Dropdown", "Drop Down"),
    ];

    static string OldNumber(SheetDrawing drawing) => (drawing.Number > 1024 ? drawing.Number % 1024 : drawing.Number - 1L).ToString(CultureInfo.InvariantCulture);

    /// <summary>The name a command of Excel 4 gives a new object: the word of old for its kind in the user's language, and its number.</summary>
    public static string OfOld(SheetDrawing drawing, string word) =>
        $"{(IsGerman(drawing.Sheet.Workbook) ? olds.FirstOrDefault(o => o.Told == word).Filed ?? word : word)} {OldNumber(drawing)}";

    static string Number(SheetDrawing drawing) => (drawing.Number - 1L).ToString(CultureInfo.InvariantCulture);

    /// <summary>The name of an object as macros are told it.</summary>
    public static string Told(SheetDrawing drawing)
    {
        var name = drawing.Name;
        if (!IsGerman(drawing.Sheet.Workbook))
            return name;
        if (Words(drawing) is { Filed.Length: > 0 } words && name == $"{words.Filed} {Number(drawing)}")
            return $"{words.Told} {Number(drawing)}";
        return name.LastIndexOf(' ') is > 0 and var end && name[(end + 1)..] == OldNumber(drawing) && olds.FirstOrDefault(o => name.AsSpan(0, end).SequenceEqual(o.Filed)).Told is { } old ? $"{old} {OldNumber(drawing)}" : name;
    }

    /// <summary>Whether an object still has the name it got when it was made.</summary>
    public static bool IsAutomatic(SheetDrawing drawing) => Made(drawing) == drawing.Name;

    /// <summary>The name an object of its kind and number gets when it is made; null for kinds whose words are not known here.</summary>
    public static string? Made(SheetDrawing drawing)
    {
        if (IsGerman(drawing.Sheet.Workbook))
            return Words(drawing) is { Filed.Length: > 0 } words ? $"{words.Filed} {Number(drawing)}" : null;
        if (drawing.Kind == DrawingKind.Shape && !drawing.IsTextBox && ShapeKinds.Of(drawing.Preset) is { } kind)
            return $"{kind.English} {Number(drawing)}";
        return Words(drawing) is { Told.Length: > 0 } told ? $"{told.Told} {Number(drawing)}" : null;
    }

    /// <summary>
    /// The place of an object by a name a macro gives: the one it is told or the one that stands in the file, whatever their case; the first of several. In an opened file the word of old finds an object
    /// whose number is another than it had when it was made, too ("Rectangle 77" is "Rechteck 77", measured).
    /// </summary>
    /// <param name="drawings">The objects.</param>
    /// <param name="name">The name.</param>
    /// <param name="given">Whether a macro gave an object its name: it is found by nothing else then.</param>
    /// <returns>-1 where there is none.</returns>
    public static int Find(IReadOnlyList<SheetDrawing> drawings, string name, Func<SheetDrawing, bool> given)
    {
        for (var i = 0; i < drawings.Count; i++)
        {
            if (string.Equals(Told(drawings[i]), name, StringComparison.OrdinalIgnoreCase) || string.Equals(drawings[i].Name, name, StringComparison.OrdinalIgnoreCase))
                return i;
        }
        for (var i = 0; i < drawings.Count; i++)
        {
            var drawing = drawings[i];
            if (IsGerman(drawing.Sheet.Workbook) && Words(drawing) is { Filed.Length: > 0 } words && drawing.Name.StartsWith(words.Filed + " ", StringComparison.OrdinalIgnoreCase)
                && (string.Equals(words.Told + drawing.Name[words.Filed.Length..], name, StringComparison.OrdinalIgnoreCase)
                    // A line is found by the name lines had before they were connectors, too (measured).
                    || drawing.Kind == DrawingKind.Connector && string.Equals("Line" + drawing.Name[words.Filed.Length..], name, StringComparison.OrdinalIgnoreCase)) && !given(drawing))
                return i;
        }
        return -1;
    }
}
