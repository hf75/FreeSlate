namespace FreeSlate.Xlsx.Drawings;

/// <summary>What Excel calls new objects, in the language of the workbook's user: "Picture 1", "Grafik 1".</summary>
static class ObjectNames
{
    static bool German(Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);

    public static string Picture(Culture culture) => German(culture) ? "Grafik" : "Picture";

    public static string Chart(Culture culture) => German(culture) ? "Diagramm" : "Chart";

    /// <summary>What a SmartArt diagram is called.</summary>
    public static string Diagram(Culture culture) => German(culture) ? "Diagramm" : "Diagram";

    public static string TextBox(Culture culture) => German(culture) ? "Textfeld" : "TextBox";

    public static string Connector(Culture culture) => German(culture) ? "Gerade Verbindung mit Pfeil" : "Straight Arrow Connector";

    public static string Ink(Culture culture) => German(culture) ? "Freihand" : "Ink";

    public static string Model(Culture culture) => German(culture) ? "3D-Modell" : "3D Model";

    public static string Group(Culture culture) => German(culture) ? "Gruppieren" : "Group";

    /// <summary>What a control is called: English in every Excel, unlike its text.</summary>
    public static string Control(ControlKind kind) => kind switch
    {
        ControlKind.CheckBox => "Check Box", ControlKind.OptionButton => "Option Button", ControlKind.GroupBox => "Group Box", ControlKind.ListBox => "List Box", ControlKind.DropDown => "Drop Down",
        ControlKind.ScrollBar => "Scroll Bar", ControlKind.EditBox => "Edit Box", _ => kind.ToString(),
    };

    public static bool HasText(ControlKind kind) => kind is ControlKind.Button or ControlKind.CheckBox or ControlKind.OptionButton or ControlKind.GroupBox or ControlKind.Label or ControlKind.EditBox or ControlKind.Dialog;

    /// <summary>The text of a new control before its number: "Button 1", "Schaltfläche 1".</summary>
    public static string ControlText(Culture culture, ControlKind kind) => !German(culture) ? Control(kind) : kind switch
    {
        ControlKind.Button => "Schaltfläche", ControlKind.CheckBox => "Kontrollkästchen", ControlKind.OptionButton => "Optionsfeld", ControlKind.GroupBox => "Gruppenfeld", ControlKind.Label => "Bezeichnung", _ => Control(kind),
    };

    public static string Shape(Culture culture, string preset) => German(culture)
        ? preset switch
        {
            "rect" => "Rechteck", "roundRect" => "Rechteck: abgerundete Ecken", "ellipse" => "Ellipse", "triangle" => "Gleichschenkliges Dreieck", "diamond" => "Raute", "rightArrow" => "Pfeil: nach rechts",
            "leftArrow" => "Pfeil: nach links", "upArrow" => "Pfeil: nach oben", "downArrow" => "Pfeil: nach unten", "star5" => "Stern: 5 Zacken", _ => "Form",
        }
        : preset switch
        {
            "rect" => "Rectangle", "roundRect" => "Rectangle: Rounded Corners", "ellipse" => "Oval", "triangle" => "Isosceles Triangle", "diamond" => "Diamond", "rightArrow" => "Arrow: Right",
            "leftArrow" => "Arrow: Left", "upArrow" => "Arrow: Up", "downArrow" => "Arrow: Down", "star5" => "Star: 5 Points", _ => "Shape",
        };
}
