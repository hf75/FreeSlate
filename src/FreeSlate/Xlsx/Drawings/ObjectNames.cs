namespace FreeSlate.Xlsx.Drawings;

/// <summary>What Excel calls new objects, in the language of the workbook's user: "Picture 1", "Grafik 1".</summary>
static class ObjectNames
{
    static bool German(Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);

    public static string Picture(Culture culture) => German(culture) ? "Grafik" : "Picture";

    public static string Chart(Culture culture) => German(culture) ? "Diagramm" : "Chart";

    public static string TextBox(Culture culture) => German(culture) ? "Textfeld" : "TextBox";

    public static string Connector(Culture culture) => German(culture) ? "Gerade Verbindung mit Pfeil" : "Straight Arrow Connector";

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
