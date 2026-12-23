using System.Globalization;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>
/// The kinds of shapes Excel makes, each with its number for macros (MsoAutoShapeType), the name files have for it, and what it is called: the names were asked of Excel for every number
/// (AddShape), the German ones read from what a German Excel saved.
/// </summary>
static class ShapeKinds
{
    /// <param name="Number">The number macros have for it.</param>
    /// <param name="Preset">Its name in files (ECMA-376 Part 1, 20.1.10.56).</param>
    /// <param name="Sites">At how many places lines can be tied to it.</param>
    /// <param name="Name">What macros call a new one, in every Excel that is not English, and what Excel called it until 2016.</param>
    /// <param name="German">What a German Excel calls a new one.</param>
    /// <param name="English">What an English Excel calls a new one (not measured: the Excel here is German).</param>
    public sealed record Kind(int Number, string Preset, int Sites, string Name, string German, string English);

    /// <summary>What macros number the shape without any of these forms (a line, a chart, a free form has numbers of its own).</summary>
    public const int Mixed = -2, NotPrimitive = 138;

    // Where a number has the form of an earlier one Excel tells the earlier (measured: 110 and 121 are 109, 117 and 118 are 113), and 137 is 106.
    const string Table = """
        1|rect|4|Rectangle|Rechteck|
        2|parallelogram|6|Parallelogram|Parallelogramm|
        3|trapezoid|4|Trapezoid|Trapezoid|
        4|diamond|4|Diamond|Raute|
        5|roundRect|4|Rounded Rectangle|Rechteck: abgerundete Ecken|Rectangle: Rounded Corners
        6|octagon|8|Octagon|Achteck|
        7|triangle|6|Isosceles Triangle|Gleichschenkliges Dreieck|
        8|rtTriangle|6|Right Triangle|Rechtwinkliges Dreieck|
        9|ellipse|8|Oval|Ellipse|
        10|hexagon|6|Hexagon|Sechseck|
        11|plus|4|Cross|Kreuz|
        12|pentagon|6|Regular Pentagon|Fünfeck|Pentagon
        13|can|5|Can|Zylinder|Cylinder
        14|cube|6|Cube|Würfel|
        15|bevel|8|Bevel|Rechteck: abgeschrägt|Rectangle: Beveled
        16|foldedCorner|4|Folded Corner|Rechteck: gefaltete Ecke|Rectangle: Folded Corner
        17|smileyFace|8|Smiley Face|Smiley|
        18|donut|8|Donut|Kreis: nicht ausgefüllt|Circle: Hollow
        19|noSmoking|8|"No" Symbol|Verbotsymbol|"Not Allowed" Symbol
        20|blockArc|3|Block Arc|Halbbogen|
        21|heart|2|Heart|Herz|
        22|lightningBolt|7|Lightning Bolt|Gewitterblitz|
        23|sun|4|Sun|Sonne|
        24|moon|4|Moon|Mond|
        25|arc|3|Arc|Bogen|
        26|bracketPair|4|Double Bracket|Runde Klammer links/rechts|
        27|bracePair|4|Double Brace|Geschweifte Klammer links/rechts|
        28|plaque|4|Plaque|Zierrahmen|
        29|leftBracket|3|Left Bracket|Eckige Klammer links|
        30|rightBracket|3|Right Bracket|Eckige Klammer rechts|
        31|leftBrace|3|Left Brace|Geschweifte Klammer links|
        32|rightBrace|3|Right Brace|Geschweifte Klammer rechts|
        33|rightArrow|4|Right Arrow|Pfeil: nach rechts|Arrow: Right
        34|leftArrow|4|Left Arrow|Pfeil: nach links|Arrow: Left
        35|upArrow|4|Up Arrow|Pfeil: nach oben|Arrow: Up
        36|downArrow|4|Down Arrow|Pfeil: nach unten|Arrow: Down
        37|leftRightArrow|8|Left-Right Arrow|Pfeil: nach links und rechts|Arrow: Left-Right
        38|upDownArrow|8|Up-Down Arrow|Pfeil: nach oben und unten|Arrow: Up-Down
        39|quadArrow|4|Quad Arrow|Pfeil: in vier Richtungen|Arrow: Quad
        40|leftRightUpArrow|4|Left-Right-Up Arrow|Pfeil: nach links, rechts und oben|Arrow: Left-Right-Up
        41|bentArrow|4|Bent Arrow|Pfeil: gebogen|Arrow: Bent
        42|uturnArrow|5|U-Turn Arrow|Pfeil: 180-Grad|Arrow: U-Turn
        43|leftUpArrow|8|Left-Up Arrow|Pfeil: nach links und oben|Arrow: Left-Up
        44|bentUpArrow|6|Bent-Up Arrow|Pfeil: nach oben gebogen|Arrow: Bent-Up
        45|curvedRightArrow|5|Curved Right Arrow|Pfeil: nach rechts gekrümmt|Arrow: Curved Right
        46|curvedLeftArrow|5|Curved Left Arrow|Pfeil: nach links gekrümmt|Arrow: Curved Left
        47|curvedUpArrow|5|Curved Up Arrow|Pfeil: nach oben gekrümmt|Arrow: Curved Up
        48|curvedDownArrow|5|Curved Down Arrow|Pfeil: nach unten gekrümmt|Arrow: Curved Down
        49|stripedRightArrow|4|Striped Right Arrow|Pfeil: gestreift nach rechts|Arrow: Striped Right
        50|notchedRightArrow|4|Notched Right Arrow|Pfeil: eingekerbt nach rechts|Arrow: Notched Right
        51|homePlate|4|Pentagon|Pfeil: Fünfeck|Arrow: Pentagon
        52|chevron|4|Chevron|Pfeil: Chevron|Arrow: Chevron
        53|rightArrowCallout|4|Right Arrow Callout|Legende: mit Pfeil nach rechts|Callout: Right Arrow
        54|leftArrowCallout|4|Left Arrow Callout|Legende: mit Pfeil nach links|Callout: Left Arrow
        55|upArrowCallout|4|Up Arrow Callout|Legende: mit Pfeil nach oben|Callout: Up Arrow
        56|downArrowCallout|4|Down Arrow Callout|Legende: mit Pfeil nach unten|Callout: Down Arrow
        57|leftRightArrowCallout|4|Left-Right Arrow Callout|Legende: mit Pfeil nach links und rechts|Callout: Left-Right Arrow
        58|upDownArrowCallout|4|Up-Down Arrow Callout|Legende: mit Pfeil nach oben und unten|Callout: Up-Down Arrow
        59|quadArrowCallout|4|Quad Arrow Callout|Legende: mit Pfeil in vier Richtungen|Callout: Quad Arrow
        60|circularArrow|4|Circular Arrow|Pfeil: gebogen|Arrow: Circular
        61|flowChartProcess|4|Flowchart: Process|Flussdiagramm: Prozess|
        62|flowChartAlternateProcess|4|Flowchart: Alternate Process|Flussdiagramm: Alternativer Prozess|
        63|flowChartDecision|4|Flowchart: Decision|Flussdiagramm: Verzweigung|
        64|flowChartInputOutput|6|Flowchart: Data|Flussdiagramm: Daten|
        65|flowChartPredefinedProcess|4|Flowchart: Predefined Process|Flussdiagramm: Vordefinierter Prozess|
        66|flowChartInternalStorage|4|Flowchart: Internal Storage|Flussdiagramm: Zentralspeicher|
        67|flowChartDocument|4|Flowchart: Document|Flussdiagramm: Dokument|
        68|flowChartMultidocument|4|Flowchart: Multidocument|Flussdiagramm: Mehrere Dokumente|
        69|flowChartTerminator|4|Flowchart: Terminator|Flussdiagramm: Grenzstelle|
        70|flowChartPreparation|4|Flowchart: Preparation|Flussdiagramm: Vorbereitung|
        71|flowChartManualInput|4|Flowchart: Manual Input|Flussdiagramm: Manuelle Eingabe|
        72|flowChartManualOperation|4|Flowchart: Manual Operation|Flussdiagramm: Manuelle Verarbeitung|
        73|flowChartConnector|8|Flowchart: Connector|Flussdiagramm: Verbinder|
        74|flowChartOffpageConnector|4|Flowchart: Off-page Connector|Flussdiagramm: Verbinder zu einer anderen Seite|
        75|flowChartPunchedCard|4|Flowchart: Card|Flussdiagramm: Karte|
        76|flowChartPunchedTape|4|Flowchart: Punched Tape|Flussdiagramm: Lochstreifen|
        77|flowChartSummingJunction|8|Flowchart: Summing Junction|Flussdiagramm: Zusammenführung|
        78|flowChartOr|8|Flowchart: Or|Flussdiagramm: Oder|
        79|flowChartCollate|3|Flowchart: Collate|Flussdiagramm: Zusammenstellen|
        80|flowChartSort|4|Flowchart: Sort|Flussdiagramm: Sortieren|
        81|flowChartExtract|4|Flowchart: Extract|Flussdiagramm: Auszug|
        82|flowChartMerge|4|Flowchart: Merge|Flussdiagramm: Zusammenführen|
        83|flowChartOnlineStorage|4|Flowchart: Stored Data|Flussdiagramm: Gespeicherte Daten|
        84|flowChartDelay|4|Flowchart: Delay|Flussdiagramm: Verzögerung|
        85|flowChartMagneticTape|4|Flowchart: Sequential Access Storage|Flussdiagramm: Datenträger mit sequenziellem Zugriff|
        86|flowChartMagneticDisk|5|Flowchart: Magnetic Disk|Flussdiagramm: Magnetplattenspeicher|
        87|flowChartMagneticDrum|5|Flowchart: Direct Access Storage|Flussdiagramm: Datenträger mit direktem Zugriff|
        88|flowChartDisplay|4|Flowchart: Display|Flussdiagramm: Anzeige|
        89|irregularSeal1|4|Explosion 1|Explosion: 8 Zacken|Explosion: 8 Points
        90|irregularSeal2|4|Explosion 2|Explosion: 14 Zacken|Explosion: 14 Points
        91|star4|4|4-Point Star|Stern: 4 Zacken|Star: 4 Points
        92|star5|5|5-Point Star|Stern: 5 Zacken|Star: 5 Points
        93|star8|8|8-Point Star|Stern: 8 Zacken|Star: 8 Points
        94|star16|16|16-Point Star|Stern: 16 Zacken|Star: 16 Points
        95|star24|4|24-Point Star|Stern: 24 Zacken|Star: 24 Points
        96|star32|4|32-Point Star|Stern: 32 Zacken|Star: 32 Points
        97|ribbon2|4|Up Ribbon|Band: nach oben gekippt|Ribbon: Tilted Up
        98|ribbon|4|Down Ribbon|Band: nach unten gekippt|Ribbon: Tilted Down
        99|ellipseRibbon2|4|Curved Up Ribbon|Band: nach oben gekrümmt und gekippt|Ribbon: Curved and Tilted Up
        100|ellipseRibbon|4|Curved Down Ribbon|Band: nach unten gekrümmt und gekippt|Ribbon: Curved and Tilted Down
        101|verticalScroll|4|Vertical Scroll|Scrollen: vertikal|Scroll: Vertical
        102|horizontalScroll|4|Horizontal Scroll|Scrollen: horizontal|Scroll: Horizontal
        103|wave|4|Wave|Welle|
        104|doubleWave|4|Double Wave|Doppelte Welle|
        105|wedgeRectCallout|5|Rectangular Callout|Sprechblase: rechteckig|Speech Bubble: Rectangle
        106|wedgeRoundRectCallout|5|Rounded Rectangular Callout|Sprechblase: rechteckig mit abgerundeten Ecken|Speech Bubble: Rectangle with Corners Rounded
        107|wedgeEllipseCallout|9|Oval Callout|Sprechblase: oval|Speech Bubble: Oval
        108|cloudCallout|5|Cloud Callout|Denkblase: wolkenförmig|Thought Bubble: Cloud
        109|borderCallout1|4|Line Callout 1|Legende: Linie|Callout: Line
        110|borderCallout1|4|Line Callout 1|Legende: Linie|Callout: Line
        111|borderCallout2|4|Line Callout 2|Legende: mit gebogener Linie|Callout: Bent Line
        112|borderCallout3|4|Line Callout 3|Legende: mit gebogener Doppellinie|Callout: Double Bent Line
        113|callout1|4|Line Callout 1 (No Border)|Legende: mit Linie ohne Rahmen|Callout: Line with No Border
        114|accentCallout1|4|Line Callout 1 (Accent Bar)|Legende: mit Linie mit Akzentuierungsbalken|Callout: Line with Accent Bar
        115|accentCallout2|4|Line Callout 2 (Accent Bar)|Legende: mit gebogener Linie mit Akzentuierungsbalken|Callout: Bent Line with Accent Bar
        116|accentCallout3|4|Line Callout 3 (Accent Bar)|Legende: mit gebogener Doppellinie mit Akzentuierungsbalken|Callout: Double Bent Line with Accent Bar
        117|callout1|4|Line Callout 1 (No Border)|Legende: mit Linie ohne Rahmen|Callout: Line with No Border
        118|callout1|4|Line Callout 1 (No Border)|Legende: mit Linie ohne Rahmen|Callout: Line with No Border
        119|callout2|4|Line Callout 2 (No Border)|Legende: mit gebogener Linie ohne Rahmen|Callout: Bent Line with No Border
        120|callout3|4|Line Callout 3 (No Border)|Legende: mit gebogener Doppellinie ohne Rahmen|Callout: Double Bent Line with No Border
        121|borderCallout1|4|Line Callout 1|Legende: Linie|Callout: Line
        122|accentBorderCallout1|4|Line Callout 1 (Border and Accent Bar)|Legende: mit Linie mit Rahmen und Akzentuierungsbalken|Callout: Line with Border and Accent Bar
        123|accentBorderCallout2|4|Line Callout 2 (Border and Accent Bar)|Legende: mit gebogener Linie mit Rahmen und Akzentuierungsbalken|Callout: Bent Line with Border and Accent Bar
        124|accentBorderCallout3|4|Line Callout 3 (Border and Accent Bar)|Legende: mit gebogener Doppellinie mit Rahmen und Akzentuierungsbalken|Callout: Double Bent Line with Border and Accent Bar
        125|actionButtonBlank|4|Action Button: Custom|Interaktive Schaltfläche: Leer|Action Button: Blank
        126|actionButtonHome|4|Action Button: Home|Interaktive Schaltfläche: Zur Startseite wechseln|Action Button: Go Home
        127|actionButtonHelp|4|Action Button: Help|Interaktive Schaltfläche: Hilfe|Action Button: Help
        128|actionButtonInformation|4|Action Button: Information|Interaktive Schaltfläche: Informationen abrufen|Action Button: Get Information
        129|actionButtonBackPrevious|4|Action Button: Back or Previous|Interaktive Schaltfläche: Zurück oder Vorherige(r)|Action Button: Go Back or Previous
        130|actionButtonForwardNext|4|Action Button: Forward or Next|Interaktive Schaltfläche: Nächste(r) oder Weiter|Action Button: Go Forward or Next
        131|actionButtonBeginning|4|Action Button: Beginning|Interaktive Schaltfläche: Zum Anfang wechseln|Action Button: Go to Beginning
        132|actionButtonEnd|4|Action Button: End|Interaktive Schaltfläche: Zum Ende wechseln|Action Button: Go to End
        133|actionButtonReturn|4|Action Button: Return|Interaktive Schaltfläche: Zurückkehren|Action Button: Return
        134|actionButtonDocument|4|Action Button: Document|Interaktive Schaltfläche: Dokument|Action Button: Document
        135|actionButtonSound|4|Action Button: Sound|Interaktive Schaltfläche: Sound|Action Button: Sound
        136|actionButtonMovie|4|Action Button: Movie|Interaktive Schaltfläche: Video|Action Button: Video
        137|wedgeRoundRectCallout|5|Rounded Rectangular Callout|Sprechblase: rechteckig mit abgerundeten Ecken|Speech Bubble: Rectangle with Corners Rounded
        139|flowChartOfflineStorage|4||Form|
        140|leftRightRibbon|6|Shape|Form|
        141|diagStripe|4|Diagonal Stripe|Diagonaler Streifen|
        142|pie|4|Pie|Teilkreis|Partial Circle
        143|nonIsoscelesTrapezoid|4|Shape|Form|
        144|decagon|10|Decagon|Zehneck|
        145|heptagon|7|Heptagon|Siebeneck|
        146|dodecagon|12|Dodecagon|Zwölfeck|
        147|star6|6|6-Point Star|Stern: 6 Zacken|Star: 6 Points
        148|star7|7|7-Point Star|Stern: 7 Zacken|Star: 7 Points
        149|star10|10|10-Point Star|Stern: 10 Zacken|Star: 10 Points
        150|star12|12|12-Point Star|Stern: 12 Zacken|Star: 12 Points
        151|round1Rect|4|Round Single Corner Rectangle|Rechteck: eine Ecke abgerundet|Rectangle: Single Corner Rounded
        152|round2SameRect|4|Round Same Side Corner Rectangle|Rechteck: obere Ecken abgerundet|Rectangle: Top Corners Rounded
        153|round2DiagRect|4|Round Diagonal Corner Rectangle|Rechteck: diagonal liegende Ecken abgerundet|Rectangle: Diagonal Corners Rounded
        154|snipRoundRect|4|Snip and Round Single Corner Rectangle|Rechteck: obere Ecken, eine abgerundet, eine abgeschnitten|Rectangle: Top Corners, One Rounded, One Snipped
        155|snip1Rect|4|Snip Single Corner Rectangle|Rechteck: eine Ecke abgeschnitten|Rectangle: Single Corner Snipped
        156|snip2SameRect|4|Snip Same Side Corner Rectangle|Rechteck: obere Ecken abgeschnitten|Rectangle: Top Corners Snipped
        157|snip2DiagRect|4|Snip Diagonal Corner Rectangle|Rechteck: diagonal liegende Ecken abgeschnitten|Rectangle: Diagonal Corners Snipped
        158|frame|4|Frame|Rahmen|
        159|halfFrame|4|Half Frame|Halber Rahmen|
        160|teardrop|8|Teardrop|Träne|
        161|chord|3|Chord|Sehne|
        162|corner|4|L-Shape|L-Form|
        163|mathPlus|4|Plus|Additionszeichen|Plus Sign
        164|mathMinus|4|Minus|Minuszeichen|Minus Sign
        165|mathMultiply|4|Multiply|Multiplikationszeichen|Multiplication Sign
        166|mathDivide|4|Division|Divisionszeichen|Division Sign
        167|mathEqual|6|Equal|Gleich|Equals
        168|mathNotEqual|6|Not Equal|Ungleich|Not Equal
        169|cornerTabs|12||Form|
        170|squareTabs|16||Form|
        171|plaqueTabs|12||Form|
        172|gear6|6|Shape|Form|
        173|gear9|9|Shape|Form|
        174|funnel|0|Shape|Form|
        175|pieWedge|2|Pie|Teilkreis|
        176|leftCircularArrow|4|Shape|Form|
        177|leftRightCircularArrow|6|Shape|Form|
        178|swooshArrow|4|Shape|Form|
        179|cloud|4|Cloud|Wolke|
        180|chartX|0||Form|
        181|chartStar|0||Form|
        182|chartPlus|0||Form|
        183|lineInv|2|Straight Connector|Gerader Verbinder|
        """;

    static readonly Lazy<Kind[]> All = new(() => [.. Table.Split('\n').Select(line => line.Trim().Split('|')).Select(p =>
        new Kind(int.Parse(p[0], CultureInfo.InvariantCulture), p[1], int.Parse(p[2], CultureInfo.InvariantCulture), p[3], p[4], p[5].Length > 0 ? p[5] : p[3].Length > 0 ? p[3] : "Shape"))]);

    static readonly Lazy<Dictionary<int, Kind>> ByNumber = new(() => All.Value.ToDictionary(k => k.Number));

    static readonly Lazy<Dictionary<string, Kind>> ByPreset = new(() => All.Value.GroupBy(k => k.Preset, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal));

    /// <summary>The kind with a number; null for a number that makes no shape.</summary>
    public static Kind? Of(int number) => ByNumber.Value.GetValueOrDefault(number);

    /// <summary>The kind with a name of files; null for one macros do not number.</summary>
    public static Kind? Of(string? preset) => preset == null ? null : ByPreset.Value.GetValueOrDefault(preset);
}
