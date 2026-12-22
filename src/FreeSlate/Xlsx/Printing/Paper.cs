namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The paper sizes a sheet names by number (pageSetup paperSize, ECMA-376 Part 1, 18.18.43, the numbers of Windows'
/// printers), in millimetres, portrait; and the page in pixels of the printer Excel lays a sheet out for.
/// </summary>
static class Paper
{
    /// <summary>Pixels per inch of the printer the pages are laid out for: Excel's own PDF lays them out at 600.</summary>
    public const int Dpi = 600;

    /// <summary>Points of a printer pixel.</summary>
    public const double Point = 72.0 / Dpi;

    const double Inch = 25.4;

    /// <summary>The number Excel gives the paper of a size in millimetres (to one of them), 0 for a size it has none for.</summary>
    public static int Number(double width, double height)
    {
        for (var number = 1; number <= 118 && width > 0 && height > 0; number++)
        {
            var (across, down) = Size(number);
            if (Math.Abs(across - width) <= 1 && Math.Abs(down - height) <= 1)
                return number == 10 || across == 210 && down == 297 ? 9 : number;
        }
        return 0;
    }

    /// <summary>A paper's width and height in millimetres, portrait; A4 for a number Excel does not know.</summary>
    public static (double Width, double Height) Size(int number) => number switch
    {
        1 or 2 or 18 => (8.5 * Inch, 11 * Inch),
        3 => (11 * Inch, 17 * Inch),
        4 => (17 * Inch, 11 * Inch),
        5 => (8.5 * Inch, 14 * Inch),
        6 => (5.5 * Inch, 8.5 * Inch),
        7 => (7.25 * Inch, 10.5 * Inch),
        8 => (297, 420),
        9 or 10 => (210, 297),
        11 => (148, 210),
        12 => (250, 353),
        13 => (176, 250),
        14 => (8.5 * Inch, 13 * Inch),
        15 => (215, 275),
        16 => (10 * Inch, 14 * Inch),
        17 => (11 * Inch, 17 * Inch),
        19 => (3.875 * Inch, 8.875 * Inch),
        20 => (4.125 * Inch, 9.5 * Inch),
        21 => (4.5 * Inch, 10.375 * Inch),
        22 => (4.75 * Inch, 11 * Inch),
        23 => (5 * Inch, 11.5 * Inch),
        24 => (17 * Inch, 22 * Inch),
        25 => (22 * Inch, 34 * Inch),
        26 => (34 * Inch, 44 * Inch),
        27 => (110, 220),
        28 => (162, 229),
        29 => (324, 458),
        30 => (229, 324),
        31 => (114, 162),
        32 => (114, 229),
        33 => (250, 353),
        34 => (176, 250),
        35 => (176, 125),
        36 => (110, 230),
        37 => (3.875 * Inch, 7.5 * Inch),
        38 => (3.625 * Inch, 6.5 * Inch),
        39 => (14.875 * Inch, 11 * Inch),
        40 => (8.5 * Inch, 12 * Inch),
        41 => (8.5 * Inch, 13 * Inch),
        42 => (250, 353),
        43 => (100, 148),
        44 => (9 * Inch, 11 * Inch),
        45 => (10 * Inch, 11 * Inch),
        46 => (15 * Inch, 11 * Inch),
        47 => (220, 220),
        50 => (9.275 * Inch, 12 * Inch),
        51 => (9.275 * Inch, 15 * Inch),
        52 => (11.69 * Inch, 18 * Inch),
        53 => (236, 322),
        54 => (8.275 * Inch, 11 * Inch),
        55 => (210, 297),
        56 => (9.275 * Inch, 12 * Inch),
        57 => (227, 356),
        58 => (305, 487),
        59 => (8.5 * Inch, 12.69 * Inch),
        60 => (210, 330),
        61 => (148, 210),
        62 => (182, 257),
        63 => (322, 445),
        64 => (174, 235),
        65 => (201, 276),
        66 => (420, 594),
        67 => (297, 420),
        68 => (322, 445),
        69 => (200, 148),
        70 => (105, 148),
        75 => (11 * Inch, 8.5 * Inch),
        76 => (420, 297),
        77 => (297, 210),
        78 => (210, 148),
        79 => (364, 257),
        80 => (257, 182),
        81 => (148, 100),
        82 => (148, 200),
        83 => (148, 105),
        88 => (128, 182),
        89 => (182, 128),
        90 => (12 * Inch, 11 * Inch),
        91 => (105, 235),
        92 => (235, 105),
        93 => (146, 215),
        94 or 95 => (97, 151),
        96 => (102, 165),
        97 => (102, 176),
        98 => (125, 176),
        99 => (110, 208),
        100 => (110, 220),
        101 => (120, 230),
        102 => (160, 230),
        103 => (120, 309),
        104 => (229, 324),
        105 => (324, 458),
        106 => (215, 146),
        107 or 108 => (151, 97),
        109 => (165, 102),
        110 => (176, 102),
        111 => (176, 125),
        112 => (208, 110),
        113 => (220, 110),
        114 => (230, 120),
        115 => (230, 160),
        116 => (309, 120),
        117 => (324, 229),
        118 => (458, 324),
        _ => (210, 297),
    };

    /// <summary>A length in millimetres in whole printer pixels.</summary>
    public static int Pixels(double millimetres) => (int)Math.Round(millimetres / Inch * Dpi, MidpointRounding.AwayFromZero);

    /// <summary>A length in inches (margins) in whole printer pixels.</summary>
    public static int InchPixels(double inches) => (int)Math.Round(inches * Dpi, MidpointRounding.AwayFromZero);

    /// <summary>The name of a paper size for the scene's @page.</summary>
    public static string Name(int number, bool landscape) => (number switch
    {
        1 or 2 or 18 => "letter",
        5 => "legal",
        8 or 67 => "a3",
        9 or 10 or 55 => "a4",
        11 or 61 => "a5",
        _ => "paper" + number,
    }) + (landscape ? "-landscape" : "");
}
