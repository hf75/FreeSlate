using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// Workbooks the engine makes to see what Excel writes saving them as CSV: numbers in many formats, dates and times,
/// logical and error values, texts with separators, quotes and line breaks, rows of different lengths. Excel is
/// given each as the engine saves it (XlsxCheck csvtruth) and the engine writes it again (XlsxCheck csv).
/// </summary>
public static class CsvBooks
{
    public static IReadOnlyList<(string Name, Func<Workbook> Make)> All { get; } =
    [
        ("formats", Formats),
        ("rows", Rows),
        ("empty", () => Workbook.Create()),
        ("texts", Texts),
        ("offset", Offset),
        ("accounting", Accounting),
        ("codepage", CodePage),
    ];

    /// <summary>Characters Windows-1252 has no place for: whether Excel writes a question mark or a look-alike.</summary>
    static Workbook CodePage()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        string[] texts =
        [
            "\u0101", "\u0141", "\u0151", "\u2010", "\u2014", "\u2264", "\u221E", "\u00BD", "\u2122", "\u0080", "\u0081", "\u009D",
            "\u00A0", "\u03A9", "\u0416", "\U0001F600", "\u2212", "\u02BC", "\uFF21", "\u00C5\u030A", "\u1E9E", "\u0192", "\u0131", "\u2002",
        ];
        for (var i = 0; i < texts.Length; i++)
            sheet.SetValue(i, 0, texts[i]);
        return book;
    }

    /// <summary>Values away from the corner and a cell with a format only: which rows and columns Excel writes.</summary>
    static Workbook Offset()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet.SetValue(2, 2, "c3");
        sheet.SetValue(3, 3, 4);
        sheet.SetNumberFormat(7, 5, "0.00");
        return book;
    }

    /// <summary>Formats with fills, padding and sections for zero and text.</summary>
    static Workbook Accounting()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        string[] formats =
        [
            "_-* #,##0.00 [$€-407]_-;-* #,##0.00 [$€-407]_-;_-* \"-\"?? [$€-407]_-;_-@_-",
            "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)",
            "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
            "**0", "0*x", "@*-", "\"[\"@\"]\"", "0.00;;;\"text: \"@", "[<10]\"small\";[>100]\"big\";0", "#,##0,\"K\"",
        ];
        double[] values = [1234.5, -1234.5, 0, 5];
        for (var c = 0; c < formats.Length; c++)
        {
            for (var r = 0; r < values.Length; r++)
            {
                sheet.SetValue(r, c, values[r]);
                sheet.SetNumberFormat(r, c, formats[c]);
            }
            sheet.SetValue(values.Length, c, "t");
            sheet.SetNumberFormat(values.Length, c, formats[c]);
        }
        return book;
    }

    static Workbook Formats()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        void Put(string cell, CellValue value, string? format = null)
        {
            var place = CellRef.Parse(cell);
            sheet.SetValue(place.Row, place.Column, value);
            if (format != null)
                sheet.SetNumberFormat(place.Row, place.Column, format);
        }
        // Numbers of the general format.
        Put("A1", 5);
        Put("B1", -5.5);
        sheet.SetFormula("C1", "0.1+0.2");
        sheet.SetFormula("D1", "1/3");
        Put("E1", 123456789012);
        Put("F1", 1234567890123456789);
        Put("G1", 1E-10);
        Put("H1", 1E21);
        Put("I1", 12345678901);
        Put("J1", 0.000123456789);
        Put("K1", 99999999999);
        Put("L1", 0.1);
        Put("M1", 1234.5678);
        Put("N1", -0.000001);
        Put("O1", 0);
        // Percentages, money, separators of thousands, fractions, exponents, a format with a comma and a semicolon of its own.
        Put("A2", 0.05, "0%");
        Put("B2", 0.0512, "0.00%");
        Put("C2", 1234.5, "\"$\"#,##0.00");
        Put("D2", -1234.5, "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)");
        Put("E2", 1234567.891, "#,##0");
        Put("F2", 1234.5, "#,##0.00");
        Put("G2", 0.5, "# ?/?");
        Put("H2", 1.5, "# ??/??");
        Put("I2", 12345.678, "0.00E+00");
        Put("J2", 5, "0\" items, more\"");
        Put("K2", 5, "0\";\"0");
        Put("L2", -5, "0;\"minus \"0");
        Put("M2", 1234.5, "#,##0.00 [$€-407]");
        Put("N2", 1234.5, "[$-407]#,##0.00");
        Put("O2", 0.5, "0.0");
        // Dates and times.
        Put("A3", 46143, "m/d/yyyy");
        Put("B3", 46143, "dd.mm.yyyy");
        Put("C3", 46143, "mmmm yyyy");
        Put("D3", 46143.5208, "yyyy-mm-dd hh:mm:ss");
        Put("E3", 0.52, "h:mm");
        Put("F3", 1.75, "[h]:mm:ss");
        Put("G3", 46143.5, "m/d/yyyy h:mm");
        Put("H3", 46143, "d-mmm-yy");
        Put("I3", 46143, "mmm-yy");
        Put("J3", 0.52, "h:mm AM/PM");
        Put("K3", 46143, "dddd, mmmm d, yyyy");
        Put("L3", 46143, "[$-407]dddd, d. mmmm yyyy");
        Put("M3", 0.5208, "mm:ss.0");
        Put("N3", 46143, "yyyy");
        Put("O3", 46143, "d.m.");
        // Logical and error values, formulas.
        Put("A4", true);
        Put("B4", false);
        Put("C4", CellError.NotAvailable);
        sheet.SetFormula("D4", "1/0");
        sheet.SetFormula("E4", "\"a\"&\"b\"");
        sheet.SetFormula("F4", "1=1");
        sheet.SetFormula("G4", "A1*2");
        Put("H4", CellError.Value);
        sheet.SetFormula("I4", "SUM(A1:B1)");
        sheet.SetFormula("J4", "\"\"");
        // Big and small numbers.
        Put("A5", 1E15);
        Put("B5", 123456789012345678);
        Put("C5", 1.5E-300);
        Put("D5", 9.99999999999E+307);
        Put("E5", 0.1 + 0.2);
        Put("F5", 2.0 / 3);
        Put("G5", 1E11);
        Put("H5", 1E10);
        Put("I5", 123456.7890123);
        Put("J5", -1E-5);
        book.Calculate();
        return book;
    }

    /// <summary>Rows of different lengths: where Excel writes the separators of the empty cells at a row's end.</summary>
    static Workbook Rows()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet.SetValue(0, 0, "a");
        sheet.SetValue(0, 3, "d");
        sheet.SetValue(1, 0, "b");
        sheet.SetValue(2, 1, "c");
        for (var row = 4; row < 40; row++)
        {
            if (row % 3 != 0)
                sheet.SetValue(row, 0, row + 1);
        }
        sheet.SetValue(25, 4, "e");
        sheet.SetValue(39, 2, "z");
        return book;
    }

    /// <summary>Texts with what a CSV file has to quote: separators, quotes, line breaks, blanks, and characters outside Windows-1252.</summary>
    static Workbook Texts()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        string[] texts =
        [
            "plain", "a,b", "a;b", "say \"hi\"", "line\nbreak", "  spaced  ", " lead", "trail ", "=not a formula", "'quoted",
            "€ und 日本", "tab\there", "\"", "\"\"", ",", ";", "x\r\ny", "007", "1,5", "1.5", "5%", "1/2", "TRUE", "#N/A",
            "-5", "+5", "@x", "Grüße", "a\u00a0b", "é",
        ];
        for (var i = 0; i < texts.Length; i++)
            sheet.SetValue(i / 5, i % 5, texts[i]);
        sheet.SetValue(6, 0, "");
        sheet.SetValue(6, 2, "after an empty text");
        return book;
    }
}
