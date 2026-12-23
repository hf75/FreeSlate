using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// The source data of the pivot tables of our own (tests/corpus/xlsx/questions/pivot/*.txt): workbooks the engine
/// makes, each with its data on a sheet "Data" from A1 on, the headers in the first row. The values come from a
/// generator of our own with a fixed seed, so that Excel and the engine are given the same cells every time.
/// </summary>
public static class PivotData
{
    public static IReadOnlyDictionary<string, Func<Workbook>> All { get; } = new Dictionary<string, Func<Workbook>>(StringComparer.Ordinal)
    {
        ["sales"] = Sales,
        ["blanks"] = Blanks,
        ["case"] = Cases,
        ["numbers"] = Numbers,
        ["dates"] = Dates,
        ["many"] = Many,
        ["types"] = Types,
        ["small"] = Small,
        ["words"] = Words,
        ["headers"] = Headers,
        ["times"] = Times,
        ["cube"] = Cube,
        ["gaps"] = Gaps,
        ["quarters"] = Quarters,
        ["calendar"] = Calendar,
        ["forms"] = Forms,
        ["places"] = Places,
    };

    /// <summary>A generator of numbers that gives the same series on every machine.</summary>
    sealed class Series(uint seed)
    {
        uint state = seed;

        public int Next(int below)
        {
            state = state * 1664525 + 1013904223;
            return (int)((state >> 8) % (uint)below);
        }
    }

    static (Workbook Book, Worksheet Data) Book(params string[] headers)
    {
        var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        for (var c = 0; c < headers.Length; c++)
            sheet.SetValue(0, c, headers[c]);
        return (book, sheet);
    }

    static readonly string[] Regions = ["East", "West", "North", "South"];
    static readonly string[] Products = ["Apples", "Bananas", "Cherries", "Dates", "Elderberries"];
    static readonly string[] Reps = ["Ann", "Bob", "Cid", "Dee", "Eve", "Flo"];

    /// <summary>Sales: region, product, rep, date, amount with cents, units; 60 rows over two years.</summary>
    static Workbook Sales()
    {
        var (book, sheet) = Book("Region", "Product", "Rep", "Date", "Amount", "Units");
        var random = new Series(7);
        var start = new DateTime(2023, 1, 1);
        for (var r = 1; r <= 60; r++)
        {
            sheet.SetValue(r, 0, Regions[random.Next(Regions.Length)]);
            sheet.SetValue(r, 1, Products[random.Next(Products.Length)]);
            sheet.SetValue(r, 2, Reps[random.Next(Reps.Length)]);
            sheet.SetValue(r, 3, Serial(start.AddDays(random.Next(730))));
            sheet.SetNumberFormat(r, 3, "yyyy-mm-dd");
            sheet.SetValue(r, 4, (random.Next(100000) + 100) / 100.0);
            sheet.SetValue(r, 5, random.Next(50) + 1);
        }
        return book;
    }

    /// <summary>Four fields of few items, each item with every other, and two numbers: 24 rows, to see which cells a part of a table takes.</summary>
    static Workbook Cube()
    {
        var (book, sheet) = Book("A", "B", "C", "D", "N", "M");
        for (var r = 0; r < 24; r++)
        {
            sheet.SetValue(r + 1, 0, new[] { "Ax", "Ay", "Az" }[r / 8]);
            sheet.SetValue(r + 1, 1, new[] { "Bx", "By" }[r / 4 % 2]);
            sheet.SetValue(r + 1, 2, new[] { "Cx", "Cy" }[r / 2 % 2]);
            sheet.SetValue(r + 1, 3, new[] { "Dx", "Dy" }[r % 2]);
            sheet.SetValue(r + 1, 4, r + 1);
            sheet.SetValue(r + 1, 5, 100 - r);
        }
        return book;
    }

    /// <summary>The same where some combinations have no records: Ax has nothing of By, Ay nothing of Cx.</summary>
    static Workbook Gaps()
    {
        var book = Cube();
        var sheet = book.Sheets[0];
        for (var r = 1; r <= 24; r++)
        {
            if (r <= 8)
                sheet.SetValue(r, 1, "Bx");
            else if (r <= 16)
                sheet.SetValue(r, 2, "Cy");
        }
        return book;
    }

    /// <summary>
    /// Three sheets of cross tables to be consolidated: items in several orders and in letters of either case, one twice,
    /// a label left out, and among the values of the third blank ones, a text, a logical value, an error and dates.
    /// </summary>
    static Workbook Quarters()
    {
        var book = Workbook.Create("North");
        void Fill(Worksheet sheet, object?[][] rows)
        {
            for (var r = 0; r < rows.Length; r++)
            {
                for (var c = 0; c < rows[r].Length; c++)
                {
                    if (rows[r][c] is string text)
                        sheet.SetValue(r, c, text);
                    else if (rows[r][c] is double number)
                        sheet.SetValue(r, c, number);
                    else if (rows[r][c] is bool logical)
                        sheet.SetValue(r, c, logical);
                    else if (rows[r][c] is CellError error)
                        sheet.SetValue(r, c, error);
                    else if (rows[r][c] is DateTime date)
                    {
                        sheet.SetValue(r, c, Serial(date));
                        sheet.SetNumberFormat(r, c, "yyyy-mm-dd");
                    }
                }
            }
        }
        Fill(book.Sheets[0], [["Goods", "Jan", "Feb", "Mar"], ["Pens", 1d, 2d, 3d], ["Ink", 4d, 5d, 6d], ["Paper", 7d, null, 9d]]);
        var south = book.AddSheet(after: book.Sheets[^1]);
        south.Name = "South";
        Fill(south, [["Goods", "Feb", "Jan", "Apr", "Mar"], ["Ink", 10d, 11d, 12d, 13d], ["Cards", 14d, 15d, 16d, 17d], ["pens", 18d, 19d, 20d, 21d], ["Ink", 22d, 23d, 24d, 25d]]);
        var west = book.AddSheet(after: book.Sheets[^1]);
        west.Name = "West";
        Fill(west, [[null, "Jan", 2024d, new DateTime(2024, 5, 1)], ["Pens", "none", true, CellError.NotAvailable], [5d, 2.5, new DateTime(2023, 3, 15), 0d], [null, 1d, 2d, 3d], ["Pens", 8d, null, 9d], [true, 4d, 4d, 4d]]);
        return book;
    }

    /// <summary>
    /// Columns of dates, times and numbers under formats that say the same or something else of them: days, moments under a
    /// format of days (those of kind b are whole days), days under one of moments, days with blank ones among them, prices,
    /// parts, times, dates among numbers, and dates under two formats.
    /// </summary>
    static Workbook Forms()
    {
        var (book, sheet) = Book("Kind", "Day", "Moment", "Whole", "Gap", "Price", "Part", "Time", "Mixed", "Both", "N");
        for (var r = 1; r <= 8; r++)
        {
            var day = Serial(new DateTime(2024, 2, 27).AddDays(r));
            sheet.SetValue(r, 0, r % 2 == 0 ? "b" : "a");
            void Put(int column, CellValue value, string format)
            {
                sheet.SetValue(r, column, value);
                sheet.SetNumberFormat(r, column, format);
            }
            Put(1, day, "dd.mm.yyyy");
            Put(2, day + (r % 2 == 0 ? 0 : r / 8.0), "dd.mm.yyyy");
            Put(3, day, "yyyy-mm-dd hh:mm");
            if (r != 3)
                Put(4, day, "dd.mm.yyyy");
            Put(5, r * 1000.25, "#,##0.00");
            Put(6, r / 16.0, "0.0%");
            Put(7, r / 24.0, "hh:mm");
            Put(8, r < 4 ? r : day + (r == 5 ? 0.25 : 0), r < 4 ? "0" : "dd.mm.yyyy");
            Put(9, day, r < 5 ? "dd.mm.yyyy" : "yyyy-mm-dd");
            sheet.SetValue(r, 10, r);
        }
        return book;
    }

    /// <summary>
    /// Names of places no sheet can have, the name of a sheet there is, one twice but for its letters' case, a blank one and
    /// a number; notes longer than a column is wide, and numbers of thirteen digits. No dates.
    /// </summary>
    static Workbook Places()
    {
        var (book, sheet) = Book("Place", "Note", "Big", "N");
        object?[] places = ["a/b", "P", "A place with a name that is longer than one of a sheet", "[b]:c*", "'q'", "History", null, 5d, "a?b", "Data", "Verlauf"];
        for (var r = 0; r < places.Length; r++)
        {
            if (places[r] is string text)
                sheet.SetValue(r + 1, 0, text);
            else if (places[r] is double number)
                sheet.SetValue(r + 1, 0, number);
            sheet.SetValue(r + 1, 1, r % 4 == 1 ? "a note that takes far more than a column has" : "short");
            sheet.SetValue(r + 1, 2, r % 4 == 2 ? 1234567890123d + r : r);
            sheet.SetValue(r + 1, 3, r + 1);
        }
        return book;
    }

    /// <summary>Months and days of the week by their names, long and short, in no order: what lists of Excel sort.</summary>
    static Workbook Calendar()
    {
        var (book, sheet) = Book("Month", "Day", "Word", "N");
        string[] months = ["Mrz", "Jan", "Dez", "Feb", "Okt", "Mai"], days = ["Fr", "Mo", "So", "Di"], words = ["Zeta", "Mo", "Alpha"];
        for (var r = 0; r < 24; r++)
        {
            sheet.SetValue(r + 1, 0, months[r % months.Length]);
            sheet.SetValue(r + 1, 1, days[r * 5 / 3 % days.Length]);
            sheet.SetValue(r + 1, 2, words[r % words.Length]);
            sheet.SetValue(r + 1, 3, r + 1);
        }
        return book;
    }

    /// <summary>A few rows to see the simplest tables whole.</summary>
    static Workbook Small()
    {
        var (book, sheet) = Book("Region", "Product", "Amount");
        (string, string, double)[] rows =
        [
            ("East", "Apples", 10), ("West", "Apples", 20), ("East", "Bananas", 30), ("North", "Cherries", 40),
            ("West", "Bananas", 5), ("East", "Apples", 7.5),
        ];
        for (var r = 0; r < rows.Length; r++)
        {
            sheet.SetValue(r + 1, 0, rows[r].Item1);
            sheet.SetValue(r + 1, 1, rows[r].Item2);
            sheet.SetValue(r + 1, 2, rows[r].Item3);
        }
        return book;
    }

    /// <summary>Blank cells among the labels and values, error values, a text among numbers, logical values.</summary>
    static Workbook Blanks()
    {
        var (book, sheet) = Book("Region", "Product", "Flag", "Amount", "Units");
        var random = new Series(11);
        for (var r = 1; r <= 40; r++)
        {
            var pick = random.Next(10);
            if (pick != 0)
                sheet.SetValue(r, 0, Regions[random.Next(3)]);
            if (random.Next(8) != 0)
                sheet.SetValue(r, 1, Products[random.Next(3)]);
            if (random.Next(5) != 0)
                sheet.SetValue(r, 2, random.Next(2) == 0);
            var amount = random.Next(12);
            if (amount == 0)
                sheet.SetValue(r, 3, CellError.NotAvailable);
            else if (amount == 1)
                sheet.SetValue(r, 3, "n/a");
            else if (amount != 2)
                sheet.SetValue(r, 3, random.Next(1000) - 200);
            if (random.Next(6) == 0)
                sheet.SetValue(r, 4, CellError.DivisionByZero);
            else
                sheet.SetValue(r, 4, random.Next(20));
        }
        return book;
    }

    /// <summary>Texts that differ in the case of their letters only, with accents and trailing spaces.</summary>
    static Workbook Cases()
    {
        var (book, sheet) = Book("Name", "Kind", "Amount");
        string[] names = ["apple", "Apple", "APPLE", "Äpfel", "äpfel", "apple ", "Banana", "banana", "ß", "SS", "ss", "Zebra", "zebra", "10", "9", "a10", "a9", "-", "_x"];
        string[] kinds = ["one", "One", "ONE", "two"];
        var random = new Series(3);
        for (var r = 1; r <= 50; r++)
        {
            sheet.SetValue(r, 0, names[(r - 1) % names.Length]);
            sheet.SetValue(r, 1, kinds[random.Next(kinds.Length)]);
            sheet.SetValue(r, 2, random.Next(100));
        }
        return book;
    }

    /// <summary>Numbers to group: whole and with fractions, negative, large; an age and a score.</summary>
    static Workbook Numbers()
    {
        var (book, sheet) = Book("Age", "Score", "Group", "Amount");
        var random = new Series(5);
        for (var r = 1; r <= 80; r++)
        {
            sheet.SetValue(r, 0, random.Next(70) + 15);
            sheet.SetValue(r, 1, (random.Next(20000) - 5000) / 100.0);
            sheet.SetValue(r, 2, "G" + (random.Next(4) + 1));
            sheet.SetValue(r, 3, random.Next(500));
        }
        return book;
    }

    /// <summary>Dates with times over three years, to group by years, quarters, months, days, hours.</summary>
    static Workbook Dates()
    {
        var (book, sheet) = Book("When", "Day", "Kind", "Amount");
        var random = new Series(13);
        var start = new DateTime(2022, 11, 20);
        for (var r = 1; r <= 90; r++)
        {
            var day = start.AddDays(random.Next(800));
            var when = day.AddMinutes(random.Next(24 * 60));
            sheet.SetValue(r, 0, Serial(when));
            sheet.SetNumberFormat(r, 0, "yyyy-mm-dd hh:mm");
            sheet.SetValue(r, 1, Serial(day));
            sheet.SetNumberFormat(r, 1, "dd.mm.yyyy");
            sheet.SetValue(r, 2, random.Next(2) == 0 ? "in" : "out");
            sheet.SetValue(r, 3, random.Next(300));
        }
        return book;
    }

    /// <summary>Many rows and many items: 1500 rows, 400 customers.</summary>
    static Workbook Many()
    {
        var (book, sheet) = Book("Customer", "Region", "Amount");
        var random = new Series(17);
        for (var r = 1; r <= 1500; r++)
        {
            sheet.SetValue(r, 0, "C" + (random.Next(400) + 1).ToString("000", System.Globalization.CultureInfo.InvariantCulture));
            sheet.SetValue(r, 1, Regions[random.Next(Regions.Length)]);
            sheet.SetValue(r, 2, random.Next(10000) / 10.0);
        }
        return book;
    }

    /// <summary>One column of values of every kind: numbers, texts that look like numbers, dates, logical values, errors, blanks.</summary>
    static Workbook Types()
    {
        var (book, sheet) = Book("Value", "Kind", "Amount");
        CellValue[] values =
        [
            1, 2.5, "1", "2.5", true, false, "TRUE", CellError.NotAvailable, CellError.Value, "", 0, -1, "b", "A", 1e10, "x",
        ];
        for (var r = 0; r < 48; r++)
        {
            var value = values[r % values.Length];
            if (!(value.IsText && value.Text.Length == 0))
                sheet.SetValue(r + 1, 0, value);
            if (r % 7 == 3)
            {
                sheet.SetValue(r + 1, 0, Serial(new DateTime(2024, 3, 1).AddDays(r)));
                sheet.SetNumberFormat(r + 1, 0, "m/d/yyyy");
            }
            sheet.SetValue(r + 1, 1, r % 3 == 0 ? "k1" : r % 3 == 1 ? "k2" : "k3");
            sheet.SetValue(r + 1, 2, r * 3 % 17);
        }
        return book;
    }

    /// <summary>The names of months and days, which Excel's own lists put in order, among other words.</summary>
    static Workbook Words()
    {
        var (book, sheet) = Book("Month", "Day", "Name", "Amount");
        string[] months = ["Mrz", "Jan", "Dez", "Feb", "Mai", "Andere", "jun", "Apr"];
        string[] days = ["Mi", "Mo", "So", "Fr", "Di"];
        string[] names = ["March", "Jan", "Januar", "January", "Montag", "Mon", "Monday", "Dezember", "Dec", "Feb", "Mo", "Sun", "Abc", "Zed", "Mai", "May"];
        var random = new Series(19);
        for (var r = 1; r <= 40; r++)
        {
            sheet.SetValue(r, 0, months[random.Next(months.Length)]);
            sheet.SetValue(r, 1, days[random.Next(days.Length)]);
            sheet.SetValue(r, 2, names[(r * 7) % names.Length]);
            sheet.SetValue(r, 3, random.Next(100));
        }
        return book;
    }

    /// <summary>Headers of every kind: a text, a number, a date, the same text twice and thrice.</summary>
    static Workbook Headers()
    {
        var (book, sheet) = Book("Kind", "", "", "Amount", "amount", "Amount");
        sheet.SetValue(0, 1, 2023);
        sheet.SetValue(0, 2, Serial(new DateTime(2024, 3, 1)));
        sheet.SetNumberFormat(0, 2, "dd.mm.yyyy");
        for (var r = 1; r <= 5; r++)
        {
            sheet.SetValue(r, 0, r % 2 == 0 ? "a" : "b");
            for (var c = 1; c < 6; c++)
                sheet.SetValue(r, c, r * c);
        }
        return book;
    }

    /// <summary>Times of day, spans over a day, and dates before March 1900.</summary>
    static Workbook Times()
    {
        var (book, sheet) = Book("Time", "Span", "Early", "Amount");
        for (var r = 1; r <= 12; r++)
        {
            sheet.SetValue(r, 0, r % 4 * 0.125 + 0.25);
            sheet.SetNumberFormat(r, 0, "hh:mm");
            sheet.SetValue(r, 1, r % 3 * 0.75 + 0.5);
            sheet.SetNumberFormat(r, 1, "[h]:mm");
            sheet.SetValue(r, 2, r * 10);
            sheet.SetNumberFormat(r, 2, "dd.mm.yyyy");
            sheet.SetValue(r, 3, r);
        }
        return book;
    }

    /// <summary>A date and time as the serial number Excel keeps it as (1900 system).</summary>
    static double Serial(DateTime when) => (when - new DateTime(1899, 12, 30)).TotalDays;
}
