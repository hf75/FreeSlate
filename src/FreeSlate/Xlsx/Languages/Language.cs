using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// The words Excel speaks in a language, whatever region Windows is set to: the names of functions, error values and
/// logical values, the words for a table's parts in formulas, the letters of cells named by numbers, what separates the
/// parts of an array, and the letters and words its users write number formats with. English and German (measured) are
/// in the program; each other language is a small text of the engine's (Languages/fr.txt), read when a culture first asks
/// for it. What a text does not name is said in English.
/// <para>
/// A line of such a text is "SUM=SOMME", "#N/A=#N/D" or "#Totals=#Totaux"; the words in small letters are explained where
/// they are read below. The names come from Microsoft's published lists of functions and articles about them, tied to
/// the English ones by the identifiers of the articles; no Excel of these languages was at hand to measure. Where the
/// sources differ or are silent, a line has several words, "general=Estándar|General": the first is written, each is read.
/// </para>
/// </summary>
sealed partial class Language
{
    /// <summary>The language's name, with a country where Excel speaks it in two ways: "fr", "pt-BR".</summary>
    public string Name { get; private init; } = "en";

    /// <summary>The logical values.</summary>
    public string True { get; private set; } = "TRUE";

    public string False { get; private set; } = "FALSE";

    /// <summary>The words that name a table's parts in a formula, with their hash signs: all, the data, the headers, the totals.</summary>
    public string TableAll { get; private set; } = "#All";

    public string TableData { get; private set; } = "#Data";

    public string TableHeaders { get; private set; } = "#Headers";

    public string TableTotals { get; private set; } = "#Totals";

    /// <summary>The words for the row a formula stands in, which Excel shows as an at sign and still reads.</summary>
    public string TableThisRow { get; private set; } = "#This Row";

    /// <summary>The letters that name a row and a column where cells are named by numbers: R1C1 in English, Z1S1 in German.</summary>
    public char RowLetter { get; private set; } = 'R';

    public char ColumnLetter { get; private set; } = 'C';

    /// <summary>What stands around a row or column counted from the formula's own cell: R[1]C[1] in English, Z(1)S(1) in German.</summary>
    public char OffsetOpen { get; private set; } = '[';

    public char OffsetClose { get; private set; } = ']';

    /// <summary>What separates the columns of an array constant ({1,2} in English, {1.2} in German) and its rows.</summary>
    public char ArrayColumns { get; private set; } = ',';

    public char ArrayRows { get; private set; } = ';';

    /// <summary>
    /// The letters number formats write the year, the month, the day, the hour, the minute and the second with; a month in
    /// a capital letter is told from the minute by it, as in German (M and m).
    /// </summary>
    public string DateLetters { get; private set; } = "ymdhms";

    /// <summary>What number formats call the general format: the word written and, behind it, others that are read for it.</summary>
    public string[] Generals { get; private set; } = ["General"];

    /// <summary>The names of the eight colors with names, in the palette's order (black, white, red, green, blue, yellow, magenta, cyan), and the word before a color's number.</summary>
    public string[] Colors { get; private set; } = ["Black", "White", "Red", "Green", "Blue", "Yellow", "Magenta", "Cyan"];

    public string ColorWord { get; private set; } = "Color";

    /// <summary>What fonts call their bold, their italic and their bold italic style: the names Windows' own fonts have in the language, several where they differ.</summary>
    string[][] styles = [["Bold"], ["Italic", "Oblique"], ["Bold Italic", "Bold Oblique"]];

    /// <summary>
    /// What the name of a font's style says in a header's or footer's code (&amp;"Arial,Fett Kursiv"). Excel knows the
    /// whole names, in capitals or small letters, the English ones and those of its own language, by which it writes
    /// them into files (measured in German: "Kursiv Fett", "Bolder" and the French "Gras" print as if nothing were said).
    /// </summary>
    public (bool Bold, bool Italic) FontStyle(string name)
    {
        for (var kind = 0; kind < styles.Length; kind++)
        {
            foreach (var own in styles[kind])
            {
                if (name.Equals(own, StringComparison.OrdinalIgnoreCase))
                    return (kind != 1, kind != 0);
            }
        }
        return ReferenceEquals(this, English) ? default : English.FontStyle(name);
    }

    /// <summary>The letters of the codes in headers and footers, in the order of <see cref="EnglishHeaderLetters"/>.</summary>
    public string HeaderLetters { get; private init; } = EnglishHeaderLetters;

    /// <summary>
    /// The sheet's name, bold, the middle part, the date, underlined twice, the file's name, a picture, a shadow, italic, a
    /// color, the left part, the number of pages, an outline, the page's number, the right part, struck out, the time,
    /// underlined, raised, lowered, the file's folder.
    /// </summary>
    public const string EnglishHeaderLetters = "ABCDEFGHIKLNOPRSTUXYZ";

    /// <summary>The words new sheets, workbooks, tables and columns of tables have before their numbers.</summary>
    public string Sheet { get; private set; } = "Sheet";

    public string Book { get; private set; } = "Book";

    public string Table { get; private set; } = "Table";

    public string TableColumn { get; private set; } = "Column";

    /// <summary>The status Excel gives a workbook that is marked as final (known of English and German alone).</summary>
    public string Final { get; private set; } = "Final";

    /// <summary>How many digits wide the columns of a new sheet are, and the inches of its top and bottom margins (measured from workbooks of the language's Excel).</summary>
    public int ColumnDigits { get; private set; } = 8;

    public double PageMargin { get; private set; } = 0.75;

    /// <summary>What INFO("recalc") says of a workbook that is calculated when it changes, and of one that is calculated when asked.</summary>
    public string Automatic { get; private set; } = "Automatic";

    public string Manual { get; private set; } = "Manual";

    /// <summary>The words of the language for what CELL and INFO tell, to the English ones.</summary>
    public readonly Dictionary<string, string> CellKinds = new(StringComparer.OrdinalIgnoreCase), InfoKinds = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The functions' names that differ from the English ones, by the English ones and by their own.</summary>
    readonly Dictionary<string, string> local = new(StringComparer.OrdinalIgnoreCase), english = new(StringComparer.OrdinalIgnoreCase);

    readonly Dictionary<CellError, string> errors = [];

    /// <summary>Other words the parts of a table and the error values are read by, with the English one of the part and the error.</summary>
    readonly List<(string Word, string Part)> parts = [];

    readonly List<(string Word, CellError Error)> otherErrors = [];

    /// <summary>Whether the language has two letters i, one with a dot and one without, in either case: its words are compared without the dots.</summary>
    bool dotted;

    /// <summary>The language of files.</summary>
    public static readonly Language English = new();

    static Language? german;

    /// <summary>German: measured from Excel 16.</summary>
    public static Language German => german ??= InGerman();

    static Language InGerman()
    {
        var language = new Language
        {
            Name = "de", True = "WAHR", False = "FALSCH",
            TableAll = "#Alle", TableData = "#Daten", TableHeaders = "#Kopfzeilen", TableTotals = "#Ergebnisse", TableThisRow = "#Diese Zeile",
            RowLetter = 'Z', ColumnLetter = 'S', OffsetOpen = '(', OffsetClose = ')', ArrayColumns = '.',
            DateLetters = "jMthms", Generals = ["Standard"],
            Colors = ["Schwarz", "Weiß", "Rot", "Grün", "Blau", "Gelb", "Magenta", "Zyan"], ColorWord = "Farbe",
            Sheet = "Tabelle", Book = "Mappe", Table = "Tabelle", TableColumn = "Spalte", Final = "Endgültig", ColumnDigits = 10, PageMargin = 0.787401575,
            // "Manuell" is not measured: it is the word of the German Excel's calculation options.
            Automatic = "Automatisch", Manual = "Manuell",
            styles = [["Fett"], ["Kursiv"], ["Fett Kursiv"]], HeaderLetters = "BFZDENICKMLAGSRHUTXYP",
        };
        foreach (var (error, text) in new[]
                 {
                     (CellError.Value, "#WERT!"), (CellError.Reference, "#BEZUG!"), (CellError.Number, "#ZAHL!"), (CellError.NotAvailable, "#NV"),
                     (CellError.GettingData, "#DATEN_ABRUFEN"), (CellError.Spill, "#ÜBERLAUF!"), (CellError.Field, "#FELD!"),
                     // Measured: a cell shows #CALC! under its English name. The names of the errors no cell can be made to
                     // show here are the ones the conditions of COUNTIF know as names of errors (they compare with no cell);
                     // "#KALK!" and "#UNBEKANNT!" are texts like any other there, so those two errors keep their English names.
                     (CellError.Connect, "#VERBINDEN!"), (CellError.Blocked, "#BLOCKIERT!"), (CellError.Busy, "#BESCHÄFTIGT!"),
                 })
            language.errors[error] = text;
        foreach (var (german, english) in new[]
                 {
                     ("Adresse", "address"), ("Spalte", "col"), ("Farbe", "color"), ("Inhalt", "contents"), ("Dateiname", "filename"),
                     ("Klammern", "parentheses"), ("Präfix", "prefix"), ("Schutz", "protect"), ("Zeile", "row"), ("Typ", "type"), ("Breite", "width"),
                 })
            language.CellKinds[german] = english;
        // The German Excel knows no words of its own for "recalc" and "osversion" (measured: none of twenty taken).
        foreach (var (german, english) in new[] { ("Verzeichnis", "directory"), ("Dateienzahl", "numfile"), ("Ursprung", "origin"), ("Version", "release"), ("Modus", "mode") })
            language.InfoKinds[german] = english;
        var names = Culture.GermanFunctions();
        for (var i = 0; i + 1 < names.Length; i += 2)
            language.Named(names[i], names[i + 1]);
        return language;
    }

    static readonly Dictionary<string, Language?> read = new(StringComparer.Ordinal);

    /// <summary>The language of a culture's name: German for "de-AT", French for "fr-CA", Brazil's Portuguese apart from that of the other countries; English for a language Excel speaks English to or without a text here.</summary>
    public static Language Of(string culture)
    {
        var parts = culture.Split('-', '_');
        var name = parts[0].ToLowerInvariant();
        switch (name)
        {
            case "en" or "":
                return English;
            case "de":
                return German;
            // "pt" alone is Brazil's, as Windows has it.
            case "pt" when parts.Length == 1 || parts[^1].Equals("BR", StringComparison.OrdinalIgnoreCase):
                name = "pt-BR";
                break;
            case "no" or "nn":
                name = "nb";
                break;
            // The Chinese of Taiwan, Hong Kong and Macao.
            case "zh" when parts.Any(p => p.Equals("Hant", StringComparison.OrdinalIgnoreCase) || p.ToUpperInvariant() is "TW" or "HK" or "MO"):
                name = "zh-Hant";
                break;
            // Serbian is written in two alphabets; Excel's own is the Latin one unless the name says otherwise.
            case "sr" when parts.Any(p => p.Equals("Cyrl", StringComparison.OrdinalIgnoreCase)):
                name = "sr-Cyrl";
                break;
        }
        lock (read)
        {
            if (!read.TryGetValue(name, out var language))
                read[name] = language = Read(name);
            return language ?? English;
        }
    }

    /// <summary>The names of the languages there is a text for, the measured ones with them.</summary>
    public static IEnumerable<string> All
    {
        get
        {
            yield return "en";
            yield return "de";
            foreach (var resource in typeof(Language).Assembly.GetManifestResourceNames())
            {
                if (resource.StartsWith(Prefix, StringComparison.Ordinal) && resource.EndsWith(Suffix, StringComparison.Ordinal)
                    && resource[Prefix.Length..^Suffix.Length] is var name && !IsTable(name))
                    yield return name;
            }
        }
    }

    const string Prefix = "xlsx-", Suffix = ".txt";

    /// <summary>The texts beside those of the languages: what Windows says of its regions, and the names of calendars.</summary>
    static bool IsTable(string name) => name is "regions" or "calendars";

    static Language? Read(string name)
    {
        // The name comes from outside: only letters and hyphens name a text.
        if (name.Length > 12 || !name.All(c => char.IsAsciiLetter(c) || c == '-') || IsTable(name))
            return null;
        using var stream = typeof(Language).Assembly.GetManifestResourceStream(Prefix + name + Suffix);
        if (stream == null)
            return null;
        var language = new Language { Name = name, dotted = name is "tr" or "az" };
        using var reader = new StreamReader(stream, Encoding.UTF8);
        while (reader.ReadLine() is { } line)
        {
            var equals = line.IndexOf('=');
            if (equals > 0 && !line.StartsWith("# ", StringComparison.Ordinal))
                language.Take(line[..equals], line[(equals + 1)..]);
        }
        return language;
    }

    void Take(string key, string value)
    {
        switch (key)
        {
            case "TRUE":
                True = value;
                Named(key, value);
                break;
            case "FALSE":
                False = value;
                Named(key, value);
                break;
            case "#All":
                TableAll = Part(key, value);
                break;
            case "#Data":
                TableData = Part(key, value);
                break;
            case "#Headers":
                TableHeaders = Part(key, value);
                break;
            case "#Totals":
                TableTotals = Part(key, value);
                break;
            case "#This Row":
                TableThisRow = Part(key, value);
                break;
            case "cells":
                // The letters of a row and a column and what stands around a distance: "LC()".
                (RowLetter, ColumnLetter, OffsetOpen, OffsetClose) = (value[0], value[1], value[2], value[3]);
                break;
            case "arrays":
                // What separates the columns of an array, then its rows: ".;".
                (ArrayColumns, ArrayRows) = (value[0], value[1]);
                break;
            case "dates":
                DateLetters = value;
                break;
            case "general":
                Generals = value.Split('|');
                break;
            case "colors":
                Colors = value.Split('|');
                break;
            case "color":
                ColorWord = value;
                break;
            case "styles":
                // Bold, italic, bold italic: "Pogrubiony,Pogrubiona|Kursywa|Pogrubiona kursywa".
                styles = [.. value.Split('|').Select(names => names.Split(','))];
                break;
            case "sheet":
                Sheet = value;
                break;
            case "book":
                Book = value;
                break;
            case "table":
                Table = value;
                break;
            case "column":
                TableColumn = value;
                break;
            case "digits":
                ColumnDigits = int.Parse(value, NumberStyles.None, CultureInfo.InvariantCulture);
                break;
            case "margin":
                PageMargin = double.Parse(value, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture);
                break;
            case "automatic":
                Automatic = value;
                break;
            case "manual":
                Manual = value;
                break;
            default:
                if (key.StartsWith("cell.", StringComparison.Ordinal))
                    CellKinds[value] = key[5..];
                else if (key.StartsWith("info.", StringComparison.Ordinal))
                    InfoKinds[value] = key[5..];
                else if (key[0] != '#')
                    Named(key, value);
                else if (CellErrors.TryParse(key, out var error))
                {
                    var words = value.Split('|');
                    errors[error] = words[0];
                    foreach (var other in words.AsSpan(1))
                        otherErrors.Add((other, error));
                }
                break;
        }
    }

    /// <summary>The first of the words for a part of a table; the others are kept to be read.</summary>
    string Part(string part, string value)
    {
        var words = value.Split('|');
        foreach (var other in words.AsSpan(1))
            parts.Add((other, part));
        return words[0];
    }

    void Named(string name, string own)
    {
        var words = own.Split('|');
        local[name] = words[0];
        // Where two functions had one name, the first keeps it: the other would be read as it.
        foreach (var word in words)
            english.TryAdd(Key(word), name);
    }

    /// <summary>A function's name in the language (SUMME for SUM); the name itself where the language has no other.</summary>
    public string FunctionName(string name) => local.TryGetValue(name, out var own) ? own : name;

    /// <summary>The English name of a function written in the language (SUM for SUMME); the name itself where it is no name of the language's.</summary>
    public string EnglishFunction(string name) => english.TryGetValue(Key(name), out var plain) ? plain : name;

    /// <summary>An error value's name in the language: #N/A is #NV in German.</summary>
    public string ErrorText(CellError error) => errors.TryGetValue(error, out var text) ? text : error.Text();

    /// <summary>The length of the error value's name a text begins with, of the longest where it begins with several; 0 for none.</summary>
    public int ErrorAt(ReadOnlySpan<char> text, out CellError error)
    {
        error = default;
        var length = 0;
        foreach (var candidate in CellErrors.All)
        {
            if (ErrorText(candidate) is var name && name.Length > length && Begins(text, name))
                (length, error) = (name.Length, candidate);
        }
        foreach (var (name, candidate) in otherErrors)
        {
            if (name.Length > length && Begins(text, name))
                (length, error) = (name.Length, candidate);
        }
        return length;
    }

    /// <summary>Whether a text is the name of an error value in the language, whatever the case of its letters.</summary>
    public bool IsError(ReadOnlySpan<char> text, CellError error)
    {
        if (Same(text, ErrorText(error)))
            return true;
        foreach (var (name, other) in otherErrors)
        {
            if (other == error && Same(text, name))
                return true;
        }
        return false;
    }

    /// <summary>The English word for the part of a table a word of the language names ("#Kopfzeilen" is "#Headers"); null where it names none.</summary>
    public string? TablePart(ReadOnlySpan<char> word)
    {
        if (Same(word, TableAll))
            return "#All";
        if (Same(word, TableHeaders))
            return "#Headers";
        if (Same(word, TableData))
            return "#Data";
        if (Same(word, TableTotals))
            return "#Totals";
        if (Same(word, TableThisRow))
            return "#This Row";
        foreach (var (other, part) in parts)
        {
            if (Same(word, other))
                return part;
        }
        return null;
    }

    /// <summary>
    /// Whether a typed word is one of the language's, whatever the case of its letters. In Turkish the small letter of İ is
    /// i and that of I is ı, which a comparison that knows no language takes for other letters: there the dots do not count.
    /// </summary>
    public bool Same(ReadOnlySpan<char> typed, string word)
    {
        if (typed.Equals(word, StringComparison.OrdinalIgnoreCase))
            return true;
        return dotted && typed.Length == word.Length && Key(typed.ToString()).Equals(Key(word), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Whether a text begins with one of the language's words.</summary>
    public bool Begins(ReadOnlySpan<char> text, string word) => text.Length >= word.Length && Same(text[..word.Length], word);

    string Key(string word) => dotted ? word.Replace('İ', 'I').Replace('ı', 'i') : word;
}
