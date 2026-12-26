using System.Globalization;
using System.Security;
using System.Xml.Linq;
using FreeSlate.Fonts;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Vba.Library;
using FreeSlate.Xlsx.Vba;
using FreeSlate.Xlsx.XmlData;

namespace FreeSlate.Xlsx;

// Workbooks that are made, opened, saved and closed, by macros and by the program, with the events of it. Files are the host's (IVbaHost.Files).
public sealed partial class ExcelApplication
{
    /// <summary>The kinds of files Excel numbers that the engine writes (XlFileFormat), the usual one of an ending first.</summary>
    static readonly (int Number, string Ending)[] formats =
    [
        (51, ".xlsx"), (52, ".xlsm"), (50, ".xlsb"), (56, ".xls"), (54, ".xltx"), (53, ".xltm"), (55, ".xlam"), (17, ".xlt"), (18, ".xla"), (60, ".ods"), (6, ".csv"), (-4158, ".txt"),
        (-4143, ".xls"), (43, ".xls"), (39, ".xls"), (62, ".csv"), (23, ".csv"), (22, ".csv"), (24, ".csv"), (20, ".txt"), (19, ".txt"), (21, ".txt"), (42, ".txt"), (1, ".xls"),
        (44, ".htm"), (44, ".html"), (45, ".mht"), (45, ".mhtml"),
    ];

    /// <summary>The number of the format a file with a name has, for one Excel opens; that of a text for any other name.</summary>
    static int FormatOf(string path) => EndingOf(path) == XmlEnding ? 51 : EndingOf(path) is { Length: > 0 } ending && formats.FirstOrDefault(f => f.Ending == ending) is { Ending: not null } known ? known.Number : -4158;

    /// <summary>The ending of a file that is an XML document, which is laid out flat on a sheet.</summary>
    const string XmlEnding = ".xml";

    static string EndingOf(string path)
    {
        var name = path[(path.LastIndexOfAny(['\\', '/']) + 1)..];
        return name.LastIndexOf('.') is > 0 and var dot ? name[dot..].ToLowerInvariant() : "";
    }

    /// <summary>
    /// The language and country of workbooks that macros make: the words for new sheets and workbooks, how values are read. That of the workbook opened first until the program says something else.
    /// </summary>
    public Culture Culture
    {
        get => culture ?? (opened.Count > 0 ? opened[0].Book.Culture : Culture.EnUS);
        set => culture = value;
    }

    Culture? culture;

    /// <summary>Where the fonts of workbooks are that macros make and open (<see cref="Workbook.Fonts"/>). Those of the workbook opened first until the program says something else.</summary>
    public FontLocator Fonts
    {
        get => fonts ?? (opened.Count > 0 ? opened[0].Book.Fonts : FontLocator.Default);
        set => fonts = value ?? throw new ArgumentNullException(nameof(value));
    }

    FontLocator? fonts;

    // ---- New ones

    /// <summary>Makes a workbook with empty sheets and brings it to the front: NewWorkbook, then what follows bringing it there.</summary>
    /// <param name="sheets">How many sheets it has; as many as the setting says (SheetsInNewWorkbook, at first one) where none is given.</param>
    public async ValueTask<Workbook> AddAsync(int? sheets = null)
    {
        var word = Workbook.SheetWord(Culture);
        var book = Workbook.Create([.. Enumerable.Range(1, sheets ?? SheetsInNewWorkbook).Select(i => word + i.ToString(CultureInfo.InvariantCulture))]);
        return Trusted(await AddAsync(book, 51));
    }

    /// <summary>A workbook made here, not from a file: it holds no macros but those it is given now, which may run (measured of macro sheets).</summary>
    Workbook Trusted(Workbook book)
    {
        Find(book).AllowsMacros = true;
        return book;
    }

    /// <summary>Takes in a workbook as a new one: it gets the name of a new one, whatever file it was made from.</summary>
    /// <param name="word">What it is called with a number behind; null for what new workbooks are called.</param>
    async ValueTask<Workbook> AddAsync(Workbook book, int format, string? word = null)
    {
        (book.Culture, book.Fonts) = (Culture, Fonts);
        book.Clock = () => Host.Now;
        GiveOptions(book);
        var before = active;
        TakeIn(book, format);
        if (word != null)
        {
            // A workbook of one sheet is called like the sheet (measured), and counted with those of its word.
            made--;
            singles[word] = singles.GetValueOrDefault(word) + 1;
            Find(book).Name = word + singles[word].ToString(CultureInfo.InvariantCulture);
        }
        active = before;
        await RaiseAsync(Object, "NewWorkbook", new WorkbookObject(book));
        await ActivateAsync(book);
        return book;
    }

    void TakeIn(Workbook book, int format)
    {
        Open(book);
        book.Saved = true;
        Find(book).Format = format;
    }

    /// <summary>How many sheets a new workbook gets.</summary>
    internal int SheetsInNewWorkbook { get; set; } = 1;

    /// <summary>Workbooks.Add: a new workbook, one like a file, or one with a single sheet of a kind.</summary>
    internal async ValueTask<Workbook> AddAsync(VbaArguments a)
    {
        if (!a.Has(0))
            return await AddAsync();
        if (a[0].IsText)
        {
            // A new workbook like the file: the file itself stays as it is, and its name is only the beginning of the workbook's.
            var path = PathOf(a, a[0].ToText());
            var read = Read(path, null, null, "Add");
            read.FileName = null;
            return await AddAsync(read, FormatOf(path) is 54 or 51 ? 51 : FormatOf(path) is 53 or 52 ? 52 : 51);
        }
        return a[0].ToInt32() switch
        {
            -4167 => Trusted(await AddAsync(Workbook.Create(Workbook.SheetWord(Culture) + "1"), 51, Workbook.SheetWord(Culture))),
            -4109 => Trusted(await AddAsync(Single(SheetKind.Chart), 51, Culture.Language.Name == "de" ? "Diagramm" : "Chart")),
            3 or 4 => Trusted(await AddAsync(Single(SheetKind.Macro, a[0].ToInt32() == 4), 51, Culture.Language.Name == "de" ? "Makro" : "Macro")),
            _ => throw ExcelErrors.MethodFailed("Add", "Workbooks"),
        };
    }

    /// <summary>How many workbooks of one sheet were made, by the word they are called with.</summary>
    readonly Dictionary<string, int> singles = [];

    /// <summary>A workbook with one sheet alone, which is no worksheet.</summary>
    Workbook Single(SheetKind kind, bool international = false)
    {
        var book = Workbook.Create(Workbook.SheetWord(Culture) + "1");
        book.Culture = Culture;
        var sheet = Make(book, kind, null, null, international);
        book.DeleteSheet(book.Sheets.First(s => s != sheet));
        return book;
    }

    // ---- Opening

    /// <summary>
    /// Opens a file of the host as the user does in Excel, and brings it to the front: a workbook of any kind the engine reads, or a text. A workbook that is open already comes to the front as it is. Its macros run where the host
    /// allows it (<see cref="IExcelHost.AllowsMacros"/>): Workbook_Open first, then what follows bringing it to the front, and Auto_Open.
    /// </summary>
    /// <param name="path">The whole path.</param>
    /// <param name="password">The password of a protected file.</param>
    /// <exception cref="IOException">There is no such file, or it cannot be read.</exception>
    /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
    /// <exception cref="InvalidDataException">The file is no workbook.</exception>
    public async ValueTask<Workbook> OpenAsync(string path, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        if (opened.Find(o => string.Equals(o.Book.FileName, path, StringComparison.OrdinalIgnoreCase)) is { } there)
        {
            await ActivateAsync(there.Book);
            return there.Book;
        }
        var book = Read(FilesNeeded(), path, password, null);
        await OpenedAsync(book, path);
        await RunAutoAsync(book, "Auto_Open");
        return book;
    }

    /// <summary>Workbooks.Open: the parameters of Excel.</summary>
    internal async ValueTask<Workbook> OpenAsync(VbaArguments a, bool shows = true)
    {
        // FileName, UpdateLinks, ReadOnly, Format, Password, WriteResPassword, IgnoreReadOnlyRecommended, Origin, Delimiter, Editable, Notify, Converter, AddToMru, Local, CorruptLoad
        var path = PathOf(a, a[0].ToText());
        if (opened.Find(o => string.Equals(o.Book.FileName, path, StringComparison.OrdinalIgnoreCase)) is { } there)
        {
            await ActivateAsync(there.Book);
            return there.Book;
        }
        CsvOptions? options = null;
        if (IsText(path))
        {
            // As a program opens it, a text is read the American way, with commas in a .csv file and tabs in others; Local reads it the user's way.
            options = new CsvOptions { Culture = a.Flag(13, false) ? Culture : Culture.EnUS, Clock = () => Host.Now, TabDelimited = EndingOf(path) != ".csv" };
            var separator = a.Whole(3, 0) switch { 1 => '\t', 2 => ',', 3 => ' ', 4 => ';', 6 when a.Text(8) is [var given, ..] => given, _ => '\0' };
            if (separator != '\0')
                options = options with { Separator = separator, TabDelimited = false };
        }
        var book = Read(path, a.Text(4), options, "Open");
        var known = await OpenedAsync(book, path, shows, isReadOnly: a.Flag(2, false) || EndingOf(path) == XmlEnding);
        known.HasPassword = a.Text(4) is { Length: > 0 } && IsProtected(path);
        return book;
    }

    /// <summary>Workbooks.OpenXML: an XML document laid out flat on a sheet, as a table that is bound to a map of it, or with the map alone.</summary>
    internal async ValueTask<Workbook> OpenXmlAsync(VbaArguments a)
    {
        var path = PathOf(a, a[0].ToText());
        // xlXmlLoadPromptUser, xlXmlLoadOpenXml, xlXmlLoadImportToList, xlXmlLoadMapXml
        var option = a.Count > 2 ? a.Whole(2, 1) : 1;
        if (option is 0 or 1)
        {
            if (opened.Find(o => string.Equals(o.Book.FileName, path, StringComparison.OrdinalIgnoreCase)) is { } there)
            {
                await ActivateAsync(there.Book);
                return there.Book;
            }
            var book = Read(path, null, null, "OpenXML");
            await OpenedAsync(book, path, isReadOnly: EndingOf(path) == XmlEnding);
            return book;
        }
        if (option is not (2 or 3))
            throw ExcelErrors.MethodFailed("OpenXML", "Workbooks");
        Workbook made;
        try
        {
            var root = ReadXml(BytesOf(FilesNeeded(), path));
            made = Workbook.Create(Workbook.SheetWord(Culture) + "1");
            made.Culture = Culture;
            if (option == 2)
                XmlImporter.New(made.Sheets[0], default, root);
            else
                made.XmlMaps.Add(root.ToString());
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or FormatException or InvalidOperationException or InvalidDataException)
        {
            throw ExcelErrors.Failed($"The file cannot be opened: {e.Message}");
        }
        await AddAsync(made, 51);
        made.Saved = false;
        Find(made).IsReadOnly = option == 3;
        return made;
    }

    /// <summary>GetObject with a file: the workbook, which stays behind the others in a hidden window; null for a file that is none, or not there.</summary>
    internal async ValueTask<Workbook?> OpenBehindAsync(string path)
    {
        if (Host.Files is not { } files || opened.Select(o => o.Machine).FirstOrDefault(m => m != null) is not { } machine)
            return null;
        path = machine.Files.Whole(path);
        if (opened.Find(o => string.Equals(o.Book.FileName, path, StringComparison.OrdinalIgnoreCase)) is { } there)
            return there.Book;
        if (files.Find(path) is not { IsFolder: false } || IsText(path) && EndingOf(path) != ".csv")
            return null;
        var book = Read(path, null, null, "Open");
        await OpenedAsync(book, path, shows: false);
        return book;
    }

    /// <summary>What Excel does when a workbook is there: WorkbookOpen, then the other one's leaving and its own coming to the front, and the calculation.</summary>
    async ValueTask<Opened> OpenedAsync(Workbook book, string path, bool shows = true, bool isReadOnly = false)
    {
        var before = active;
        book.FileName = path;
        TakeIn(book, FormatOf(path));
        var known = Find(book);
        known.IsReadOnly = isReadOnly;
        active = before;
        if ((book.Macros != null || RunsMacroSheets && HasMacroSheets(book)) && AutomationSecurity != 3 && Host.AllowsMacros(book, path))
            EnableMacros(book);
        if (!shows)
            book.WindowShown = false;
        book.Saved = true;
        await RaiseAsync(book, "Open", "WorkbookOpen");
        if (shows)
            await ActivateAsync(book);
        await CalculatedAsync(book);
        book.Saved = true;
        return known;
    }

    /// <summary>
    /// Runs what Excel runs when the user has opened a workbook and allowed its macros: Workbook_Open, WorkbookOpen of the application, and Auto_Open. For a program that opened the workbook itself (<see cref="Open(Workbook)"/>) and
    /// allowed the macros (<see cref="EnableMacros"/>).
    /// </summary>
    public async ValueTask StartAsync(Workbook book)
    {
        if (!Find(book).AllowsMacros)
            return;
        await RaiseAsync(book, "Open", "WorkbookOpen");
        await EnteredAsync(book);
        await RunAutoAsync(book, "Auto_Open");
    }

    /// <summary>Runs the procedure of one of the names Excel knows, where a standard module of the workbook has it.</summary>
    internal async ValueTask RunAutoAsync(Workbook book, string name)
    {
        if (!Find(book).AllowsMacros)
            return;
        await RunSheetsAutoAsync(book, name);
        if (Machine(book) is { } machine && machine.HasProcedure(name))
            await RunAsync(book, name, [], default);
    }

    /// <summary>What a new workbook's macros may do that a macro opens: 1 for all (msoAutomationSecurityLow), 2 for what the user allows, 3 for nothing.</summary>
    internal int AutomationSecurity { get; set; } = 1;

    /// <summary>
    /// Workbooks.OpenText: a text file with values between separators, or in columns of fixed widths.
    /// </summary>
    internal async ValueTask OpenTextAsync(VbaArguments a)
    {
        // Filename, Origin, StartRow, DataType, TextQualifier, ConsecutiveDelimiter, Tab, Semicolon, Comma, Space, Other, OtherChar, FieldInfo, TextVisualLayout, DecimalSeparator, ThousandsSeparator, TrailingMinusNumbers, Local
        var path = PathOf(a, a[0].ToText());
        var text = TextOf(FilesNeeded(), path, a.Whole(1, 0));
        var lines = text.ReplaceLineEndings("\n").Split('\n').Skip(Math.Max(0, a.Whole(2, 1) - 1)).ToList();
        if (lines.Count > 0 && lines[^1].Length == 0)
            lines.RemoveAt(lines.Count - 1);
        if (lines.Count > Grid.Rows)
            lines.RemoveRange(Grid.Rows, lines.Count - Grid.Rows);
        var book = Workbook.Create(SheetNameOf(path));
        // Days are read the American way unless Local says the user's, but the point of numbers is the user's all the same (measured in German: 1,5 is a number, 01.02.2020 and 3.4 are texts).
        (book.Culture, book.Fonts) = (a.Flag(17, false) ? Culture : Culture.EnUS, Fonts);
        book.Clock = () => Host.Now;
        var sheet = book.Sheets[0];
        for (var row = 0; row < lines.Count; row++)
            sheet.SetValue(row, 0, lines[row]);
        if (lines.Count > 0)
        {
            var options = TextOptions(a, book.Culture, dataType: 3, qualifier: 4, consecutive: 5, separators: 6, fields: 12, points: 14);
            sheet.TextToColumns(new RangeRef(0, 0, lines.Count - 1, 0), new CellRef(0, 0), options with { DecimalSeparator = options.DecimalSeparator ?? Culture.DecimalSeparator, ThousandsSeparator = options.ThousandsSeparator ?? Culture.GroupSeparator });
        }
        await OpenedAsync(book, path);
    }

    /// <summary>What the parameters mean that Workbooks.OpenText and Range.TextToColumns have alike.</summary>
    /// <param name="a">The arguments.</param>
    /// <param name="culture">Whose numbers and separators are meant where nothing is said.</param>
    /// <param name="dataType">The place of DataType.</param>
    /// <param name="qualifier">The place of TextQualifier.</param>
    /// <param name="consecutive">The place of ConsecutiveDelimiter.</param>
    /// <param name="separators">The place of Tab, behind which Semicolon, Comma, Space, Other and OtherChar stand.</param>
    /// <param name="fields">The place of FieldInfo.</param>
    /// <param name="points">The place of DecimalSeparator, behind which ThousandsSeparator and TrailingMinusNumbers stand.</param>
    internal static TextToColumnsOptions TextOptions(VbaArguments a, Culture culture, int dataType, int qualifier, int consecutive, int separators, int fields, int points)
    {
        var isFixed = a.Whole(dataType, 1) == 2;
        var starts = new List<int>();
        var kinds = new List<TextColumnKind>();
        if (a.Has(fields) && a[fields].AsArray is { } info)
        {
            // Pairs of a column's number, or of the place it begins at, and of how it is read; one pair may stand alone.
            var pairs = info.Length > 0 && info.ElementAt(0).AsArray != null ? Enumerable.Range(0, info.Length).Select(i => info.ElementAt(i).AsArray).OfType<VbaArray>().ToList() : [info];
            foreach (var pair in pairs.Where(p => p.Length >= 2))
            {
                var place = pair.ElementAt(0).ToInt32();
                var kind = pair.ElementAt(1).ToInt32() is >= 1 and <= 9 and var number ? (TextColumnKind)(number - 1) : TextColumnKind.General;
                if (isFixed)
                {
                    starts.Add(Math.Max(0, place));
                    kinds.Add(kind);
                    continue;
                }
                if (place is < 1 or > Grid.Columns)
                    continue;
                while (kinds.Count < place)
                    kinds.Add(TextColumnKind.General);
                kinds[place - 1] = kind;
            }
        }
        var separating = "";
        foreach (var (at, separator) in new[] { (0, '\t'), (1, ';'), (2, ','), (3, ' ') })
        {
            if (a.Flag(separators + at, false))
                separating += separator;
        }
        if (a.Flag(separators + 4, false) && a.Text(separators + 5) is [var other, ..])
            separating += other;
        return new TextToColumnsOptions
        {
            Delimiters = separating, Starts = isFixed ? starts : null, Columns = kinds, Consecutive = a.Flag(consecutive, false), Quote = a.Whole(qualifier, 1) switch { 2 => '\'', -4142 => null, _ => '"' },
            DecimalSeparator = a.Text(points) is [var point, ..] ? point : null, ThousandsSeparator = a.Text(points + 1) is [var group, ..] ? group : null, TrailingMinus = a.Flag(points + 2, true),
        };
    }

    /// <summary>The text of a file by its byte order mark, else in the code page a macro names (65001, 1252; 2 for the Windows one).</summary>
    static string TextOf(VbaFiles files, string path, int origin)
    {
        var bytes = BytesOf(files, path);
        if (origin == 65001 && bytes is not [0xEF, 0xBB, 0xBF, ..] and not [0xFF, 0xFE, ..])
            return System.Text.Encoding.UTF8.GetString(bytes);
        return bytes switch
        {
            [0xEF, 0xBB, 0xBF, ..] => System.Text.Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3),
            [0xFF, 0xFE, ..] => System.Text.Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2),
            _ => Windows1252.Decode(bytes),
        };
    }

    static string SheetNameOf(string path)
    {
        var name = path[(path.LastIndexOfAny(['\\', '/']) + 1)..];
        if (name.LastIndexOf('.') is > 0 and var dot)
            name = name[..dot];
        name = name.Replace('[', '(').Replace(']', ')');
        return name.Length is 0 ? "Sheet1" : name.Length > 31 ? name[..31] : name;
    }

    // ---- Files

    VbaFiles FilesNeeded() => Host.Files ?? throw new VbaException(70, "Permission denied: macros may not use files here.");

    /// <summary>The bytes of a file a macro names; null where there is none.</summary>
    internal byte[]? FileOf(string path) => FilesNeeded() is var files && files.Find(path) is { IsFolder: false } ? BytesOf(files, path) : null;

    /// <summary>The whole path of what a macro writes, from the folder it is in.</summary>
    internal static string PathOf(VbaArguments a, string path) => a.Machine.Files.Whole(path);

    /// <summary>Whether a file of the name is read as a text.</summary>
    static bool IsText(string path) => EndingOf(path) is not (".xlsx" or ".xlsm" or ".xlsb" or ".xls" or ".xltx" or ".xltm" or ".xlam" or ".xlt" or ".xla" or ".ods" or ".ots" or ".fods");

    static byte[] BytesOf(VbaFiles files, string path)
    {
        using var stream = files.Open(path, FileMode.Open, FileAccess.Read);
        using var bytes = new MemoryStream();
        stream.CopyTo(bytes);
        return bytes.ToArray();
    }

    /// <summary>A document of XML; the workbooks Excel 2003 wrote in it are no such document, which Excel opens as what they are whatever is asked for.</summary>
    static XElement ReadXml(byte[] bytes) => XmlText.Read(bytes) is var root && root.Name == XName.Get("Workbook", "urn:schemas-microsoft-com:office:spreadsheet")
        ? throw new InvalidDataException("Workbooks written in the XML of Excel 2003 are not read.") : root;

    Workbook Read(VbaFiles files, string path, string? password, CsvOptions? options)
    {
        var bytes = BytesOf(files, path);
        // A workbook is known by its first bytes, whatever the name says.
        if (!IsText(path) || bytes is [(byte)'P', (byte)'K', 3, 4, ..] or [0xD0, 0xCF, 0x11, 0xE0, ..])
            return Workbook.Open(bytes, password, Fonts);
        if (EndingOf(path) == XmlEnding)
        {
            var flat = Workbook.FlattenXml(ReadXml(bytes), SheetNameOf(path), Culture);
            flat.Fonts = Fonts;
            return flat;
        }
        var book = Workbook.OpenCsv(bytes, SheetNameOf(path), options ?? new CsvOptions { TabDelimited = EndingOf(path) != ".csv" });
        book.Fonts = Fonts;
        return book;
    }

    /// <summary>Reads a workbook for a macro, which gets error 1004 for all that can go wrong.</summary>
    internal Workbook Read(string path, string? password, CsvOptions? options, string member)
    {
        var files = FilesNeeded();
        try
        {
            return Read(files, path, password, options);
        }
        catch (Exception e) when (e is FileNotFoundException or DirectoryNotFoundException)
        {
            throw ExcelErrors.Failed($"Sorry, there is no file {path} (Workbooks.{member}).");
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or InvalidDataException or FormatException or PasswordException or SecurityException)
        {
            throw ExcelErrors.Failed($"The file cannot be opened: {e.Message}");
        }
    }

    bool IsProtected(string path)
    {
        try
        {
            Read(FilesNeeded(), path, null, null).Dispose();
            return false;
        }
        catch (PasswordException)
        {
            return true;
        }
    }

    // ---- Saving

    /// <summary>
    /// Saves a workbook under the name it has, as the user does: BeforeSave, whose procedures may refuse it, the file, AfterSave.
    /// </summary>
    /// <returns>False where a macro refused it.</returns>
    /// <exception cref="InvalidOperationException">The workbook was never saved, so that it has no name; or it was opened to be read only.</exception>
    public async ValueTask<bool> SaveAsync(Workbook book)
    {
        var known = Find(book);
        if (book.FileName is not { } path)
            throw new InvalidOperationException("The workbook has no file yet: it is to be saved under a name.");
        if (known.IsReadOnly)
            throw new InvalidOperationException("The workbook was opened to be read only.");
        return await SavedAsync(known, () => Write(FilesNeeded(), path, Bytes(known, known.Format, Culture)));
    }

    /// <summary>Saves a workbook under a name, of the kind the name says, which it has from then on.</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="path">The whole path.</param>
    /// <param name="password">A password the file is protected with.</param>
    /// <returns>False where a macro refused it.</returns>
    public ValueTask<bool> SaveAsAsync(Workbook book, string path, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        return SaveAsAsync(Find(book), path, FormatOf(path), password, null, Culture);
    }

    async ValueTask<bool> SaveAsAsync(Opened known, string path, int format, string? password, string? writePassword, Culture culture)
    {
        FilesNeeded();
        if (known.Format != format || !string.Equals(known.Book.FileName, path, StringComparison.OrdinalIgnoreCase))
        {
            if (opened.Exists(o => o != known && string.Equals(o.Book.FileName, path, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("A workbook of that name is open.");
        }
        return await SavedAsync(known, () =>
        {
            known.Password = password;
            known.HasPassword = !string.IsNullOrEmpty(password);
            if (writePassword != null)
                known.Book.ReserveWriting(writePassword);
            Store(known, path, format, culture);
        });
    }

    /// <summary>Writes a workbook into a file, which is its own from then on.</summary>
    void Store(Opened known, string path, int format, Culture culture)
    {
        Write(FilesNeeded(), path, Bytes(known, format, culture));
        var readers = ReadersOf(known);
        (known.Format, known.Book.FileName, known.IsReadOnly) = (format, path, false);
        foreach (var (reader, source) in readers)
            reader.ChangeLink(source, path, known.Book);
        // A text file has one sheet, and that the name of the file, as it will be when it is opened again (measured).
        if (FormatIsText(format) && known.Book.Sheets.All(s => s == known.Book.ActiveSheet || !string.Equals(s.Name, SheetNameOf(path), StringComparison.OrdinalIgnoreCase)) && !known.Book.IsProtected)
            known.Book.RenameSheet(known.Book.ActiveSheet, SheetNameOf(path));
    }

    ValueTask<bool> SavedAsync(Opened known, Action save) => SavedAsync(known, () =>
    {
        save();
        return new ValueTask<bool>(true);
    });

    async ValueTask<bool> SavedAsync(Opened known, Func<ValueTask<bool>> save)
    {
        var book = known.Book;
        // SaveAsUI says whether Excel asks for a name.
        if (await RefusedAsync(book, "BeforeSave", "WorkbookBeforeSave", known.IsReadOnly))
        {
            await RaiseAsync(book, "AfterSave", "WorkbookAfterSave", false);
            return false;
        }
        Settle(book);
        // What the user calculates himself is calculated before it is saved, where the option says so.
        if (!CalculatesItself && book.CalculatesBeforeSaving && book.NeedsCalculation)
            await CalculateAsync();
        var done = await save();
        if (done)
        {
            Republish(book);
            book.Saved = true;
        }
        await RaiseAsync(book, "AfterSave", "WorkbookAfterSave", done);
        return done;
    }

    static bool FormatIsText(int format) => format is 6 or 62 or 22 or 23 or 24 or -4158 or 19 or 20 or 21 or 42;

    /// <summary>The bytes of a file of a kind.</summary>
    byte[] Bytes(Opened known, int format, Culture culture)
    {
        var book = known.Book;
        if (FormatIsText(format))
        {
            var sheet = book.ActiveSheet;
            return sheet.HasCells
                ? sheet.ToCsv(new CsvOptions
                {
                    Culture = culture, TabDelimited = format is not (6 or 62 or 22 or 23 or 24), Encoding = format switch { 62 => CsvEncoding.Utf8, 42 => CsvEncoding.Utf16, _ => CsvEncoding.Windows1252 },
                })
                : throw new InvalidOperationException("A sheet without cells is not saved as a text.");
        }
        return format is 44 or 45 ? PageOf(book, format == 45) : book.FileOf(formats.First(f => f.Number == format).Ending, known.Password);
    }

    static void Write(VbaFiles files, string path, byte[] bytes)
    {
        using var stream = files.Open(path, FileMode.Create, FileAccess.Write);
        stream.Write(bytes);
    }

    /// <summary>Workbook.Save for a macro.</summary>
    internal async ValueTask SaveAsync(VbaArguments a, Workbook book)
    {
        // One without a file goes into the folder the macro is in, under the name it has.
        var known = Find(book);
        if (book.FileName == null)
            await SaveAsAsync(known, PathOf(a, NameOf(book) + formats.First(f => f.Number == known.Format).Ending), known.Format, null, null, Culture);
        else if (!known.IsReadOnly)
            await SaveAsync(book);
        else
        {
            // One that was opened to be read only is saved elsewhere: where the user says, or, with alerts off, under its name in the folder that is always tried first (measured).
            var path = PathOf(a, NameOf(book));
            await SavedAsync(known, async () =>
            {
                if (DisplayAlerts)
                {
                    var ending = EndingOf(path);
                    if (await Host.ChooseFiles(new ExcelFileQuestion(ExcelFileChoice.Save, "Save As", NameOf(book), [("*" + ending, "*" + ending)])) is not [var chosen, ..])
                        return false;
                    path = chosen;
                }
                Store(known, path, known.Format, Culture);
                return true;
            });
        }
    }

    /// <summary>Workbook.SaveAs and Worksheet.SaveAs: the parameters of Excel.</summary>
    /// <param name="a">The arguments.</param>
    /// <param name="book">The workbook.</param>
    /// <param name="isSheet">Whether it is SaveAs of a sheet, which lacks AccessMode and ConflictResolution.</param>
    /// <summary>Application.Save: saves the workbook in front, under a name where one is given.</summary>
    internal async ValueTask SaveFrontAsync(VbaArguments a)
    {
        var book = active ?? throw ExcelErrors.MethodFailed("Save", "Application");
        if (a.Text(0) is not { Length: > 0 } name)
        {
            await SaveAsync(a, book);
            return;
        }
        var path = PathOf(a, name);
        if (!formats.Any(f => f.Ending == EndingOf(path)))
            path += formats.First(f => f.Number == Find(book).Format).Ending;
        await AskToReplaceAsync(path, book);
        await SaveAsAsync(book, path);
    }

    internal async ValueTask SaveAsAsync(VbaArguments a, Workbook book, bool isSheet = false)
    {
        // Filename, FileFormat, Password, WriteResPassword, ReadOnlyRecommended, CreateBackup, AccessMode, ConflictResolution, AddToMru, TextCodepage, TextVisualLayout, Local
        var known = Find(book);
        // The kind stays what it is where none is said, but a new workbook is one in Office Open XML.
        var format = a.Whole(1, known.Format);
        if (!formats.Any(f => f.Number == format))
            throw ExcelErrors.MethodFailed("SaveAs", "Workbook");
        var name = a.Text(0) ?? book.FileName ?? NameOf(book);
        if (!formats.Any(f => f.Ending == EndingOf(name)))
            name += formats.First(f => f.Number == format).Ending;
        var path = PathOf(a, name);
        await AskToReplaceAsync(path, book);
        if (a.Has(4))
            book.ReadOnlyRecommended = a[4].ToBoolean();
        // xlShared and xlExclusive.
        if (!isSheet && a.Whole(6, 1) is 2 or 3 && book.IsShared == (a[6].ToInt32() == 3))
        {
            try
            {
                if (book.IsShared)
                    book.StopSharing();
                else
                    book.Share();
            }
            catch (InvalidOperationException)
            {
                throw ExcelErrors.ObjectFailed("SaveAs", "Workbook");
            }
        }
        // A text is written the American way unless Local says the user's.
        var isLocal = (isSheet ? 9 : 11) is var place && a.Count > place && a.Flag(place, false);
        try
        {
            await SaveAsAsync(known, path, format, a.Text(2), a.Text(3), isLocal ? Culture : Culture.EnUS);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            throw ExcelErrors.Failed($"The file {path} cannot be written.");
        }
    }

    /// <summary>Asks whether a file that is there may go; with DisplayAlerts off it goes.</summary>
    async ValueTask AskToReplaceAsync(string path, Workbook? book)
    {
        if (!DisplayAlerts || FilesNeeded().Find(path) is not { IsFolder: false } || string.Equals(book?.FileName, path, StringComparison.OrdinalIgnoreCase))
            return;
        // Yes, No and Cancel, with the second as the one that Enter means.
        if (!await ConfirmAsync($"There is a file named '{path}' already. Do you want to replace it?", 3 + 256 + 48, VbaMessageButton.Yes))
            throw ExcelErrors.MethodFailed("SaveAs", "Workbook");
    }

    /// <summary>Workbook.SaveCopyAs: a file with what the workbook holds; the workbook stays the file it was, and unsaved.</summary>
    internal void SaveCopy(VbaArguments a, Workbook book)
    {
        if (!a.Has(0))
            throw ExcelErrors.MethodFailed("SaveCopyAs", "Workbook");
        var known = Find(book);
        Settle(book);
        try
        {
            Write(FilesNeeded(), PathOf(a, a[0].ToText()), Bytes(known, known.Format, Culture));
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            throw ExcelErrors.MethodFailed("SaveCopyAs", "Workbook");
        }
    }

    // ---- Closing

    /// <summary>Workbooks.Close: closes all workbooks, one after the other, until a macro or the user refuses it for one.</summary>
    internal async ValueTask CloseAllAsync()
    {
        foreach (var known in opened.ToArray())
        {
            if (opened.Contains(known) && !await CloseAsync(known.Book, null, null))
                return;
        }
    }

    /// <summary>
    /// Closes a workbook: BeforeClose, whose procedures may refuse it; what was not saved is saved, or not, or the user is asked (<see cref="IExcelHost.Confirm"/>); then it leaves the front and the application, and
    /// the workbook that was in front before comes there again.
    /// </summary>
    /// <param name="book">The workbook.</param>
    /// <param name="saves">Whether changes are saved; the user is asked where nothing is said, if there are any and <see cref="DisplayAlerts"/> is on.</param>
    /// <returns>False where a macro or the user refused it.</returns>
    public ValueTask<bool> CloseAsync(Workbook book, bool? saves = null) => CloseAsync(book, saves, null, false);

    internal ValueTask<bool> CloseAsync(Workbook book, bool? saves, string? path) => CloseAsync(book, saves, path, true);

    async ValueTask<bool> CloseAsync(Workbook book, bool? saves, string? path, bool isMacro)
    {
        var known = Find(book);
        if (!isMacro)
            await RunAutoAsync(book, "Auto_Close");
        if (await RefusedAsync(book, "BeforeClose", "WorkbookBeforeClose"))
            return false;
        if (!book.Saved && saves == null && DisplayAlerts)
        {
            var answer = await Host.Confirm(new VbaMessage($"Do you want to save your changes of '{NameOf(book)}'?", 3 + 48, "Microsoft Excel"));
            if (answer == VbaMessageButton.Cancel)
                return false;
            saves = answer == VbaMessageButton.Yes;
        }
        if (saves == true && !book.Saved)
        {
            if (path != null)
                await SaveAsAsync(known, path, FormatOf(path), null, null, Culture);
            else if (book.FileName != null)
                await SaveAsync(book);
            else
                throw new InvalidOperationException("The workbook has no file yet: it is to be saved under a name.");
        }
        if (!opened.Contains(known))
            return true;
        if (active == book)
        {
            await LeftAsync(book);
            Close(book);
            if (active != null)
                await EnteredAsync(active);
        }
        else
            Close(book);
        return true;
    }
}
