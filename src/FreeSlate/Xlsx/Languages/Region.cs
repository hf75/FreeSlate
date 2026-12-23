using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// What Windows says of a region: the separators, the currency, how dates and times are written, the names of months
/// and days. Excel takes from there how numbers, money and dates are written, whatever language it speaks itself. The
/// table (regions.txt) comes from Windows' own data and is read when a region is first asked for, so the engine
/// answers alike on every machine and in a browser.
/// </summary>
sealed class Region
{
    /// <summary>The region's name as the web names it, its language first: "fr-CA".</summary>
    public readonly string Name;

    /// <summary>The number Windows gives the region, which format codes name it by ([$-C0C]); 0 for one that has none of its own.</summary>
    public readonly int Number;

    public readonly char Decimal, Group;

    /// <summary>What separates the parts of a list. Where that is the decimal separator, Excel takes the semicolon (documented for the wizard of functions, not measured).</summary>
    public readonly char List;

    public readonly string Currency;

    /// <summary>Where the currency stands with a positive number: 0 before it, 1 after it, 2 and 3 the same with a blank between.</summary>
    public readonly int Positive;

    /// <summary>
    /// How a negative amount is written, by Windows' numbers: 0 ($1), 1 -$1, 2 $-1, 3 $1-, 4 (1$), 5 -1$, 6 1-$, 7 1$-,
    /// 8 -1 $, 9 -$ 1, 10 1 $-, 11 $ 1-, 12 $ -1, 13 1- $, 14 ($ 1), 15 (1 $).
    /// </summary>
    public readonly int Negative;

    /// <summary>The ways the region writes a date and a time, in Windows' letters: "dd.MM.yyyy", "dddd, d. MMMM yyyy", "HH:mm", "HH:mm:ss".</summary>
    public readonly string ShortDate, LongDate, ShortTime, LongTime;

    /// <summary>
    /// What stands between the parts of the short date and of a time. It is one sign: the blank behind the point of a
    /// Slovak date ("1. 5. 2026") is a character of its own, as workbooks of Hungarian Excel have it, whose short date
    /// is "yyyy/\ m/\ d\." in the file.
    /// </summary>
    public readonly char DateSeparator, TimeSeparator;

    /// <summary>What ends the short date behind its last part: the point in Croatian ("1.5.2026."), " г." in Bulgarian; else nothing.</summary>
    public readonly string DateEnd;

    public readonly DateNames Names;

    /// <summary>The names Excel shows for the region's number in a format code ([$-405]mmm): Windows' own but where the table says otherwise (measured).</summary>
    public readonly DateNames Tagged;

    Region(string line, Table table)
    {
        var parts = line.Split('\t');
        Name = parts[0];
        var number = int.Parse(parts[1], NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        Number = number == NoNumber ? 0 : number;
        (Decimal, Group, List) = (Sign(parts[2][0]), Sign(parts[2][1]), Sign(parts[2][2]));
        if (List == Decimal)
            List = ';';
        Currency = parts[3];
        var places = parts[4].Split(' ');
        Positive = int.Parse(places[0], NumberStyles.None, CultureInfo.InvariantCulture);
        Negative = int.Parse(places[1], NumberStyles.None, CultureInfo.InvariantCulture);
        (ShortDate, LongDate, ShortTime, LongTime) = (parts[5], parts[6], parts[7], parts[8]);
        DateSeparator = Between(ShortDate, "dMy") ?? '/';
        TimeSeparator = Between(LongTime, "Hhms") ?? ':';
        DateEnd = ShortDate[(ShortDate.AsSpan().LastIndexOfAny("dMy") + 1)..].Replace("'", "", StringComparison.Ordinal);
        Names = table.Named(parts[11], parts[9], parts[10]);
        Tagged = table.Tagged(Number, Names);

        static char Sign(char c) => c switch { '_' => '\u00A0', '~' => '\u202F', _ => c };
    }

    /// <summary>The sign behind the first of a pattern's parts that are written with the given letters, where another follows.</summary>
    static char? Between(string pattern, string letters)
    {
        var from = pattern.AsSpan().IndexOfAny(letters);
        while (from >= 0 && from < pattern.Length && letters.Contains(pattern[from]))
            from++;
        var to = from;
        while (to >= 0 && to < pattern.Length && !letters.Contains(pattern[to]))
            to++;
        return from >= 0 && to < pattern.Length && to > from ? pattern[from] : null;
    }

    /// <summary>Whether a date begins with its year, and whether its day stands before its month.</summary>
    public bool YearFirst => ShortDate.IndexOf('y') < ShortDate.IndexOf('M');

    public bool DayFirst => ShortDate.IndexOf('d') < ShortDate.IndexOf('M');

    /// <summary>Whether the short date writes a day below ten with two digits, and the short time an hour.</summary>
    public bool TwoDigitDay => ShortDate.Contains("dd", StringComparison.Ordinal);

    public bool TwoDigitHour => ShortTime.Contains("HH", StringComparison.Ordinal) || ShortTime.Contains("hh", StringComparison.Ordinal);

    /// <summary>
    /// One of Windows' patterns as a format code in the notation of files: "d. MMMM yyyy" is "d. mmmm yyyy", "h:mm tt" is
    /// "h:mm AM/PM". The era, which Excel shows as nothing, goes. The separators of dates and times stand for whatever
    /// the region has there where <paramref name="separators"/> says so: "dd.MM.yyyy" is "dd/mm/yyyy" then.
    /// </summary>
    public string Code(string pattern, bool separators)
    {
        var code = new StringBuilder(pattern.Length + 8);
        var i = 0;
        while (i < pattern.Length)
        {
            var c = pattern[i];
            var run = 1;
            while (i + run < pattern.Length && pattern[i + run] == c)
                run++;
            switch (c)
            {
                case '\'':
                {
                    var end = pattern.IndexOf('\'', i + 1);
                    if (end < 0)
                        end = pattern.Length;
                    foreach (var literal in pattern.AsSpan(i + 1, end - i - 1))
                        Literal(literal);
                    i = end + 1;
                    continue;
                }
                case 'd' or 's':
                    code.Append(c, run);
                    break;
                case 'M' or 'H':
                    code.Append(char.ToLowerInvariant(c), run);
                    break;
                case 'm' or 'h':
                    code.Append(c, run);
                    break;
                case 'y':
                    code.Append('y', run <= 2 ? 2 : 4);
                    break;
                case 't':
                    code.Append("AM/PM");
                    break;
                case 'g':
                    // The blank after the era goes with it.
                    if (i + run < pattern.Length && pattern[i + run] == ' ')
                        run++;
                    break;
                default:
                    if (separators && code.Length > 0 && Stands(DateSeparator, "dMy"))
                        code.Append('/');
                    else if (Stands(TimeSeparator, "Hhms"))
                        code.Append(':');
                    else
                        Literal(c);
                    run = 1;
                    break;
            }
            i += run;
        }
        return code.ToString();

        // A separator between two parts of its kind, with a blank behind it or without.
        bool Stands(char separator, string letters)
        {
            var next = i + 1;
            while (next < pattern.Length && pattern[next] == ' ')
                next++;
            return pattern[i] == separator && i > 0 && letters.Contains(pattern[i - 1]) && next < pattern.Length && letters.Contains(pattern[next]);
        }

        void Literal(char literal)
        {
            if (char.IsLetter(literal) || literal is '/' or ':' or '\\' or '"' or '[' or ']' or '*' or '_' or '@' or '#' or '?' or ';' or '%')
                code.Append('\\');
            code.Append(literal);
        }
    }

    /// <summary>The number Windows gives every region that has none of its own.</summary>
    const int NoNumber = 0x1000;

    static readonly Lazy<Table> table = new(() => new Table());

    /// <summary>The names of the regions there are.</summary>
    public static IReadOnlyList<string> All => table.Value.All;

    /// <summary>The region of a name ("fr-CA", in capital or small letters); null for a name the table does not have.</summary>
    public static Region? Of(string name) => table.Value.Of(name);

    /// <summary>The region of a number (0x40C); null for a number the table does not have.</summary>
    public static Region? Of(int number) => table.Value.Of(number);

    /// <summary>
    /// The names Excel shows for a language's number alone ([$-C]mmm), which are the low ten bits of its regions' numbers:
    /// those of its main region, or its own where the table has them; null for a number without names. The months beside a
    /// day are those of the flag that asks for them ([$-FC19]d mmmm), none where Excel shows the user's then.
    /// </summary>
    public static DateNames? OfLanguage(int language) => table.Value.OfLanguage(language);

    /// <summary>The main region of a language by its name alone ("fr"); null for a language without data.</summary>
    public static Region? Main(string language) => table.Value.Main(language);

    /// <summary>
    /// The region meant by a name the table may not have: the region itself, the language's in the country the name
    /// ends with ("zh-Hans-CN" is "zh-CN"), or the language's main one ("fr", "fr-XX"); null for a language without data.
    /// </summary>
    public static Region? Nearest(string name)
    {
        var regions = table.Value;
        if (regions.Of(name) is { } exact)
            return exact;
        var parts = name.Split('-', '_');
        if (parts[0].Equals("no", StringComparison.OrdinalIgnoreCase))
            parts[0] = "nb";
        for (var i = parts.Length - 1; i > 0; i--)
        {
            if (parts[i].Length is 2 or 3 && regions.Of(parts[0] + "-" + parts[i]) is { } inCountry)
                return inCountry;
        }
        if (parts.Length > 1 && parts[0].Equals("zh", StringComparison.OrdinalIgnoreCase) && parts[1].Equals("Hant", StringComparison.OrdinalIgnoreCase))
            return regions.Of("zh-TW");
        return regions.Main(parts[0]);
    }

    /// <summary>The table as it lies in the engine: lines, of which only those asked for are taken apart.</summary>
    sealed class Table
    {
        readonly List<string> all = [];
        readonly Dictionary<string, string> lines = new(StringComparer.OrdinalIgnoreCase), names = new(StringComparer.Ordinal), main = new(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<int, string> numbers = [], tagged = [];
        readonly Dictionary<string, Region> read = new(StringComparer.OrdinalIgnoreCase);

        public Table()
        {
            using var stream = typeof(Region).Assembly.GetManifestResourceStream("xlsx-regions.txt") ?? throw new InvalidOperationException("The engine was built without its table of regions.");
            using var reader = new StreamReader(stream, Encoding.UTF8);
            while (reader.ReadLine() is { } line)
            {
                if (line.Length == 0 || line[0] == '#')
                    continue;
                var tab = line.IndexOf('\t');
                if (line[0] == '=')
                {
                    names[line[1..tab]] = line[(tab + 1)..];
                    continue;
                }
                if (line[0] == '!')
                {
                    tagged[int.Parse(line.AsSpan(1, tab - 1), NumberStyles.HexNumber, CultureInfo.InvariantCulture)] = line[(tab + 1)..];
                    continue;
                }
                var name = line[..tab];
                all.Add(name);
                lines[name] = line;
                main.TryAdd(name[..name.IndexOf('-')], name);
                var number = line[(tab + 1)..line.IndexOf('\t', tab + 1)];
                if (int.Parse(number, NumberStyles.HexNumber, CultureInfo.InvariantCulture) is var known && known != NoNumber)
                    numbers.TryAdd(known, name);
            }
        }

        public IReadOnlyList<string> All => all;

        public Region? Of(string name)
        {
            lock (read)
            {
                if (!read.TryGetValue(name, out var region) && lines.TryGetValue(name, out var line))
                    read[name] = region = new Region(line, this);
                return region;
            }
        }

        public Region? Of(int number) => numbers.TryGetValue(number, out var name) ? Of(name) : null;

        public Region? Main(string language) => main.TryGetValue(language, out var name) ? Of(name) : null;

        public DateNames? OfLanguage(int language)
        {
            // Croatian, Bosnian and Serbian share a number, which is Croatia's (measured); of several regions else the
            // table's first, which is the language's main one.
            var region = Of(0x41A);
            if (language != 0x1A)
            {
                region = null;
                foreach (var name in all)
                {
                    var line = lines[name];
                    var tab = line.IndexOf('\t');
                    var number = int.Parse(line.AsSpan(tab + 1, line.IndexOf('\t', tab + 1) - tab - 1), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                    if (number != NoNumber && (number & 0x3FF) == language)
                    {
                        region = Of(name);
                        break;
                    }
                }
            }
            if (region == null && !tagged.ContainsKey(language))
                return null;
            // Excel has another form of the months beside a day for these languages (measured for all): Russian,
            // Ukrainian, Belarusian, Lithuanian and Kannada, and for those the table tells.
            var names = Tagged(language, region?.Tagged ?? DateNames.English);
            return region != null && language is 0x19 or 0x22 or 0x23 or 0x27
                ? new DateNames(names.Months, names.ShortMonths, names.Days, names.ShortDays, names.Am, names.Pm, region!.Names.MonthsOfDay) : names;
        }

        /// <summary>A region's names with what Excel shows otherwise for a number.</summary>
        public DateNames Tagged(int number, DateNames own)
        {
            if (!tagged.TryGetValue(number, out var line))
                return own.MonthsOfDay == own.Months ? own : new DateNames(own.Months, own.ShortMonths, own.Days, own.ShortDays, own.Am, own.Pm);
            var parts = line.Split('\t');
            return new DateNames(Part(0, own.Months), Part(1, own.ShortMonths), Part(2, own.Days), Part(3, own.ShortDays),
                parts[4].Length > 0 ? parts[4] : own.Am, parts[5].Length > 0 ? parts[5] : own.Pm,
                parts.Length < 7 ? null : parts[6] == "user" ? [] : parts[6].Split('|'));

            string[] Part(int at, string[] otherwise) => parts[at].Length > 0 ? parts[at].Split('|') : otherwise;
        }

        /// <summary>The names of a set, with the words for the halves of a day; AM and PM where the region has none.</summary>
        public DateNames Named(string set, string am, string pm)
        {
            var parts = names[set].Split('\t');
            var (months, shortMonths) = (parts[0].Split('|'), parts[2].Split('|'));
            return new DateNames(months, shortMonths, parts[4].Split('|'), parts[5].Split('|'), am.Length > 0 ? am : "AM", pm.Length > 0 ? pm : "PM",
                parts[1].Length > 0 ? parts[1].Split('|') : months, parts[3].Length > 0 ? parts[3].Split('|') : shortMonths);
        }
    }
}
