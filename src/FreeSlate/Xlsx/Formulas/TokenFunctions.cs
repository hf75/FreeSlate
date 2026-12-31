using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// What the tokens of a call need to know of the function: its number in the format or the name it is called by, and
/// how its arguments and its result are taken, which decides the classes of the tokens in them.
/// </summary>
sealed class TokenFunction
{
    /// <summary>What a result is by its nature.</summary>
    public enum Gives : byte
    {
        /// <summary>A reference where one is taken, else an array: what a cell spills (A1#).</summary>
        Spill,

        /// <summary>One value (ABS), of the class the place asks for.</summary>
        Value,

        /// <summary>Several values (MMULT): an array where the place takes one.</summary>
        Array,

        /// <summary>Perhaps a reference (INDEX, IF, a function of the user's): one where the place takes references.</summary>
        Reference,

        /// <summary>A value wherever it stands: what LAMBDA gives.</summary>
        Always,
    }

    /// <summary>The functions whose calls have a shape of their own.</summary>
    public enum Shape : byte { Plain, If, Choose, IfError, Sum, Single }

    /// <summary>The function's number in the format; 255 for one called by name.</summary>
    public int Number = ByName;

    /// <summary>One of the commands of macro sheets, which have numbers of their own.</summary>
    public bool Command;

    /// <summary>Whether the format fixes the number of arguments, so that the token does not say it.</summary>
    public bool Fixed;

    public int Least, Most = 255;

    /// <summary>The name a call by name names.</summary>
    public string Name = "";

    /// <summary>A function of the former Analysis ToolPak, which .xls files call as an add-in's.</summary>
    public bool AddIn;

    /// <summary>Excel calculates the formula every time it calculates.</summary>
    public bool Volatile;

    /// <summary>A function .xls files cannot call at all: Excel puts #VALUE! in place of the whole formula (LET and LAMBDA, and so what takes one).</summary>
    public bool Unknown;

    public Gives Result = Gives.Reference;
    public Shape Form;

    string head = "", tail = "w";

    public const int ByName = 0xFF;

    /// <summary>How an argument is taken, by the letters of <see cref="Function.Class"/>.</summary>
    public char Class(int index, int count)
    {
        // The last argument of SWITCH, where it stands alone, is what it gives when nothing matches.
        if (lastAlone && index == count - 1)
            return 'w';
        return index < head.Length ? head[index] : tail.Length > 0 ? tail[(index - head.Length) % tail.Length] : head.Length > 0 ? head[^1] : 'v';
    }

    bool lastAlone;

    TokenFunction Taking(string classes)
    {
        var plus = classes.IndexOf('+');
        (head, tail) = plus < 0 ? (classes, "") : (classes[..plus], classes[(plus + 1)..]);
        return this;
    }

    /// <summary>
    /// The functions whose arguments or results Excel's tokens class otherwise than the letters say that were measured
    /// from how it calculates, and the ones the engine's table does not have. Measured from the tokens Excel writes for
    /// each function with a cell, an area, a sum of areas, a function's result, a function's reference, a name and an
    /// array constant in the place of each argument, in a cell, in an array formula, inside SUMPRODUCT and inside SUM.
    /// The result: v one value, a an array, r a reference, l a value always.
    /// </summary>
    static readonly Dictionary<string, (string Classes, char Result)> measured = new(StringComparer.OrdinalIgnoreCase)
    {
        ["AGGREGATE"] = ("vvax+F", 'v'), ["BYCOL"] = ("aw", 'a'), ["BYROW"] = ("aw", 'a'), ["CHOOSE"] = ("T+w", 'r'),
        ["CUBEKPIMEMBER"] = ("+v", 'v'), ["CUBEMEMBER"] = ("vRv", 'v'), ["CUBEMEMBERPROPERTY"] = ("+v", 'v'),
        ["CUBERANKEDMEMBER"] = ("+v", 'v'), ["CUBESET"] = ("vRvvv", 'v'), ["CUBESETCOUNT"] = ("v", 'v'), ["CUBEVALUE"] = ("v+R", 'v'),
        ["DETECTLANGUAGE"] = ("+v", 'v'), ["DROP"] = ("aVV", 'r'), ["FILTER"] = ("aaT", 'a'), ["FILTERXML"] = ("ww", 'r'),
        ["FORECAST.ETS"] = ("vaavvv", 'v'), ["FORECAST.ETS.CONFINT"] = ("vaavvvv", 'v'), ["FORECAST.ETS.SEASONALITY"] = ("aavv", 'v'),
        ["FORECAST.ETS.STAT"] = ("aavvvv", 'v'), ["FREQUENCY"] = ("aa", 'a'), ["GROUPBY"] = ("aAwvvAAv", 'a'), ["GROWTH"] = ("aaaB", 'a'),
        ["HLOOKUP"] = ("VwwV", 'v'), ["HYPERLINK"] = ("VT", 'v'), ["IF"] = ("Tww", 'r'), ["IFERROR"] = ("Tw", 'v'), ["IFNA"] = ("Tw", 'v'),
        ["IFS"] = ("+Tw", 'r'), ["IMAGE"] = ("+v", 'v'), ["IRR"] = ("av", 'v'), ["LAMBDA"] = ("+w", 'l'), ["LET"] = ("+w", 'r'),
        ["LINEST"] = ("aaBB", 'a'), ["LOGEST"] = ("aaBB", 'a'), ["MAKEARRAY"] = ("VVw", 'a'), ["MAP"] = ("a+w", 'a'), ["MIRR"] = ("avv", 'v'),
        ["PIVOTBY"] = ("aaAwvvAvAAv", 'a'), ["REDUCE"] = ("waw", 'r'), ["RTD"] = ("+v", 'v'), ["SCAN"] = ("waw", 'a'), ["SINGLE"] = ("R", 'r'),
        ["STOCKHISTORY"] = ("+V", 'a'), ["SWITCH"] = ("T+Tw", 'r'), ["TAKE"] = ("aVV", 'r'), ["TRANSLATE"] = ("+v", 'v'), ["TREND"] = ("aaaB", 'a'),
        ["VLOOKUP"] = ("VwwV", 'v'), ["WEBSERVICE"] = ("v", 'v'), ["XLOOKUP"] = ("VaawVV", 'r'),
    };

    /// <summary>The functions of the format as they are called by the name a file writes, found once each.</summary>
    static readonly System.Collections.Concurrent.ConcurrentDictionary<string, TokenFunction> xlsb = new(StringComparer.OrdinalIgnoreCase), xls = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What the tokens need to know of the function a formula calls by a name, as files write names (_xlfn.CONCAT).</summary>
    public static TokenFunction Of(string name, TokenFormat format)
    {
        var known = format == TokenFormat.Xlsb ? xlsb : xls;
        if (known.TryGetValue(name, out var function))
            return function;
        function = Find(name, format);
        // Names are the files': what is kept of them is bounded.
        if (known.Count < 4096)
            known.TryAdd(name, function);
        return function;
    }

    static TokenFunction Find(string name, TokenFormat format)
    {
        var made = new TokenFunction { Name = name };
        if (name.StartsWith(Openable.Mark, StringComparison.OrdinalIgnoreCase))
        {
            // A function of the user's that is named as one of Excel's: the tokens tell them apart, the name goes without the mark.
            made.Name = name[Openable.Mark.Length..];
            return made;
        }
        var plain = name;
        var marked = false;
        foreach (var prefix in (ReadOnlySpan<string>)["_xlfn.", "_xlws."])
        {
            if (plain.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                (plain, marked) = (plain[prefix.Length..], true);
        }
        // The two that share their names with commands of macro sheets, and Python, have a mark more, which other programs forget.
        if (marked && plain.ToUpperInvariant() is "FILTER" or "SORT" or "PY")
            made.Name = "_xlfn._xlws." + plain;
        var function = Functions.Find(plain);
        var exception = measured.TryGetValue(plain, out var own);
        if (function == null && !exception)
            return Numbered(made, name, format, bare: false);
        if (exception)
        {
            made.Taking(own.Classes);
            made.Result = own.Result switch { 'r' => Gives.Reference, 'a' => Gives.Array, 'l' => Gives.Always, _ => Gives.Value };
        }
        else
        {
            made.Taking(function!.Classes);
            made.Result = function.Is(FunctionFlags.Reference) ? Gives.Reference : function.Is(FunctionFlags.Array) ? Gives.Array : Gives.Value;
        }
        var upper = plain.ToUpperInvariant();
        made.lastAlone = upper == "SWITCH";
        // Measured: these count as volatile to the tokens, SHEET, SHEETS and FORMULATEXT too.
        made.Volatile = function?.Is(FunctionFlags.Volatile) == true || upper is "SHEET" or "SHEETS" or "FORMULATEXT";
        if (upper == "ANCHORARRAY")
            made.Result = Gives.Spill;
        made.Form = upper switch { "IF" => Shape.If, "CHOOSE" => Shape.Choose, "IFERROR" => Shape.IfError, "SUM" => Shape.Sum, "SINGLE" => Shape.Single, _ => Shape.Plain };
        made.Unknown = format == TokenFormat.Xls && upper is "LET" or "LAMBDA";
        // ISO.CEILING, NETWORKDAYS.INTL and WORKDAY.INTL stand without a mark in .xlsx files, though the binary formats have no number for them.
        return Numbered(made, marked ? plain : name, format, bare: !marked && function != null && TypedFormula.Stored(function.Name) == function.Name);
    }

    /// <summary>Gives the function its number where the format has one, else the name it is called by there.</summary>
    static TokenFunction Numbered(TokenFunction made, string name, TokenFormat format, bool bare)
    {
        if (format == TokenFormat.Xlsb)
        {
            var number = Xlsb.Functions.Number(name, command: false);
            // FILTER is a command of macro sheets, _xlfn._xlws.FILTER the function.
            made.Command = number < 0 && !made.Name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase) && (number = Xlsb.Functions.Number(name, command: true)) >= 0;
            if (number < 0 || number == ByName)
            {
                if (bare)
                    made.Name = "_xlfn." + name.ToUpperInvariant();
                return made;
            }
            made.Number = number;
            (made.Least, made.Most) = Xlsb.Functions.Arguments(number, made.Command);
            made.Fixed = !made.Command && made.Least == made.Most;
            return made;
        }
        // RTD and the functions of the Thai Excel have numbers in the older format too, but Excel calls them by their names there.
        var real = name.ToUpperInvariant() is "RTD" or "BAHTTEXT" or "THAIDAYOFWEEK" or "THAIDIGIT" or "THAIMONTHOFYEAR" or "THAINUMSOUND" or "THAINUMSTRING" or "THAISTRINGLENGTH"
            or "ISTHAIDIGIT" or "ROUNDBAHTDOWN" or "ROUNDBAHTUP" or "THAIYEAR";
        if (!real && Xls.FunctionTable.Of(Xls.FunctionTable.Number(name)) is { } old)
        {
            made.Number = Xls.FunctionTable.Number(name);
            (made.Least, made.Most) = (old.Least, old.Most);
            made.Fixed = old.Least == old.Most;
            return made;
        }
        // The ones Excel 2007 took over from the Analysis ToolPak have the numbers 384 to 476 there, HEX2BIN to FVSCHEDULE.
        var later = Xlsb.Functions.Number(name, command: false);
        made.AddIn = later is >= 384 and <= 476;
        // COUNTIFS, IFERROR, CUBEVALUE and the others Excel 2007 brought are functions of the future to the older format.
        if (!made.AddIn && (bare || later >= 0 && later != ByName || real) && !made.Name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase))
            made.Name = "_xlfn." + name.ToUpperInvariant();
        return made;
    }
}
