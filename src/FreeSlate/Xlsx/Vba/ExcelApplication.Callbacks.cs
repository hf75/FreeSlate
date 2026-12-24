using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Macros that wait for something: a time (OnTime), a key (OnKey), a sheet that comes to the front (OnSheetActivate and what else is called so). The program has the clock and the keys: it asks when a macro
// is due, and tells of keys.
public sealed partial class ExcelApplication
{
    /// <summary>A macro that waits for its time.</summary>
    /// <param name="Time">When it is to run at the earliest.</param>
    /// <param name="Latest">When it is too late to run it.</param>
    /// <param name="Macro">The macro as the one that asked for it wrote it.</param>
    /// <param name="From">The workbook of the macro that asked.</param>
    sealed record Waiting(DateTime Time, DateTime? Latest, string Macro, Workbook? From);

    /// <summary>Those that wait, the one asked for last at the end.</summary>
    readonly List<Waiting> waiting = [];

    /// <summary>
    /// When the next macro is to run that another gave a time to (Application.OnTime); null where none waits. A program sets a timer for it and calls <see cref="RunDueAsync"/>. The host is told of
    /// another time as of a setting ("OnTime").
    /// </summary>
    public DateTime? NextTime => waiting.Count == 0 ? null : waiting.Min(w => w.Time);

    /// <summary>
    /// Runs the macros whose time has come by the host's clock, by their times, of those of one time the one asked for last first (measured). They run also when a macro calls DoEvents.
    /// </summary>
    /// <returns>How many ran.</returns>
    public async ValueTask<int> RunDueAsync()
    {
        var count = 0;
        while (true)
        {
            var now = Host.Now;
            var next = -1;
            for (var i = waiting.Count - 1; i >= 0; i--)
            {
                if (waiting[i].Time <= now && (next < 0 || waiting[i].Time < waiting[next].Time))
                    next = i;
            }
            if (next < 0)
                return count;
            var due = waiting[next];
            waiting.RemoveAt(next);
            Host.SettingChanged(this, "OnTime");
            if (due.Latest < now)
                continue;
            await RunNamedAsync(due.Macro, due.From);
            count++;
        }
    }

    /// <summary>Application.OnTime: a macro is to run at a time, or no longer (Schedule is False).</summary>
    internal void Schedule(VbaArguments a)
    {
        var time = TimeOf(a[0]);
        var macro = a[1].ToText();
        if (a.Flag(3, true))
            waiting.Add(new Waiting(time, a.Has(2) ? TimeOf(a[2]) : null, macro, BookOf(a.Caller)));
        else
        {
            // Only what was asked for by the same time and the same name is taken back.
            var place = waiting.FindLastIndex(w => Math.Abs((w.Time - time).TotalSeconds) < 0.5 && string.Equals(w.Macro, macro, StringComparison.OrdinalIgnoreCase));
            if (place < 0)
                throw ExcelErrors.ObjectFailed("OnTime", "Application");
            waiting.RemoveAt(place);
        }
        Host.SettingChanged(this, "OnTime");
    }

    /// <summary>A time a macro gives: a date with its time, or a time alone, which is that of today, or of tomorrow where it has passed.</summary>
    DateTime TimeOf(VbaValue value)
    {
        double days;
        try
        {
            days = value.ToDateTime().ToOADate();
        }
        catch (VbaException)
        {
            throw ExcelErrors.ObjectFailed("OnTime", "Application");
        }
        if (days is >= 0 and < 1)
        {
            var now = Host.Now;
            var today = now.Date.AddDays(days);
            return today < now.AddSeconds(-1) ? today.AddDays(1) : today;
        }
        return days is > -600000 and < 2958466 ? DateTime.FromOADate(days) : throw ExcelErrors.ObjectFailed("OnTime", "Application");
    }

    /// <summary>
    /// Application.Wait: the macro goes on when the time has come. The program's clock tells it, and others work meanwhile; where the clock stands still, there is nothing to wait for.
    /// </summary>
    internal async ValueTask WaitAsync(VbaValue until)
    {
        double days;
        try
        {
            days = until.ToDateTime().ToOADate();
        }
        catch (VbaException)
        {
            throw ExcelErrors.ObjectFailed("Wait", "Application");
        }
        var begun = Host.Now;
        var end = days is >= 0 and < 1 ? begun.Date.AddDays(days) : days is > 1 and < 2958466 ? DateTime.FromOADate(days) : begun;
        for (var now = begun; now < end;)
        {
            await Task.Delay(TimeSpan.FromMilliseconds(Math.Clamp((end - now).TotalMilliseconds, 1, 50)));
            var later = Host.Now;
            if (later == now)
                return;
            now = later;
        }
    }

    // ---- Keys

    readonly Dictionary<string, (string Macro, Workbook? From)> keys = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Application.OnKey: a macro for a key; an empty name for a key that does nothing, none for what the key does usually.</summary>
    internal void SetKey(VbaArguments a)
    {
        var key = Keys.Read(a[0].ToText()) ?? throw ExcelErrors.ObjectFailed("OnKey", "Application");
        if (a.Has(1))
            keys[key] = (a[1].ToText(), BookOf(a.Caller));
        else
            keys.Remove(key);
        Host.SettingChanged(this, "OnKey");
    }

    /// <summary>The keys macros took (Application.OnKey), in Excel's notation: "^+T" for Ctrl+Shift+T, "%{F4}" for Alt+F4.</summary>
    public IReadOnlyCollection<string> AssignedKeys => keys.Keys;

    /// <summary>
    /// The user pressed a key: runs the macro that waits for it, by Application.OnKey or as the shortcut key of a macro (<see cref="ExcelMacro.ShortcutKey"/>). A program calls it before it does itself
    /// what the key means.
    /// </summary>
    /// <param name="key">The key in Excel's notation: "^t" for Ctrl+T, "^+t" with Shift, "%{F4}" for Alt+F4, "{F2}".</param>
    /// <returns>True where a macro ran, or where a macro switched the key off: then the program does nothing more.</returns>
    /// <exception cref="FormatException">That is no key.</exception>
    public async ValueTask<bool> PressAsync(string key)
    {
        ArgumentNullException.ThrowIfNull(key);
        var known = Keys.Read(key) ?? throw new FormatException($"'{key}' is no key.");
        if (keys.TryGetValue(known, out var own))
        {
            if (own.Macro.Length > 0)
                await RunNamedAsync(own.Macro, own.From);
            return true;
        }
        foreach (var macro in Macros)
        {
            if (macro.ShortcutKey is not { } letter || Keys.Read(char.IsUpper(letter) ? $"^+{char.ToLowerInvariant(letter)}" : $"^{letter}") != known)
                continue;
            await RunAsync(macro.Workbook, macro.Name, [], default);
            return true;
        }
        return false;
    }

    /// <summary>Keys as macros write them.</summary>
    static class Keys
    {
        /// <summary>The names of keys in braces, those that mean one key in a row.</summary>
        static readonly string[][] names =
        [
            ["BACKSPACE", "BS", "BKSP"], ["BREAK"], ["CAPSLOCK"], ["CLEAR"], ["DELETE", "DEL"], ["DOWN"], ["END"], ["ENTER"], ["ESCAPE", "ESC"], ["HELP"], ["HOME"], ["INSERT", "INS"], ["LEFT"], ["NUMLOCK"],
            ["PGDN"], ["PGUP"], ["RETURN"], ["RIGHT"], ["SCROLLLOCK"], ["TAB"], ["UP"], ["F1"], ["F2"], ["F3"], ["F4"], ["F5"], ["F6"], ["F7"], ["F8"], ["F9"], ["F10"], ["F11"], ["F12"], ["F13"], ["F14"], ["F15"],
        ];

        /// <summary>A key in one way of writing: "+", "^" and "%" in this order before it, its first name; null for what is none.</summary>
        public static string? Read(string text)
        {
            var (shift, control, alt) = (false, false, false);
            var place = 0;
            while (place < text.Length - 1 && text[place] is '+' or '^' or '%')
            {
                shift |= text[place] == '+';
                control |= text[place] == '^';
                alt |= text[place] == '%';
                place++;
            }
            var rest = text[place..];
            string name;
            if (rest is ['{', _, .., '}'])
            {
                var inner = rest[1..^1];
                if (names.FirstOrDefault(n => n.Contains(inner, StringComparer.OrdinalIgnoreCase)) is { } known)
                    name = "{" + known[0] + "}";
                else if (inner.Length == 1)
                    name = inner;
                else
                    return null;
            }
            else if (rest == "~")
                name = "{RETURN}";
            else if (rest.Length == 1)
                name = rest;
            else
                return null;
            return (shift ? "+" : "") + (control ? "^" : "") + (alt ? "%" : "") + name;
        }
    }

    // ---- Macros of old for what the user does

    readonly Dictionary<(object Of, string Name), (string Macro, Workbook? From)> assigned = [];

    /// <summary>The macro a property like OnSheetActivate names, as Excel gives it back: behind the workbook's whole name.</summary>
    /// <param name="of">What has the property: the application, a workbook, a sheet, a window.</param>
    /// <param name="name">The property.</param>
    internal string MacroFor(object of, string name) =>
        assigned.TryGetValue((of, name), out var there) ? there.Macro.Contains('!') || there.From is not { } from ? there.Macro : $"'{from.FileName ?? NameOf(from)}'!{there.Macro}" : "";

    /// <summary>Sets such a property; an empty name takes the macro away.</summary>
    internal void SetMacroFor(object of, string name, string macro, Workbook? from)
    {
        if (macro.Length == 0)
            assigned.Remove((of, name));
        else
            assigned[(of, name)] = (macro, from);
    }

    /// <summary>Runs what such properties name for something the user did: that of the thing itself, or of its workbook or of the application. Nothing for what macros do (measured).</summary>
    async ValueTask RunAssignedAsync(string name, params object[] of)
    {
        if (assigned.Count == 0 || running > 0)
            return;
        foreach (var one in of)
        {
            if (!assigned.TryGetValue((one, name), out var there))
                continue;
            await RunNamedAsync(there.Macro, there.From);
            return;
        }
    }

    /// <summary>Runs a macro a text names, with arguments where it has some ("'Report 5, ""x""'"), in the workbook of the macro that named it.</summary>
    async ValueTask<VbaValue> RunNamedAsync(string macro, Workbook? from)
    {
        from = from != null && opened.Exists(o => o.Book == from) ? from : null;
        if (MacroSheetOf(macro, from) is { } own)
            return await RunSheetAsync(own.Book, own.Start, macro, [], default);
        var (book, procedure, arguments) = CallOf(macro, from);
        return await RunAsync(book, procedure, arguments, default);
    }

    /// <summary>
    /// What a macro's name means that may have arguments behind it, for which it stands in quotation marks: "'LaterWith 5'", "Tools.xlsm!'Fill ""x"", 3'". The arguments are numbers, texts in double quotation marks and truth values.
    /// </summary>
    (Workbook Book, string Procedure, VbaValue[] Arguments) CallOf(string macro, Workbook? from)
    {
        var trimmed = macro.Trim();
        // "'Name.xlsm'!Macro" begins with a quotation mark too.
        var mark = BookMark(trimmed);
        var (prefix, call) = mark < 0 ? ("", trimmed) : (trimmed[..(mark + 1)], trimmed[(mark + 1)..]);
        if (call is ['\'', .., '\''] && call.Length > 1)
            call = call[1..^1].Trim();
        var end = call.AsSpan().IndexOfAny(' ', '(');
        var arguments = new List<VbaValue>();
        if (end > 0)
        {
            var rest = call[end..].Trim();
            if (rest is ['(', .., ')'])
                rest = rest[1..^1];
            foreach (var part in Parts(rest))
                arguments.Add(ValueOf(part.Trim()));
            call = call[..end];
        }
        var (book, procedure) = MacroOf(prefix + call, from);
        return (book, procedure, [.. arguments]);

        static VbaValue ValueOf(string part)
        {
            if (part is ['"', .., '"'] && part.Length > 1)
                return part[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal);
            if (part.Equals("True", StringComparison.OrdinalIgnoreCase) || part.Equals("False", StringComparison.OrdinalIgnoreCase))
                return part.Equals("True", StringComparison.OrdinalIgnoreCase);
            if (part.Length == 0)
                return VbaValue.Missing;
            if (int.TryParse(part, System.Globalization.NumberStyles.AllowLeadingSign, System.Globalization.CultureInfo.InvariantCulture, out var whole))
                return whole;
            return double.TryParse(part, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var number) ? number : part;
        }

        static IEnumerable<string> Parts(string text)
        {
            var (begin, quoted) = (0, false);
            for (var i = 0; i < text.Length; i++)
            {
                if (text[i] == '"')
                    quoted = !quoted;
                else if (text[i] == ',' && !quoted)
                {
                    yield return text[begin..i];
                    begin = i + 1;
                }
            }
            yield return text[begin..];
        }
    }

    /// <summary>Where the "!" stands behind the name of a workbook, which may stand in quotation marks; -1 where there is none.</summary>
    static int BookMark(string macro)
    {
        var quoted = false;
        for (var i = 0; i < macro.Length; i++)
        {
            if (macro[i] == '\'')
                quoted = !quoted;
            else if (macro[i] == '!' && !quoted)
                return i;
            else if (macro[i] == '"')
                return -1;
        }
        return -1;
    }
}
