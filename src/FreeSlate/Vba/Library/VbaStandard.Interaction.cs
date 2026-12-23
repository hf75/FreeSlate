namespace FreeSlate.Vba.Library;

/// <summary>
/// The functions that reach the user and the world around a program: all of them ask the host (<see cref="IVbaHost"/>), which refuses what it does not allow.
/// </summary>
static partial class VbaStandard
{
    static void DescribeInteraction(VbaModuleBuilder m)
    {
        m.Sub("AppActivate(Title, [Wait])", async a => await a.Host.Activate(a[0], a.Has(1) && a[1]), "Brings the window of a program to the front.");
        m.Sub("Beep", a => a.Host.Beep(), "A sound.");
        m.Function("CallByName(Object As Object, ProcName As String, CallType As VbCallType, ParamArray Args() As Any)", async a =>
        {
            var target = a[0].AsObject ?? throw VbaErrors.Invalid();
            var kinds = Long(a, 2) switch
            {
                1 => VbaMemberKinds.Method,
                2 => VbaMemberKinds.Get,
                3 => VbaMemberKinds.Method | VbaMemberKinds.Get,
                4 => VbaMemberKinds.Let,
                8 => VbaMemberKinds.Set,
                _ => throw VbaErrors.Raise(VbaErrors.NoSuchMember),
            };
            return await a.Machine.CallAsync(target, Text(a, 1), kinds, a.From(3));
        }, "Calls a member of an object by a name the program has as a text.");
        m.Function("Choose(Index As Single, ParamArray Choice() As Any)", a => Math.Truncate(a[0].Number) is >= 1 and var index && index < a.Count ? VbaRecord.CopyOf(a[(int)index]) : VbaValue.Null, "The value at a place in a list.");
        Same(m, "Command", "", a => a.Host.CommandLine, "What the program was started with.");
        m.Function("CreateObject(Class As String, [ServerName As String = \"\"])", a => a.Machine.CreateObject(Text(a, 0), Text(a, 1)), "An object of a class by its name: \"Scripting.Dictionary\".");
        m.Sub("DeleteSetting(AppName As String, [Section], [Key])", a =>
        {
            var (section, key) = (a.Has(1) ? Text(a, 1) : null, a.Has(2) ? Text(a, 2) : null);
            if (section == null && key != null)
                throw VbaErrors.Invalid();
            a.Host.SaveSetting(Text(a, 0), section, key, null);
        }, "Takes away what SaveSetting saved.");
        m.Function("DoEvents As Integer", async a =>
        {
            await a.Machine.Dialogs.DoEventsAsync();
            return VbaValue.Integer(0);
        }, "Lets the program around the macro work.");
        Same(m, "Environ", "Expression", a =>
        {
            if (a[0].kind == VbaKind.String)
                return a.Host.GetEnvironment(a[0].Characters) ?? "";
            var names = a.Host.EnvironmentNames;
            return Long(a, 0) is >= 1 and var number ? number <= names.Count ? names[number - 1] + "=" + a.Host.GetEnvironment(names[number - 1]) : "" : throw VbaErrors.Invalid();
        }, "A variable of the environment by its name, or by its number with its name.");
        m.Function("GetAllSettings(AppName As String, Section As String)", a =>
        {
            var settings = a.Host.GetSettings(Text(a, 0), Text(a, 1));
            if (settings.Count == 0)
                return VbaValue.Empty;
            var array = new VbaArray(VbaKind.String, (0, settings.Count), (0, 2));
            for (var i = 0; i < settings.Count; i++)
                (array[i, 0], array[i, 1]) = (settings[i].Key, settings[i].Value);
            return array;
        }, "All that was saved in a section.");
        m.Function("GetObject([PathName], [Class])", async a =>
        {
            var (path, name) = (a.Has(0) ? Text(a, 0) : null, a.Has(1) ? Text(a, 1) : null);
            if (path == null && name == null)
                throw VbaErrors.Invalid();
            // An empty path asks for a new object.
            if (path == "")
                return a.Machine.CreateObject(name ?? "");
            return await a.Host.GetObject(path, name) ?? throw VbaErrors.Raise(path == null ? VbaErrors.CannotCreate : VbaErrors.NoSuchClass);
        }, "An object that is there already, or the one a file holds.");
        m.Function("GetSetting(AppName As String, Section As String, Key As String, [Default]) As String", a =>
            a.Host.GetSetting(Text(a, 0), Text(a, 1), Text(a, 2)) ?? (a.Has(3) ? Text(a, 3) : ""), "What SaveSetting saved.");
        m.Function("IIf(Expression, TruePart As Any, FalsePart As Any)", a => !a[0].IsNull && a.Region.ToBoolean(a[0]) ? VbaRecord.CopyOf(a[1]) : VbaRecord.CopyOf(a[2]), "One of two values.");
        m.Function("InputBox(Prompt, [Title], [Default], [XPos], [YPos], [HelpFile], [Context]) As String", async a =>
            VbaValue.Text(await a.Host.AskText(new VbaQuestion(Text(a, 0), a.Has(1) ? Text(a, 1) : "", a.Has(2) ? Text(a, 2) : "", a.Has(3) ? Double(a, 3) : null, a.Has(4) ? Double(a, 4) : null, a.Has(5) ? Text(a, 5) : "", Long(a, 6)))),
            "Asks the user for a text; vbNullString where he cancels.");
        m.Function("MacScript(Script As String) As String", _ => throw VbaErrors.Raise(VbaErrors.CannotContinue), "For Macintosh.");
        m.Function("MsgBox(Prompt, [Buttons As VbMsgBoxStyle = vbOKOnly], [Title], [HelpFile], [Context]) As VbMsgBoxResult", async a =>
            (int)await a.Host.ShowMessage(new VbaMessage(Text(a, 0), Long(a, 1), a.Has(2) ? Text(a, 2) : "", a.Has(3) ? Text(a, 3) : "", Long(a, 4))), "Shows a message and waits for the user's answer.");
        m.Function("Partition(Number, Start, Stop, Interval)", Partition, "The range of a row of ranges a number is in: \" 10: 19\".");
        m.Sub("SaveSetting(AppName As String, Section As String, Key As String, Setting As String)", a => a.Host.SaveSetting(Text(a, 0), Text(a, 1), Text(a, 2), Text(a, 3)), "Keeps a text for later runs.");
        m.Sub("SendKeys(String As String, [Wait])", async a => await a.Host.SendKeys(Text(a, 0), a.Has(1) && a[1]), "Types keys.");
        m.Function("Shell(PathName, [WindowStyle As VbAppWinStyle = vbMinimizedFocus]) As Double", async a => await a.Host.Shell(Text(a, 0), Long(a, 1)), "Starts a program.");
        m.Function("Switch(ParamArray VarExpr() As Any)", a =>
        {
            if (a.Count % 2 != 0)
                throw VbaErrors.Invalid();
            for (var i = 0; i < a.Count; i += 2)
            {
                if (!a[i].IsNull && a.Region.ToBoolean(a[i]))
                    return VbaRecord.CopyOf(a[i + 1]);
            }
            return VbaValue.Null;
        }, "The value behind the first condition that is true.");
        m.Hide("MacScript");
    }

    /// <summary>Measured: "  0:  9" for 5 in ranges of 10 from 0 to 100, "101:   " beyond, "   : -1" below, each side as wide as the numbers around the row.</summary>
    static VbaValue Partition(VbaArguments a)
    {
        for (var i = 0; i < 4; i++)
        {
            if (a[i].IsNull)
                return VbaValue.Null;
        }
        long number = Long(a, 0), start = Long(a, 1), stop = Long(a, 2), interval = Long(a, 3);
        if (start < 0 || stop <= start || interval < 1)
            throw VbaErrors.Invalid();
        var width = Math.Max((stop + 1).ToString(System.Globalization.CultureInfo.InvariantCulture).Length, (start - 1).ToString(System.Globalization.CultureInfo.InvariantCulture).Length);
        if (number < start)
            return Side(null) + ":" + Side(start - 1);
        if (number > stop)
            return Side(stop + 1) + ":" + Side(null);
        var from = start + (number - start) / interval * interval;
        return Side(from) + ":" + Side(Math.Min(stop, from + interval - 1));

        string Side(long? number) => (number?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "").PadLeft(width);
    }
}
