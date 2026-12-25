namespace FreeSlate.Xlsx.Calc;

// The functions that get values from outside the workbook. What Excel says of their arguments where nothing answers was
// measured (tests/corpus/xlsx/questions/live); how a value arrives follows its documentation.
static partial class Functions
{
    /// <summary>How many arguments RTD takes and how it treats them, which Excel's list of functions leaves out.</summary>
    static readonly (string Name, int Least, int Most, string Classes)[] liveFunctions = [("RTD", 3, 255, "+v"), ("WEBSERVICE", 1, 1, "v"), ("PY", 2, 254, "VV+R")];

    static void RegisterLive()
    {
        Set("RTD", RealTime);
        Set("WEBSERVICE", WebService);
        Set("PY", PythonOf);
        Set("IMPORTTEXT", ImportText, FunctionFlags.TakesNothing);
        Set("IMPORTCSV", ImportCsv);
    }

    /// <summary>
    /// RTD(program, computer, topic, …): the value a program that runs beside the workbook has for the topic. #N/A while it has none,
    /// and where there is no such program (measured).
    /// </summary>
    static Value RealTime(ref Args a)
    {
        var (program, computer) = (a.Text(0), a.Text(1));
        var names = new string[a.Count - 2];
        for (var i = 0; i < names.Length; i++)
            names[i] = a.Text(i + 2);
        if (a.Failed)
            return a.Failure;
        return a.E.Calc.Book.Live.Read(a.E, LiveKind.RealTime, program, computer, names, null) ?? a.E.NotAvailable("RTD");
    }

    /// <summary>PY(code, kind, reads, …): what the Python code of the cell gives, which the workbook keeps by its number ([MS-XLSX] 2.3.10.2).</summary>
    static Value PythonOf(ref Args a)
    {
        var (script, kind) = (a.Number(0), a.Number(1));
        if (a.Failed)
            return a.Failure;
        var inputs = new FunctionArgument[a.Count - 2];
        for (var i = 0; i < inputs.Length; i++)
            inputs[i] = FunctionArgument.Of(a.E, a[i + 2]);
        return a.E.Calc.Python.Read(a.E, (int)Math.Clamp(script, -1, int.MaxValue), kind != 0, inputs) ?? a.E.NotAvailable("PY");
    }

    /// <summary>The longest address WEBSERVICE takes, by its documentation.</summary>
    const int LongestAddress = 2048;

    /// <summary>
    /// WEBSERVICE(address): the text the web answers with. #VALUE! for what is no address of the web, one too long, and
    /// where nothing answers (measured).
    /// </summary>
    static Value WebService(ref Args a)
    {
        var address = a.Text(0);
        if (a.Failed)
            return a.Failure;
        if (address.Length > LongestAddress || !address.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && !address.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            return Value.BadValue;
        return a.E.Calc.Web.Read(a.E, address, "WEBSERVICE", address, WebAnswers.Text, Value.BadValue) ?? a.E.NotAvailable("WEBSERVICE");
    }
}
