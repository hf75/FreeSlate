using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

/// <summary>
/// Asks Excel how it reads and writes formulas that name cells by numbers (R1C1, in German Z1S1): the questions stand in
/// tests/corpus/xlsx/questions/r1c1, a line each, and the answers behind them on the same line (see the README there
/// and <see cref="NotationCheck"/>, which holds the engine against them).
/// </summary>
[SupportedOSPlatform("windows")]
static class NotationTruth
{
    public static int Run(List<string> files)
    {
        foreach (var file in files)
        {
            var lines = File.ReadAllLines(file).ToList();
            var kind = Path.GetFileNameWithoutExtension(file);
            for (var start = 0; start < lines.Count;)
            {
                // No longer than some minutes at a time: others wait for their turn.
                var end = Math.Min(lines.Count, start + 2500);
                var from = start;
                Turn.With(excel =>
                {
                    dynamic book = Prepare(excel, NotationCheck.MoreSheets(kind, lines));
                    try
                    {
                        for (var i = from; i < end; i++)
                        {
                            if (lines[i].Length > 0 && lines[i][0] != '#')
                                lines[i] = Answer(excel, book, kind, lines[i].Split('\t').Select(Entries.Unescape).ToArray());
                        }
                    }
                    finally
                    {
                        ExcelSession.Close(book);
                    }
                    return 0;
                });
                start = end;
            }
            File.WriteAllText(file, string.Join("\n", lines) + "\n");
            Console.Error.WriteLine($"r1c1: {file}: {lines.Count(l => l.Length > 0 && l[0] != '#')} lines asked");
        }
        return 0;
    }

    /// <summary>The workbook the questions are asked in, as <see cref="NotationCheck.Book"/> makes it with the engine; Data is its active sheet and D30 the active cell.</summary>
    static dynamic Prepare(ExcelSession excel, IReadOnlyCollection<string> more)
    {
        dynamic app = excel.Application;
        dynamic book = app.Workbooks.Add();
        while ((int)book.Worksheets.Count > 1)
            book.Worksheets[2].Delete();
        dynamic data = book.Worksheets[1];
        data.Name = "Data";
        dynamic last = data;
        foreach (var name in NotationCheck.Sheets.Skip(1).Concat(more))
        {
            last = book.Worksheets.Add(Type.Missing, last);
            last.Name = name;
            if (Array.IndexOf(NotationCheck.Named, name) is >= 0 and var at)
            {
                last.Range["A1"].Value2 = 100 + at;
                last.Range["A2"].Value2 = 200 + at;
            }
        }
        for (var r = 1; r <= 5; r++)
        {
            for (var c = 1; c <= 5; c++)
                data.Cells[r, c].Value2 = r * c;
        }
        string[] headers = ["Item", "Qty", "Price", "Amount"];
        for (var c = 0; c < headers.Length; c++)
            data.Cells[10, 8 + c].Value2 = headers[c];
        for (var r = 11; r <= 14; r++)
        {
            data.Cells[r, 8].Value2 = "x" + r;
            for (var c = 9; c <= 11; c++)
                data.Cells[r, c].Value2 = r + c;
        }
        dynamic table = data.ListObjects.Add(1, data.Range["H10:K14"], Type.Missing, 1);
        table.Name = "Sales";
        ExcelSession.Call((object)book.Names, "Add", [("Name", "Total"), ("RefersToLocal", "=Data!$A$1:$A$5")]);
        data.Activate();
        data.Range["D30"].Select();
        return book;
    }

    static string Answer(ExcelSession excel, dynamic book, string kind, string[] question)
    {
        dynamic app = excel.Application;
        dynamic data = book.Worksheets["Data"];
        string[] answers;
        switch (kind)
        {
            case "typed" or "sheets" or "fields":
                {
                    question = question[..3];
                    object cell = data.Range[question[1]];
                    answers = Tried(() => { ExcelSession.Set(cell, question[0], question[2]); return (object?)null; }, out _)
                        ? [.. NotationCheck.Shown.Select(p => (string)ExcelSession.Get(cell, p)!), Entries.Value(ExcelSession.Get(cell, "Value2"))]
                        : ["refused"];
                    ((dynamic)cell).ClearContents();
                    break;
                }
            case "names":
                {
                    question = question[..1];
                    var taken = Tried(() => ExcelSession.Call((object)book.Names, "Add", [("Name", question[0]), ("RefersTo", "=1")]), out var made);
                    if (taken)
                        ((dynamic)made!).Delete();
                    answers = [taken ? "taken" : "refused"];
                    break;
                }
            case "refers":
                {
                    question = question[..2];
                    if (!Tried(() => ExcelSession.Call((object)book.Names, "Add", [("Name", "nn"), (question[0], question[1])]), out var made))
                    {
                        answers = ["refused"];
                        break;
                    }
                    var said = new List<string>();
                    foreach (var active in NotationCheck.Actives)
                    {
                        data.Range[active].Select();
                        said.AddRange(NotationCheck.Referring.Select(p => (string)ExcelSession.Get(made!, p)!));
                    }
                    data.Range["D30"].Select();
                    ((dynamic)made!).Delete();
                    answers = [.. said];
                    break;
                }
            case "addresses":
                {
                    question = question[..5];
                    object range = data.Range[question[0]];
                    var arguments = new List<(string, object)> { ("RowAbsolute", question[1] == "1"), ("ColumnAbsolute", question[2] == "1"), ("ReferenceStyle", question[3] == "R1C1" ? -4150 : 1) };
                    if (question[4].Length > 0)
                        arguments.Add(("RelativeTo", (object)data.Range[question[4]]));
                    string Address(string property) => (string)range.GetType().InvokeMember(property, System.Reflection.BindingFlags.GetProperty, null, range,
                        arguments.Select(a => a.Item2).ToArray(), null, CultureInfo.GetCultureInfo("en-US"), arguments.Select(a => a.Item1).ToArray())!;
                    answers = [Address("Address"), Address("AddressLocal")];
                    break;
                }
            case "converted":
                {
                    question = question[..5];
                    var result = ExcelSession.Call((object)app, "ConvertFormula", [("Formula", question[0]), ("FromReferenceStyle", question[1] == "R1C1" ? -4150 : 1),
                        ("ToReferenceStyle", question[2] == "R1C1" ? -4150 : 1), ("ToAbsolute", question[3].Length > 0 ? int.Parse(question[3], CultureInfo.InvariantCulture) : Type.Missing), ("RelativeTo", (object)data.Range[question[4]])]);
                    // Excel names the workbook before a sheet; it has another name every time.
                    answers = [result is string text ? text.Replace("[" + (string)book.Name + "]", "[]") : "refused"];
                    break;
                }
            case "formulas":
                {
                    question = question[..2];
                    object cell = data.Range[question[0]];
                    if (Tried(() => { ExcelSession.Set(cell, "Formula2", question[1]); return (object?)null; }, out _))
                    {
                        var (a1, r1c1, local) = ((string)ExcelSession.Get(cell, "Formula2")!, (string)ExcelSession.Get(cell, "Formula2R1C1")!, (string)ExcelSession.Get(cell, "Formula2R1C1Local")!);
                        question[1] = a1;
                        var back = Tried(() => { ExcelSession.Set(cell, "Formula2R1C1", r1c1); return (object?)null; }, out _) ? (string)ExcelSession.Get(cell, "Formula2")! : "refused";
                        answers = back == a1 ? [r1c1, local] : [r1c1, local, back];
                    }
                    else
                        answers = ["refused"];
                    ((dynamic)cell).ClearContents();
                    break;
                }
            default:
                throw new InvalidOperationException($"r1c1: no questions of the kind {kind}");
        }
        return string.Join('\t', question.Concat(answers).Select(Entries.Escape));
    }

    static bool Tried(Func<object?> step, out object? result)
    {
        try
        {
            result = step();
            return true;
        }
        catch (Exception e) when ((e is System.Reflection.TargetInvocationException ? e.InnerException : e) is COMException)
        {
            result = null;
            return false;
        }
    }
}
