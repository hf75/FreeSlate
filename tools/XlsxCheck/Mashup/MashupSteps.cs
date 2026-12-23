using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace XlsxCheck.Mashup;

/// <summary>Formulas of Power Query as a program works with them: their trees, changes of their text, runs that end early.</summary>
public sealed class MashupSteps : SmallSteps
{
    public override string Name => "m";

    public override void Run(string folder)
    {
        Formulas();
        Sections();
        Queries();
        Wrongs();
        Runs();
    }

    void Formulas()
    {
        const string Text = "let\r\n    // where it comes from\r\n    Source = Orders, /* all of them */\r\n    #\"Paid Ones\" = Table.SelectRows(Source, each [Paid]),\r\n    First = Table.FirstN(#\"Paid Ones\", 10)\r\nin\r\n    First\r\n";
        var formula = MashupFormula.Parse(Text);
        Is("steps", "Source, Paid Ones, First", string.Join(", ", formula.Steps.Select(s => s.Name)));
        Is("a step's expression", "Table.SelectRows(Source, each [Paid])", formula.Steps[1].Formula);
        Is("the result", "First", formula.Result);
        Is("names from outside", "Orders, Table.SelectRows, Table.FirstN", string.Join(", ", formula.OuterNames));
        formula.RenameStep("Paid Ones", "Paid");
        Is("a step renamed", Text.Replace("#\"Paid Ones\"", "Paid"), formula.Text);
        formula.RenameStep("Paid", "Paid Ones");
        Is("and back", Text, formula.Text);
        formula.AddStep("Changed Type", "Table.Buffer(First) // kept");
        Is("a step added", Text.Replace("10)\r\nin\r\n    First", "10),\r\n    #\"Changed Type\" = Table.Buffer(First) // kept\r\n\r\nin\r\n    #\"Changed Type\""), formula.Text);
        formula.RemoveStep("Changed Type");
        Is("and taken out, all but the comment behind it", Text.Replace("10)", "10) // kept"), formula.Text.Replace("\r\n\r\n", "\r\n"));
        formula = MashupFormula.Parse(Text);
        formula.AddStep("Kept", "Table.Buffer(#\"Paid Ones\")", "Paid Ones");
        Is("a step between two", Text.Replace("[Paid]),\r\n    First = Table.FirstN(#\"Paid Ones\",", "[Paid]),\r\n    Kept = Table.Buffer(#\"Paid Ones\"),\r\n    First = Table.FirstN(Kept,"), formula.Text);
        formula.RemoveStep("Kept");
        Is("and taken out again", Text, formula.Text);
        formula.RenameOuter("Orders", "Old Orders");
        Is("a query renamed", Text.Replace("Orders", "#\"Old Orders\""), formula.Text);
        Refused<InvalidOperationException>("the first step cannot go", () => formula.RemoveStep("Source"));
        Refused<InvalidOperationException>("two steps of one name", () => formula.RenameStep("First", "Source"));
        Refused<InvalidOperationException>("a step that hides a function", () => formula.RenameStep("First", "Table.SelectRows"));
        Refused<MashupSyntaxException>("two expressions for one step", () => formula.SetStep("First", "1, b = 2"));

        formula = MashupFormula.Parse("Orders");
        formula.AddStep("Count", "Table.RowCount(Source)");
        Is("a formula without steps", "let\n    Source = Orders,\n    Count = Table.RowCount(Source)\nin\n    Count", formula.Text);
        formula = MashupFormula.Parse("let f = (n) => if n = 0 then 1 else n * @f(n - 1), g = [f = 2, h = f] in f(5)");
        formula.RenameStep("f", "factorial");
        Is("a function that calls itself", "let factorial = (n) => if n = 0 then 1 else n * @factorial(n - 1), g = [f = 2, h = f] in factorial(5)", formula.Text);
        Refused<InvalidOperationException>("a name a parameter has", () => formula.RenameStep("factorial", "n"));
        Is("nothing was changed by that", 2, formula.Steps.Count);
        Is("names with blanks at their ends", "#\" a\", #\"a \", a.b, #\"a.\"", string.Join(", ", new[] { " a", "a ", "a.b", "a." }.Select(MashupNames.Text)));
        formula = MashupFormula.Parse("let a = 1, b = a + 1, c = b * a, d = c in d");
        formula.MoveStep("c", 1);
        Is("a step moved", "let a = 1, c = a * a, b = c + 1, d = b in d", formula.Text);
        formula.MoveStep("c", 2);
        Is("and back, on the step before it", "let a = 1, b = a + 1, c = b * b, d = c in d", formula.Text);
        Refused<InvalidOperationException>("a step before the one it uses", () => formula.MoveStep("c", 0));
        Is("names in types", "T, Number.From", string.Join(", ", MashupFormula.Parse("type table [a = T, b = nullable number] meta [c = Number.From]").OuterNames));
    }

    void Sections()
    {
        const string Text = "section Section1;\r\n\r\nshared Orders = #table({\"a\"}, {{1}});\r\n\r\n[ Description = \"only some\" ]\r\nshared #\"Some Orders\" = Table.FirstN(Orders, 1);\r\n\r\nhelper = 1;";
        var section = MashupSection.Parse(Text);
        Is("the name", "Section1", section.Name);
        Is("members", "Orders, Some Orders, helper", string.Join(", ", section.Members.Select(m => m.Name)));
        Is("what stands before one", "[ Description = \"only some\" ]", section.Members[1].Attributes);
        Is("one that is not shared", false, section.Members[2].IsShared);
        section.Rename("Orders", "All Orders");
        Is("a member renamed", Text.Replace("Orders =", "#\"All Orders\" =").Replace("Some #\"All Orders\"", "Some Orders").Replace("(Orders", "(#\"All Orders\"").Replace("#\"Some #\"All Orders\" =", "#\"Some Orders\" ="), section.Text);
        section.Rename("All Orders", "Orders");
        Is("and back", Text, section.Text);
        section.Add("New", "let a = 1 in a // one");
        Is("a member added", Text + "\r\n\r\nshared New = let a = 1 in a // one\r\n;", section.Text);
        section.SetFormula("New", "2");
        section.Remove("New");
        Is("and taken out", Text, section.Text);
        section.SetAttributes("Some Orders", null);
        Is("no attributes any more", Text.Replace("[ Description = \"only some\" ]\r\n", ""), section.Text);
        section = new MashupSection();
        section.Add("Query 1", "1", attributes: "[ Description = \"one\" ]");
        Is("a new section", "section Section1;\r\n\r\n[ Description = \"one\" ]\r\nshared #\"Query 1\" = 1;\r\n", section.Text);
        Refused<InvalidOperationException>("two members of one name", () => section.Add("Query 1", "2"));
        Refused<MashupSyntaxException>("a formula is no section", () => MashupSection.Parse("1 + 1"));
    }

    /// <summary>Queries that use each other, as those of a workbook do.</summary>
    void Queries()
    {
        var section = MashupSection.Parse("""
            section Section1;
            shared Orders = #table({"a"}, {{1}, {2}});
            shared #"Row Count" = Table.RowCount(Orders) + helper;
            helper = 10;
            shared Round = Around + 1;
            shared Around = Round + 1;
            shared Wrong = NoName + 1;
            shared Clock = DateTime.LocalNow();
            shared Clocks = {Clock, Clock, Clock};
            """);
        var host = new Clock();
        var engine = new MashupEngine(host);
        engine.Load(section);
        double Number(MValue value) => ((MNumber)value).Double;
        Is("a query that uses others", 12.0, Number(engine.ValueOf("Row Count")));
        Is("a formula that uses a query", 13.0, Number(engine.Evaluate("#\"Row Count\" + 1")));
        Is("a member by the name of its section", 10.0, Number(engine.Evaluate("Section1!helper")));
        Refused<MashupSyntaxException>("a member that is not shared", () => engine.Evaluate("helper"));
        Refused<MException>("queries in a circle", () => engine.ValueOf("Round"));
        Refused<MException>("a query with a name that means nothing", () => engine.ValueOf("Wrong"));
        Refused<InvalidOperationException>("no such query", () => engine.ValueOf("Nothing"));
        Refused<InvalidOperationException>("a section twice", () => engine.Load(section));
        Is("queries are found in #shared", true, engine.Evaluate("Record.HasFields(#shared, {\"Orders\", \"Row Count\"})") is MLogical { IsTrue: true });
        Is("a query is worked out once", 3, ((MList)engine.ValueOf("Clocks")).Values.Count());
        Is("and asks the clock once", 1, host.Looks);
    }

    /// <summary>A host with nothing but a clock, which counts who looks at it.</summary>
    sealed class Clock : IMashupHost
    {
        public int Looks { get; private set; }

        public TimeZoneInfo TimeZone => TimeZoneInfo.Utc;

        public DateTimeOffset Now
        {
            get
            {
                Looks++;
                return new DateTimeOffset(2024, 1, 2, 3, 4, 5, TimeSpan.Zero);
            }
        }
    }

    void Wrongs()
    {
        try
        {
            MashupFormula.Parse("let\n  a = 1,\n  b = a +\nin b");
        }
        catch (MashupSyntaxException wrong)
        {
            Is("the place of an error", (3, 0), MashupSyntaxException.Place(wrong.Text, wrong.Errors[0].Start));
        }
        // Texts made to exhaust the stack end in an error, or are read.
        foreach (var (open, close) in new[] { ("(", ")"), ("{", "}"), ("[a=", "]"), ("each ", ""), ("not ", ""), ("-", ""), ("let a = ", " in a"), ("if true then ", " else 1"), ("type {", "}"), ("f(", ")"), ("1 + (", ")") })
        {
            var text = string.Concat(Enumerable.Repeat(open, 100_000)) + "1" + string.Concat(Enumerable.Repeat(close, 100_000));
            Steps1($"many times \"{open}\"", () => MashupFormula.Parse(text));
        }
    }

    /// <summary>A step that only has to end, with an error of formulas or without.</summary>
    void Steps1(string what, Action step)
    {
        try
        {
            step();
        }
        catch (Exception e) when (e is MashupSyntaxException or MException)
        {
        }
        Is(what, true, true);
    }

    void Runs()
    {
        MValue Value(string formula) => new MashupEngine().Evaluate(formula);
        Is("a sum", 6.0, ((MNumber)Value("List.Sum({1, 2, 3})")).Double);
        Is("no clock", true, Value("(try DateTime.LocalNow())[HasError]") is MLogical { IsTrue: true });
        Is("a million items", 499999500000.0, ((MNumber)Value("List.Sum(List.Transform({0..999999}, each _ + 0))")).Double);
        Is("calls a hundred deep", 100.0, ((MNumber)Value("let f = (n) => if n = 0 then 0 else 1 + @f(n - 1) in f(100)")).Double);
        Refused<MException>("calls without end", () => Value("let f = (n) => 1 + @f(n + 1) in f(0)"));
        Refused<MException>("a value that needs itself", () => Value("let a = @a + 1 in a"));
        using var time = new CancellationTokenSource(TimeSpan.FromMilliseconds(200));
        Refused<OperationCanceledException>("a run is cancelled", () => new MashupEngine(null, time.Token).Evaluate("List.Count(List.Generate(() => 0, each true, each _ + 1))"));
        using var other = new CancellationTokenSource(TimeSpan.FromMilliseconds(200));
        Refused<OperationCanceledException>("a run in one function is cancelled", () => new MashupEngine(null, other.Token).Evaluate("List.Sum(List.Repeat({1}, 2000000000))"));
        // What a few letters ask for may be more than there is memory.
        Refused<MException>("a list too long to be held", () => Value("List.Sort({1..2147483647})"));
        Refused<MException>("a text too long", () => Value("Text.Repeat(\"abc\", 2000000000)"));
        Refused<MException>("a text doubled too often", () => Value("List.Accumulate({1..40}, \"a\", (s, x) => s & s)"));
        Refused<MException>("a table with too many columns", () => Value("#table(2147483647, {})"));
        // What a format leaves out is that of the host's clock, not of the machine's.
        MValue Then(string formula) => new MashupEngine(new Clock()).Evaluate(formula);
        Is("a day without a year", "2024-02-29", ((MText)Then("Date.ToText(Date.FromText(\"1/3\", [Format = \"d/M\", Culture = \"en-US\"]) - #duration(1, 0, 0, 0), \"yyyy-MM-dd\")")).Text);
        Is("a time without a day", "2024-01-02 10:12", ((MText)Then("DateTime.ToText(DateTime.FromText(\"10:12\", [Format = \"HH:mm\"]), \"yyyy-MM-dd HH:mm\")")).Text);
    }
}
