using FreeSlate.Vba;

namespace XlsxCheck.Vba;

/// <summary>Programs that stand, go on by steps, are looked into and are stopped: what a program needs for a debugger of its own.</summary>
public sealed class DebugSteps : SmallSteps
{
    public override string Name => "vba-debug";

    /// <summary>A debugger that writes down where the program stands and goes on as it was told.</summary>
    sealed class Watcher : IVbaHost
    {
        public readonly Queue<VbaStep> Next = new();
        public readonly List<string> Stood = [];
        public Func<VbaPause, ValueTask>? Look;
        public string Printed = "";

        public void Print(string text, bool endsLine) => Printed += text + (endsLine ? "|" : "");

        public async ValueTask<VbaStep> Paused(VbaPause pause)
        {
            Stood.Add($"{(pause.Reason == VbaPauseReason.Step ? "" : pause.Reason + " ")}{pause.Calls[0].Place.Procedure} {pause.Calls[0].Place.Line}");
            if (Look != null)
                await Look(pause);
            return Next.Count > 0 ? Next.Dequeue() : VbaStep.Continue;
        }

        public string Trace => string.Join(", ", Stood);
    }

    Watcher watcher = new();

    VbaMachine Machine(string code, params VbaStep[] steps)
    {
        var project = new VbaProject("Checks");
        project.Add(VbaModuleKind.Standard, "Module1", code);
        project.Add(VbaModuleKind.Class, "Counter", "Public Name As String\nPrivate count As Long\nSub Add()\ncount = count + 1\nEnd Sub");
        watcher = new Watcher();
        foreach (var step in steps)
            watcher.Next.Enqueue(step);
        return new VbaMachine(project, watcher) { StepLimit = 1_000_000 };
    }

    const string Code = """
        Function F()
        Dim a, b
        a = 1

        b = Twice(a): a = 5
        F = a & b
        End Function
        Function Twice(ByVal x As Long) As Long
        Dim y As Long
        y = x * 2
        Twice = y
        End Function
        """;

    public override void Run(string folder)
    {
        Breakpoints();
        Steps_();
        Statements();
        Looking();
        Errors();
        Stopping();
        Waiting();
    }

    void Breakpoints()
    {
        var machine = Machine(Code);
        Is("a line without a statement has no breakpoint", "False False True True", $"{machine.SetBreakpoint("Module1", 3)} {machine.SetBreakpoint("Nowhere", 2)} {machine.SetBreakpoint("module1", 4)} {machine.SetBreakpoint("Module1", 9)}");
        Is("it stands at breakpoints", "52", (string)machine.Run("F"));
        Is("where", "Breakpoint F 4, Breakpoint Twice 9", watcher.Trace);
        Is("which there are", "Module1 4, Module1 9", string.Join(", ", machine.Breakpoints.Order().Select(b => $"{b.Module} {b.Line}")));
        watcher.Stood.Clear();
        Is("one is taken away", true, machine.SetBreakpoint("Module1", 4, false));
        machine.Run("F");
        Is("the others stay", "Breakpoint Twice 9", watcher.Trace);
        watcher.Stood.Clear();
        machine.ClearBreakpoints();
        machine.Run("F");
        Is("none", "", watcher.Trace);

        machine = Machine("Function F()\nDim i As Long\nFor i = 1 To 3\nF = F & i\nNext\nEnd Function");
        machine.SetBreakpoint("Module1", 3);
        Is("in a loop each time", "123 3", $"{(string)machine.Run("F")} {watcher.Stood.Count}");
    }

    void Steps_()
    {
        var machine = Machine(Code, VbaStep.Into, VbaStep.Into, VbaStep.Into, VbaStep.Into, VbaStep.Into, VbaStep.Into, VbaStep.Into, VbaStep.Into, VbaStep.Into, VbaStep.Into, VbaStep.Into);
        machine.StepInto();
        machine.Run("F");
        Is("statement by statement, into what is called", "F 0, F 2, F 4, Twice 7, Twice 9, Twice 10, Twice 11, F 4, F 5, F 6", watcher.Trace);
        machine = Machine(Code, VbaStep.Over, VbaStep.Over, VbaStep.Over, VbaStep.Over, VbaStep.Over, VbaStep.Over);
        machine.StepInto();
        machine.Run("F");
        Is("over what is called", "F 0, F 2, F 4, F 4, F 5, F 6", watcher.Trace);
        machine = Machine(Code, VbaStep.Out, VbaStep.Continue);
        machine.SetBreakpoint("Module1", 9);
        machine.Run("F");
        Is("out of what was called", "Breakpoint Twice 9, F 4", watcher.Trace);
        machine = Machine(Code, VbaStep.Out, VbaStep.Continue);
        machine.StepInto();
        machine.SetBreakpoint("Module1", 9);
        machine.Run("F");
        Is("a breakpoint while stepping out", "F 0, Breakpoint Twice 9", watcher.Trace);
    }

    void Statements()
    {
        var machine = Machine("Function F()\nDebug.Assert 1 = 1\nF = 1\nDebug.Assert F = 2\nStop\nF = F + 1\nEnd Function", VbaStep.Continue, VbaStep.Into, VbaStep.Continue);
        Is("Stop and Assert", "2", machine.Run("F").ToString());
        Is("where they stand", "Assert F 3, Stop F 4, F 5", watcher.Trace);
    }

    void Looking()
    {
        // The place, the text there, the calls, the variables.
        var machine = Machine("Private kept As String\nSub Main()\nDim c As New Counter, a(1 To 2) As Long, t\nkept = \"k\": c.Name = \"n\": c.Add: a(2) = 7\nt = Inner(5, a)\nDebug.Print t; kept\nEnd Sub\nFunction Inner(ByVal n As Integer, given() As Long)\nStatic s As Double\ns = s + 0.5\nInner = n + given(2) + s\nEnd Function");
        machine.SetBreakpoint("Module1", 10);
        var seen = new List<string>();
        watcher.Look = async pause =>
        {
            var (inner, outer) = (pause.Calls[0], pause.Calls[1]);
            seen.Add($"{pause.Calls.Count} {inner.Place.Module}.{inner.Place.Procedure} {inner.Place.Line} < {outer.Place.Procedure} {outer.Place.Line}");
            seen.Add($"{inner.Start} {inner.Length}");
            seen.Add(string.Join(", ", inner.Variables.Select(v => $"{v.Name} As {v.TypeName}{(v.Parts.Count > 0 ? "[" + string.Join(' ', v.Parts.Select(p => p.Name + "=" + p.Value)) + "]" : "=" + v.Value)}")));
            seen.Add(string.Join(", ", outer.Variables.Select(v => $"{v.Name} As {v.TypeName}{(v.Parts.Count > 0 ? "[" + string.Join(' ', v.Parts.Select(p => p.Name + "=" + p.Value)) + "]" : "=" + (v.Value.IsObject ? "object" : v.Value))}")));
            seen.Add($"{await inner.EvaluateAsync("? n * 2")} {(string)await inner.EvaluateAsync("given(2) & kept")} {(string)await outer.EvaluateAsync("? c.Name & TypeName(t)")}");
            await inner.EvaluateAsync("n = 10");
            await outer.EvaluateAsync("kept = \"changed\"");
            inner.Variables.First(v => v.Name == "s").Value = "2,5".Replace(',', '.');
            inner.Variables.First(v => v.Name == "given").Parts[1].Value = 100;
            seen.Add($"{inner.Variables.First(v => v.Name == "given").CanChange} {inner.Variables.First(v => v.Name == "n").CanChange}");
        };
        machine.Run("Main");
        Is("the calls", "2 Module1.Inner 10 < Main 4", seen[0]);
        Is("the statement in the text", "Inner = n + given(2) + s", machine.Project["Module1"]!.Code.ReplaceLineEndings("\n").Substring(int.Parse(seen[1].Split(' ')[0]), int.Parse(seen[1].Split(' ')[1])));
        Is("the variables of the procedure, then of the module", "Inner As Variant=, n As Integer=5, given As Long()[(1)=0 (2)=7], s As Double=0.5, kept As String=k", seen[2]);
        Is("those of the caller", "c As Counter[Name=n count=1], a As Long()[(1)=0 (2)=7], t As Variant=, kept As String=k", seen[3]);
        Is("expressions there", "10 7k nEmpty", seen[4]);
        Is("what can be changed", "False True", seen[5]);
        Is("and what was goes on changed", " 112.5 changed|", watcher.Printed);

        machine = Machine(Code);
        machine.SetBreakpoint("Module1", 4);
        watcher.Look = pause =>
        {
            Is("goes on elsewhere", "False True", $"{pause.Calls[0].GoTo(3)} {pause.Calls[0].GoTo(5)}");
            return default;
        };
        Is("what is left out was not done", "1", (string)machine.Run("F"));

        machine = Machine("Public p\nFunction Add(a, b)\nAdd = a + b\nEnd Function");
        Is("the immediate window", "5 Empty 6", $"{Now("? Add(2, 3)")} {Now("p = 6").Kind} {Now("?p")}");
        Refused<VbaException>("an error in it", () => Now("? 1 / 0"));
        Refused<VbaCompileException>("no line of the language", () => Now("? = 1"));

        VbaValue Now(string line) => machine.EvaluateAsync(line).AsTask().GetAwaiter().GetResult();
    }

    void Errors()
    {
        const string Wrong = "Function F()\nDim d\nd = 0\nF = 10 / d\nF = F & \"!\"\nEnd Function";
        var machine = Machine(Wrong);
        Refused<VbaException>("an error ends the run", () => machine.Run("F"));
        machine = Machine(Wrong);
        machine.PausesAtErrors = true;
        watcher.Look = async pause =>
        {
            Is("it stands at an error", "11 Division by zero", $"{pause.Error!.Number} {pause.Error.Message}");
            await pause.Calls[0].EvaluateAsync("d = 5");
        };
        Is("repaired, the statement is done again", "2!", (string)machine.Run("F"));
        Is("where", "Error F 3", watcher.Trace);
        machine = Machine(Wrong, VbaStep.Stop);
        machine.PausesAtErrors = true;
        Refused<VbaException>("given up", () => machine.Run("F"));
        machine = Machine("Function F()\nOn Error Resume Next\nF = 1 / 0\nF = Err.Number\nEnd Function");
        machine.PausesAtErrors = true;
        Is("one that is handled does not count", "11 ", $"{machine.Run("F")} {watcher.Trace}");
    }

    void Stopping()
    {
        const string Endless = "Public n As Long\nSub Main()\nDo\nn = n + 1\nLoop\nEnd Sub\nFunction Caught()\nOn Error GoTo there\nMain\nthere: Caught = Err.Number\nEnd Function\nFunction Deep(x)\nDeep = Deep(x + 1)\nEnd Function\nFunction N_()\nN_ = n > 0\nEnd Function";
        var machine = Machine(Endless);
        machine.StepLimit = 0;
        Later(machine.Stop);
        Refused<OperationCanceledException>("stopped from outside", () => machine.Run("Main"));
        Is("and ready for the next", "True False", $"{machine.Run("N_")} {machine.IsRunning}");
        machine.StepLimit = 100_000;
        Refused<OperationCanceledException>("more steps than it may take", () => machine.Run("Main"));
        machine.StepLimit = 0;
        Later(machine.Interrupt);
        Is("a key that interrupts is an error to handle", "18", machine.Run("Caught").ToString());
        using var over = new CancellationTokenSource();
        Later(over.Cancel);
        Refused<OperationCanceledException>("cancelled", () => machine.RunAsync("Main", null, over.Token).AsTask().GetAwaiter().GetResult());
        try
        {
            machine.Run("Deep", 1);
            Is("recursion without an end", "error 28", "none");
        }
        catch (VbaException e)
        {
            Is("recursion without an end", "error 28", $"error {e.Number}");
        }
        machine = Machine(Code, VbaStep.Stop);
        machine.SetBreakpoint("Module1", 4);
        Refused<OperationCanceledException>("stopped where it stands", () => machine.Run("F"));

        static void Later(Action act) => _ = Task.Delay(30).ContinueWith(_ => act(), TaskScheduler.Default);
    }

    void Waiting()
    {
        // The program gives control back while the debugger looks at it, and goes on when its answer is there.
        var machine = Machine(Code);
        machine.SetBreakpoint("Module1", 4);
        var answer = new TaskCompletionSource();
        watcher.Look = _ => new ValueTask(answer.Task);
        var run = machine.RunAsync("F").AsTask();
        Is("it waits", "False True Breakpoint F 4", $"{run.IsCompleted} {machine.IsRunning} {watcher.Trace}");
        answer.SetResult();
        Is("and goes on", "52", (string)run.GetAwaiter().GetResult());
        machine = Machine(Code);
        machine.SetBreakpoint("Module1", 4);
        watcher.Look = async _ => await Task.Delay(1);
        Refused<InvalidOperationException>("a run that cannot wait", () => machine.Run("F"));
    }
}
