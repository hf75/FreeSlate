using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// Has the Python of a workbook's cells run, one after the other in their order, and all of them where one reads other values than the last
/// time (documented). Between two of them the workbook calculates, so that each finds what the ones before it gave.
/// </summary>
sealed class PythonRuns(Workbook book, OutsideValues outside)
{
    sealed class Running((Worksheet Sheet, long Key) place)
    {
        public readonly (Worksheet Sheet, long Key) Place = place;
        public readonly OutsideValue Value = new(Calc.Value.Fail(CellError.Busy));
        public string? Script;
        public bool AsObject;
        public FunctionArgument[] Inputs = [];

        /// <summary>The cell reads something else than its code was given last.</summary>
        public bool Waits;
        public string? Failure;
    }

    readonly Dictionary<(Worksheet Sheet, long Key), Running> cells = [];
    readonly OutsideValue nobody = new(Value.Fail(CellError.Blocked)) { Lasting = true };

    // The cells of the run through all of them that is under way, how far it has come, and what is running now.
    List<Running>? pass;
    int at, passes;
    (Running Cell, Task<PythonAnswer> Task)? running;
    CancellationTokenSource stop = new();

    /// <summary>What went wrong with the code of a cell; null for nothing.</summary>
    public string? Failure(Worksheet sheet, int row, int column) => cells.GetValueOrDefault((sheet, Grid.Key(row, column)))?.Failure;

    /// <summary>The value of a cell whose formula is its code; null where nobody runs it and the file has a value for the cell to keep, or where no cell asks.</summary>
    public Value? Read(Evaluator evaluator, int number, bool asObject, FunctionArgument[] inputs)
    {
        if (!evaluator.Sheet.Cells.TryGet(evaluator.Row, evaluator.Column, out var held) || (held.Flags & CellFlags.Busy) == 0)
            return null;
        if (book.Python.Runner == null)
        {
            // What somebody gave who ran it before stays as well.
            if (cells.TryGetValue((evaluator.Sheet, Grid.Key(evaluator.Row, evaluator.Column)), out var last) && !last.Waits && ReferenceEquals(last.Script, book.Python.Script(number)))
                return outside.Read(evaluator, last.Value);
            var kept = !outside.Alone(evaluator);
            var none = outside.Read(evaluator, kept ? outside.Kept : nobody);
            return kept ? (Value?)null : none;
        }
        if (book.Python.Script(number) is not { } script)
            return Value.BadReference;
        var place = (evaluator.Sheet, Grid.Key(evaluator.Row, evaluator.Column));
        if (!cells.TryGetValue(place, out var cell))
        {
            cells[place] = cell = new Running(place);
            var mine = cell;
            cell.Value.Left = () =>
            {
                if (cells.GetValueOrDefault(place) == mine)
                    cells.Remove(place);
            };
        }
        if (!ReferenceEquals(cell.Script, script) || cell.AsObject != asObject || !FunctionArgument.Same(cell.Inputs, inputs))
        {
            (cell.Script, cell.AsObject, cell.Inputs, cell.Waits) = (script, asObject, inputs, true);
            cell.Value.Value = Value.Fail(CellError.Busy);
        }
        return outside.Read(evaluator, cell.Value);
    }

    /// <summary>Somebody else runs the code from now on, or nobody: then the cells keep what they have.</summary>
    public void Changed()
    {
        outside.Renewed(outside.Kept);
        outside.Renewed(nobody);
        if (book.Python.Runner == null)
            Stop();
        else
            Reset();
    }

    /// <summary>All code runs again.</summary>
    public void Reset()
    {
        Stop();
        foreach (var cell in cells.Values)
        {
            cell.Waits = true;
            cell.Value.Value = Value.Fail(CellError.Busy);
            outside.Renewed(cell.Value);
        }
    }

    /// <summary>What runs is told to stop, and nobody waits for it: the cells that have no value yet run with the next calculation.</summary>
    public void Stop()
    {
        if (running is { } left)
        {
            stop.Cancel();
            stop = new CancellationTokenSource();
            left.Cell.Waits = true;
        }
        (running, pass, passes) = (null, null, 0);
    }

    /// <summary>Takes the answer of the code that ran, if it is there: the cells that show it are calculated.</summary>
    public void Arrived()
    {
        if (running is not { Task.IsCompleted: true } done)
            return;
        running = null;
        at++;
        var (cell, answer) = (done.Cell, done.Task.Result);
        cell.Failure = answer.Failure;
        if (cell.Waits)
            return;
        cell.Value.Value = answer.ToValue(book);
        outside.Renewed(cell.Value);
    }

    /// <summary>After a calculation: has the code of the next cell run, where one waits. Whether its answer is there at once.</summary>
    public bool Go()
    {
        if (running == null && book.Python.Runner is { } runner && Next() is { } cell)
        {
            cell.Waits = false;
            var (row, column) = Grid.Cell(cell.Place.Key);
            var read = new Dictionary<string, FunctionArgument>(StringComparer.Ordinal);
            var code = cell.Script!;
            if (cell.Place.Sheet.Cells.TryGet(row, column, out var held) && WorkbookPython.CallOf(cell.Place.Sheet, row, column, held.Formula) is { } call)
            {
                code = book.Python.Shown(call);
                for (var i = 0; i < cell.Inputs.Length && i + 2 < call.Arguments.Length; i++)
                    read[WorkbookPython.Written(call.Arguments[i + 2], row, column, book.Culture)] = cell.Inputs[i];
            }
            running = (cell, Run(runner, new PythonRun(cell.Place.Sheet, new CellRef(row, column), code, cell.AsObject, at == 0, at == 0 ? book.Python.Initialization : null, read), stop.Token));
        }
        return running is { Task.IsCompleted: true };
    }

    /// <summary>The next cell of the run through all of them; one begins where a cell waits. Cells whose results go round in what they read are not run for ever.</summary>
    Running? Next()
    {
        while (true)
        {
            if (pass == null)
            {
                if (!cells.Values.Any(c => c.Waits) || passes++ > cells.Count)
                {
                    passes = 0;
                    return null;
                }
                pass = [.. cells.Values.Where(c => c.Place.Sheet.Index >= 0).OrderBy(c => c.Place.Sheet.Index).ThenBy(c => c.Place.Key)];
                at = 0;
            }
            // One that lost its formula meanwhile has nothing to run.
            while (at < pass.Count && cells.GetValueOrDefault(pass[at].Place) != pass[at])
                pass.RemoveAt(at);
            if (at < pass.Count)
                return pass[at];
            pass = null;
        }
    }

    static async Task<PythonAnswer> Run(IPythonRunner runner, PythonRun run, CancellationToken cancel)
    {
        try
        {
            return await runner.Run(run, cancel).ConfigureAwait(false) ?? PythonAnswer.Failed("");
        }
        catch (Exception e)
        {
            return PythonAnswer.Failed(e.Message);
        }
    }

    /// <summary>What there is to wait for; null for nothing.</summary>
    public Task? Waiting => running?.Task;
}
