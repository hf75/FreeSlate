namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// What is asked for formulas and takes a while to answer: an address on the web, a function of the program's that waits for a service.
/// The same is asked once, however many formulas want it, until the whole workbook is calculated anew; until its answer is there, it is #BUSY!.
/// </summary>
sealed class Answers(OutsideValues outside)
{
    sealed class Asked(object key)
    {
        public readonly object Key = key;
        public readonly OutsideValue Shown = new(Value.Fail(CellError.Busy));
        public readonly CancellationTokenSource Stop = new();
        public Task<Value>? Task;
    }

    readonly Dictionary<object, Asked> answers = [];
    readonly List<Asked> waiting = [];

    /// <summary>The value a formula asks for by some key, which is asked for if nobody did so far.</summary>
    /// <param name="ask">Gives the answer; what it throws is not caught here.</param>
    public Value Read(Evaluator evaluator, object key, Func<CancellationToken, ValueTask<Value>> ask)
    {
        if (!answers.TryGetValue(key, out var answer))
        {
            answers[key] = answer = new Asked(key);
            answer.Shown.Left = () => Leave(answer);
            var asked = ask(answer.Stop.Token);
            if (asked.IsCompletedSuccessfully)
                answer.Shown.Value = asked.Result;
            else
            {
                answer.Task = asked.AsTask();
                waiting.Add(answer);
            }
        }
        return outside.Read(evaluator, answer.Shown);
    }

    void Leave(Asked answer)
    {
        answers.Remove(answer.Key);
        if (waiting.Remove(answer))
            answer.Stop.Cancel();
    }

    /// <summary>Takes the answers that came since the last calculation: the formulas that wait for them are calculated.</summary>
    public void Arrived()
    {
        for (var i = waiting.Count - 1; i >= 0; i--)
        {
            var answer = waiting[i];
            if (answer.Task is not { IsCompleted: true } task)
                continue;
            answer.Shown.Value = task.Result;
            outside.Renewed(answer.Shown);
            waiting.RemoveAt(i);
        }
    }

    /// <summary>What there is still to wait for; null where everything has answered.</summary>
    public Task? Waiting => waiting.Count == 0 ? null : Task.WhenAll(waiting.Select(w => w.Task!));

    /// <summary>What some keys stand for is asked for again, and the formulas that show it are calculated.</summary>
    public void Again(Predicate<object> which)
    {
        foreach (var answer in answers.Values.Where(a => which(a.Key)).ToList())
        {
            answer.Shown.Left = null;
            Leave(answer);
            outside.Renewed(answer.Shown);
        }
    }

    /// <summary>Everything is asked for again, or what some keys stand for.</summary>
    public void Clear(Predicate<object>? which = null)
    {
        foreach (var answer in answers.Values.Where(a => which == null || which(a.Key)).ToList())
        {
            answer.Shown.Left = null;
            Leave(answer);
        }
    }
}

/// <summary>A call of a function of the program's: calls with the same arguments have one answer.</summary>
sealed class FunctionKey(string name, FunctionArgument[] arguments) : IEquatable<FunctionKey>
{
    public string Name { get; } = name;

    readonly FunctionArgument[] arguments = arguments;

    public bool Equals(FunctionKey? other) => other != null && Name.Equals(other.Name, StringComparison.OrdinalIgnoreCase) && FunctionArgument.Same(arguments, other.arguments);

    public override bool Equals(object? obj) => Equals(obj as FunctionKey);

    public override int GetHashCode()
    {
        var hash = new HashCode();
        hash.Add(Name, StringComparer.OrdinalIgnoreCase);
        foreach (var argument in arguments)
        {
            hash.Add(argument.Rows);
            hash.Add(argument.Columns);
            hash.Add(argument.Value);
        }
        return hash.ToHashCode();
    }
}
