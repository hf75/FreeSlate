namespace FreeSlate.Xlsx.Calc;

// The values formulas get from outside the workbook: of programs that run beside it, of the web, of scripts.
sealed partial class Calculator
{
    OutsideValues? outside;

    /// <summary>Which cells show values from outside.</summary>
    public OutsideValues Outside => outside ??= new OutsideValues();

    /// <summary>Whether a value from outside became another one since the formulas that show it were calculated.</summary>
    bool Told => outside is { Waits: true };

    /// <summary>The calculation is over: values from outside no formula asks for any more go, and code that waits runs. Whether what it gave is there at once, to be calculated with.</summary>
    public bool Settled()
    {
        outside?.Settle();
        return python != null && python.Go();
    }

    Answers? answers;

    /// <summary>What is asked for formulas and takes a while to answer.</summary>
    public Answers Answers => answers ??= new Answers(Outside);

    WebAnswers? web;

    /// <summary>What the web answered formulas.</summary>
    public WebAnswers Web => web ??= Pages();

    WebAnswers Pages()
    {
        var made = new WebAnswers(Book, Outside, Answers);
        made.Look();
        return made;
    }

    PythonRuns? python;

    /// <summary>The Python of cells.</summary>
    public PythonRuns Python => python ??= new PythonRuns(Book, Outside);

    /// <summary>What formulas wait for; null where everything has answered.</summary>
    public Task? Waiting => (answers?.Waiting, python?.Waiting) switch
    {
        (null, var code) => code,
        (var asked, null) => asked,
        var (asked, code) => Task.WhenAny(asked, code),
    };

    /// <summary>What was asked for once is asked for again: the whole workbook is calculated because somebody wants it anew.</summary>
    public void AskAgain()
    {
        answers?.Clear();
        python?.Reset();
    }

    /// <summary>Takes what came from outside since the last calculation.</summary>
    void Arrived()
    {
        web?.Look();
        answers?.Arrived();
        python?.Arrived();
    }

    /// <summary>Nobody waits for code that runs any more.</summary>
    public void StopWaiting() => python?.Stop();
}
