using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx;

/// <summary>
/// What a user of the workbook did, step by step, to be undone and done again. A program calls <see cref="Begin"/>
/// before it carries out what the user asked for: everything that is changed from then on, with however many calls, is
/// one step until the next one begins. Nothing is kept before the first.
/// Undoing brings back what the workbook held when the step began: its cells and formats, sheets, names, tables, pivot
/// tables, drawings, what its window shows. Results of formulas are not kept: calculate after undoing as after any change
/// (<see cref="Workbook.Recalculate"/> calculates only what the step reaches). Tables, charts, drawings and pivot tables a program
/// holds are to be asked for anew afterwards; the sheets and the names stay the same objects. What belongs to the program and
/// not to the workbook's file (its culture, clock, functions and lists) is no part of the steps.
/// </summary>
public sealed class History
{
    readonly Workbook book;
    readonly List<Step> done = [], undone = [];

    /// <summary>The step that takes what is changed now; null before the first.</summary>
    Step? open;

    int limit = 100;

    internal History(Workbook book) => this.book = book;

    sealed class Step(string? name, Workbook.State before)
    {
        public string? Name = name;

        /// <summary>What the workbook held beside its rows as the step began.</summary>
        public readonly Workbook.State Before = before;

        /// <summary>What it held as the step was undone.</summary>
        public Workbook.State? After;

        /// <summary>The rows and formats that changed, as they were before.</summary>
        public readonly List<Change> Changes = [];
    }

    /// <summary>How many steps are kept to be undone (100 at first, as in Excel); older ones are forgotten.</summary>
    public int Limit
    {
        get => limit;
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            limit = value;
            Trim();
        }
    }

    /// <summary>
    /// Begins a step: what follows belongs to it until the next begins. A step that changed nothing is not kept, nor is
    /// one that changed only what the window shows (the sheet in front, what is selected, the zoom); steps that were undone cannot be done again
    /// once something else was changed.
    /// </summary>
    /// <param name="name">What a list of the steps calls it ("Typing in B3").</param>
    public void Begin(string? name = null)
    {
        var now = book.Take(open?.Before);
        if (open != null && Changed(open, now))
            Close(open);
        Open(name, now);
    }

    void Open(string? name, Workbook.State now)
    {
        open = new Step(name, now);
        var journal = book.Keep();
        (journal.Step, journal.Edited) = (open.Changes, false);
        journal.Next();
    }

    /// <summary>The open step is over: it can be undone, and what was undone before it is gone.</summary>
    void Close(Step step)
    {
        done.Add(step);
        undone.Clear();
        Trim();
    }

    void Trim()
    {
        if (done.Count > limit)
            done.RemoveRange(0, done.Count - limit);
    }

    /// <summary>Whether anything was changed since a step began that is neither a formula's result nor what the window shows.</summary>
    bool Changed(Step step, Workbook.State now) => book.Keep().Edited || !now.Holds(step.Before);

    bool OpenChanged => open != null && (book.Keep().Edited || Changed(open, book.Take(open.Before)));

    /// <summary>Whether steps are kept: one was begun.</summary>
    internal bool IsKept => open != null;

    /// <summary>
    /// Begins a step where the open one has changed something already; one that has not, which a program may have begun just now, gets the name where it has none. Nothing where no steps are kept.
    /// </summary>
    internal void Part(string name)
    {
        if (open == null)
            return;
        if (OpenChanged)
            Begin(name);
        else
            open.Name ??= name;
    }

    /// <summary>Whether there is a step to undo.</summary>
    public bool CanUndo => done.Count > 0 || OpenChanged;

    /// <summary>Whether there is a step to do again.</summary>
    public bool CanRedo => undone.Count > 0 && !OpenChanged;

    /// <summary>The names of the steps that can be undone, the last one first.</summary>
    public IReadOnlyList<string?> Steps
    {
        get
        {
            var names = done.Select(s => s.Name).Reverse().ToList();
            if (OpenChanged)
                names.Insert(0, open!.Name);
            return names;
        }
    }

    /// <summary>The names of the steps that can be done again, the next one first.</summary>
    public IReadOnlyList<string?> UndoneSteps => CanRedo ? undone.Select(s => s.Name).Reverse().ToList() : [];

    /// <summary>Undoes the last step; false where there is none.</summary>
    public bool Undo()
    {
        if (open == null)
            return false;
        var journal = book.Keep();
        var now = book.Take(open.Before);
        Step step;
        if (Changed(open, now))
        {
            step = open;
            undone.Clear();
        }
        else if (done.Count > 0)
        {
            // What the calculation alone did since the step goes first.
            journal.Step = null;
            journal.Revert(open.Changes);
            now = open.Before;
            book.Restore(now);
            step = done[^1];
            done.RemoveAt(done.Count - 1);
        }
        else
            return false;
        journal.Step = null;
        step.After = now;
        journal.Revert(step.Changes);
        book.Restore(step.Before);
        undone.Add(step);
        Open(null, step.Before);
        return true;
    }

    /// <summary>Does the step again that was undone last; false where there is none, or where something else was changed since.</summary>
    public bool Redo()
    {
        if (open == null || !CanRedo)
            return false;
        var journal = book.Keep();
        journal.Step = null;
        journal.Revert(open.Changes);
        book.Restore(open.Before);
        var step = undone[^1];
        undone.RemoveAt(undone.Count - 1);
        journal.Repeat(step.Changes);
        // The window shows the place where the step was made.
        book.Restore(step.After!, step.Before);
        done.Add(step);
        Open(null, step.After!);
        return true;
    }

    /// <summary>Forgets all steps; nothing is kept until the next one begins.</summary>
    public void Clear()
    {
        done.Clear();
        undone.Clear();
        open = null;
        book.Keep().Step = null;
    }

    /// <summary>A sheet was read from its part now: what it holds is what it held at every moment before.</summary>
    internal void Loaded(Worksheet sheet) => open?.Before.Add(sheet);
}
