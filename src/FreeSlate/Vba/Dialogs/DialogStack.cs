using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba.Dialogs;

/// <summary>
/// The dialogs of a machine: those that are loaded (UserForms), and what the user does with them. Mouse, keys and what else comes from outside wait until the
/// program lets them in: at once where none runs, while a modal dialog waits, and in DoEvents. So a program is never entered in the middle of a statement,
/// as in Office, where they are messages Windows keeps.
/// </summary>
sealed class DialogStack(VbaMachine machine)
{
    /// <summary>A place where the program waits and lets the user work: how many runs stand below it, and the modal dialog it waits for.</summary>
    sealed class Level
    {
        public int Runs;
        public Dialog? Dialog;
        public bool IsBusy;
        public TaskCompletionSource? Rest;
    }

    readonly List<Level> levels = [new Level()];
    readonly Queue<(Func<ValueTask> Work, TaskCompletionSource? Done)> waiting = [];

    internal VbaMachine Machine { get; } = machine;

    /// <summary>The dialogs that are loaded, the first one first.</summary>
    internal List<Dialog> Loaded { get; } = [];

    /// <summary>The dialog that has to be answered before anything else; null where no modal one is shown.</summary>
    internal Dialog? Modal => levels[^1].Dialog ?? levels.FindLast(l => l.Dialog is { IsVisible: true })?.Dialog;

    /// <summary>The dialog in front, which has the keys.</summary>
    internal Dialog? Front { get; set; }

    /// <summary>Something the user does, or that has to happen when the program lets it: done when it is over.</summary>
    internal ValueTask DoAsync(Func<ValueTask> work)
    {
        var level = levels[^1];
        if (!level.IsBusy && waiting.Count == 0 && Machine.Active.Count == level.Runs)
            return WorkAsync(level, work);
        var done = new TaskCompletionSource();
        waiting.Enqueue((work, done));
        return new(done.Task);
    }

    /// <summary>Something that happens when the program next lets it, and nobody waits for.</summary>
    internal void Post(Func<ValueTask> work) => waiting.Enqueue((work, null));

    /// <summary>Does something in the way the program around the machine wants it done.</summary>
    ValueTask AnswerAsync(Func<ValueTask> work) => Machine.Answering is { } answering ? answering(work) : work();

    async ValueTask WorkAsync(Level level, Func<ValueTask> work)
    {
        level.IsBusy = true;
        try
        {
            await AnswerAsync(work);
        }
        finally
        {
            level.IsBusy = false;
            Rest(level);
        }
        await DrainAsync();
    }

    /// <summary>A level has nothing to do any more: whoever waits for its end, or for the end of its dialog, goes on.</summary>
    static void Rest(Level level)
    {
        if (level.IsBusy || level.Rest is not { } rest || level.Dialog is { IsVisible: true })
            return;
        level.Rest = null;
        rest.TrySetResult();
    }

    /// <summary>Does what waits, as long as this is the level that may.</summary>
    internal async ValueTask DrainAsync()
    {
        while (waiting.Count > 0 && levels[^1] is { IsBusy: false } level && Machine.Active.Count == level.Runs)
        {
            var (work, done) = waiting.Dequeue();
            level.IsBusy = true;
            try
            {
                await AnswerAsync(work);
                done?.TrySetResult();
            }
            catch (Exception e) when (done != null)
            {
                done.TrySetException(e);
            }
            finally
            {
                level.IsBusy = false;
                Rest(level);
            }
        }
    }

    /// <summary>The last program ended: what waited for that is done.</summary>
    internal ValueTask IdleAsync() => waiting.Count > 0 && levels.Count == 1 ? DrainAsync() : default;

    /// <summary>DoEvents: what waits is done, and what comes while the host works.</summary>
    internal async ValueTask DoEventsAsync()
    {
        var level = new Level { Runs = Machine.Active.Count };
        levels.Add(level);
        try
        {
            await DrainAsync();
            await Machine.Host.DoEvents();
            await DrainAsync();
            while (level.IsBusy)
                await (level.Rest ??= new TaskCompletionSource()).Task;
        }
        finally
        {
            levels.Remove(level);
        }
    }

    /// <summary>Waits until a dialog is hidden or unloaded, while the user works with it.</summary>
    internal async ValueTask WaitAsync(Dialog dialog)
    {
        var level = new Level { Runs = Machine.Active.Count, Dialog = dialog };
        levels.Add(level);
        try
        {
            await DrainAsync();
            while (dialog.IsVisible || level.IsBusy)
                await (level.Rest ??= new TaskCompletionSource()).Task;
        }
        finally
        {
            levels.Remove(level);
        }
    }

    /// <summary>The machine is stopped: no dialog is waited for any more.</summary>
    internal void Stopped()
    {
        foreach (var level in levels.ToList())
        {
            if (level.Dialog != null)
                level.Dialog.Close();
            level.Rest?.TrySetCanceled();
        }
    }

    /// <summary>All is as at the beginning: the dialogs close without any event.</summary>
    internal void Forget()
    {
        foreach (var dialog in Loaded.ToList())
            dialog.Drop();
        Loaded.Clear();
        while (waiting.TryDequeue(out var item))
            item.Done?.TrySetCanceled();
        foreach (var level in levels.Skip(1).ToList())
            level.Rest?.TrySetCanceled();
    }

    // ---------------------------------------------------------------- what the language has for them

    /// <summary>Load: a dialog is there as soon as a program names it, so there is nothing left to do (measured: error 361 for what is none, 91 for nothing).</summary>
    internal static void Load(VbaValue target) => _ = Of(target);

    internal static ValueTask UnloadAsync(VbaValue target) => Of(target).UnloadAsync(1);

    /// <summary>The dialog a value is.</summary>
    static Dialog Of(VbaValue target) => (target.AsObject ?? throw VbaErrors.Raise(VbaErrors.ObjectNotSet)) switch
    {
        VbaInstance { Base: FormControl { Kind: VbaControlKind.Form, Dialog: { } dialog } } => dialog.EndedEarly ? throw VbaErrors.Raise(VbaErrors.ObjectNotSet) : dialog,
        FormControl { Kind: VbaControlKind.Form, Dialog: { } dialog } => dialog,
        // Error$(361) has no text; these two give one (measured).
        _ => throw new VbaException(361, "Can't load or unload this object"),
    };

    /// <summary>UserForms.Add: a new dialog by the name of its module; error 424 where there is none.</summary>
    internal async ValueTask<VbaValue> AddAsync(string name) =>
        Machine.Program.Find(name) is { IsClass: true, CreateBase: not null } ? await Machine.CreateAsync(name) : throw VbaErrors.Raise(VbaErrors.ObjectRequired);
}

/// <summary>The collection UserForms: the dialogs that are loaded.</summary>
sealed class UserFormsObject(DialogStack dialogs) : VbaObject
{
    static readonly VbaType Described = VbaType.Of<UserFormsObject>("UserForms", t =>
    {
        t.Get("Count As Long", o => o.Dialogs.Loaded.Count, "How many dialogs are loaded.");
        t.Get("Item(Index)", (o, a) => o.At(a[0]), "A dialog that is loaded, by its number from 0.");
        t.Method("Add(Name As String) As Object", (o, a) => o.Dialogs.AddAsync(a[0]), "Loads another dialog of a module.");
        t.Default("Item");
        t.Each(o => o.Dialogs.Loaded.ToList().Select(d => (VbaValue)d.Instance));
    });

    DialogStack Dialogs { get; } = dialogs;

    /// <summary>Numbers alone name them: error 13 for a text, 9 for a number there is none of (measured).</summary>
    VbaValue At(VbaValue index) => (Dialogs.Machine.Region.ToLong(index) is var i && i >= 0 && i < Dialogs.Loaded.Count ? Dialogs.Loaded[i] : throw VbaErrors.Raise(VbaErrors.Subscript)).Instance;

    public override VbaType Type => Described;

    /// <summary>Measured: TypeName gives "Object".</summary>
    public override string TypeName => "Object";

    public override object Identity => Dialogs;
}
