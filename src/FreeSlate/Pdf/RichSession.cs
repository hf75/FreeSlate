namespace FreeSlate;

/// <summary>One opt-in instance of a RichMedia annotation. Activation changes
/// state and supplies data to the host. The engine executes no asset or script.</summary>
public sealed partial class PdfRichMediaSession : IDisposable
{
    readonly PdfDocument document;
    readonly int index;
    readonly bool allowPageActivation;
    bool closed, wasCurrent, wasVisible;
    public PdfRichMedia Media { get; }
    public bool Active { get; private set; }
    public int? Configuration { get; private set; }
    public int? View { get; private set; }
    public bool ShowSnapshot => Active && View is int i && Media.Views[i].HasSnapshot;
    public IReadOnlyList<PdfRichState> State { get; private set; } = [];

    internal PdfRichMediaSession(PdfDocument document, int index, PdfRichMedia media, bool allowPageActivation,
        IPdfRichMediaRuntime? runtime)
    {
        this.runtime=runtime;
        (this.document,this.index,Media,this.allowPageActivation) = (document,index,media,allowPageActivation);
        (Configuration,View) = (media.InitialConfiguration,media.InitialView);
    }

    void EnsureOpen()
    {
        ObjectDisposedException.ThrowIf(closed,this);
        if (invoking) throw new InvalidOperationException("Reentrant RichMedia runtime call.");
    }

    public void Activate(int? configuration = null, int? view = null)
    {
        EnsureOpen();
        int id = configuration ?? Media.InitialConfiguration ?? throw new InvalidDataException("Missing RichMedia configuration.");
        var selected = view ?? Media.InitialView;
        if ((uint)id >= Media.Configurations.Count || selected is int v && (uint)v >= Media.Views.Count)
            throw new ArgumentOutOfRangeException(nameof(configuration));
        var state = document.RichViewState(index,id,selected);
        Deliver(id,state);
        (Configuration,View,State,Active) = (id,selected,state,true);
    }

    public void Deactivate()
    {
        EnsureOpen();
        Active = false;
        State = [];
    }

    public void SelectView(int view)
    {
        EnsureOpen();
        if (!Active) throw new InvalidOperationException("Inactive RichMedia annotation.");
        Activate(Configuration,view);
    }

    public void NotifyPage(bool current, bool visible)
    {
        EnsureOpen();
        if (allowPageActivation && !Active &&
            (Media.Activation == "PO" && current && !wasCurrent || Media.Activation == "PV" && visible && !wasVisible))
            Activate();
        if (Active && (Media.Deactivation == "PC" && wasCurrent && !current ||
                       Media.Deactivation == "PI" && wasVisible && !visible))
            Deactivate();
        (wasCurrent,wasVisible) = (current,visible);
    }

    static IReadOnlyList<PdfRichState> CloneState(IEnumerable<PdfRichState> state, int count)
    {
        long left = 16 * 1024 * 1024;
        var prepared = new List<PdfRichState>();
        foreach (var item in state)
        {
            if ((uint)item.Instance >= count || (item.Text == null) == (item.Bytes == null) ||
                prepared.Count >= 250000 || (left -= (item.Bytes?.Length ?? item.Text!.Length * 2L) +
                (item.Node?.Length??0)*2L) < 0)
                throw new InvalidDataException("Invalid rich media instance state.");
            prepared.Add(item with { Bytes = item.Bytes?.ToArray() });
        }
        return prepared.AsReadOnly();
    }

    /// <summary>Ask the host for state for each active instance, in configuration
    /// order. A null result means the instance supplies no state for this view.</summary>
    public PdfRichBookmark Save(Func<int,PdfRichInstance,PdfRichState?>? capture = null)
    {
        EnsureOpen();
        if (!Active || Configuration is not int id) throw new InvalidOperationException("Inactive RichMedia annotation.");
        var entries = Media.Configurations[id].Instances;
        IEnumerable<PdfRichState> Capture()
        {
            for (int i = 0; i < entries.Count; i++)
                if (capture!(i,entries[i]) is { } state) yield return state with { Instance = i };
        }
        if (capture==null && runtime!=null) capture=runtime.SaveState;
        invoking=true;
        try
        {
            var copy=CloneState(capture==null ? State : Capture(),entries.Count);
            ObjectDisposedException.ThrowIf(closed,this);
            return new(id,View,copy);
        }
        finally { invoking=false; }
    }

    public void Restore(PdfRichBookmark saved)
    {
        EnsureOpen();
        if ((uint)saved.Configuration >= Media.Configurations.Count ||
            saved.View is int view && (uint)view >= Media.Views.Count)
            throw new ArgumentOutOfRangeException(nameof(saved));
        var state = CloneState(saved.State,Media.Configurations[saved.Configuration].Instances.Count);
        Deliver(saved.Configuration,state);
        (Configuration,View,State,Active) = (saved.Configuration,saved.View,state,true);
    }

    public void Dispose()
    {
        if (closed) return;
        closed = true;
        Active = false;
        State = [];
        document.ForgetRich(this);
    }
}
