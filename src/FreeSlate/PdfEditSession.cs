using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A PDF file that is being edited. Every change is a step that can be undone, and <see cref="Document"/>
/// always is the file as it stands now, to be drawn, read and searched like any other. Text, fonts and pictures keep
/// the form they are stored in. Nothing is written before <see cref="Save(string, PdfSaveOptions?)"/>. Pages are
/// one-based, and their numbers are the ones they have at the moment of the call. Use a session on one thread at a time.
/// </summary>
public sealed partial class PdfEditSession : IDisposable
{
    // The bytes of states that continue each other. Each of the states is a beginning of them.
    sealed class Bytes(byte[] all)
    {
        internal byte[] All = all;
        internal byte[] Until(int length) => length == All.Length ? All : All[..length];
    }

    sealed record State(int Id,string? Name,Bytes Bytes,int Length);

    readonly State source;
    // The first one is the file as it was opened or, when there have been too many steps, the oldest one that is kept.
    readonly List<State> states;
    int at, limit = 100, groups, made, saved;
    PdfDocument document;
    bool disposed;

    PdfEditSession(PdfDocument document)
    {
        this.document = document;
        var bytes = document.Source.Source.ToArray();
        source = new(0,null,new(bytes),bytes.Length);
        var first = source;
        if (!document.CanContinue && !document.IsSigned)
        {
            if (document.WithOwnAnnotations(default) is { } more)
            {
                source.Bytes.All = more;
                first = first with { Length = more.Length };
                this.document = document.Next(more);
            }
            if (!this.document.CanContinue)
            {
                // A damaged file is put in order first. What it shows stays the same.
                bytes = document.Consolidated(null,default);
                if (this.document != document) this.document.Dispose();
                this.document = document.Next(bytes);
                first = new(0,null,new(bytes),bytes.Length);
            }
            document.Dispose();
        }
        states = [first];
    }

    /// <summary>Open a file for editing. The file is read once and may be replaced by <see cref="Save(string, PdfSaveOptions?)"/>.</summary>
    public static PdfEditSession Open(string path,string? password = null) =>
        Start(PdfDocument.Open(path,password));

    /// <summary>Read a file for editing from the current position of a stream, which stays open.</summary>
    public static PdfEditSession Open(Stream stream,string? password = null) =>
        Start(PdfDocument.Open(stream,password));

    /// <summary>Open a file that is encrypted for the holder of a certificate with its private key.</summary>
    public static PdfEditSession OpenWithCertificate(string path,X509Certificate2 certificate) =>
        Start(PdfDocument.OpenWithCertificate(path,certificate));

    /// <inheritdoc cref="OpenWithCertificate(string, X509Certificate2)"/>
    public static PdfEditSession OpenWithCertificate(Stream stream,X509Certificate2 certificate) =>
        Start(PdfDocument.OpenWithCertificate(stream,certificate));

    static PdfEditSession Start(PdfDocument document)
    {
        try { return new(document); }
        catch
        {
            document.Dispose();
            throw;
        }
    }

    /// <summary>The document as it stands now. Every step, and every step that is undone, makes another one and closes
    /// this one, so ask for it anew after each change.</summary>
    public PdfDocument Document
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            return document;
        }
    }

    public int PageCount => Document.PageCount;

    /// <summary>Asked while a step is being made. One that is cancelled leaves the document as it was.</summary>
    public CancellationToken CancellationToken { get; set; }

    /// <summary>Whether the document is another one than the one opened or saved last.</summary>
    public bool Changed => states[at].Id != saved;

    /// <summary>How many steps can be undone at most (100 at first). Older ones are forgotten.</summary>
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

    public bool CanUndo => at > 0 && groups == 0;
    public bool CanRedo => at < states.Count-1 && groups == 0;

    /// <summary>The names of the steps that can be undone, the last one first.</summary>
    public IReadOnlyList<string> Steps => Enumerable.Range(0,at).Select(i => states[at-i].Name!).ToArray();

    /// <summary>The names of the steps that can be done again, the next one first.</summary>
    public IReadOnlyList<string> UndoneSteps => states.Skip(at+1).Select(s => s.Name!).ToArray();

    /// <summary>Undo the last step. False where there is none.</summary>
    public bool Undo() => CanUndo && Go(at-1);

    /// <summary>Do the step again that was undone last. False where there is none.</summary>
    public bool Redo() => CanRedo && Go(at+1);

    bool Go(int to)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        Show(document.Next(states[to].Bytes.Until(states[to].Length)));
        at = to;
        return true;
    }

    void Show(PdfDocument next)
    {
        document.Dispose();
        document = next;
    }

    /// <summary>Make one step of everything that is changed until the result is disposed of.</summary>
    /// <param name="name">What a list of the steps calls it.</param>
    public IDisposable Group(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ObjectDisposedException.ThrowIf(disposed,this);
        return new StepGroup(this,name);
    }

    sealed class StepGroup : IDisposable
    {
        readonly PdfEditSession session;
        readonly string name;
        readonly State before;
        bool closed;

        internal StepGroup(PdfEditSession session,string name)
        {
            (this.session,this.name,before) = (session,name,session.states[session.at]);
            session.groups++;
        }

        public void Dispose()
        {
            if (closed) return;
            closed = true;
            session.groups--;
            int first = session.states.IndexOf(before);
            if (first < 0 || first >= session.at) return;
            session.states[session.at] = session.states[session.at] with { Name = name };
            session.states.RemoveRange(first+1,session.at-first-1);
            session.at = first+1;
            session.Trim();
        }
    }

    // Several changes that only make sense together: either all of them are made or none.
    void Together(string name,Action change)
    {
        var (before,undone) = (states[at],states.GetRange(at+1,states.Count-at-1));
        var bytes = before.Bytes.All;
        try
        {
            using (Group(name)) change();
        }
        catch
        {
            int first = states.IndexOf(before);
            if (first != at)
            {
                before.Bytes.All = bytes;
                Show(document.Next(before.Bytes.Until(before.Length)));
                states.RemoveRange(first+1,states.Count-first-1);
                states.AddRange(undone);
                at = first;
            }
            throw;
        }
    }

    // One step. A plan without a change makes none.
    /// <param name="forget">Whether nothing of what the step changes may stay in the file, so that it begins new bytes.</param>
    internal void Step(string name,Action<PdfDocument,ObjectPlan> change,bool forget = false)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CancellationToken.ThrowIfCancellationRequested();
        var plan = document.Source.CreateWholePlan();
        change(document,plan);
        if (plan.Empty && plan.NewInfo == null) return;
        // A step that brings very much, or one after very many others, begins new bytes instead of continuing the old ones.
        bool whole = forget || !document.IsSigned && (document.Source.HasLongHistory || plan.Added.Count > 200_000 ||
            plan.Added.Sum(a => (a as Dict)?.Stream?.LongLength ?? 0) > 64L << 20);
        var bytes = whole ? document.Consolidated(plan,CancellationToken) : document.Appended(plan,CancellationToken);
        var next = document.Next(bytes);
        var run = whole ? new Bytes(bytes) : states[at].Bytes;
        run.All = bytes;
        states.RemoveRange(at+1,states.Count-at-1);
        states.Add(new(++made,name,run,bytes.Length));
        at++;
        Show(next);
        Trim();
    }

    void Trim()
    {
        // The steps of an open group are one step in the end.
        int more = groups == 0 ? at-limit : 0;
        if (more <= 0) return;
        states.RemoveRange(0,more);
        at -= more;
    }

    byte[] Written(PdfSaveOptions? options)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        // Another arrangement of the bytes breaks a signature, and needs a right that not every password gives.
        if (options == null && (document.IsSigned || !document.AccessRights.CanModify)) return Revised();
        return document.Rewritten(options ?? new(),Changed || states[at].Bytes != source.Bytes || states[at].Length != source.Length,CancellationToken);
    }

    byte[] Revised()
    {
        var now = states[at];
        if (now.Bytes != source.Bytes) throw new InvalidOperationException("Only a complete file can hold what has been changed.");
        // A file that is not damaged is a beginning of the bytes that all states share.
        var before = new ReadOnlyMemory<byte>(source.Bytes.All,0,source.Length);
        if (now.Id == source.Id) return before.ToArray();
        try { return document.SingleRevision(before,CancellationToken); }
        catch (NotSupportedException) { return now.Bytes.Until(now.Length); }
    }

    /// <summary>Write the document as a complete new file, without what was deleted or replaced. An existing file is
    /// replaced after the new one has been written completely, also the one that was opened. Without options the file
    /// keeps its protection, and a signed one gets the changes appended (<see cref="SaveRevision(string)"/>), because
    /// anything else would break its signatures.</summary>
    public void Save(string path,PdfSaveOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        PdfDocument.ReplaceFile(path,Written(options));
        saved = states[at].Id;
    }

    /// <summary>Write the document as a complete new file to an empty stream, which stays open.</summary>
    /// <inheritdoc cref="Save(string, PdfSaveOptions?)"/>
    public void Save(Stream output,PdfSaveOptions? options = null)
    {
        PdfDocument.CheckNewOutput(output);
        output.Write(Written(options));
        saved = states[at].Id;
    }

    /// <summary>Write the bytes of the file as it was opened and all changes as one revision behind them. What was
    /// deleted or replaced stays in such a file for everybody who looks for it. A file that was damaged, or was changed in
    /// more than a hundred steps, can only be saved completely.</summary>
    public void SaveRevision(string path)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        ObjectDisposedException.ThrowIf(disposed,this);
        PdfDocument.ReplaceFile(path,Revised());
        saved = states[at].Id;
    }

    /// <inheritdoc cref="SaveRevision(string)"/>
    public void SaveRevision(Stream output)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        PdfDocument.CheckNewOutput(output);
        output.Write(Revised());
        saved = states[at].Id;
    }

    public void Dispose()
    {
        if (disposed) return;
        disposed = true;
        document.Dispose();
        states.Clear();
        at = 0;
    }
}
