using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>One comment of a thread: what was written, by whom and when, in the time of the computer that reads it.</summary>
public sealed record CellComment(string Text, string Author, DateTime Date)
{
    /// <summary>What tells the comment from all others, whatever is written in it.</summary>
    internal string Id { get; init; } = "";

    /// <summary>The service the author signed in to and who it is there; null where the file does not say.</summary>
    internal string? Provider { get; init; }
    internal string? User { get; init; }
}

/// <summary>
/// A thread of comments at a cell, as Excel has them beside the older notes (<see cref="CellNote"/>): the comment it
/// began with, the replies to it and whether what it is about is done. The thread goes where its cell goes.
/// </summary>
public sealed class CommentThread
{
    readonly string id;

    internal CommentThread(Worksheet sheet, string id)
    {
        Sheet = sheet;
        this.id = id;
    }

    public Worksheet Sheet { get; }

    internal string Id => id;

    /// <summary>The cell the thread belongs to.</summary>
    /// <exception cref="InvalidOperationException">The thread was removed, or its cell was deleted.</exception>
    public CellRef Cell => Read().Cell;

    /// <summary>The comment the thread began with and the replies in their order.</summary>
    public IReadOnlyList<CellComment> Comments => Read().Comments;

    /// <summary>What the thread began with.</summary>
    public string Text => Comments[0].Text;

    /// <summary>Who began the thread.</summary>
    public string Author => Comments[0].Author;

    /// <summary>Whether what the thread is about is done. A thread that is done takes no reply until it is opened again.</summary>
    public bool Resolved
    {
        get => Read().Resolved;
        set
        {
            Sheet.Formattable("objects");
            CommentThreads.Resolve(Sheet, id, value);
            Sheet.Touch();
        }
    }

    /// <summary>Adds a reply at the thread's end; its text may be empty, as Excel's macros may leave it (measured).</summary>
    /// <exception cref="InvalidOperationException">The thread is resolved.</exception>
    public void Reply(string text, string author)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentException.ThrowIfNullOrWhiteSpace(author);
        Sheet.Formattable("objects");
        if (Resolved)
            throw new InvalidOperationException("The thread is resolved; it takes a reply when it is opened again.");
        CommentThreads.Reply(Sheet, id, text, author);
        Sheet.Touch();
    }

    /// <summary>Gives one of the comments another text; the first is number 0.</summary>
    public void Edit(int index, string text)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        Sheet.Formattable("objects");
        CommentThreads.Edit(Sheet, id, index, text);
        Sheet.Touch();
    }

    /// <summary>Takes a reply away; the first comment, number 0, goes with the thread only (<see cref="Delete"/>).</summary>
    public void DeleteReply(int index)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        Sheet.Formattable("objects");
        CommentThreads.Edit(Sheet, id, index, null);
        Sheet.Touch();
    }

    /// <summary>Takes the thread away with all its comments.</summary>
    public void Delete()
    {
        Sheet.Formattable("objects");
        CommentThreads.Delete(Sheet, id);
        Sheet.Touch();
    }

    (CellRef Cell, List<CellComment> Comments, bool Resolved) Read() =>
        CommentThreads.Read(Sheet, id) ?? throw new InvalidOperationException("The thread is no longer in the workbook.");
}

public sealed partial class Worksheet
{
    /// <summary>The threads of comments at the sheet's cells, row by row (not the older notes, see <see cref="Notes"/>).</summary>
    public IReadOnlyList<CommentThread> Comments
    {
        get
        {
            Load();
            return CommentThreads.All(this).Select(t => new CommentThread(this, t.Id)).ToList();
        }
    }

    /// <summary>The thread of comments at a cell; null for a cell without one.</summary>
    public CommentThread? Comment(int row, int column)
    {
        Load();
        return CommentThreads.All(this).Find(t => t.Cell == new CellRef(row, column)).Id is { } id ? new CommentThread(this, id) : null;
    }

    public CommentThread? Comment(string cell) => CellRef.Parse(cell) is var place ? Comment(place.Row, place.Column) : null;

    /// <summary>Begins a thread of comments at a cell.</summary>
    /// <param name="text">What it says; it may be empty, as Excel's macros may leave it (measured).</param>
    /// <param name="author">The name the comment is shown under.</param>
    /// <exception cref="InvalidOperationException">The cell has a note or a thread already: a cell has one of them.</exception>
    public CommentThread AddComment(int row, int column, string text, string author)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentException.ThrowIfNullOrWhiteSpace(author);
        Check(row, column);
        Formattable("objects");
        Refusals.Unshared(Workbook);
        var cell = new CellRef(row, column);
        if (Comment(row, column) != null)
            throw new InvalidOperationException($"The cell {cell} has a thread of comments; reply to it.");
        if (Note(row, column) != null)
            throw new InvalidOperationException($"The cell {cell} has a note, which takes no thread of comments beside it.");
        var id = CommentThreads.Begin(this, cell, text, author);
        Touch();
        return new CommentThread(this, id);
    }

    public CommentThread AddComment(string cell, string text, string author)
    {
        var place = CellRef.Parse(cell);
        return AddComment(place.Row, place.Column, text, author);
    }
}
