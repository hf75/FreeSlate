using FreeSlate.Vba;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The note at a cell, which goes where the cell goes. (The threads of comments newer than notes are <see cref="ThreadObject"/>.)</summary>
sealed class CommentObject(RangeObject cell) : SheetPart(cell.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<CommentObject>("Comment", t =>
    {
        t.Get("Author As String", o => o.Note.Author ?? "");
        t.Property("Visible As Boolean", o => o.Note.Visible, (o, value) => o.Sheet.ShowNote(o.Note.Cell.Row, o.Note.Cell.Column, value.ToBoolean()));
        t.Method("Text([Text], [Start], [Overwrite]) As String", (o, a) => o.Text(a));
        t.Method("Delete", o =>
        {
            o.Sheet.RemoveNote(o.Note.Cell.Row, o.Note.Cell.Column);
            o.Excel.Forget(o.Sheet);
        });
        t.Get("Shape As Shape", o => new NoteShapeObject(o));
        t.Method("Next As Comment", o => o.Beside(1));
        t.Method("Previous As Comment", o => o.Beside(-1));
        t.Inherits(Shared);
    });

    readonly RangeObject cell = cell;

    /// <summary>The cell of the note.</summary>
    public RangeObject Cell => cell;

    /// <exception cref="VbaException">Error 424: the note was deleted.</exception>
    public CellNote Note => Excel.NotesOf(Sheet).FirstOrDefault(n => n.Cell == cell.Area.First) ?? throw ExcelErrors.Deleted();

    public static CommentObject Of(Worksheet sheet, CellNote note) => new(new RangeObject(sheet, new RangeRef(note.Cell)));

    /// <summary>
    /// The text, after it was given another where one is told (measured): from a place on in place of all that stands from there on, or put in there. An empty text alone changes nothing, and
    /// Overwrite without a place is refused.
    /// </summary>
    string Text(VbaArguments a)
    {
        var (now, place) = (Note.Text, Note.Cell);
        if (!a.Has(0))
            return now;
        if (!a[0].IsText)
            throw ExcelErrors.MethodFailed("Text", "Comment");
        var given = a[0].ToText();
        if (!a.Has(1))
        {
            if (a.Has(2))
                throw ExcelErrors.Invalid();
            if (given.Length > 0)
                Sheet.SetNote(place.Row, place.Column, given);
            return Note.Text;
        }
        // What follows is replaced where nothing is said of it; to say so is an error (measured).
        var start = a[1].ToInt32() - 1;
        if (start < 0 || a.Flag(2, false))
            throw ExcelErrors.Invalid();
        start = Math.Min(start, now.Length);
        Sheet.ReplaceNoteText(place.Row, place.Column, start, a.Has(2) ? 0 : now.Length - start, given);
        return Note.Text;
    }

    VbaValue Beside(int by)
    {
        var all = Excel.NotesOf(Sheet);
        var place = Note.Cell;
        for (var i = 0; i < all.Count; i++)
        {
            if (all[i].Cell == place)
                return i + by >= 0 && i + by < all.Count ? Of(Sheet, all[i + by]) : VbaValue.Nothing;
        }
        return VbaValue.Nothing;
    }

    public override VbaType Type => Described;

    public override object Identity => cell.Exists ? (OriginSheet, "Comment", cell.Area.First) : this;

    public override VbaObject? Parent => cell;
}

/// <summary>The notes of a sheet, row by row.</summary>
sealed class CommentsObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<CommentsObject>("Comments", t =>
    {
        t.Collection("Comment", o => o.All.Count, (o, index) => index.ToInt32() is >= 1 and var number && number <= o.All.Count ? CommentObject.Of(o.Sheet, o.All[number - 1]) : throw ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    IReadOnlyList<CellNote> All => Excel.NotesOf(Sheet);

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "Comments");
}

/// <summary>The text of a note, whose characters have fonts of their own: what the text frame of its box hands out.</summary>
sealed class NoteCharacters(VbaObject owner, RangeObject cell) : CharacterSource(owner, cell.Book)
{
    (Worksheet Sheet, int Row, int Column) At => (cell.Sheet, cell.Area.Row, cell.Area.Column);

    public override string Text => At is var (sheet, row, column) ? string.Concat(sheet.NoteRuns(row, column).Select(r => r.Text)) : "";

    public override ValueTask ReplaceAsync(int start, int length, string text)
    {
        var (sheet, row, column) = At;
        sheet.ReplaceNoteText(row, column, start, length, text);
        return default;
    }

    public override LookTarget LookOf(VbaObject characters, int start, int length) => new NoteLook(characters, this, start, length);

    /// <summary>The fonts of some characters of a note.</summary>
    sealed class NoteLook(VbaObject owner, NoteCharacters note, int start, int length) : LookTarget(note.Book, owner)
    {
        public override IEnumerable<Formatting> Looks
        {
            get
            {
                var (sheet, row, column) = note.At;
                var (at, told, runs) = (0, false, sheet.NoteRuns(row, column));
                foreach (var run in runs)
                {
                    if (at < start + (long)length && at + run.Text.Length > start)
                    {
                        yield return new Formatting(run.Font);
                        told = true;
                    }
                    at += run.Text.Length;
                }
                if (!told)
                    yield return new Formatting(runs.Count > 0 ? runs[^1].Font : Worksheet.NoteFont);
            }
        }

        public override void Change(Func<Formatting, FormatChange> change)
        {
            var (sheet, row, column) = note.At;
            sheet.FormatNoteText(row, column, start, length, change(Looks.First()));
        }
    }
}

/// <summary>A comment of a thread at a cell: the one that began it, or a reply.</summary>
sealed class ThreadObject(CommentThread thread, string? reply) : SheetPart(thread.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ThreadObject>("CommentThreaded", t =>
    {
        t.Get("Author As Author", o => new AuthorObject(o.Own, o));
        t.Get("Date", o => VbaValue.Date(o.Own.Date.ToOADate()));
        t.Get("Replies As CommentsThreaded", o => new ThreadsObject(o.Sheet, o));
        // A reply is never resolved, only its thread is (measured).
        t.Property("Resolved As Boolean", o => o.reply == null && o.Thread.Resolved, (o, value) => o.Thread.Resolved = o.reply == null ? value.ToBoolean() : throw ExcelErrors.Failed());
        t.Method("AddReply([Text]) As CommentThreaded", (o, a) => o.Reply(a));
        t.Method("Text([Text], [Start], [Overwrite]) As String", (o, a) => o.Text(a));
        t.Method("Delete", o =>
        {
            if (o.reply == null)
                o.Thread.Delete();
            else
                o.Thread.DeleteReply(o.Place);
        });
        t.Method("Next As CommentThreaded", o => o.Beside(1));
        t.Method("Previous As CommentThreaded", o => o.Beside(-1));
        t.Inherits(Shared);
    });

    /// <summary>What tells the reply from the others of the thread; null for the comment that began it.</summary>
    readonly string? reply = reply;

    /// <summary>Whether it is a reply, which has none of its own.</summary>
    public bool IsReply => reply != null;

    /// <exception cref="VbaException">Error 424: the thread was deleted.</exception>
    public CommentThread Thread => Excel.ThreadsOf(Sheet).Any(t => t.Id == thread.Id) ? thread : throw ExcelErrors.Deleted();

    /// <summary>The place of the comment in the thread; the one that began it is number 0.</summary>
    int Place
    {
        get
        {
            if (reply == null)
                return 0;
            var all = Thread.Comments;
            for (var i = 1; i < all.Count; i++)
            {
                if (all[i].Id == reply)
                    return i;
            }
            throw ExcelErrors.Deleted();
        }
    }

    CellComment Own => Thread.Comments[Place];

    /// <summary>A reply at the thread's end, with or without a text; nothing where the thread is resolved (measured).</summary>
    VbaValue Reply(VbaArguments a)
    {
        if (Thread.Resolved)
            return VbaValue.Nothing;
        Thread.Reply(a.Text(0, ""), RangeObject.Name(Excel));
        return new ThreadObject(thread, Thread.Comments[^1].Id);
    }

    string Text(VbaArguments a)
    {
        var now = Own.Text;
        if (!a.Has(0))
            return now;
        var given = a[0].ToText();
        if (a.Has(1))
        {
            var start = Math.Min(a[1].ToInt32() - 1, now.Length);
            if (start < 0)
                throw ExcelErrors.MethodFailed("Text", "CommentThreaded");
            given = now[..start] + given + (a.Flag(2, true) ? "" : now[start..]);
        }
        if (string.IsNullOrWhiteSpace(given))
            throw ExcelErrors.MethodFailed("Text", "CommentThreaded");
        Thread.Edit(Place, given);
        return given;
    }

    VbaValue Beside(int by)
    {
        if (reply != null)
        {
            var at = Place + by;
            return at > 0 && at < Thread.Comments.Count ? new ThreadObject(thread, Thread.Comments[at].Id) : VbaValue.Nothing;
        }
        var all = Excel.ThreadsOf(Sheet);
        for (var i = 0; i < all.Count; i++)
        {
            if (all[i].Id == thread.Id)
                return i + by >= 0 && i + by < all.Count ? new ThreadObject(all[i + by], null) : VbaValue.Nothing;
        }
        return VbaValue.Nothing;
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, thread.Id, reply);

    /// <summary>The cell; of a reply the comment that began the thread (measured).</summary>
    public override VbaObject? Parent => reply == null ? new RangeObject(Sheet, new RangeRef(Thread.Cell)) : new ThreadObject(thread, null);
}

/// <summary>The threads of comments of a sheet, row by row, or the replies to a comment: a reply has none (measured).</summary>
sealed class ThreadsObject(Worksheet sheet, ThreadObject? comment) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ThreadsObject>("CommentsThreaded", t =>
    {
        t.Collection("CommentThreaded", o => o.Count, (o, index) => index.ToInt32() is >= 1 and var number && number <= o.Count ? o.At(number) : throw ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    int Count => comment == null ? Excel.ThreadsOf(Sheet).Count : comment.IsReply ? 0 : comment.Thread.Comments.Count - 1;

    ThreadObject At(int number) => comment == null ? new(Excel.ThreadsOf(Sheet)[number - 1], null) : new(comment.Thread, comment.Thread.Comments[number].Id);

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "CommentsThreaded", comment?.Identity);

    public override VbaObject? Parent => comment ?? base.Parent;
}

/// <summary>Who wrote a comment of a thread.</summary>
sealed class AuthorObject(CellComment comment, ThreadObject of) : BookPart(of.Book)
{
    public static readonly VbaType Described = VbaType.Of<AuthorObject>("Author", t =>
    {
        t.Get("Name As String", o => o.comment.Author);
        // Where users sign in to a service, it and their name there; "None" and the name itself where they do not.
        t.Get("ProviderID As String", o => o.comment.Provider ?? "None");
        t.Get("UserID As String", o => o.comment.User ?? o.comment.Author);
        t.Inherits(Shared);
    });

    readonly CellComment comment = comment;

    public override VbaType Type => Described;

    public override VbaObject? Parent => of;
}
