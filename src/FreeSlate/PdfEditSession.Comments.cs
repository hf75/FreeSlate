using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Who writes comments, answers and decisions where they do not say it themselves.</summary>
    public string Author { get; set => field = value ?? ""; } = "";

    /// <summary>Put a comment on a page, above everything that is there.</summary>
    /// <returns>The comment as the document has it now, with its name, its dates and the sizes that were left open.</returns>
    public PdfComment AddComment(int page,PdfComment comment) => AddComments(page,comment)[0];

    /// <summary>Put comments on a page in one step.</summary>
    /// <inheritdoc cref="AddComment"/>
    public IReadOnlyList<PdfComment> AddComments(int page,params IReadOnlyList<PdfComment> comments)
    {
        Checked([page]);
        ArgumentNullException.ThrowIfNull(comments);
        return Add(comments.Count == 1 ? "Add comment" : "Add comments",comments.Select(c => (page,c)).ToArray());
    }

    IReadOnlyList<PdfComment> Add(string name,IReadOnlyList<(int Page,PdfComment Comment)> comments,Func<int,string?>? joined = null)
    {
        if (comments.Count == 0) return [];
        if (comments.Any(c => c.Comment == null)) throw new ArgumentNullException(nameof(comments));
        IReadOnlyList<string> names = [];
        Step(name,(pdf,plan) => names = pdf.BuildComments(plan,comments,Author,CancellationToken,joined));
        var stored = comments.Select(c => c.Page).Distinct().ToDictionary(p => p,p => document.ReadComments(p).ToLookup(c => c.Name));
        return comments.Select((c,i) => stored[c.Page][names[i]].First()).ToArray();
    }

    /// <summary>Mark a text wherever it stands, regardless of line breaks.</summary>
    /// <param name="like">What the marks are to be: a <see cref="PdfTextMark"/> or a <see cref="PdfRedactionMark"/>, whose areas
    /// are not regarded. Without it the text is highlighted.</param>
    /// <param name="pages">The pages to look at, all of them without a list.</param>
    /// <returns>The marks, one for each place where the text stands.</returns>
    public IReadOnlyList<PdfComment> MarkText(string text,PdfComment? like = null,bool matchCase = false,IReadOnlyList<int>? pages = null)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        var wanted = pages == null ? null : Checked(pages).ToHashSet();
        var marks = new List<(int,PdfComment)>();
        PdfPageText? page = null;
        foreach (var hit in document.FindText(text,matchCase,cancellationToken:CancellationToken))
        {
            if (wanted?.Contains(hit.Page) == false) continue;
            if (page?.Page != hit.Page) page = document.PageText(hit.Page);
            if (page.Areas(new(hit.Start,hit.Length)) is { Count:>0 } areas) marks.Add((hit.Page,Mark(like,areas)));
        }
        return Add("Mark text",marks);
    }

    /// <summary>Mark some of the text of a page.</summary>
    /// <param name="range">What is to be marked, as <see cref="PdfDocument.PageText"/> gives it.</param>
    /// <param name="like"><inheritdoc cref="MarkText(string, PdfComment?, bool, IReadOnlyList{int}?)" path="/param[@name='like']"/></param>
    public PdfComment MarkText(int page,PdfTextRange range,PdfComment? like = null)
    {
        Checked([page]);
        var areas = document.PageText(page).Areas(range);
        if (areas.Count == 0) throw new ArgumentException("There is no text to be marked.",nameof(range));
        return Add("Mark text",[(page,Mark(like,areas))])[0];
    }

    static PdfComment Mark(PdfComment? like,IReadOnlyList<PdfQuad> areas) => like switch
    {
        null => new PdfTextMark(PdfTextMarkKind.Highlight,areas), PdfTextMark mark => mark with { Areas = areas }, PdfRedactionMark mark => mark with { Areas = areas },
        _ => throw new ArgumentException("Expected a mark on text.",nameof(like))
    };

    /// <summary>Suggest another text without changing the one that is there. The old text is struck out, and a sign shows
    /// where the new one is to be put, which stands in the comment. Without a new text the old one is to be deleted, and at a
    /// range without a length something is to be inserted.</summary>
    /// <returns>The comment that holds the new text.</returns>
    public PdfComment SuggestText(int page,PdfTextRange range,string text)
    {
        Checked([page]);
        ArgumentNullException.ThrowIfNull(text);
        if (text.Length == 0 && range.Length == 0) throw new ArgumentException("There is nothing to be changed.",nameof(text));
        var letters = document.PageText(page);
        var areas = letters.Areas(range);
        if (range.Length != 0 && areas.Count == 0) throw new ArgumentException("There is no text to be changed.",nameof(range));
        const uint color = 0x1e5ad2;
        var gone = new PdfTextMark(PdfTextMarkKind.StrikeOut,areas) { Color = text.Length == 0 ? 0xe02020 : color,Subject = "Cross-out" };
        if (text.Length == 0) return Add("Suggest text",[(page,gone)])[0];
        // Behind the last character, or before the first one of the line that follows.
        var at = range.Length != 0 ? new PdfQuad(areas[^1].TopRight,areas[^1].TopRight,areas[^1].BottomRight,areas[^1].BottomRight)
            : letters.CursorAt(range.Start) ?? throw new ArgumentException("There is no place in the text.",nameof(range));
        double height = Math.Max(4,Math.Sqrt(Math.Pow(at.TopLeft.X-at.BottomLeft.X,2)+Math.Pow(at.TopLeft.Y-at.BottomLeft.Y,2))), size = height*.5;
        var sign = new PdfCaret(new(at.BottomLeft.X-size/2,at.BottomLeft.Y-size*.6,size,size)) { Text = text,Color = color,Subject = range.Length == 0 ? "Inserted Text" : "Replacement Text" };
        return range.Length == 0 ? Add("Suggest text",[(page,sign)])[0]
            : Add("Suggest text",[(page,sign),(page,gone)],i => i == 0 ? "Replace" : "StrikeOutTextEdit")[0];
    }

    /// <summary>Change a comment. Only that is written in which the given one differs from the one in the document, so
    /// that everything stays that other programs have said about it.</summary>
    /// <param name="comment">A comment that was read or returned before, with other values:
    /// <c>session.ChangeComment(note with { Text = "Done" })</c>.</param>
    /// <returns>The comment as the document has it now.</returns>
    public PdfComment ChangeComment(PdfComment comment)
    {
        ArgumentNullException.ThrowIfNull(comment);
        Step("Change comment",(pdf,plan) => pdf.BuildCommentChange(plan,comment,CancellationToken));
        return Again(comment);
    }

    /// <summary>Move a comment, together with others that are bound to it.</summary>
    /// <param name="dx">How far to the right, in points.</param>
    /// <param name="dy">How far down, in points.</param>
    /// <returns>The comment as the document has it now.</returns>
    public PdfComment MoveComment(PdfComment comment,double dx,double dy)
    {
        ArgumentNullException.ThrowIfNull(comment);
        Step("Move comment",(pdf,plan) => pdf.BuildCommentMove(plan,comment,dx,dy,CancellationToken));
        return Again(comment);
    }

    // Nothing has been added or deleted since.
    PdfComment Again(PdfComment comment)
    {
        var all = document.ReadComments(comment.Page);
        return (comment.Name.Length != 0 ? all.FirstOrDefault(c => c.Name == comment.Name && c.Index == comment.Index) ?? all.FirstOrDefault(c => c.Name == comment.Name) : null) ??
            all.First(c => c.Index == comment.Index);
    }

    /// <summary>Delete comments, with the answers to them and what has been decided about them.</summary>
    public void DeleteComments(params IReadOnlyList<PdfComment> comments)
    {
        ArgumentNullException.ThrowIfNull(comments);
        if (comments.Count == 0) return;
        Step(comments.Count == 1 ? "Delete comment" : "Delete comments",(pdf,plan) => pdf.BuildCommentDeletion(plan,comments,CancellationToken));
    }

    /// <summary>Answer a comment, in the name of the <see cref="Author"/>.</summary>
    /// <returns>The answer, which is a comment itself.</returns>
    public PdfComment ReplyTo(PdfComment comment,string text)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        Step("Reply to comment",(pdf,plan) => pdf.BuildReply(plan,comment,Author,text,null,CancellationToken));
        return document.ReadComments(comment.Page)[^1];
    }

    /// <summary>Say what the <see cref="Author"/> has decided about a comment. <see cref="PdfDocument.CommentThreads"/> tells it.</summary>
    public void SetCommentState(PdfComment comment,PdfCommentState state)
    {
        if (!Enum.IsDefined(state)) throw new ArgumentOutOfRangeException(nameof(state));
        Step("Set state of comment",(pdf,plan) => pdf.BuildReply(plan,comment,Author,state+" set by "+Author,state.ToString(),CancellationToken));
    }

    /// <summary>Put a check mark behind a comment for the <see cref="Author"/>, or take it away.</summary>
    public void CheckComment(PdfComment comment,bool done = true) =>
        Step(done ? "Check comment" : "Uncheck comment",(pdf,plan) => pdf.BuildReply(plan,comment,Author,(done ? "Marked" : "Unmarked")+" set by "+Author,done ? "Marked" : "Unmarked",CancellationToken));
}
