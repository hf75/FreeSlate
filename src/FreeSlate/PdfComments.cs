namespace FreeSlate;

public enum PdfTextMarkKind { Highlight, Underline, StrikeOut, Squiggly }

public enum PdfShapeKind { Rectangle, Ellipse }

/// <summary>What a line ends with.</summary>
public enum PdfLineEnding { None, OpenArrow, ClosedArrow, ReversedOpenArrow, ReversedClosedArrow, Butt, Slash, Diamond, Square, Circle }

/// <summary>What somebody has decided about a comment.</summary>
public enum PdfCommentState { None, Accepted, Rejected, Cancelled, Completed }

/// <summary>A comment on a page: a mark on text, a note, a drawing, a stamp and whatever else is laid over the page
/// without being a part of its content. <see cref="PdfDocument.Comments"/> reads them,
/// <see cref="PdfEditSession.AddComment"/> adds one, and one that was read can be changed with a <c>with</c> expression
/// and given to <see cref="PdfEditSession.ChangeComment"/>. Places and lengths are in points on the page as it is shown,
/// from its upper left corner, whatever its rotation and its unit.</summary>
public abstract record PdfComment
{
    private protected PdfComment() { }

    /// <summary>Who wrote it. Without a name a new comment gets the author of the session.</summary>
    public string Author { get; init; } = "";

    /// <summary>What it says. Lines end with a line feed. A text box and a line with a caption show it on the page.</summary>
    public string Text { get; init; } = "";
    public string Subject { get; init; } = "";

    /// <summary>The color of its lines or its mark as 0xRRGGBB. Without one a new comment gets the usual one:
    /// yellow for highlighting, notes and files, black for the frame of a text box, red for the others.</summary>
    public uint? Color { get; init; }

    /// <summary>From 0, not to be seen, to 1, covering what is below it.</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>Whether it is there when the page is printed.</summary>
    public bool Printed { get; init; } = true;
    public bool Hidden { get; init; }

    /// <summary>Whether programs have to leave it as it is. It has to be unlocked before anything else can be changed.</summary>
    public bool Locked { get; init; }

    /// <summary>The page it was read from, zero for a new one.</summary>
    public int Page { get; internal init; }

    /// <summary>Its place among everything that is laid over the page, from zero, as in <see cref="PdfAnnotationArea"/>
    /// and <see cref="PdfPageComment"/>. It changes when something before it is deleted.</summary>
    public int Index { get; internal init; } = -1;

    /// <summary>The name that tells it from the others of the page. Comments of some programs have none.</summary>
    public string Name { get; internal init; } = "";

    /// <summary>The <see cref="Index"/> of the comment it answers.</summary>
    public int? ReplyTo { get; internal init; }
    public DateTimeOffset? Created { get; internal init; }
    public DateTimeOffset? Modified { get; internal init; }

    /// <summary>The upright box around everything it draws.</summary>
    public PdfViewBox Bounds { get; internal init; } = new(0,0,0,0);
}

/// <summary>A mark on text. The areas are those of <see cref="PdfPageText.Areas"/>.</summary>
public sealed record PdfTextMark(PdfTextMarkKind Kind,IReadOnlyList<PdfQuad> Areas) : PdfComment
{
    /// <summary>A mark on an upright box.</summary>
    public PdfTextMark(PdfTextMarkKind kind,PdfViewBox area) : this(kind,[PdfQuad.Of(area)]) { }
}

/// <summary>A note, shown as an icon of the same size at every zoom, with its upper left corner at a place.</summary>
public sealed record PdfNote(PdfPoint Place) : PdfComment
{
    /// <summary>Note, Comment, Key, Help, Paragraph, NewParagraph or Insert.</summary>
    public string Icon { get; init; } = "Note";

    /// <summary>Whether its text is shown at once.</summary>
    public bool Open { get; init; }
}

/// <summary>Text on the page, in a frame if <see cref="Width"/> is not zero. A height of zero makes the box as high as
/// the text.</summary>
public sealed record PdfTextBox(PdfViewBox Area) : PdfComment
{
    public PdfTextFormat Format { get; init; } = new();

    /// <summary>The color behind the text as 0xRRGGBB, none without one.</summary>
    public uint? Fill { get; init; }

    /// <summary>The width of the frame. Its color is <see cref="PdfComment.Color"/>.</summary>
    public double Width { get; init; }

    /// <summary>A line that leads from what the text is about to the frame: two points, or three with a bend.</summary>
    public IReadOnlyList<PdfPoint>? Callout { get; init; }

    /// <summary>What the line has at its first point.</summary>
    public PdfLineEnding Ending { get; init; } = PdfLineEnding.OpenArrow;
}

/// <summary>Lines drawn by hand.</summary>
public sealed record PdfInk(IReadOnlyList<IReadOnlyList<PdfPoint>> Strokes) : PdfComment
{
    public double Width { get; init; } = 1;
}

/// <summary>A straight line, with arrows at its ends if they are wanted.</summary>
public sealed record PdfLine(PdfPoint From,PdfPoint To) : PdfComment
{
    public double Width { get; init; } = 1;
    public PdfLineEnding Start { get; init; }
    public PdfLineEnding End { get; init; }

    /// <summary>The color inside of closed endings as 0xRRGGBB.</summary>
    public uint? Fill { get; init; }

    /// <summary>The lengths of dashes and gaps, none for a solid line.</summary>
    public IReadOnlyList<double>? Dashes { get; init; }

    /// <summary>Whether the line shows its text.</summary>
    public bool Caption { get; init; }
}

/// <summary>A rectangle, or an ellipse inside of one. The line runs along the inner side of the area.</summary>
public sealed record PdfShape(PdfShapeKind Kind,PdfViewBox Area) : PdfComment
{
    public double Width { get; init; } = 1;

    /// <summary>The color inside as 0xRRGGBB, none without one.</summary>
    public uint? Fill { get; init; }
    public IReadOnlyList<double>? Dashes { get; init; }

    /// <summary>How large the bows of a line are that is drawn like a cloud, up to 2. Zero is an ordinary line.</summary>
    public double Cloud { get; init; }
}

/// <summary>A line through several points, closed to a polygon or open.</summary>
public sealed record PdfPolygon(IReadOnlyList<PdfPoint> Points,bool Closed = true) : PdfComment
{
    public double Width { get; init; } = 1;
    public uint? Fill { get; init; }
    public IReadOnlyList<double>? Dashes { get; init; }

    /// <inheritdoc cref="PdfShape.Cloud"/>
    public double Cloud { get; init; }

    /// <summary>What an open line has at its first point.</summary>
    public PdfLineEnding Start { get; init; }

    /// <summary>What an open line has at its last point.</summary>
    public PdfLineEnding End { get; init; }
}

/// <summary>A stamp: a label in a frame, or a picture. If one side of the area is zero, it follows from the other one and
/// from the picture. If both are, the picture gets its natural size, and a label is 36 points high.</summary>
public sealed record PdfStamp(PdfViewBox Area) : PdfComment
{
    /// <summary>What it says. The first line is the large one. Known to every program are Approved, NotApproved, AsIs,
    /// Confidential, Departmental, Draft, Experimental, Expired, Final, ForComment, ForPublicRelease,
    /// NotForPublicRelease, Sold and TopSecret.</summary>
    public string Label { get; init; } = "";

    /// <summary>A PNG, JPEG, GIF, BMP or TIFF file to be shown instead of a label, or a PDF file of which the first page is shown. It
    /// is not read back.</summary>
    public byte[]? Picture { get; init; }
}

/// <summary>A sign where text is missing.</summary>
public sealed record PdfCaret(PdfViewBox Area) : PdfComment
{
    /// <summary>Whether a new paragraph begins there.</summary>
    public bool Paragraph { get; init; }
}

/// <summary>A mark on something that is to be blacked out. Nothing is removed yet, everything below it can still be read.</summary>
public sealed record PdfRedactionMark(IReadOnlyList<PdfQuad> Areas) : PdfComment
{
    /// <summary>A mark on an upright box.</summary>
    public PdfRedactionMark(PdfViewBox area) : this([PdfQuad.Of(area)]) { }

    /// <summary>The color the area is filled with in the end as 0xRRGGBB. Without one it is left empty.</summary>
    public uint? Fill { get; init; } = 0;

    /// <summary>What is written over the area in the end.</summary>
    public string Overlay { get; init; } = "";
    public PdfTextFormat Format { get; init; } = new() { Color = 0xffffff };

    /// <summary>Whether that text is repeated until it fills the area.</summary>
    public bool Repeat { get; init; }
}

/// <summary>A file that is attached to a place of a page. <see cref="PdfDocument.Attachments"/> lists it as well and
/// gives its content.</summary>
public sealed record PdfFileComment(PdfPoint Place,string FileName) : PdfComment
{
    /// <summary>The content of the file. It has to be given for a new comment and is not read back.</summary>
    public byte[]? Data { get; init; }
    public string MediaType { get; init; } = "application/octet-stream";

    /// <summary>PushPin, Graph, Paperclip or Tag.</summary>
    public string Icon { get; init; } = "PushPin";
}

/// <summary>A comment of a kind that can be read, moved and deleted, but not made: sounds and what later versions of the
/// format bring.</summary>
public sealed record PdfOtherComment(string Type,PdfViewBox Area) : PdfComment;
