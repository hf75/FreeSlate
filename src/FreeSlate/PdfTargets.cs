namespace FreeSlate;

/// <summary>Where a link, a bookmark or a button leads: to a <see cref="PdfPageTarget"/> in the document, a
/// <see cref="PdfWebTarget"/>, another file with <see cref="PdfFileTarget"/>, or to a <see cref="PdfCommandTarget"/> of the
/// program that shows the document.</summary>
public abstract record PdfTarget
{
    private protected PdfTarget() { }
}

/// <summary>A place in the document. The view says what is to be seen of the page, in points on the page as it is shown.</summary>
public sealed record PdfPageTarget(PdfViewTarget View) : PdfTarget
{
    /// <summary>The beginning of a page, as large as the reader has chosen.</summary>
    public PdfPageTarget(int page) : this(new PdfViewTarget(page,"XYZ",0,0)) { }

    /// <summary>A place on a page that is to be at the upper left of what is seen.</summary>
    /// <param name="zoom">How large, 1 for the size on paper. Without it the reader decides.</param>
    public PdfPageTarget(int page,PdfPoint place,double? zoom = null) : this(new PdfViewTarget(page,"XYZ",place.X,place.Y,zoom)) { }

    /// <summary>A part of a page that is to fill what is seen.</summary>
    public PdfPageTarget(int page,PdfViewBox area) : this(new PdfViewTarget(page,"FitR",Rectangle:area)) { }

    /// <summary>The number of the page.</summary>
    public int Page => View.Page;
}

/// <summary>An address on the web, for mail (<c>mailto:</c>) or of anything else that has one.</summary>
public sealed record PdfWebTarget(string Address) : PdfTarget;

/// <summary>Another file, named as the document sees it: <c>annex.pdf</c> or <c>../2026/report.pdf</c>. A file that is no
/// PDF file is opened by the program it belongs to.</summary>
public sealed record PdfFileTarget(string Path) : PdfTarget
{
    /// <summary>The page to be opened, in a PDF file.</summary>
    public int? Page { get; init; }

    /// <summary>The place to be opened by its name in that file, instead of a page.</summary>
    public string? Place { get; init; }

    /// <summary>Whether a new window is opened. Without it the reader decides.</summary>
    public bool? NewWindow { get; init; }
}

/// <summary>A command of the program that shows the document. Every program knows NextPage, PrevPage, FirstPage and
/// LastPage, many of them know Print, GoBack and others.</summary>
public sealed record PdfCommandTarget(string Name) : PdfTarget;

/// <summary>Empty the fields of a form, or give them the values they had at first.</summary>
/// <param name="Fields">The full names of the fields, all of them without a list.</param>
/// <param name="Others">Whether all fields but these are meant.</param>
public sealed record PdfResetTarget(IReadOnlyList<string>? Fields = null,bool Others = false) : PdfTarget;

/// <summary>How the values of a form are sent.</summary>
public enum PdfSubmitFormat { Fdf, Html, Xfdf, Pdf }

/// <summary>Send the values of a form to an address.</summary>
public sealed record PdfSubmitTarget(string Address,PdfSubmitFormat Format = PdfSubmitFormat.Html) : PdfTarget
{
    /// <summary>The full names of the fields that are sent, all of them without a list.</summary>
    public IReadOnlyList<string>? Fields { get; init; }

    /// <summary>Whether all fields but these are meant.</summary>
    public bool Others { get; init; }
}

/// <summary>Hide some fields of a form, or show them again.</summary>
/// <param name="Fields">Their full names.</param>
public sealed record PdfHideTarget(IReadOnlyList<string> Fields,bool Hidden = true) : PdfTarget;

/// <summary>Run a script in the language of Acrobat (JavaScript). This library never runs one itself. Many programs do
/// not do so either, or ask first.</summary>
public sealed record PdfScriptTarget(string Script) : PdfTarget;

/// <summary>An action of a kind that can be read but not made. It stays as it is until another target takes its place.</summary>
public sealed record PdfOtherTarget(string Type) : PdfTarget;
