using System.Security;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Links between workbooks: those that are open in the application follow each other after each change, as Excel's do; the values of others are read from the files of the host when a formula is entered that names
// them, or when a macro has them updated.
public sealed partial class ExcelApplication
{
    /// <summary>The open workbook a link means, by its whole path or by the name alone: Excel has no two workbooks of one name open.</summary>
    Opened? OpenedAs(string path, Workbook but) => opened.Find(o => o.Book != but
        && (string.Equals(o.Book.FileName, path, StringComparison.OrdinalIgnoreCase) || string.Equals(NameOf(o.Book), path[(path.LastIndexOfAny(['\\', '/']) + 1)..], StringComparison.OrdinalIgnoreCase)));

    /// <summary>How formulas show another workbook: one that is open by its name alone, others by their path.</summary>
    internal string ShownAs(string path, Workbook from) => OpenedAs(path, from) is { } there ? NameOf(there.Book) : path;

    /// <summary>The workbook with a path for the links of another: an open one, else what the host's file holds; null where there is none that can be read.</summary>
    Workbook? Source(Workbook from, string path)
    {
        if (OpenedAs(path, from) is { } there)
            return there.Book;
        if (Host.Files is not { } files || IsText(path))
            return null;
        try
        {
            return files.Find(path) is { IsFolder: false } ? Read(files, path, null, null) : null;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or InvalidDataException or FormatException or PasswordException or SecurityException)
        {
            return null;
        }
    }

    /// <summary>The open workbooks that read another one, each with the path it knows that by: saved under another name they read it there (Excel leads the links of open workbooks along).</summary>
    List<(Workbook Book, string Source)> ReadersOf(Opened known) =>
        [.. opened.Where(o => o != known && o.Book.Links.Books.Count > 0).SelectMany(o => o.Book.LinkSources.Where(s => s.Kind == LinkSourceKind.Workbook && OpenedAs(s.Path, o.Book) == known).Select(s => (o.Book, s.Path)))];

    /// <summary>Brings over what formulas of a workbook read of others that are open, where these hold something else than the last time.</summary>
    void Follow(Opened known)
    {
        if (opened.Count < 2 || known.Book.Links.Books.Count == 0)
            return;
        foreach (var source in known.Book.LinkSources)
        {
            if (source.Kind != LinkSourceKind.Workbook || OpenedAs(source.Path, known.Book) is not { } other)
                continue;
            Settle(other.Book);
            if (known.Followed.TryGetValue(other.Book, out var stamp) && stamp.Equals(other.Book.Stamp))
                continue;
            known.Followed[other.Book] = other.Book.Stamp;
            var saved = known.Book.Saved;
            known.Book.UpdateLink(source.Path, other.Book);
            known.Book.Saved = saved;
        }
    }

    /// <summary>The kind of link a macro means: 1 for other workbooks (xlExcelLinks), 2 for objects of other programs (xlOLELinks); others there are none of.</summary>
    static IEnumerable<LinkSource> LinksOf(Workbook book, int kind) =>
        book.LinkSources.Where(s => kind switch { 1 => s.Kind == LinkSourceKind.Workbook, 2 => s.Kind is LinkSourceKind.Ole or LinkSourceKind.Dde, _ => false });

    /// <summary>Workbook.LinkSources: the paths of the workbooks formulas read, as an array that counts from 1; Empty where there are none (measured).</summary>
    internal static VbaValue LinkSources(Workbook book, int kind)
    {
        var paths = LinksOf(book, kind).Select(s => (VbaValue)s.Path).ToArray();
        return paths.Length > 0 ? CellValues.List(paths) : VbaValue.Empty;
    }

    /// <summary>Workbook.LinkInfo: 1 whether a link is updated by itself (1) or by hand (2), 3 how it stands (XlLinkStatus).</summary>
    internal VbaValue LinkInfo(Workbook book, string name, int wanted, int kind)
    {
        if (LinksOf(book, kind).FirstOrDefault(s => IsNamed(s, name)) is not { } source)
            throw ExcelErrors.MethodFailed("LinkInfo", "Workbook");
        return wanted switch
        {
            1 => 1,
            3 when OpenedAs(source.Path, book) != null => 9,
            3 => source.State switch { LinkState.MissingFile => 1, LinkState.MissingSheet => 2, _ => 0 },
            _ => throw ExcelErrors.MethodFailed("LinkInfo", "Workbook"),
        };
    }

    static bool IsNamed(LinkSource source, string name) =>
        string.Equals(source.Path, name, StringComparison.OrdinalIgnoreCase) || name.IndexOfAny(['\\', '/']) < 0 && string.Equals(source.Path[(source.Path.LastIndexOfAny(['\\', '/']) + 1)..], name, StringComparison.OrdinalIgnoreCase);

    /// <summary>Workbook.UpdateLink: takes the values of other workbooks anew; those of all links where none is named.</summary>
    internal async ValueTask UpdateLinksAsync(Workbook book, VbaValue names)
    {
        IReadOnlyList<string> wanted = names.IsMissing ? [.. LinksOf(book, 1).Select(s => s.Path)] : names.AsArray is { } many ? [.. Enumerable.Range(0, many.Length).Select(i => many.ElementAt(i).ToText())] : [names.ToText()];
        foreach (var name in wanted)
        {
            if (LinksOf(book, 1).FirstOrDefault(s => IsNamed(s, name)) is not { } source || Source(book, source.Path) is not { } other)
                throw ExcelErrors.MethodFailed("UpdateLink", "Workbook");
            book.UpdateLink(source.Path, other);
        }
        await Affected(book);
    }

    /// <summary>Workbook.ChangeLink: leads a link to another file.</summary>
    internal async ValueTask ChangeLinkAsync(Workbook book, string name, string target)
    {
        if (LinksOf(book, 1).FirstOrDefault(s => IsNamed(s, name)) is not { } source)
            throw ExcelErrors.MethodFailed("ChangeLink", "Workbook");
        var own = string.Equals(book.FileName, target, StringComparison.OrdinalIgnoreCase);
        if (!own && Source(book, target) is null)
            throw ExcelErrors.MethodFailed("ChangeLink", "Workbook");
        book.ChangeLink(source.Path, target, own ? book : Source(book, target));
        await Affected(book);
    }

    /// <summary>Workbook.BreakLink: formulas that read the other workbook become their values.</summary>
    internal async ValueTask BreakLinkAsync(Workbook book, string name)
    {
        if (LinksOf(book, 1).FirstOrDefault(s => IsNamed(s, name)) is not { } source)
            throw ExcelErrors.MethodFailed("BreakLink", "Workbook");
        Settle(book);
        book.BreakLink(source.Path);
        await Affected(book);
    }
}
