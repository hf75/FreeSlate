using System.Globalization;
using System.Text;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Pages of the web that macros write: parts that are published, whole workbooks.
public sealed partial class ExcelApplication
{
    /// <summary>Writes the page of a part: a new one, or the one that is there with what the part holds now.</summary>
    internal void Publish(VbaArguments? a, PublishedPart part, bool isNew)
    {
        var files = FilesNeeded();
        var path = a is { } called ? PathOf(called, part.FileName) : part.FileName;
        try
        {
            Settle(part.Sheet.Workbook);
            var page = !isNew && files.Find(path) is { IsFolder: false } ? Encoding.UTF8.GetString(BytesOf(files, path)) : null;
            Write(files, path, PageBytes(part.ToHtml(page)));
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or InvalidOperationException)
        {
            throw ExcelErrors.Failed(e.Message);
        }
    }

    /// <summary>Whether the folder of a file is there; so it is taken to be where a program gives macros no files.</summary>
    internal bool HasFolderOf(string path) => Host.Files is not { } files || Path.GetDirectoryName(path) is not { Length: > 0 } folder || files.Find(folder) is { IsFolder: true };

    /// <summary>Publishes what is published each time the workbook is saved. Excel asks before it does, and where no questions are to be asked it does not (measured).</summary>
    void Republish(Workbook book)
    {
        if (!DisplayAlerts)
            return;
        foreach (var part in book.PublishedParts.Where(p => p.Republishes))
            Publish(null, part, false);
    }

    /// <summary>A page in letters every program reads alike, whatever code page it takes them to be in: others by their numbers, as Excel writes those its code page lacks.</summary>
    static byte[] PageBytes(string page)
    {
        var plain = new StringBuilder(page.Length);
        foreach (var rune in page.EnumerateRunes())
        {
            if (rune.IsAscii)
                plain.Append((char)rune.Value);
            else
                plain.Append(CultureInfo.InvariantCulture, $"&#{rune.Value};");
        }
        return Encoding.ASCII.GetBytes(plain.ToString());
    }

    /// <summary>A workbook as a page of the web, by itself or as the only part of an archive of one (MHTML).</summary>
    byte[] PageOf(Workbook book, bool isArchive)
    {
        Settle(book);
        var page = PageBytes(book.ToWebPage());
        if (!isArchive)
            return page;
        var archive = new StringBuilder("MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=\"----=_Workbook\"\r\n\r\n------=_Workbook\r\nContent-Location: file:///C:/workbook.htm\r\n"
            + "Content-Transfer-Encoding: base64\r\nContent-Type: text/html; charset=\"us-ascii\"\r\n\r\n");
        archive.Append(Convert.ToBase64String(page, Base64FormattingOptions.InsertLineBreaks)).Append("\r\n------=_Workbook--\r\n");
        return Encoding.ASCII.GetBytes(archive.ToString());
    }
}
