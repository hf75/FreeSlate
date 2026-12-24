using System.Text;
using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Calc;

// The functions that read a file of text into cells. Everything here was measured (tests/corpus/xlsx/questions/live/03-import, 04-import-values).
static partial class Functions
{
    /// <summary>The functions that read a file, which "Refresh All" reads again.</summary>
    internal static bool Imports(string name) => name is "IMPORTTEXT" or "IMPORTCSV";

    /// <summary>IMPORTTEXT(file, delimiter or widths, rows to skip, rows to take, code page, language).</summary>
    static Value ImportText(ref Args a)
    {
        var form = Form(ref a, 1);
        var (skip, take, page) = (a.Number(2, 0), a.Has(3) ? a.Number(3) : double.NaN, a.Has(4) ? a.Number(4) : TextCode.Utf8);
        if (a.Failed)
            return a.Failure;
        if (form == null || Culture(ref a, 5) is not { } culture)
            return TextImport.Wrong;
        // 0 is the code page of the system, which is that of Western Europe here.
        page = Math.Truncate(page);
        if (page is < 0 or > ushort.MaxValue || TextCode.Of(page == 0 ? TextCode.Windows : (int)page) is not { } code)
            return TextImport.Wrong;
        return Imported(ref a, "IMPORTTEXT", new TextImport(form, code, culture, skip, take));
    }

    /// <summary>IMPORTCSV(file, rows to skip, rows to take, language): cells with commas between them, in UTF-8.</summary>
    static Value ImportCsv(ref Args a)
    {
        var (skip, take) = (a.Number(1, 0), a.Has(2) ? a.Number(2) : double.NaN);
        if (a.Failed)
            return a.Failure;
        if (Culture(ref a, 3) is not { } culture)
            return TextImport.Wrong;
        return Imported(ref a, "IMPORTCSV", new TextImport(new CsvForm(",", false, true), Encoding.UTF8, culture, skip, take));
    }

    static Value Imported(ref Args a, string name, TextImport import)
    {
        var file = a.Text(0).Trim();
        if (a.Failed)
            return a.Failure;
        if (file.Length == 0)
            return TextImport.Wrong;
        var given = new FunctionArgument[a.Count];
        for (var i = 0; i < given.Length; i++)
            given[i] = FunctionArgument.Of(a.E, a[i]);
        var book = a.E.Calc.Book;
        return a.E.Calc.Web.Read(a.E, new FunctionKey(name, given), name, file, bytes => import.Read(bytes, book), TextImport.Wrong) ?? a.E.NotAvailable(name);
    }

    /// <summary>What divides the cells of a line: a text, or the places they begin at; null where the argument says neither.</summary>
    static CsvForm? Form(ref Args a, int argument)
    {
        const string Tab = "\t";
        if (!a.Has(argument))
            return new CsvForm(Tab, false, true);
        if (!a.E.ToArray(a[argument], out var given, out var failure))
        {
            a.Fail(failure);
            return null;
        }
        if (!a[argument].IsArray && given is { Rows: 1, Columns: 1 } && given[0, 0] is { IsText: true, Text: var text })
        {
            // Where several characters divide the cells, a quote counts wherever it stands.
            return new CsvForm(text.Length == 0 ? Tab : text, text.Length > 1, true);
        }
        var places = new int[given.Rows == 1 ? given.Columns : 0];
        for (var i = 0; i < places.Length; i++)
        {
            var place = given[0, i];
            if (place.IsError)
                a.Fail(place);
            if (place.IsText || place.IsError)
                return null;
            var at = place.IsNumber ? Math.Truncate(place.Number) : place.IsLogical && place.Logical ? 1 : 0;
            if (at is < 0 or > int.MaxValue || i > 0 && at <= places[i - 1])
                return null;
            places[i] = (int)at;
        }
        return places.Length == 0 ? null : new CsvForm("", false, true, places);
    }

    /// <summary>
    /// The language an argument names, the user's where it names none; null for one that is not known. (The Excel this was measured with gives #VALUE!
    /// for every language, against its documentation.)
    /// </summary>
    static Culture? Culture(ref Args a, int argument)
    {
        if (!a.Has(argument) || a.Count > argument && a[argument].IsEmpty)
            return a.E.Calc.Book.Culture;
        var name = a.Text(argument);
        if (a.Failed)
            return null;
        try
        {
            return name.Length == 0 ? null : Xlsx.Culture.Get(name);
        }
        catch (ArgumentException)
        {
            return null;
        }
    }
}
