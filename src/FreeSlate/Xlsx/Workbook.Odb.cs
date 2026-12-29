using FreeSlate.Fonts;
using FreeSlate.Odf;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate;

// Databases of OpenDocument (.odb), which LibreOffice Base writes: each table a sheet.
public sealed partial class Workbook
{
    /// <summary>
    /// The database the workbook was opened from (.odb): its tables as the file defines them, its queries, its forms and reports, and statements
    /// that ask it; null for a workbook of any other kind.
    /// </summary>
    public Database? Database { get; private set; }

    /// <summary>Opens a database of OpenDocument (.odb); see <see cref="OpenOdb(byte[], FontLocator?)"/>.</summary>
    public static Workbook OpenOdb(string path, FontLocator? fonts = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        return OpenOdb(File.ReadAllBytes(path), fonts);
    }

    /// <summary>
    /// Opens a database of OpenDocument (.odb), as LibreOffice Base keeps them: each table whose data lie in the file becomes a sheet of its name
    /// with a table on it, its columns with their names, widths, number formats, order and filters as the database shows them, its values numbers,
    /// texts, logical values, dates and times. A picture in a table is one in its cell; other bytes are a line that says how many they are, and stay
    /// in the database as long as the line does. Rows beyond those of a sheet are not shown, but kept. The database's queries and views become
    /// queries of the workbook (<see cref="Queries"/>) that ask these tables; each is worked out when it is loaded or looked at.
    /// <see cref="Database"/> tells the rest: how the tables are defined, and the forms and reports, each of which opens as the document it is with the
    /// data in it. Of a file that only names a database elsewhere nothing is fetched: its sheets have the headings the file tells of, and no rows.
    /// </summary>
    /// <exception cref="InvalidDataException">The file is damaged.</exception>
    public static Workbook OpenOdb(byte[] bytes, FontLocator? fonts = null) => OpenOdb(bytes, null, fonts);

    static Workbook OpenOdb(byte[] bytes, string? password, FontLocator? fonts)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        using var package = OdfPackage.Open(bytes, password);
        var database = OdfDatabase.Read(package);
        var tables = database.Tables.FindAll(t => t.Statement == null);
        var book = Create(tables.Count > 0 ? [.. DatabaseSheets.Names(tables.Select(t => t.Name))] : ["Sheet1"]);
        book.Format = WorkbookFormat.Database;
        book.Package.Signed = OdfSigned.Of(package);
        if (fonts != null)
            book.Faces = BookFonts.Of(fonts);
        DatabaseSheets.Fill(book, database);
        // A view is a query that is asked like a table.
        var queries = database.Tables.Where(t => t.Statement != null).Select(t => new DatabaseQuery(t.Name, t.Statement!, t.Description)).Concat(database.Queries).ToList();
        var unshown = DatabaseSheets.Ask(book, tables, queries);
        book.Database = new Database(book, package.Plain(), database) { Unshown = unshown, Asked = DatabaseSheets.Queries(book) };
        foreach (var table in DatabaseSheets.Tables(book, book.Database))
        {
            if (table.Known is { } known)
                known.Shape = DatabaseShape.Of(table, known.Fields.Count);
        }
        return book;
    }

    /// <summary>Saves the workbook as a database of OpenDocument (.odb); see <see cref="ToOdb"/>.</summary>
    public void SaveOdb(string path) => File.WriteAllBytes(path, ToOdb());

    /// <summary>
    /// The workbook's tables as the bytes of a database of OpenDocument (.odb) that LibreOffice Base opens: each table of a sheet
    /// becomes a table of the database, named as its sheet where that has no other; a sheet without tables is one itself, its
    /// first row the names of the columns where it holds nothing but texts. A column is of the type all its values have (whole or
    /// decimal numbers, dates, times, logical values, pictures, else texts), and the first one tells the rows apart where no two of its
    /// values are alike. Formulas are kept by their results. Queries in the language M have no place in a database.
    /// <para>
    /// A database that was opened (<see cref="Database"/>) is the file it was with what has changed since: rows, columns and tables with their
    /// keys and relations, how tables are shown (widths, number formats, hidden columns, order, filters), queries. Its forms, reports, scripts and
    /// settings stay as they are, and where nothing has changed the bytes are the same. A sheet with another name is a table with another name,
    /// which queries, forms and reports then name so too; a sheet that is deleted is a table that goes. A column with another header has another
    /// name, and gets a wider type where its values need one. The number of a new row that the database counts itself may be left out.
    /// </para>
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// The database would not take what the sheets hold: a row without a value its column must have, two rows with the same key, one that names a row of
    /// another table that is not there; or its data lie elsewhere and have been changed.
    /// </exception>
    public byte[] ToOdb()
    {
        if (Database is { } database)
            return DatabaseSaving.Save(this, database);
        var tables = DatabaseSheets.Tables(this, null).ConvertAll(t =>
        {
            var table = new DatabaseTable(t.Name);
            var rows = t.Read();
            table.Fields.AddRange(rows.Columns);
            table.Rows = [.. rows.Rows.Cast<object?[]>()];
            return table;
        });
        return OdfDatabase.Write(tables, DatabaseSheets.Queries(this), Culture);
    }
}
