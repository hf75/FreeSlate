using FreeSlate.Fonts;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Databases;

/// <summary>
/// A form of a database: a document with fields, lists, check boxes and tables its author has bound to the columns of a table, a query or a statement. Opened it
/// is a text or a workbook of its own that shows one record as the database has it now.
/// </summary>
public sealed class DatabaseForm
{
    readonly Database database;
    readonly OdfComponent said;
    bool? isSheet;

    internal DatabaseForm(Database database, OdfComponent said) => (this.database, this.said) = (database, said);

    /// <summary>The form's name; behind those of the folders it lies in, each with a slash after it: "Sales/New order".</summary>
    public string Name => said.Name;

    /// <summary>What the form is titled in the list of the forms; null for its name.</summary>
    public string? Title => said.Title;

    /// <summary>What its author says of it; null for nothing.</summary>
    public string? Description => said.Description;

    /// <summary>Whether it is a workbook; nearly all are texts.</summary>
    public bool IsSheet => isSheet ??= database.Package(p => OdfForm.IsSheetIn(p, said));

    /// <summary>
    /// The records it goes through: the rows its table, query or statement gives now, in its order and with its filter. A document that holds several forms side by side
    /// goes through those of the first; there are none where the database does not have what it asks for.
    /// </summary>
    /// <exception cref="InvalidDataException">The form is damaged.</exception>
    public DatabaseRows Records() => OdfForm.Records(Document(), database);

    /// <summary>
    /// The form as a text, with the values of a record in its fields, as LibreOffice shows and prints it: the lists have their entries, a form within the form shows
    /// the first record that belongs to this one, a table its rows. Without any record the fields have what a new one begins with. It stands for itself: changes of
    /// it are none of the database.
    /// </summary>
    /// <param name="record">Which of the <see cref="Records"/> it shows, from 0.</param>
    /// <param name="fonts">The fonts it is laid out with; null for those of the computer.</param>
    /// <exception cref="ArgumentOutOfRangeException">There are not as many records.</exception>
    /// <exception cref="InvalidOperationException">It is a workbook: see <see cref="IsSheet"/>.</exception>
    /// <exception cref="InvalidDataException">The form is damaged.</exception>
    public WordDocument OpenText(int record = 0, FontLocator? fonts = null) =>
        !IsSheet ? database.Text(Written(record), fonts) : throw new InvalidOperationException($"The form \"{Name}\" is a workbook: {nameof(OpenSheet)} opens it.");

    /// <summary>The form as a workbook; see <see cref="OpenText"/>.</summary>
    /// <param name="record">Which of the <see cref="Records"/> it shows, from 0.</param>
    /// <param name="fonts">The fonts it is laid out with; null for those of the computer.</param>
    /// <exception cref="ArgumentOutOfRangeException">There are not as many records.</exception>
    /// <exception cref="InvalidOperationException">It is a text: see <see cref="IsSheet"/>.</exception>
    /// <exception cref="InvalidDataException">The form is damaged.</exception>
    public Workbook OpenSheet(int record = 0, FontLocator? fonts = null) =>
        IsSheet ? database.Sheet(Written(record), fonts) : throw new InvalidOperationException($"The form \"{Name}\" is a text: {nameof(OpenText)} opens it.");

    byte[] Document() => database.Package(p => OdfForm.Document(p, said));

    /// <summary>The form as a file of OpenDocument with the values of a record.</summary>
    internal byte[] Written(int record)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(record);
        return OdfForm.Filled(Document(), database, record);
    }
}
