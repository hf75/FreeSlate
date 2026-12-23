using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx
{
    public sealed partial class Culture
    {
        /// <summary>
        /// What a cell shows for an entity whose maker gave it no text (measured in German; the English word is the one
        /// Excel's interface uses for such a value, not measured).
        /// </summary>
        internal string RecordWord => IsGerman ? "Eintrag" : "Record";

        /// <summary>What Excel calls a picture in a cell that has no alternative text (measured in German; the English word is not measured).</summary>
        internal string PictureWord => IsGerman ? "Bild" : "Picture";

        bool IsGerman => Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);
    }
}

namespace FreeSlate.Xlsx.Rich
{
    /// <summary>What cells and formulas show of rich values, and where these come in an order.</summary>
    static class RichShown
    {
        /// <summary>
        /// The value a cell shows for a rich one through its number format: the text of an entity or a link, #UNKNOWN! for what
        /// there is no way to show; a number, a text, a logical value and an error are themselves, and a picture is no value to show.
        /// </summary>
        public static CellValue Of(RichValue rich, Culture culture) => rich.IsUnknown ? CellValue.From(CellError.Unknown) : rich.Kind switch
        {
            RichKind.FormattedNumber or RichKind.Annotated or RichKind.Error or RichKind.Picture or RichKind.WebPicture => CellValue.From(rich),
            _ => CellValue.From(rich.Text.Length > 0 ? rich.Text : culture.RecordWord),
        };

        /// <summary>What a value of any kind is where cells are shown: a rich one as <see cref="Of(RichValue, Culture)"/> has it.</summary>
        public static CellValue Of(in CellValue value, Culture culture) => value.Rich is { } rich ? Of(rich, culture) : value;

        /// <summary>The kind of value a cell shows: an entity and a link are texts there.</summary>
        public static ValueKind Kind(in Cells.Cell cell, Culture culture) => cell.Kind == ValueKind.Error && cell.Rich is { } rich ? Of(rich, culture).Kind : cell.Kind;

        /// <summary>
        /// The text that stands for a rich value where one is asked for (VALUETOTEXT): what its cell shows, a number with its own
        /// format in that format, a picture as its alternative text.
        /// </summary>
        public static string Text(RichValue rich, Culture culture, bool date1904)
        {
            if (rich.Kind is RichKind.Picture or RichKind.WebPicture)
                return rich.Picture?.Description is { Length: > 0 } told ? told : culture.PictureWord;
            var shown = Of(rich, culture);
            if (rich.ShownFormat is { } format && format.Format(shown.Plain, culture, date1904) is { Overflow: false } formatted)
                return formatted.Text;
            return shown.Kind switch
            {
                ValueKind.Number => culture.General(shown.Number),
                ValueKind.Logical => culture.Logical(shown.Logical),
                ValueKind.Error => culture.ErrorText(shown.Error),
                _ => shown.Text,
            };
        }

        /// <summary>
        /// What Find looks for in the cell of a rich value (measured): the text it shows, a picture's alternative text, and of the
        /// fields its card shows the names and the values: a number as its field shows it or, where contents are looked for, as it
        /// is entered; the items of several values, the text of an entity but none of its own fields.
        /// </summary>
        public static IEnumerable<string> Words(RichValue rich, Culture culture, bool date1904, bool contents)
        {
            yield return Text(rich, culture, date1904);
            if (contents && rich.Basic.Kind == ValueKind.Number)
                yield return culture.General(rich.Basic.Number);
            foreach (var field in rich.Fields)
            {
                if (!field.OnCard)
                    continue;
                yield return field.Name;
                var format = !contents && field.NumberFormat is { } code && NumberFormat.TryParse(code, out var given) ? given : null;
                if (field.Value.Rich is { Kind: RichKind.Array } several)
                {
                    for (var i = 0; i < several.Rows * several.Columns; i++)
                        yield return Word(several[i / several.Columns, i % several.Columns], null);
                }
                else
                    yield return Word(field.Value, format);
            }

            string Word(CellValue value, NumberFormat? format) => format != null && value.IsNumber && format.Format(value.Plain, culture, date1904) is { Overflow: false } shown ? shown.Text : Plain(value);

            string Plain(CellValue value) => value.Rich is { } inner ? Text(inner, culture, date1904) : value.Kind switch
            {
                ValueKind.Number => culture.General(value.Number),
                ValueKind.Logical => culture.Logical(value.Logical),
                ValueKind.Error => culture.ErrorText(value.Error),
                ValueKind.Text => value.Text,
                _ => "",
            };
        }

        /// <summary>
        /// The order of two values that are neither numbers, texts, logical values nor errors, upwards, where SORT and the sorting
        /// of cells put them, after the texts and before the logical values: links, then pictures the workbook keeps, then
        /// entities, then pictures from the web; those of one kind by the text shown for them, pictures with the same text by their
        /// files or their addresses (measured).
        /// </summary>
        public static int Compare(RichValue x, RichValue y, Culture culture)
        {
            var order = Rank(x.Kind).CompareTo(Rank(y.Kind));
            if (order == 0 && !ReferenceEquals(x, y))
                order = culture.Compare(Text(x, culture, false), Text(y, culture, false));
            if (order == 0 && x.Picture is { } one && y.Picture is { } other)
                order = one.Address == null ? one.Order.CompareTo(other.Order) : string.CompareOrdinal(one.Address, other.Address);
            return order;

            static int Rank(RichKind kind) => kind switch { RichKind.Link => 0, RichKind.Picture => 1, RichKind.WebPicture => 3, _ => 2 };
        }
    }
}
