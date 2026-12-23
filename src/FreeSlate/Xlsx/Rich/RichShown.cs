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
        /// The order of two values that are neither numbers, texts, logical values nor errors, upwards, where SORT and the sorting
        /// of cells put them, after the texts and before the logical values: links, then pictures the workbook keeps, then
        /// entities, then pictures from the web; those of one kind by the text shown for them (measured).
        /// </summary>
        public static int Compare(RichValue x, RichValue y, Culture culture)
        {
            var order = Rank(x.Kind).CompareTo(Rank(y.Kind));
            return order != 0 ? order : culture.Compare(Text(x, culture, false), Text(y, culture, false));

            static int Rank(RichKind kind) => kind switch { RichKind.Link => 0, RichKind.Picture => 1, RichKind.WebPicture => 3, _ => 2 };
        }
    }
}
