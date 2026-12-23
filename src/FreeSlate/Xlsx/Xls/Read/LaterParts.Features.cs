using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class LaterParts
{
    static readonly XNamespace Excel2018 = "http://schemas.microsoft.com/office/spreadsheetml/2018/08/main";

    /// <summary>The checks of cells a bit each says are ignored, as measured: the format's documentation leaves the last ones out.</summary>
    static readonly XName[] Checks =
    [
        "evalError", "emptyCellReference", "numberStoredAsText", "formulaRange", "formula", "twoDigitTextYear", "unlockedFormula", "listDataValidation", "calculatedColumn",
        Excel2018 + "misleadingFormat",
    ];

    sealed partial class SheetRecords
    {
        /// <summary>The cells whose errors are not pointed out ([MS-XLS] 2.4.112 Feat with 2.5.124 FeatFormulaErr2).</summary>
        void IgnoredErrors()
        {
            const int OfErrors = 3;
            var areas = new List<XElement>();
            foreach (var record in records)
            {
                if (record.Type != Rt.Feat || record.Length < 27)
                    continue;
                // The kind of the feature, how many ranges, the ranges, what it says of them.
                record.Position = 12;
                var kind = record.U16();
                record.Skip(5);
                var count = record.U16();
                record.Skip(6);
                if (kind != OfErrors || record.Remaining < 8 * count + 4)
                    continue;
                var ranges = new RangeRef[count];
                for (var i = 0; i < count; i++)
                {
                    var (row, last, column, lastColumn) = (record.U16(), record.U16(), record.U16(), record.U16());
                    ranges[i] = new RangeRef(row, column & 0xFF, Math.Max(row, last), Math.Max(column, lastColumn) & 0xFF);
                }
                var checks = record.U32();
                var area = Element("ignoredError", ("sqref", string.Join(' ', ranges)));
                for (var i = 0; i < Checks.Length; i++)
                {
                    if ((checks >> i & 1) != 0)
                        area.SetAttributeValue(Checks[i], "1");
                }
                if (count > 0 && area.Attributes().Skip(1).Any())
                    areas.Add(area);
            }
            if (areas.Count > 0 && Root.Element(Main + "ignoredErrors") == null)
                Put(With(Element("ignoredErrors"), areas));
        }
    }
}
