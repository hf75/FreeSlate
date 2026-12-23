using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // What a sheet was put together from (Data > Consolidate).
    sealed partial class SheetRecords
    {
        static readonly string[] Aggregates = ["average", "countNums", "count", "max", "min", "product", "stdDev", "stdDevp", "sum", "var", "varp"];

        void Consolidation()
        {
            if (Section("dataConsolidate") is not { } settings)
                return;
            Output.Begin(Rt.DCon).U16(Math.Max(0, Array.IndexOf(Aggregates, Text(settings, "function") ?? "sum")));
            // Excel writes one of the two names and reads the other.
            Output.U16(Flag(settings, "startLabels") || Flag(settings, "leftLabels") ? 1 : 0).U16(Flag(settings, "topLabels") ? 1 : 0).U16(Flag(settings, "link") ? 1 : 0).End();
            // Excel writes the ranges first, then the names of sheets, then those of the workbook.
            var references = Children(Child(settings, "dataRefs"), "dataRef").OrderBy(r => Text(r, "name") == null ? 0 : Text(r, "sheet") != null ? 1 : 2);
            foreach (var reference in references)
            {
                var target = RelationshipId(reference) is { } id && sheet.Part != null ? sheet.Workbook.Package.Relationship(sheet.Part, id)?.Target : null;
                Source(Output, Text(reference, "ref"), Text(reference, "sheet"), Text(reference, "name"), target);
            }
        }
    }

    /// <summary>
    /// A range data comes from, of the workbook or another ([MS-XLS] 2.4.86 DConRef, 2.4.85 DConName): what a consolidation
    /// reads and what a pivot table's data is taken from.
    /// </summary>
    /// <param name="cells">The range; null for one that a name says.</param>
    /// <param name="sheet">The sheet; for a name the one it belongs to, null for a name of the workbook.</param>
    /// <param name="name">The name.</param>
    /// <param name="target">The address of another workbook; null for this one.</param>
    static void Source(BiffWriter output, string? cells, string? sheet, string? name, string? target)
    {
        var place = target != null ? LinkTable.Encoded(target, XString.Decode(sheet ?? "")) : sheet != null ? "\u0002" + XString.Decode(sheet) : "";
        if (name != null)
        {
            output.Begin(Rt.DConName).Text(SheetRecords.Cut(XString.Decode(name), 255)).U16(place.Length);
            if (place.Length > 0)
                output.Uncounted(place);
        }
        else
        {
            var range = RangeRef.TryParse(cells ?? "", out var given) && Within(given) is { } within ? within : default;
            output.Begin(Rt.DConRef).U16(range.Row).U16(range.LastRow).U8(range.Column).U8(range.LastColumn).U16(place.Length).Uncounted(place);
        }
        output.End();
    }
}
