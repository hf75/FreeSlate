using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class LaterParts
{
    /// <summary>
    /// What the ranges data come from say of their place ([MS-XLS] 2.5.88 DConFile): a sheet of this workbook, or the path of
    /// another one with the file's name in brackets and the sheet behind it.
    /// </summary>
    /// <returns>The sheet and the address of the other workbook, each null where there is none.</returns>
    static (string? Sheet, string? Target) PlaceOf(string written)
    {
        if (written.Length == 0)
            return default;
        if (written[0] == '\u0002')
            return (Given(written[1..]), null);
        var (open, close) = (written.LastIndexOf('['), written.LastIndexOf(']'));
        if (open < 0 || close < open)
            return (null, XlsxParts.ExternalPath(written));
        return (Given(written[(close + 1)..]), XlsxParts.ExternalPath(written[..open] + written[(open + 1)..close]));
    }

    /// <summary>The names the format itself gives a meaning, by their numbers ([MS-XLS] 2.4.150 Lbl).</summary>
    static readonly string[] BuiltInNames =
    [
        "Consolidate_Area", "Auto_Open", "Auto_Close", "Extract", "Database", "Criteria", "Print_Area", "Print_Titles", "Recorder", "Data_Form", "Auto_Activate", "Auto_Deactivate",
        "Sheet_Title", "_FilterDatabase",
    ];

    /// <summary>A range, a name or a built-in name data come from ([MS-XLS] 2.4.84 to 2.4.86): what a consolidation and a pivot table name so.</summary>
    /// <returns>The attributes ref, name and sheet, and the address of another workbook.</returns>
    static (string? Range, string? Name, string? Sheet, string? Target) SourceOf(BiffRecord record)
    {
        record.Position = 0;
        string? range = null, name = null;
        if (record.Type == Rt.DConRef)
        {
            var (row, last, column, lastColumn) = (record.U16(), record.U16(), record.U8(), record.U8());
            range = new RangeRef(row, column, Math.Max(row, last), Math.Max(column, lastColumn)).ToString();
        }
        else if (record.Type == Rt.DConBin)
        {
            name = record.U8() is var number && number < BuiltInNames.Length ? "_xlnm." + BuiltInNames[number] : null;
            record.Skip(3);
        }
        else
            name = record.XLUnicodeString();
        var length = record.Remaining >= 2 ? record.U16() : 0;
        var (sheet, target) = PlaceOf(length > 0 ? record.XLUnicodeStringNoCch(length) : "");
        return (range, name, sheet, target);
    }

    sealed partial class SheetRecords
    {
        /// <summary>The values cells take by turns ([MS-XLS] 2.4.244 ScenMan, 2.4.246 SCENARIO).</summary>
        void Scenarios()
        {
            var at = records.FindIndex(r => r.Type == Rt.ScenMan);
            if (at < 0)
                return;
            var manager = records[at];
            manager.Position = 0;
            var (count, current, shown, results) = (manager.U16(), manager.I16(), manager.I16(), manager.U16());
            var ranges = new List<string>();
            for (; results > 0 && manager.Remaining >= 8; results--)
                ranges.Add(Range8(manager).ToString());
            var all = Element("scenarios", ("current", current >= 0 ? current : null), ("show", shown >= 0 ? shown : null), ("sqref", ranges.Count > 0 ? string.Join(' ', ranges) : null));
            for (; count > 0 && at + 1 < records.Count && records[at + 1].Type == Rt.Scenario; count--)
            {
                var record = records[++at];
                record.Position = 0;
                var (cells, locked, hidden, nameLength, commentLength, userLength) = (record.U16(), record.U8() != 0, record.U8() != 0, record.U8(), record.U8(), record.U8());
                var name = record.XLUnicodeStringNoCch(nameLength);
                var user = userLength > 0 ? record.XLUnicodeString() : null;
                var comment = commentLength > 0 ? record.XLUnicodeString() : null;
                var changing = new CellRef[Math.Min((int)cells, record.Remaining / 4)];
                for (var i = 0; i < changing.Length; i++)
                    changing[i] = new CellRef(record.U16(), record.U16());
                var values = Array.ConvertAll(changing, _ => record.XLUnicodeString());
                // How the numbers are shown, by their places in Excel's list (measured; the specification calls the words unused).
                var formats = Array.ConvertAll(changing, _ => record.Remaining >= 2 ? owner.FormatAt(record.U16()) : 0);
                all.Add(With(Element("scenario", ("name", name), ("locked", locked ? true : null), ("hidden", hidden ? true : null), ("count", changing.Length), ("user", string.IsNullOrWhiteSpace(user) ? null : user), ("comment", Given(comment))),
                    changing.Select((c, i) => Element("inputCells", ("r", c.ToString()), ("val", values[i]), ("numFmtId", Unless(formats[i], 0)))).ToArray<object>()));
            }
            if (all.HasElements)
                Put(all);
        }

        static readonly string[] Aggregates = ["average", "countNums", "count", "max", "min", "product", "stdDev", "stdDevp", "sum", "var", "varp"];

        /// <summary>What the sheet was put together from ([MS-XLS] 2.4.82 DCon).</summary>
        void Consolidation()
        {
            var at = records.FindIndex(r => r.Type == Rt.DCon);
            if (at < 0)
                return;
            var record = records[at];
            record.Position = 0;
            var (function, left, top, link) = (record.U16(), record.U16() != 0, record.U16() != 0, record.U16() != 0);
            var settings = Element("dataConsolidate", ("function", function < Aggregates.Length && function != 8 ? Aggregates[function] : null), ("leftLabels", left ? true : null), ("startLabels", left ? true : null), ("topLabels", top ? true : null),
                ("link", link ? true : null));
            var sources = Element("dataRefs");
            while (at + 1 < records.Count && records[at + 1].Type is Rt.DConRef or Rt.DConName or Rt.DConBin)
            {
                var (range, name, sheet, target) = SourceOf(records[++at]);
                var source = Element("dataRef", ("ref", range), ("name", name), ("sheet", sheet));
                if (target != null)
                    source.SetAttributeValue(Relations + "id", Outside("externalLinkPath", target));
                sources.Add(source);
            }
            if (sources.HasElements)
            {
                sources.SetAttributeValue("count", sources.Elements().Count());
                settings.Add(sources);
            }
            Put(settings);
        }

        /// <summary>The cells the watch window shows.</summary>
        void Watches()
        {
            var watched = records.Where(r => r.Type == Rt.CellWatch && r.Length >= 12).Select(r =>
            {
                r.Position = 4;
                return Element("cellWatch", ("r", Range8(r) is var range ? new CellRef(range.Row, range.Column).ToString() : null));
            }).ToArray<object>();
            if (watched.Length > 0)
                Put(With(Element("cellWatches"), watched));
        }
    }
}
