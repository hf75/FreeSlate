using System.Xml.Linq;
using static FreeSlate.Xlsx.Xls.PivotNumbers;

namespace FreeSlate.Xlsx.Xls;

sealed partial class LaterParts
{
    sealed partial class SheetRecords
    {
        /// <summary>What versions since 2000 say of a pivot table behind the records of Excel 97: its layout and that of its fields, its style, its conditional formats and its filters.</summary>
        sealed class PivotAdded
        {
            /// <summary>The versions that updated the table last, that may refresh it, and that made it.</summary>
            public int Updated, Least, Created;

            /// <summary>The marks of the record of Excel 2002, of the one of Excel 2000 and of the one of Excel 2007, which older files do not have: all of it is off then.</summary>
            public int Marks;
            public uint Printing, Layout;
            public string? GrandTotal, RowCaption, ColumnCaption;

            /// <summary>Whether its data are those of a cube.</summary>
            public bool Cube;
            public XElement Style = Element("pivotTableStyleInfo", ("showRowHeaders", true), ("showColHeaders", true), ("showRowStripes", false), ("showColStripes", false), ("showLastColumn", true));
            public readonly XElement Conditions = Element("conditionalFormats"), Filters = Element("filters");

            /// <summary>The fields whose items a filter chooses by their values.</summary>
            public readonly HashSet<int> Measured = [];

            readonly List<(int Kind, int What, BiffRecord Data)> additions;
            int at;

            public PivotAdded(List<PivotFieldShown> fields, PivotRead data, RecordReader reader)
            {
                if (reader.Take(Rt.QsiSxTag) is { } tag)
                {
                    tag.Skip(12);
                    (Updated, Least) = (tag.U8(), tag.U8());
                }
                reader.Extension(data.Query ?? new QueryRead());
                // The records of a cube's hierarchies begin with one of its own.
                Cube = data.Query is { Kind: 5 } query && (query.Command & 7) == 1 || reader.Next == Rt.SxViewEx;
                if (reader.Take(Rt.SxViewEx9) is { } more)
                {
                    more.Skip(8);
                    Printing = more.U32();
                    more.Skip(2);
                    GrandTotal = more.Remaining >= 3 ? more.XLUnicodeString() : null;
                }
                additions = Additions(reader);
                for (; at < additions.Count; at++)
                {
                    var (kind, what, record) = additions[at];
                    switch (kind, what)
                    {
                        case (OfView, 0x02):
                            (Created, Marks) = (record.U8(), record.U16());
                            break;
                        case (OfView, 0x19):
                            Layout = record.U32();
                            break;
                        case (OfView, 0x1E):
                            record.Skip(6);
                            var (marks, length) = (record.U16(), record.U16());
                            Style = Element("pivotTableStyleInfo", ("name", Given(record.Chars(length, true))), ("showRowHeaders", (marks & 0x10) != 0), ("showColHeaders", (marks & 0x20) != 0), ("showRowStripes", (marks & 4) != 0),
                                ("showColStripes", (marks & 8) != 0), ("showLastColumn", (marks & 2) != 0));
                            break;
                        case (OfView, 0x21):
                            RowCaption = AdditionText(additions, ref at);
                            break;
                        case (OfView, 0x22):
                            ColumnCaption = AdditionText(additions, ref at);
                            break;
                        case (OfField2002 or OfField, 0x00):
                            Field(kind, fields, data);
                            break;
                        case (OfFormat, 0x35):
                            Condition(record);
                            break;
                        case (OfFilter, 0x00):
                            Filter(record.I32(), fields.Count);
                            break;
                    }
                }
            }

            /// <summary>What is said of one field, which its name tells; up to the end of the class.</summary>
            void Field(int kind, List<PivotFieldShown> fields, PivotRead data)
            {
                var name = AdditionText(additions, ref at);
                var place = data.Fields.FindIndex(f => f.Name == name);
                var field = (uint)place < (uint)fields.Count ? fields[place] : new PivotFieldShown();
                for (at++; at < additions.Count; at++)
                {
                    var (of, what, record) = additions[at];
                    switch (of, what)
                    {
                        case (OfField2002, 0x02):
                            field.Bare = (record.U32() & 1) != 0;
                            break;
                        case (OfField, 0x19):
                            field.Looks = (int)record.U32();
                            break;
                        case (OfField, 0x37):
                            field.Ranked = record.I32();
                            break;
                        case (OfAutoSort, 0x00):
                            field.Scope = Area(additions, ref at);
                            break;
                        case (OfField2002 or OfField, EndMark) when of == kind:
                            return;
                        case (OfView or OfFormats or OfFilters, _):
                            at--;
                            return;
                    }
                }
            }

            static readonly string?[] Scopes = [null, "data", "field"], Ranks = [null, "all", "row", "column"];

            /// <summary>The areas one of the sheet's conditional formats has that follows the table.</summary>
            void Condition(BiffRecord record)
            {
                record.Skip(6);
                var (scope, rank, priority, count) = (record.I32(), record.I32(), record.I32(), record.I32());
                var areas = Element("pivotAreas");
                for (; count > 0 && at + 1 < additions.Count && additions[at + 1].Kind == OfRule; count--)
                {
                    at++;
                    areas.Add(Area(additions, ref at));
                }
                Conditions.Add(With(Element("conditionalFormat", ("scope", Named(Scopes!, scope)), ("type", Named(Ranks!, rank)), ("priority", priority)), Counted(areas)));
            }

            /// <summary>A filter by labels, dates or values, from the head of its class on ([MS-XLS] 2.4.273.82).</summary>
            void Filter(int id, int fields)
            {
                string? name = null, description = null, first = null, second = null;
                var words = new string?[2];
                var (field, property, kind, measure) = (-1, -1, 0, 0);
                BiffRecord? criteria = null;
                for (at++; at < additions.Count && additions[at].Kind == OfFilter && additions[at].What != EndMark; at++)
                {
                    var record = additions[at].Data;
                    switch (additions[at].What)
                    {
                        case 0x38:
                            record.Skip(6);
                            (field, property, kind) = (record.I32(), record.I32(), record.I32());
                            record.Skip(4);
                            measure = record.I32();
                            break;
                        case 0x2F:
                            name = AdditionText(additions, ref at);
                            break;
                        case 0x39:
                            description = AdditionText(additions, ref at);
                            break;
                        case 0x3A:
                            first = AdditionText(additions, ref at);
                            break;
                        case 0x3B:
                            second = AdditionText(additions, ref at);
                            break;
                        case 0x3C:
                            criteria = record;
                            break;
                        case 0x3D:
                            words[0] = AdditionText(additions, ref at);
                            break;
                        case 0x3E:
                            words[1] = AdditionText(additions, ref at);
                            break;
                    }
                }
                if ((uint)field >= (uint)fields || kind < 1 || kind > FilterKinds.Length || criteria == null)
                    return;
                var valued = kind is <= 3 or >= 0x12 and <= 0x19;
                if (valued)
                    Measured.Add(field);
                Filters.Add(With(Element("filter", ("fld", field), ("mpFld", property >= 0 ? property : null), ("type", FilterKinds[kind - 1]), ("evalOrder", -1), ("id", id), ("iMeasureFld", valued ? measure : null), ("name", name),
                    ("description", description), ("stringValue1", first), ("stringValue2", second)), With(Element("autoFilter", ("ref", "A1")), With(Element("filterColumn", ("colId", 0)), Criteria(criteria, kind, words)))));
            }

            /// <summary>What a filter lets through, as an autofilter says it: the first or last so many, a span of time by its name, or one or two comparisons.</summary>
            static XElement Criteria(BiffRecord record, int kind, string?[] words)
            {
                record.Skip(6);
                var (by, count) = (record.I32(), record.I32());
                if (kind <= 3)
                {
                    var (percent, marks, value) = (record.I32() == 2, record.U16(), record.F64());
                    return Element("top10", ("top", Bit(marks, 1, true)), ("percent", percent ? true : null), ("val", value), ("filterVal", value));
                }
                if (Dynamic(by) is { } span)
                    return Element("dynamicFilter", ("type", span));
                var comparisons = Element("customFilters");
                for (var i = 0; i < 2; i++)
                {
                    var (what, sign) = (record.U8(), record.U8());
                    var end = record.Position + 8;
                    var number = what == 4 ? record.F64() : 0;
                    record.Position = end;
                    if (i < count)
                        comparisons.Add(Element("customFilter", ("operator", (uint)sign < (uint)Signs.Length ? Signs[sign] : null), ("val", what == 4 ? number : words[i] ?? "")));
                }
                if (count > 1 && record.I32() == 1)
                    comparisons.SetAttributeValue("and", "1");
                // A text that is a value as it stands is one of a list (measured).
                return count == 1 && kind == 4 && words[0] is { } word && !word.AsSpan().ContainsAny('*', '?', '~') ? With(Element("filters"), Element("filter", ("val", word))) : comparisons;
            }
        }
    }
}
