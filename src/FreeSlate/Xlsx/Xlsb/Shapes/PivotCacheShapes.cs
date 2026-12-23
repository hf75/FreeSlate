using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The definition of a pivot cache ([MS-XLSB] 2.1.7.38): where the data come from, the fields with the values that
/// occur in them, how they are grouped, calculated fields and items; of a cube its hierarchies, measures and sets.
/// </summary>
static class PivotCacheShapes
{
    // ----------------------------------------------------------------------------------------------------------------
    // Items

    /// <summary>Whether a value says more than itself: that it is not used any more, that a formula makes it, its caption, its properties.</summary>
    static bool Told(XElement item) => item.HasElements || item.Attributes().Any(a => a.Name.LocalName is "u" or "f" or "c" or "cp");

    /// <summary>What a value of a field says of itself (PCDIAddlInfo): "u" and "f", its caption and the values of its properties.</summary>
    static void About(Exchange x)
    {
        x.Flags(2, "u f ?c -13");
        x.Optional("c");
        var properties = x.Count("x", null);
        if (x.Writes)
        {
            foreach (var property in x.Element.Elements().Where(e => e.Name.LocalName == "x"))
                x.Records.I32((int?)property.Attribute("v") ?? 0);
            return;
        }
        if (properties <= 0)
            return;
        var values = new int[Math.Min(properties, x.Left / 4)];
        for (var i = 0; i < values.Length; i++)
            values[i] = x.I32(null);
        x.Markup.Attr("cp", values.Length);
        x.Later(markup =>
        {
            foreach (var value in values)
                markup.Start("x").Attr("v", value, 0).End();
        });
    }

    /// <summary>A date as its parts, which a record gives in eight bytes.</summary>
    static void Date(Exchange x)
    {
        if (x.Writes)
        {
            WriteDate(x.Records, x.Attribute("v"));
            return;
        }
        x.Markup.Attr("v", DateText(x.Bytes(8)));
    }

    /// <summary>
    /// A date and time without a zone (2025-01-10T00:00:00) as the year and the month in two bytes each, the day, the
    /// hour, the minute and the second. The first two months of 1900 are Excel's in a record, whose February had 29
    /// days: the date with the number 1 is the 1900-01-01 there and the 1899-12-31 in markup (measured).
    /// </summary>
    public static void WriteDate(RecordWriter records, string? text)
    {
        var date = Moment(text);
        if (Days(date) is >= 0 and <= 60 and var days)
            (date.Year, date.Month, date.Day) = days <= 31 ? (1900, 1, days) : (1900, 2, days - 31);
        records.U16(date.Year).U16(date.Month).U8(date.Day).U8(date.Hour).U8(date.Minute).U8(date.Second);
    }

    /// <summary>The days since the 1899-12-30, which markup counts Excel's dates from; -1 for what is no date.</summary>
    static int Days((int Year, int Month, int Day, int Hour, int Minute, int Second) date) =>
        date.Year is < 1 or > 9999 || date.Month is < 1 or > 12 || date.Day is < 0 or > 31 ? -1 : (new DateTime(date.Year, date.Month, 1) - new DateTime(1899, 12, 30)).Days + date.Day - 1;

    static (int Year, int Month, int Day, int Hour, int Minute, int Second) Moment(string? text)
    {
        Span<int> parts = [1900, 1, 1, 0, 0, 0];
        var at = 0;
        var part = 0;
        text ??= "";
        while (at < text.Length && part < parts.Length)
        {
            var start = at;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
                at++;
            if (at == start || !int.TryParse(text.AsSpan(start, at - start), NumberStyles.None, CultureInfo.InvariantCulture, out parts[part]))
                break;
            part++;
            if (at < text.Length && text[at] is '-' or 'T' or ':')
                at++;
            else
                break;
        }
        return (parts[0], parts[1], parts[2], parts[3], parts[4], parts[5]);
    }

    /// <summary>A date's record as markup has it.</summary>
    public static string DateText(ReadOnlySpan<byte> bytes)
    {
        var (year, month, day) = (bytes[0] | bytes[1] << 8, bytes[2] | bytes[3] << 8, (int)bytes[4]);
        if (year == 1900 && month is 1 or 2 && day <= 31)
        {
            var date = new DateTime(1899, 12, 30).AddDays(month == 1 ? day : day + 31);
            (year, month, day) = (date.Year, date.Month, date.Day);
        }
        return string.Create(CultureInfo.InvariantCulture, $"{year:0000}-{month:00}-{day:00}T{bytes[5]:00}:{bytes[6]:00}:{bytes[7]:00}");
    }

    /// <summary>A date and time as the number the workbook's cells have for it.</summary>
    static double Serial(Exchange x, string? text)
    {
        var moment = Moment(text);
        var days = Days(moment);
        if (days < 0)
            return 0;
        if (x.Context.Date1904)
            days -= 1462;
        return days + (moment.Hour * 3600 + moment.Minute * 60 + moment.Second) / 86400.0;
    }

    /// <summary>The date and time of a number.</summary>
    static string SerialText(Exchange x, double serial)
    {
        if (!double.IsFinite(serial) || serial is < 0 or > 2958466)
            serial = 0;
        var seconds = (long)Math.Round(serial * 86400, MidpointRounding.AwayFromZero);
        var days = seconds / 86400;
        if (x.Context.Date1904)
            days += 1462;
        return new DateTime(1899, 12, 30).AddDays(days).AddSeconds(seconds % 86400).ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
    }

    /// <summary>The values an attribute gives a flag and an error in one byte.</summary>
    static void Logical(Exchange x) => x.U8("v", null);

    public static int ErrorCode(string? text) => SheetRecords.Code(CellErrors.TryParse(text ?? "", out var error) ? error : CellError.Value);

    static void Error(Exchange x)
    {
        if (x.Writes)
            x.Records.U8(ErrorCode(x.Attribute("v")));
        else
            x.Markup.Attr("v", ((CellError)x.U8(null)).Text());
    }

    static void Index(Exchange x) => x.U32("v");

    /// <summary>The values of a field, those that say something of themselves first: each of them has a record of its own.</summary>
    static readonly Shape[] items =
    [
        new("m", Brt.PCDIAMissing, 0, About) { Fits = Told },
        new("n", Brt.PCDIANumber, 0, x => { x.F64("v", null); About(x); }) { Fits = Told },
        new("b", Brt.PCDIABoolean, 0, x => { Logical(x); About(x); }) { Fits = Told },
        new("e", Brt.PCDIAError, 0, x => { Error(x); About(x); }) { Fits = Told },
        new("s", Brt.PCDIAString, 0, x => { x.Text("v"); About(x); }) { Fits = Told },
        new("d", Brt.PCDIADatetime, 0, x => { Date(x); About(x); }) { Fits = Told },
        new("m", Brt.PCDIMissing), new("n", Brt.PCDINumber, 0, x => x.F64("v", null)), new("b", Brt.PCDIBoolean, 0, Logical), new("e", Brt.PCDIError, 0, Error),
        new("s", Brt.PCDIString, 0, x => x.Text("v")), new("d", Brt.PCDIDatetime, 0, Date), new("x", Brt.PCDIIndex, 0, Index),
        new("", Brt.BeginPCDIRun, Brt.EndPCDIRun, Run),
    ];

    /// <summary>The kinds of values that stand many in one record, with the least number of them (measured: three have a record each).</summary>
    const int Numbers = 1, Strings = 2, Errors = 0x10, Dates = 0x20, Several = 4;

    static int RunKind(XElement item) => Told(item) ? 0 : item.Name.LocalName switch { "n" => Numbers, "s" => Strings, "e" => Errors, "d" => Dates, _ => 0 };

    /// <summary>Writes the values of a field, those of one kind that follow each other in one record.</summary>
    static void Items(Exchange x)
    {
        var given = x.Element.Elements().Where(e => e.Name.LocalName is "m" or "n" or "b" or "e" or "s" or "d").ToList();
        for (var i = 0; i < given.Count;)
        {
            var kind = RunKind(given[i]);
            var last = i;
            while (kind != 0 && last + 1 < given.Count && RunKind(given[last + 1]) == kind)
                last++;
            if (kind == 0 || last - i + 1 < Several)
            {
                for (var single = i; single <= last; single++)
                    items.First(s => s.Element == given[single].Name.LocalName && (s.Fits == null || s.Fits(given[single]))).Write(x.Records, given[single], x.Context);
                i = last + 1;
                continue;
            }
            x.Records.Begin(Brt.BeginPCDIRun).U16(kind).I32(last - i + 1);
            for (; i <= last; i++)
            {
                var value = (string?)given[i].Attribute("v") ?? "";
                switch (kind)
                {
                    case Numbers:
                        x.Records.F64(Exchange.Number("v", value));
                        break;
                    case Strings:
                        x.Records.Text(XString.Decode(value));
                        break;
                    case Errors:
                        x.Records.U8(ErrorCode(value));
                        break;
                    default:
                        WriteDate(x.Records, value);
                        break;
                }
            }
            x.Records.End();
            x.Records.Empty(Brt.EndPCDIRun);
        }
    }

    /// <summary>Reads values of one kind.</summary>
    static void Run(Exchange x)
    {
        var kind = x.U16(null);
        var count = x.U32(null);
        for (var i = 0u; i < count && x.Left > 0; i++)
        {
            switch (kind)
            {
                case Numbers:
                    x.Markup.Start("n");
                    x.F64("v", null);
                    break;
                case Strings:
                    x.Markup.Start("s");
                    x.Text("v");
                    break;
                case Errors:
                    x.Markup.Start("e");
                    Error(x);
                    break;
                case Dates:
                    x.Markup.Start("d");
                    Date(x);
                    break;
                default:
                    throw new InvalidDataException($"Values of a cache of the kind {kind} are unknown.");
            }
            x.Markup.End();
        }
    }

    /// <summary>The number of values an element has, which markup leaves out where there are none.</summary>
    static void Number(Exchange x)
    {
        if (x.Writes)
            x.Records.I32(x.Element.Elements().Count(e => e.Name.LocalName != "extLst"));
        else
            x.I32("count");
    }

    /// <summary>The values that occur in a field, and what kinds of them.</summary>
    static readonly Shape Shared = new("sharedItems", Brt.BeginPCDFAtbl, Brt.EndPCDFAtbl, x =>
    {
        const string flags = "!containsSemiMixedTypes !containsNonDate containsDate !containsString containsBlank containsMixedTypes containsNumber containsInteger";
        // The least and the largest: numbers, or dates.
        var dates = x.Attribute("minDate") != null;
        if (x.Writes)
        {
            var bits = Exchange.Gather(x.Element, flags) | (Exchange.Gather(x.Element, "longText") << 9) | 0x400;
            var there = dates || x.Attribute("minValue") != null;
            x.Records.U16((int)(bits | (there ? 0x100u : 0)));
            Number(x);
            if (!there)
                return;
            x.Records.F64(dates ? Serial(x, x.Attribute("minDate")) : x.Attribute("minValue") is { } least ? Exchange.Number("minValue", least) : 0);
            x.Records.F64(dates ? Serial(x, x.Attribute("maxDate")) : x.Attribute("maxValue") is { } largest ? Exchange.Number("maxValue", largest) : 0);
            return;
        }
        var read = x.Flags(2, flags + " -1 longText -6");
        var count = x.I32(null);
        if ((read & 0x100) != 0)
        {
            var (first, last) = (x.F64(null), x.F64(null));
            if ((read & 4) != 0)
                x.Markup.Attr("minDate", SerialText(x, first)).Attr("maxDate", SerialText(x, last));
            else
                x.Markup.Attr("minValue", first).Attr("maxValue", last);
        }
        x.Markup.Attr("count", count, 0);
    }, items) { Own = Items };

    // ----------------------------------------------------------------------------------------------------------------
    // Groups

    static readonly Shape Range = new("rangePr", Brt.BeginPCDFGRange, Brt.EndPCDFGRange, x =>
    {
        var by = (int)x.Flags(1, "groupBy/8=range|seconds|minutes|hours|days|months|quarters|years");
        if (x.Writes)
        {
            x.Put(1, Exchange.Gather(x.Element, "!autoStart !autoEnd") | (by > 0 ? 4u : 0));
            x.Records.F64(by > 0 ? Serial(x, x.Attribute("startDate")) : x.Attribute("startNum") is { } start ? Exchange.Number("startNum", start) : 0);
            x.Records.F64(by > 0 ? Serial(x, x.Attribute("endDate")) : x.Attribute("endNum") is { } end ? Exchange.Number("endNum", end) : 0);
        }
        else
        {
            var dates = (x.Flags(1, "!autoStart !autoEnd -6") & 4) != 0;
            var (first, last) = (x.F64(null), x.F64(null));
            if (dates)
                x.Markup.Attr("startDate", SerialText(x, first)).Attr("endDate", SerialText(x, last));
            else
                x.Markup.Attr("startNum", first).Attr("endNum", last);
        }
        x.F64("groupInterval", 1);
    });

    static readonly Shape Group = new("fieldGroup", Brt.BeginPCDFGroup, Brt.EndPCDFGroup, x =>
    {
        x.I32("par", -1);
        x.I32("base", -1);
    },
    Range,
    new Shape("discretePr", Brt.BeginPCDFGDiscrete, Brt.EndPCDFGDiscrete, Number, new Shape("x", Brt.PCDIIndex, 0, Index)),
    new Shape("groupItems", Brt.BeginPCDFGItems, Brt.EndPCDFGItems, Number, items) { Own = Items });

    // ----------------------------------------------------------------------------------------------------------------
    // Fields

    static readonly Shape Field = new("cacheField", Brt.BeginPCDField, Brt.EndPCDField, x =>
    {
        x.Flags(2, "serverField ^!uniqueList !databaseField ?caption memberPropertyField -3 ?formula ?propertyName -6");
        x.U32("numFmtId", uint.MaxValue);
        x.I16("sqlType");
        x.I32("hierarchy");
        x.U32("level");
        var maps = x.Count("mpMap", null);
        x.Text("name");
        x.Optional("caption");
        if (x.Has("formula"))
            PivotNames.Formula(x, "formula", item: false);
        if (maps > 0)
        {
            // The number of the bytes that follow, then the properties of a member that stand in this field.
            if (x.Writes)
            {
                x.Records.I32(maps * 4);
                foreach (var map in x.Element.Elements().Where(e => e.Name.LocalName == "mpMap"))
                    x.Records.I32((int?)map.Attribute("v") ?? 0);
            }
            else
            {
                x.Skip(4);
                var values = new int[Math.Min(maps, x.Left / 4)];
                for (var i = 0; i < values.Length; i++)
                    values[i] = x.I32(null);
                x.Markup.Attr("mappingCount", values.Length);
                x.Later(markup =>
                {
                    foreach (var value in values)
                        markup.Start("mpMap").Attr("v", value, 0).End();
                });
            }
        }
        x.Optional("propertyName");
    },
    PivotNames.Records, Shared, Group,
    new Shape("x14:cacheField", Brt.PCDField14, 0, x => { x.Skip(4); x.Bool32("ignore"); }).Of(0xE02, "{63CAB8AC-B538-458D-9797-405883B0398D}"),
    new Shape("x15:cachedUniqueNames", Brt.BeginItemUniqueNames, Brt.EndItemUniqueNames, x => x.Skip(4),
        new Shape("x15:cachedUniqueName", Brt.ItemUniqueName, 0, x => { x.Skip(4); x.U32("index"); x.Text("name"); }))
        .Of(0xF03, "{4F2E5C28-24EA-4EB8-9CBF-B6C8F9C3D259}")) { Inside = PivotNames.Write };

    // ----------------------------------------------------------------------------------------------------------------
    // Where the data come from

    /// <summary>A range of a sheet, by its cells or a name, perhaps in another workbook: the name's own flags, then what is there of sheet and workbook.</summary>
    static void Place(Exchange x)
    {
        var (named, inside) = (false, false);
        if (x.Writes)
        {
            named = x.Attribute("name") != null;
            inside = named && x.Attribute("name")!.StartsWith("_xlnm.", StringComparison.Ordinal);
            x.Records.U8(named ? 1 : 0).U8(inside ? 1 : 0);
        }
        else
            (named, inside) = (x.U8(null) != 0, x.U8(null) != 0);
        x.Flags(1, "?r:id ?sheet -6");
        x.Optional("sheet");
        x.Optional("r:id");
        if (!named)
            x.Area("ref");
        else if (x.Writes)
            x.Records.Text(XString.Decode(x.Attribute("name")!)[(inside ? 6 : 0)..]);
        else
        {
            var name = x.Text(null);
            x.Markup.Escaped("name", inside && !name.StartsWith("_xlnm.", StringComparison.Ordinal) ? "_xlnm." + name : name);
        }
    }

    static readonly Shape Source = new("cacheSource", Brt.BeginPCDSource, Brt.EndPCDSource, x =>
    {
        x.Flags(4, "type/32,*=worksheet|external|consolidation|scenario");
        x.U32("connectionId");
    },
    new Shape("worksheetSource", Brt.BeginPCDSRange, Brt.EndPCDSRange, Place),
    new Shape("consolidation", Brt.BeginPCDSConsol, Brt.EndPCDSConsol, x => x.Flags(2, "!autoPage -15"),
        new Shape("pages", Brt.BeginPCDSCPages, Brt.EndPCDSCPages, x => x.Count("page"),
            new Shape("page", Brt.BeginPCDSCPage, Brt.EndPCDSCPage, x => x.Count("pageItem"),
                new Shape("pageItem", Brt.BeginPCDSCPItem, Brt.EndPCDSCPItem, x => x.Text("name")))),
        new Shape("rangeSets", Brt.BeginPCDSCSets, Brt.EndPCDSCSets, x => x.Count("rangeSet"),
            new Shape("rangeSet", Brt.BeginPCDSCSet, Brt.EndPCDSCSet, x =>
            {
                foreach (var item in (string[])["i1", "i2", "i3", "i4"])
                    x.I32(item, -1);
                Place(x);
            }))),
    new Shape("x14:sourceConnection", Brt.PivotCacheConnectionName, 0, x => { x.Skip(4); x.Text("name"); }).Of(0xE02, "{F057638F-6D5F-4E77-A914-E7F072B9BCA8}"));

    // ----------------------------------------------------------------------------------------------------------------
    // Cubes

    static readonly Shape Hierarchy = new("cacheHierarchy", Brt.BeginPCDHierarchy, Brt.EndPCDHierarchy, x =>
    {
        // Three flags of a level's shape are only there where the source knows them.
        if (x.Writes)
        {
            var bits = Exchange.Gather(x.Element, "measure set attribute measures oneField time keyAttribute -1 -1 unbalanced -1 unbalancedGroup hidden");
            x.Records.U16((int)(bits | (x.Attribute("memberValueDatatype") != null ? 0x80u : 0) | (x.Attribute("unbalanced") != null ? 0x100u : 0) | (x.Attribute("unbalancedGroup") != null ? 0x400u : 0)));
        }
        else
        {
            var bits = x.Flags(2, "measure set attribute measures oneField time keyAttribute -5 hidden -3");
            if ((bits & 0x100) != 0)
                x.Markup.Attr("unbalanced", (bits & 0x200) != 0 ? 1 : 0);
            if ((bits & 0x400) != 0)
                x.Markup.Attr("unbalancedGroup", (bits & 0x800) != 0 ? 1 : 0);
        }
        x.U32("count");
        x.I32("parentSet", -1);
        x.I32("iconSet");
        x.Flags(1, "?dimensionUniqueName ?defaultMemberUniqueName ?allUniqueName ?allCaption ?displayFolder ?measureGroup -2");
        x.U16("memberValueDatatype");
        x.Text("uniqueName");
        x.Text("caption");
        x.Optional("dimensionUniqueName");
        x.Optional("defaultMemberUniqueName");
        x.Optional("allUniqueName");
        x.Optional("allCaption");
        x.Optional("displayFolder");
        x.Optional("measureGroup");
    },
    new Shape("fieldsUsage", Brt.BeginPCDHFieldsUsage, Brt.EndPCDHFieldsUsage, x => Numbered(x, "fieldUsage", "x")),
    new Shape("groupLevels", Brt.BeginPCDHGLevels, Brt.EndPCDHGLevels, x => x.Count("groupLevel"),
        new Shape("groupLevel", Brt.BeginPCDHGLevel, Brt.EndPCDHGLevel, x => { x.Flags(1, "user -7"); x.Text("uniqueName"); x.Text("caption"); },
            new Shape("groups", Brt.BeginPCDHGLGroups, Brt.EndPCDHGLGroups, x => x.Count("group"),
                new Shape("group", Brt.BeginPCDHGLGroup, Brt.EndPCDHGLGroup, x => { x.I32("id", -1); x.Flags(1, "?uniqueParent -7"); x.Text("name"); x.Text("uniqueName"); x.Text("caption"); x.Optional("uniqueParent"); },
                    new Shape("groupMembers", Brt.BeginPCDHGLGMembers, Brt.EndPCDHGLGMembers, x => x.Count("groupMember"),
                        new Shape("groupMember", Brt.BeginPCDHGLGMember, Brt.EndPCDHGLGMember, x => { x.Bool32("group"); x.Text("uniqueName"); })))))),
    new Shape("x14:cacheHierarchy", Brt.PCDH14, 0, x =>
    {
        x.Skip(4);
        x.Flags(4, "flattenHierarchies measuresSet hierarchizeDistinct ignore -28");
        Levels(x);
    }).Of(0xE02, "{8CF416AD-EC4C-4ABA-99F5-12A058AE0983}"),
    new Shape("x15:cacheHierarchy", Brt.PCDH15, 0, x => { x.Skip(4); x.U32("aggregatedColumn"); }).Of(0xF03, "{B97F6D7D-B522-45F9-BDA1-12C45D357490}"));

    /// <summary>Numbers after their count, each an element of its own in markup.</summary>
    public static void Numbered(Exchange x, string element, string attribute)
    {
        var count = x.Count(element);
        if (x.Writes)
        {
            foreach (var item in x.Element.Elements().Where(e => e.Name.LocalName == element))
                x.Records.I32((int?)item.Attribute(attribute) ?? 0);
            return;
        }
        var values = new int[Math.Min(Math.Max(count, 0), x.Left / 4)];
        for (var i = 0; i < values.Length; i++)
            values[i] = x.I32(null);
        x.Later(markup =>
        {
            foreach (var value in values)
                markup.Start(element).Attr(attribute, value).End();
        });
    }

    /// <summary>The hierarchies whose levels a set has (x14:setLevels).</summary>
    static void Levels(Exchange x)
    {
        if (x.Writes)
        {
            var levels = x.Child("setLevels")?.Elements().Where(e => e.Name.LocalName == "setLevel").ToList() ?? [];
            x.Records.I32(levels.Count);
            foreach (var level in levels)
                x.Records.I32((int?)level.Attribute("hierarchy") ?? 0);
            return;
        }
        var count = x.I32(null);
        if (count <= 0)
            return;
        var values = new int[Math.Min(count, x.Left / 4)];
        for (var i = 0; i < values.Length; i++)
            values[i] = x.I32(null);
        x.Later(markup =>
        {
            markup.Start("x14:setLevels").Attr("count", values.Length);
            foreach (var value in values)
                markup.Start("x14:setLevel").Attr("hierarchy", value).End();
            markup.End();
        });
    }

    static readonly Shape Kpi = new("kpi", Brt.BeginPCDKPI, Brt.EndPCDKPI, x =>
    {
        x.Flags(1, "?displayFolder ?measureGroup ?parent ?goal ?status ?trend ?weight ?time");
        x.Text("uniqueName");
        x.Text("caption");
        x.Optional("displayFolder");
        x.Optional("measureGroup");
        x.Optional("parent");
        x.Text("value");
        x.Optional("goal");
        x.Optional("status");
        x.Optional("trend");
        x.Optional("weight");
        x.Optional("time");
    });

    static void Member(Exchange x)
    {
        x.Flags(4, "?memberName ?hierarchy ?parent -29");
        x.I32("solveOrder");
        x.Bool32("set");
        x.Text("name");
        x.Text("mdx");
        x.Optional("memberName");
        x.Optional("hierarchy");
        x.Optional("parent");
    }

    static readonly Shape[] more =
    [
        new Shape("x14:calculatedMember", Brt.BeginPCDCalcMem14, Brt.EndPCDCalcMem14, x =>
        {
            x.Skip(4);
            x.Flags(1, "flattenHierarchies dynamicSet !hierarchizeDistinct -5");
            x.Text("displayFolder", "");
            // A long expression stands here in full, a text of its own in markup.
            if (x.Writes)
                x.Records.Text(XString.Decode(x.Child("mdxLong")?.Value ?? ""));
            else if (x.Text(null) is { Length: > 0 } mdx)
                x.Later(markup => markup.TextElement("x14:mdxLong", mdx));
        }).Of(0xE02, "{0C70D0D5-359C-4A49-802D-23BBF952B5CE}"),
        new Shape("x15:calculatedMember", Brt.PCDCalcMem15, 0, x => { x.Skip(4); x.Flags(1, "measure numberFormat/2=default|number|percent -5"); x.Text("measureGroup", ""); }).Of(0xF03, "{57DEB092-E4DC-418E-9C9A-C0C97F8552CB}"),
    ];

    /// <summary>Members and sets of a cube the workbook adds.</summary>
    public static readonly Shape CalculatedMembers = new("calculatedMembers", Brt.BeginPCDCalcMems, Brt.EndPCDCalcMems, x => x.Count("calculatedMember"),
        new Shape("calculatedMember", Brt.BeginPCDCalcMem, Brt.EndPCDCalcMem, Member, more));

    /// <summary>The same of a connection that no cache uses: in records of their own.</summary>
    public static readonly Shape ConnectionMembers = new("x14:calculatedMembers", Brt.BeginPCDCalcMemsExt, Brt.EndPCDCalcMemsExt, x => { x.Skip(4); x.Count("calculatedMember"); },
        new Shape("x14:calculatedMember", Brt.BeginPCDCalcMemExt, Brt.EndPCDCalcMemExt, x => { x.Skip(4); Member(x); }, more));

    // ----------------------------------------------------------------------------------------------------------------
    // What cube functions got of a cube

    /// <summary>How the server wants a value shown.</summary>
    static void Look(Exchange x)
    {
        x.Flags(1, "?in ?bc ?fc i un b st -1");
        if (x.Has("in"))
            x.U32("in", null);
        Shade(x, "bc");
        Shade(x, "fc");
    }

    static void Shade(Exchange x, string attribute)
    {
        if (!x.Has(attribute))
            return;
        if (x.Writes)
        {
            var color = uint.TryParse(x.Attribute(attribute), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var value) ? value : 0;
            x.Records.U8((int)(color >> 16 & 0xFF)).U8((int)(color >> 8 & 0xFF)).U8((int)(color & 0xFF)).U8((int)(color >> 24));
            return;
        }
        var bytes = x.Bytes(4);
        x.Markup.Attr(attribute, ((uint)bytes[3] << 24 | (uint)bytes[0] << 16 | (uint)bytes[1] << 8 | bytes[2]).ToString("X8", CultureInfo.InvariantCulture));
    }

    static readonly Shape Member1 = new("tpl", Brt.BeginPCDSDTCEMember, Brt.EndPCDSDTCEMember, x =>
    {
        x.Flags(1, "?fld ?hier -6");
        if (x.Has("fld"))
            x.U32("fld", null);
        else if (x.Has("hier"))
            x.U32("hier", null);
        x.I32("item", null);
    });

    static readonly Shape Members = new("tpls", Brt.BeginPCDSDTCEMembers, Brt.EndPCDSDTCEMembers, x => x.Count("tpl", "c"), Member1);

    static readonly Shape TupleCache = new("tupleCache", Brt.BeginPCDSDTupleCache, Brt.EndPCDSDTupleCache, null,
        new Shape("entries", Brt.BeginPCDSDTCEntries, Brt.EndPCDSDTCEntries, Number,
            new Shape("m", Brt.PCDIMissing, 0, Look) { Inside = Of }, new Shape("n", Brt.PCDINumber, 0, x => { x.F64("v", null); Look(x); }) { Inside = Of },
            new Shape("e", Brt.PCDIError, 0, x => { Error(x); Look(x); }) { Inside = Of }, new Shape("s", Brt.PCDIString, 0, x => { x.Text("v"); Look(x); }) { Inside = Of }),
        new Shape("sets", Brt.BeginPCDSDTCSets, Brt.EndPCDSDTCSets, x => x.Count("set"),
            new Shape("set", Brt.BeginPCDSDTCSet, Brt.EndPCDSDTCSet, x =>
            {
                x.U32("count", null);
                x.U32("maxRank", null);
                x.Flags(4, "sortType/32=none|ascending|descending|ascendingAlpha|descendingAlpha|ascendingNatural|descendingNatural");
                if (x.Writes)
                    x.Records.U8((x.Truth("queryFailed", false) ? 1 : 0) | (x.Child("sortByTuple") != null ? 2 : 0));
                else
                    x.Flags(1, "queryFailed -7");
                x.Text("setDefinition");
            },
            Members, new Shape("sortByTuple", Brt.BeginPCDSDTCEMembersSortBy, Brt.EndPCDSDTCEMembers, x => x.Count("tpl", "c"), Member1))),
        new Shape("queryCache", Brt.BeginPCDSDTCQueries, Brt.EndPCDSDTCQueries, x => x.Count("query"),
            new Shape("query", Brt.BeginPCDSDTCQuery, Brt.EndPCDSDTCQuery, x => x.Text("mdx"), Members)),
        new Shape("serverFormats", Brt.BeginPcdSFCIEntries, Brt.EndPCDSFCIEntries, x => x.Count("serverFormat"),
            new Shape("serverFormat", Brt.PCDSFCIEntry, 0, x =>
            {
                // A language whose money it is, or a format.
                if (x.Writes)
                    x.Records.U8(x.Attribute("culture") != null ? 1 : 0).Text(XString.Decode(x.Attribute("culture") ?? x.Attribute("format") ?? ""));
                else
                    x.Text(x.U8(null) != 0 ? "culture" : "format");
            })));

    /// <summary>What a value of the cache of cube functions belongs to stands behind it.</summary>
    static void Of(Exchange x)
    {
        foreach (var tuple in x.Element.Elements().Where(e => e.Name.LocalName == "tpls"))
            Members.Write(x.Records, tuple, x.Context);
    }

    // ----------------------------------------------------------------------------------------------------------------

    static readonly Shape CalculatedItems = new("calculatedItems", Brt.BeginPCDCalcItems, Brt.EndPCDCalcItems, x => x.Count("calculatedItem"),
        new Shape("calculatedItem", Brt.BeginPCDCalcItem, Brt.EndPCDCalcItem, x =>
        {
            x.I32("field", -1);
            PivotNames.Formula(x, "formula", item: true);
        }, PivotAreas.Area, PivotNames.Records)
        {
            Own = x =>
            {
                if (x.Child("pivotArea") is { } area)
                    PivotAreas.Area.Write(x.Records, area, x.Context);
                PivotNames.Write(x);
            },
        });

    /// <summary>The whole definition.</summary>
    public static readonly Shape Definition = new("pivotCacheDefinition", Brt.BeginPivotCacheDef, Brt.EndPivotCacheDef, x =>
    {
        if (!x.Writes)
            x.Markup.Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main").Attr("xmlns:r", Exchange.Namespace("r"));
        x.U8("refreshedVersion");
        x.U8("minRefreshableVersion");
        x.U8("createdVersion");
        x.Flags(1, "!saveData invalid refreshOnLoad optimizeMemory !enableRefresh backgroundQuery upgradeOnRefresh tupleCache");
        x.I32("missingItemsLimit", -1);
        x.F64("refreshedDate");
        x.Flags(1, "?refreshedBy ?r:id supportSubquery supportAdvancedDrill -4");
        x.U32("recordCount");
        x.Optional("refreshedBy");
        x.Optional("r:id");
        if (x.Writes && !x.Has("refreshedBy"))
            x.Records.Zeros(4);
    },
    Source, new Shape("cacheFields", Brt.BeginPCDFields, Brt.EndPCDFields, x => x.Count("cacheField"), Field),
    CalculatedItems,
    new Shape("cacheHierarchies", Brt.BeginPCDHierarchies, Brt.EndPCDHierarchies, x => x.Count("cacheHierarchy"), Hierarchy),
    new Shape("kpis", Brt.BeginPCDKPIs, Brt.EndPCDKPIs, x => x.Count("kpi"), Kpi),
    CalculatedMembers, TupleCache,
    new Shape("dimensions", Brt.BeginDims, Brt.EndDims, x => x.Count("dimension"),
        new Shape("dimension", Brt.BeginDim, Brt.EndDim, x => { x.Flags(1, "measure -7"); x.Text("name"); x.Text("uniqueName"); x.Text("caption"); })),
    new Shape("measureGroups", Brt.BeginMgs, Brt.EndMGs, x => x.Count("measureGroup"),
        new Shape("measureGroup", Brt.BeginMG, Brt.EndMG, x => { x.Skip(1); x.Text("name"); x.Text("caption"); })),
    new Shape("maps", Brt.BeginMGMaps, Brt.EndMGMaps, x => x.Count("map"),
        new Shape("map", Brt.BeginMap, Brt.EndMap, x => { x.U32("measureGroup"); x.U32("dimension"); })),
    new Shape("x14:pivotCacheDefinition", Brt.BeginPCD14, Brt.EndPCD14, x =>
    {
        x.Skip(4);
        x.Flags(1, "slicerData supportSubqueryCalcMem supportSubqueryNonVisual supportAddCalcMems -4");
        x.U32("pivotCacheId");
    }).Of(0xE02, "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"),
    new Shape("x15:pivotCacheIdVersion", Brt.PivotCacheIdVersion, 0, x => { x.U8("cacheIdSupportedVersion"); x.U8("cacheIdCreatedVersion"); }).Of(0xF03, "{ABF5C744-AB39-4b91-8756-CFA1BBC848D5}"),
    new Shape("xxpvi:cacheVersionInfo", Brt.BeginCacheVersionInfo, Brt.EndCacheVersionInfo, null, Versions).Of(0x20041, "{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}"),
    new Shape("xlpdsc:dataSourceClean", Brt.PivotCacheDataSourceClean, 0, x =>
    {
        if (x.Writes)
            x.Records.U8(Exchange.Truth(x.Element.Value.Trim()) ? 1 : 0);
        else
            x.Markup.Text(x.U8(null) != 0 ? "1" : "0");
    }).Of(0x20054, "{F4336242-56EE-4DD3-A5F7-E900642BF6E9}")) { Marked = 0x1000, Order = ["cacheSource", "cacheFields", "cacheHierarchies", "kpis", "tupleCache", "calculatedItems", "calculatedMembers", "dimensions", "measureGroups", "maps"], Complete = Extended };

    /// <summary>The names of features a report needs or was refreshed with last.</summary>
    public static Shape[] Versions =>
    [
        new("xxpvi:requiredFeature", Brt.PivotRequiredFeature, 0, Feature), new("xxpvi:lastRefreshFeature", Brt.PivotLastUsedFeature, 0, Feature),
        new("xxpvi:lastUpdateFeature", Brt.PivotLastUsedFeature, 0, Feature) { Written = true },
    ];

    static void Feature(Exchange x)
    {
        x.Skip(4);
        if (x.Writes)
            x.Records.Text(XString.Decode(x.Element.Value));
        else
            x.Markup.Text(XString.Encode(x.Text(null)));
    }

    /// <summary>What Excel 2010 added to a cache has its records in every one of them.</summary>
    static XElement Extended(XElement definition)
    {
        XNamespace x14 = Exchange.Namespace("x14");
        if (definition.Descendants(x14 + "pivotCacheDefinition").Any())
            return definition;
        var main = definition.Name.Namespace;
        var complete = new XElement(definition);
        if (complete.Element(main + "extLst") is not { } list)
            complete.Add(list = new XElement(main + "extLst"));
        list.AddFirst(new XElement(main + "ext", new XAttribute("uri", "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"), new XElement(x14 + "pivotCacheDefinition")));
        return complete;
    }
}
