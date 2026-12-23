using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The slicers of a sheet ([MS-XLSB] 2.1.7.48) and what they choose from (2.1.7.47): the items of a field of pivot
/// tables, the members of a cube's levels, or the values in the column of a table.
/// </summary>
static class SlicerShapes
{
    /// <summary>The slicers on a sheet.</summary>
    public static readonly Shape Slicers = new("slicers", Brt.BeginSlicers, Brt.EndSlicers, null, new Shape("slicer", Brt.BeginSlicer, Brt.EndSlicer, x =>
    {
        x.Flags(1, "!showCaption ?caption ?style lockedPosition -4");
        x.U32("startItem");
        x.U32("columnCount", 1);
        x.U32("level");
        x.U32("rowHeight", null);
        x.Text("name");
        x.Text("cache");
        x.Optional("caption");
        x.Optional("style");
    })
    { Marked = 0x1102, Mark = "xr10:uid" })
    { Space = "x14", Declares = "| x xr10" };

    // ----------------------------------------------------------------------------------------------------------------

    const string Filtering = "crossFilter/2,1=none|showItemsWithDataAtTop|showItemsWithNoData";

    static IEnumerable<XElement> Named(XElement element, string name) => Exchange.Children(element).Where(e => e.Name.LocalName == name);

    /// <summary>Which pivot tables follow the slicer, by the number of their sheet and their name.</summary>
    static void WriteTables(RecordWriter records, XElement? tables)
    {
        var given = tables == null ? [] : Named(tables, "pivotTable").ToList();
        records.I32(given.Count);
        foreach (var table in given)
            records.U32(uint.TryParse((string?)table.Attribute("tabId"), out var sheet) ? sheet : uint.MaxValue).Text(XString.Decode((string?)table.Attribute("name") ?? ""));
    }

    static void ReadTables(Exchange x, uint count, string element)
    {
        for (var i = 0u; i < count && x.Left >= 8; i++)
        {
            var sheet = x.U32(null);
            x.Markup.Start(element).Attr("tabId", sheet).Escaped("name", x.Text(null)).End();
        }
    }

    /// <summary>The names of the members above another, the nearest first.</summary>
    static void Parents(Exchange x, int count)
    {
        if (x.Writes)
        {
            foreach (var parent in Named(x.Element, "p"))
                x.Records.Text(XString.Decode((string?)parent.Attribute("n") ?? ""));
            return;
        }
        for (var i = 0; i < count && x.Left >= 4; i++)
            x.Markup.Start("p").Escaped("n", x.Text(null)).End();
    }

    static readonly Shape Ranges = new("ranges", Brt.BeginSlicerCacheSiRanges, Brt.EndSlicerCacheSiRanges, null,
        new Shape("range", Brt.BeginSlicerCacheSiRange, Brt.EndSlicerCacheSiRange, x =>
        {
            x.U32("startItem", null);
            x.Count("i", null);
        }, new Shape("i", Brt.SlicerCacheOlapItem, 0, x =>
        {
            if (x.Writes)
            {
                x.Records.U8((x.Truth("nd", false) ? 1 : 0) | Math.Min(Named(x.Element, "p").Count(), 127) << 1);
                x.Text("n");
                x.Text("c");
                Parents(x, 0);
                return;
            }
            var bits = x.U8(null);
            x.Text("n");
            x.Text("c");
            x.Markup.Flag("nd", (bits & 1) != 0);
            Parents(x, bits >> 1);
        })))
    { Quiet = true };

    static readonly Shape Level = new("level", Brt.BeginSlicerCacheLevelData, Brt.EndSlicerCacheLevelData, x =>
    {
        x.U32("count", null);
        x.Flags(1, "sortOrder/2=natural|ascending|descending " + Filtering + " -4");
        x.Text("uniqueName");
        x.NullableText("sourceCaption");
    }, Ranges)
    {
        // A level without members in markup has the records of an empty list.
        Inside = x =>
        {
            if (x.Child("ranges") == null)
                x.Records.Empty(Brt.BeginSlicerCacheSiRanges).Empty(Brt.EndSlicerCacheSiRanges);
        },
    };

    /// <summary>The members of a cube, level by level, and which of them are chosen.</summary>
    static readonly Shape Cube = new("olap", Brt.BeginSlicerCacheOlapImpl, Brt.EndSlicerCacheOlapImpl, x => x.U32("pivotCacheId", null),
        new Shape("levels", Brt.BeginSlicerCacheLevelsData, Brt.EndSlicerCacheLevelsData, x => x.Count("level"), Level),
        new Shape("selections", Brt.BeginSlicerCacheSelections, Brt.EndSlicerCacheSelections, x => x.Count("selection"), new Shape("selection", Brt.SlicerCacheSelection, 0, x =>
        {
            var parents = x.Count("p", null);
            x.Text("n");
            Parents(x, parents);
        })));

    /// <summary>The items of a field, in the order they are shown in.</summary>
    static readonly Shape Field = new("tabular", Brt.BeginSlicerCacheNative, Brt.EndSlicerCacheNative, x =>
    {
        x.Skip(4);
        x.U32("pivotCacheId", null);
        x.Flags(1, "sortOrder/2,1=|ascending|descending " + Filtering + " !customListSort !showMissing -2");
    }, new Shape("items", Brt.SlicerCacheNativeItem, 0, x =>
    {
        if (x.Writes)
        {
            var items = Named(x.Element, "i").ToList();
            x.Records.I32(items.Count);
            foreach (var item in items)
                x.Records.U32(uint.TryParse((string?)item.Attribute("x"), out var index) ? index : 0).U8((int)Exchange.Gather(item, "s nd -6"));
            return;
        }
        var count = x.U32("count", null);
        for (var i = 0u; i < count && x.Left >= 5; i++)
        {
            x.Markup.Start("i");
            x.U32("x", null);
            x.Flags(1, "s nd -6");
            x.Markup.End();
        }
    }));

    /// <summary>What a slicer hides: items without data; of a cube the levels it does so in.</summary>
    static readonly Shape Hiding = new Shape("x15:slicerCacheHideItemsWithNoData", Brt.SlicerCacheHideItemsWithNoData, 0, x =>
    {
        x.Skip(4);
        if (x.Writes)
        {
            var levels = Named(x.Element, "slicerCacheOlapLevelName").ToList();
            x.Records.I32(levels.Count == 0 ? 1 : 0);
            if (levels.Count == 0)
                return;
            x.Records.I32(levels.Count);
            foreach (var level in levels)
                x.Records.U32(uint.TryParse((string?)level.Attribute("count"), out var hidden) ? hidden : 0).Text(XString.Decode((string?)level.Attribute("uniqueName") ?? ""));
            return;
        }
        x.Skip(4);
        if (x.Left < 4)
            return;
        var count = x.U32("count");
        for (var i = 0u; i < count && x.Left >= 8; i++)
        {
            var hidden = x.U32(null);
            x.Markup.Start("x15:slicerCacheOlapLevelName").Escaped("uniqueName", x.Text(null)).Attr("count", hidden).End();
        }
    }).Of(0xF03, "{470722E0-AACD-4C17-9CDC-17EF765DBC7E}");

    static readonly Shape Definition = new("", Brt.BeginSlicerCacheDef, Brt.EndSlicerCacheDef, x =>
    {
        x.Text("name");
        x.Marked("xr10:uid");
        x.Text("sourceName");
    },
        new Shape("", Brt.SlicerCachePivotTables, 0, x =>
        {
            if (x.U32(null) is not (> 0 and var count))
                return;
            x.Markup.Start("pivotTables");
            ReadTables(x, count, "pivotTable");
            x.Markup.End();
        }),
        new Shape("data", 0, 0, null, Cube, Field),
        new Shape("x15:slicerCachePivotTables", Brt.SlicerCacheBookPivotTables, 0, x =>
        {
            x.Skip(4);
            if (x.Writes)
                WriteTables(x.Records, x.Element);
            else
                ReadTables(x, x.U32(null), "pivotTable");
        }).Of(0xF03, "{03082B11-2C62-411C-B77F-237D8FCFBE4C}"),
        new Shape("x15:tableSlicerCache", Brt.BeginTableSlicerCache, Brt.EndTableSlicerCache, x =>
        {
            x.Skip(4);
            x.U32("column", null);
            x.U32("tableId", null);
            x.Flags(1, "sortOrder/2,1=|ascending|descending " + Filtering + " !customListSort -3");
        }).Of(0xF03, "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}"),
        Hiding)
    {
        Marked = 0x1102, Mark = "xr10:uid",
        // Also for one that no pivot table follows.
        Inside = x =>
        {
            x.Records.Begin(Brt.SlicerCachePivotTables);
            WriteTables(x.Records, x.Child("pivotTables"));
            x.Records.End();
        },
    };

    /// <summary>What a slicer chooses from.</summary>
    public static readonly Shape Cache = new("slicerCacheDefinition", Brt.BeginSlicerCache, Brt.EndSlicerCache, null, Definition)
    {
        Own = x => Definition.Write(x.Records, x.Element, x.Context),
        Space = "x14", Declares = "| x xr10",
    };
}
