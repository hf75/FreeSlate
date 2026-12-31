using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// What cells and values say besides themselves ([MS-XLSB] 2.1.7.34): that a formula fills cells, that a value is one
/// of rich data, what it is in a cube; and the cells whose formulas wait for a server or a cube (2.1.7.60).
/// </summary>
static class MetadataShapes
{
    static readonly Shape Types = new("metadataTypes", Brt.BeginEsmdtinfo, Brt.EndEsmdtinfo, x => x.Count("metadataType"), new Shape("metadataType", Brt.Mdtinfo, 0, x =>
    {
        // Bit 27, which the specification reserves, is set by Excel.
        x.Flags(4, "ghostRow ghostCol edit delete copy pasteAll pasteFormulas pasteValues pasteFormats pasteComments pasteDataValidation pasteBorders pasteColWidths pasteNumberFormats merge"
            + " splitFirst splitAll rowColShift clearAll clearFormats clearContents clearComments assign -4 +1 coerce adjust cellMeta +1");
        x.U32("minSupportedVersion", null);
        x.Text("name");
    }));

    static readonly Shape Strings = new("metadataStrings", Brt.BeginEsstr, Brt.EndEsstr, x => x.Count("s"), new Shape("s", Brt.Str, 0, x => x.Text("v")));

    // ----------------------------------------------------------------------------------------------------------------
    // Cubes

    static readonly Shape MemberName = new("n", Brt.MdxMbrIstr, 0, x =>
    {
        x.U32("x", null);
        x.Flags(1, "s -7");
    });

    /// <summary>The members a value belongs to, and how the server wants it shown.</summary>
    static readonly Shape Tuple = new("t", Brt.BeginMdxTuple, Brt.EndMdxTuple, x =>
    {
        const string flags = "-3 ?bc ?fc i u b st -7";
        if (x.Writes)
        {
            x.Records.I32((int)x.Whole("c", Exchange.Children(x.Element).Count(e => e.Name.LocalName == "n")));
            foreach (var name in (ReadOnlySpan<string>)["bc", "fc"])
                x.Records.U32(uint.TryParse(x.Attribute(name), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var color) ? color : 0);
            var (currency, text, number) = (x.Attribute("ct"), x.Attribute("si"), x.Attribute("fi"));
            x.Put(2, Exchange.Gather(x.Element, flags) | (currency != null ? 3u : text != null ? 5u : number != null ? 1u : 0));
            if (currency != null)
                x.Records.NullableText(XString.Decode(currency));
            else if (text != null || number != null)
                x.Records.I32(4).U32((uint)x.Whole(text != null ? "si" : "fi"));
            return;
        }
        x.U32("c", null);
        var (back, fore) = (x.U32(null), x.U32(null));
        var bits = x.Flags(2, flags);
        if ((bits & 8) != 0)
            x.Markup.Attr("bc", back.ToString("X8", CultureInfo.InvariantCulture));
        if ((bits & 16) != 0)
            x.Markup.Attr("fc", fore.ToString("X8", CultureInfo.InvariantCulture));
        if ((bits & 1) == 0)
            return;
        if ((bits & 2) != 0)
            x.NullableText("ct");
        else
        {
            x.Skip(4);
            x.U32((bits & 4) != 0 ? "si" : "fi", null);
        }
    }, MemberName);

    static readonly Shape Cubes = new("mdxMetadata", Brt.BeginEsmdx, Brt.EndEsmdx, x => x.Count("mdx"), new Shape("mdx", Brt.BeginMdx, Brt.EndMdx, x =>
    {
        x.U32("n", null);
        x.Flags(4, "f/32,*=|m|v|s|c|r|p|k");
    }, Tuple,
        new Shape("ms", Brt.BeginMdxSet, Brt.EndMdxSet, x =>
        {
            x.U32("ns", null);
            x.Flags(4, "o/32=u|a|d|aa|ad|na|nd");
            x.U32("c", null);
        }, MemberName),
        new Shape("p", Brt.BeginMdxMbrProp, Brt.EndMdxMbrProp, x =>
        {
            x.U32("n", null);
            x.U32("np", null);
        }),
        new Shape("k", Brt.BeginMdxKPI, Brt.EndMdxKPI, x =>
        {
            x.U32("n", null);
            x.Flags(4, "p/32,*=|v|g|s|t|w|m");
            x.U32("np", null);
        })));

    // ----------------------------------------------------------------------------------------------------------------
    // Kinds newer than the format

    static readonly Shape Newer = new("futureMetadata", Brt.BeginEsfmd, Brt.EndEsfmd, x =>
    {
        x.Count("bk");
        x.Text("name");
    }, new Shape("bk", Brt.BeginFmd, Brt.EndFmd, null,
        new Shape("xda:dynamicArrayProperties", Brt.BeginDynamicArrayPr, Brt.EndDynamicArrayPr)
        {
            Last = x =>
            {
                x.U8("fDynamic", null);
                x.U8("fCollapsed", null);
            },
            // In small letters: Excel does not open a file whose arrays that spill are told by the same in capitals (measured).
        }.Of(0x20002, "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"),
        new Shape("xlrd:rvb", Brt.BeginRichValueBlock, Brt.EndRichValueBlock)
        {
            Last = x =>
            {
                x.Skip(4);
                x.U32("i", null);
            },
        }.Of(0x20001, "{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}")));

    // ----------------------------------------------------------------------------------------------------------------

    /// <summary>What a cell or a value has, by the kind and the number of what is said.</summary>
    static readonly Shape Block = new("bk", Brt.Mdb, 0, x =>
    {
        if (x.Writes)
        {
            var given = x.Element.Elements().Where(e => e.Name.LocalName == "rc").ToList();
            x.Records.I32(given.Count);
            foreach (var record in given)
            {
                foreach (var name in (ReadOnlySpan<string>)["t", "v"])
                    x.Records.U32(uint.TryParse((string?)record.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : 0);
            }
            return;
        }
        var count = x.U32(null);
        for (var i = 0u; i < count && x.Left >= 8; i++)
        {
            x.Markup.Start("rc");
            x.U32("t", null);
            x.U32("v", null);
            x.Markup.End();
        }
    });

    static Shape Blocks(string element, int cells) => new(element, Brt.BeginEsmdb, Brt.EndEsmdb, x =>
    {
        x.Count("bk");
        if (x.Writes)
            x.Records.I32(cells);
        else
            x.Skip(4);
    }, Block)
    { Meant = reader => reader.Length >= 8 && (reader.Bytes[4] != 0 ? 1 : 0) == cells };

    public static readonly Shape Metadata = new("metadata", Brt.BeginMetadata, Brt.EndMetadata, null, Types, Strings, Cubes, Newer, Blocks("cellMetadata", 1), Blocks("valueMetadata", 0)) { Declares = "" };

    // ----------------------------------------------------------------------------------------------------------------
    // What waits for an answer

    static Shape Answer(int record, string kind, Func<Exchange, string> value) => new("", record, 0, x =>
    {
        var text = value(x);
        if (kind != "n")
            x.Markup.Attr("t", kind);
        x.Markup.TextElement("v", text);
    });

    /// <summary>What was answered last for a question, and which cells ask it.</summary>
    static readonly Shape Topic = new("tp", Brt.BeginVolTopic, Brt.EndVolTopic, null,
        Answer(Brt.VolNum, "n", x => Markup.Number(x.F64(null))),
        Answer(Brt.VolErr, "e", x => ((CellError)x.U8(null)).Text()),
        Answer(Brt.VolStr, "s", x => x.Text(null)),
        Answer(Brt.VolBool, "b", x => x.U8(null) != 0 ? "1" : "0"),
        new Shape("stp", Brt.VolSubtopic, 0, x => x.Records.Text(XString.Decode(x.Element.Value))) { Written = true },
        new Shape("", Brt.VolSubtopic, 0, x => x.Markup.TextElement("stp", x.Text(null))),
        new Shape("tr", Brt.VolRef, 0, x =>
        {
            x.Cell("r", always: true);
            x.U32("s", null);
        }))
    {
        Inside = x =>
        {
            var value = XString.Decode(x.Child("v")?.Value ?? "");
            switch (x.Attribute("t"))
            {
                case "s":
                    x.Records.Begin(Brt.VolStr).Text(value).End();
                    break;
                case "b":
                    x.Records.Begin(Brt.VolBool).U8(Exchange.Truth(value) ? 1 : 0).End();
                    break;
                case "e":
                    x.Records.Begin(Brt.VolErr).U8(PivotCacheShapes.ErrorCode(value)).End();
                    break;
                default:
                    x.Records.Begin(Brt.VolNum).F64(value.Length > 0 ? Exchange.Number("v", value) : 0).End();
                    break;
            }
        },
    };

    public static readonly Shape Volatile = new("volTypes", Brt.BeginVolDeps, Brt.EndVolDeps, null,
        new Shape("volType", Brt.BeginVolType, Brt.EndVolType, x => x.Flags(4, "type/1,*=realTimeData|olapFunctions -31"),
            new Shape("main", Brt.BeginVolMain, Brt.EndVolMain, x => x.Text("first"), Topic))) { Declares = "" };
}
