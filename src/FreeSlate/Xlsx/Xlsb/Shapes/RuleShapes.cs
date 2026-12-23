using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// Conditional formats, data validations and sparklines and the records that stand for them, in the form Excel 2007
/// knows and in the one Excel 2010 added (x14), whose records name their cells and formulas in a header.
/// </summary>
static class RuleShapes
{
    /// <summary>The version the records Excel 2010 added are marked with.</summary>
    const int V14 = 0xE02;

    // ----------------------------------------------------------------------------------------------------------------
    // Rules

    /// <summary>The templates of the periods of time, in the order the rules' parameter counts them.</summary>
    static readonly int[] Periods = [15, 17, 18, 21, 23, 19, 16, 22, 20, 24];

    /// <summary>A rule's kind (CFType), the template it is made from (CFTemp), its parameter and its flags.</summary>
    static (int Kind, int Template, int Parameter, int Flags) Kind(Exchange x)
    {
        var stop = x.Truth("stopIfTrue", false) ? 2 : 0;
        switch (x.Attribute("type"))
        {
            case "cellIs":
                return (1, 0, Math.Max(1, Array.IndexOf(RuleNames.Operators, x.Attribute("operator") ?? "between")), stop);
            case "colorScale":
                return (3, 2, 0, stop);
            case "dataBar":
                return (4, 3, 0, stop);
            case "iconSet":
                return (6, 4, 0, stop);
            case "top10":
                return (5, 5, (int)(Number(x.Attribute("rank")) ?? 10), stop | (x.Truth("bottom", false) ? 8 : 0) | (x.Truth("percent", false) ? 16 : 0));
            case "uniqueValues":
                return (2, 7, 0, stop);
            case "containsText":
                return (2, 8, 0, stop);
            case "notContainsText":
                return (2, 8, 1, stop);
            case "beginsWith":
                return (2, 8, 2, stop);
            case "endsWith":
                return (2, 8, 3, stop);
            case "containsBlanks":
                return (2, 9, 0, stop);
            case "notContainsBlanks":
                return (2, 10, 0, stop);
            case "containsErrors":
                return (2, 11, 0, stop);
            case "notContainsErrors":
                return (2, 12, 0, stop);
            case "timePeriod":
                var period = Math.Max(0, Array.IndexOf(RuleNames.TimePeriods, x.Attribute("timePeriod")));
                return (2, Periods[period], period, stop);
            case "aboveAverage":
                var (above, equal) = (x.Truth("aboveAverage", true), x.Truth("equalAverage", false));
                return (2, equal ? above ? 0x1D : 0x1E : above ? 0x19 : 0x1A, (int)(Number(x.Attribute("stdDev")) ?? 0), stop | (above ? 4 : 0));
            case "duplicateValues":
                return (2, 0x1B, 0, stop);
            default:
                return (2, 1, 0, stop);
        }
    }

    static double? Number(string? text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : null;

    /// <summary>Whether a rule has formulas: those that compare with the other cells of their range or draw something into them have none.</summary>
    static bool Calculates(int kind, int template) => kind < 3 && template is not (7 or 0x19 or 0x1A or 0x1B or 0x1D or 0x1E);

    /// <summary>What a rule's formula is: those Excel makes itself for dates take values as those of validations do.</summary>
    static TokenPlace Place(int template) => template is >= 15 and <= 24 ? TokenPlace.Validation : TokenPlace.Rule;

    // ----------------------------------------------------------------------------------------------------------------
    // The rules of Excel 2007

    /// <summary>A value a scale, a bar or a set of icons begins at.</summary>
    static Shape Point(bool icons) => new("cfvo", Brt.CFVO, 0, x =>
    {
        if (!x.Writes)
        {
            var (read, value) = (x.I32(null), x.F64(null));
            var (saves, equal) = (x.I32(null) != 0, x.I32(null) != 0);
            x.Markup.Attr("type", RuleNames.ValueObject(read));
            if (x.I32(null) != 0)
                x.Markup.Escaped("val", x.ReadFormula(TokenPlace.Value, x.Context.Origin.Row, x.Context.Origin.Column));
            else if (read is 1 or 4 or 5)
                x.Markup.Attr("val", value);
            if (saves && !equal)
                x.Markup.Attr("gte", "0");
            return;
        }
        var kind = Math.Max(1, Array.IndexOf(RuleNames.ValueObjects, x.Attribute("type") ?? "num"));
        var text = x.Attribute("val");
        Value(x, kind, text, out var number, out var formula);
        x.Records.I32(kind).F64(number).I32(icons ? 1 : 0).I32(icons && x.Truth("gte", true) ? 1 : 0).I32(formula ? x.Context.Tokens!.Tokens.Length + 4 : 0);
        if (formula)
            x.Context.Put(x.Records);
    });

    /// <summary>What a value's text stands for: a number, or a formula, which the context holds as tokens then.</summary>
    static void Value(Exchange x, int kind, string? text, out double number, out bool formula)
    {
        (number, formula) = (0, false);
        if (kind is not (1 or 4 or 5 or 7) || string.IsNullOrWhiteSpace(text))
            return;
        if (kind != 7 && Number(text) is { } value)
        {
            number = value;
            return;
        }
        formula = true;
        x.Context.Encode(XString.Decode(text), TokenPlace.Value, x.Context.Origin.Row, x.Context.Origin.Column);
    }

    static readonly Shape Color = new("color", Brt.Color, 0, x =>
    {
        if (x.Writes)
            Exchange.PutColor(x.Records, x.Element, x.Context.Styles);
        else
            StylesPart.Color(x.Markup, x.Bytes(8));
    });

    static readonly Shape Scale = new("colorScale", Brt.BeginColorScale, Brt.EndColorScale, null, Point(false), Color);

    static readonly Shape Bar = new("dataBar", Brt.BeginDatabar, Brt.EndDatabar, x =>
    {
        x.U8("minLength", 10);
        x.U8("maxLength", 90);
        x.Flags(1, "!showValue -7");
        if (x.Writes && !x.Truth("showValue", true) && x.Element.Parent is { } rule && Exchange.Children(rule).FirstOrDefault(e => e.Name.LocalName == "extLst")?.Descendants().FirstOrDefault(e => e.Name.LocalName == "id") is { Value: var id })
            x.Context.Bare.Add(id.Trim());
    }, Point(false), Color);

    /// <summary>The bits behind the flags of a set of icons say nothing; those Excel leaves there differ by how many icons it has.</summary>
    static ulong IconFlags(Exchange x, string fields, string value) =>
        Exchange.Gather(x.Element, fields) | (Exchange.Children(x.Element).Count(e => e.Name.LocalName == value) > 3 ? 0x78u : 0x38u);

    static readonly Shape Icons = new("iconSet", Brt.BeginIconSet, Brt.EndIconSet, x =>
    {
        x.Flags(4, "iconSet/32,3" + RuleNames.IconValues);
        if (x.Writes)
            x.Put(2, IconFlags(x, IconSetFlags, "cfvo"));
        else
            x.Flags(2, IconSetFlags + " -13");
    }, Point(true));

    const string IconSetFlags = "- ^!showValue reverse";

    /// <summary>The identifier by which a rule of Excel 2010 adds to this one.</summary>
    static readonly Shape Identifier = new Shape("x14:id", Brt.CFRuleExt, 0, x =>
    {
        x.Header();
        if (x.Writes)
            x.Records.Bytes(Identity(x.Element.Value));
        else
        {
            var text = new Guid(x.Bytes(16)).ToString("B").ToUpperInvariant();
            x.Later(markup => markup.Text(text));
        }
    }).Of(V14, "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}");

    static byte[] Identity(string? text) => Guid.TryParse(text, out var guid) ? guid.ToByteArray() : new byte[16];

    static readonly Shape Rule = new("cfRule", Brt.BeginCFRule, Brt.EndCFRule, x =>
    {
        if (!x.Writes)
        {
            ReadRule(x);
            return;
        }
        var (kind, template, parameter, flags) = Kind(x);
        x.Records.I32(kind).I32(template);
        x.I32("dxfId", -1);
        x.I32("priority", 1);
        x.Records.I32(parameter).Zeros(8).U16(flags);
        var sizes = x.Records.Count;
        x.Records.Zeros(12).NullableText(template == 8 && x.Attribute("text") is { } text ? XString.Decode(text) : null);
        if (!Calculates(kind, template))
            return;
        var count = 0;
        foreach (var formula in Exchange.Children(x.Element).Where(e => e.Name.LocalName == "formula").Take(3))
        {
            x.Context.Encode(XString.Decode(formula.Value), Place(template), x.Context.Origin.Row, x.Context.Origin.Column);
            x.Records.Set32(sizes + 4 * count++, x.Context.Tokens!.Tokens.Length);
            x.Context.Put(x.Records);
        }
    }, Scale, Bar, Icons, Identifier);

    static void ReadRule(Exchange x)
    {
        var (kind, template, format, priority, parameter) = (x.I32(null), x.I32(null), x.U32(null), x.I32(null), x.I32(null));
        x.Skip(8);
        var flags = x.U16(null);
        // Three sizes say how many formulas follow.
        var formulas = 0;
        for (var i = 0; i < 3; i++)
            formulas += x.I32(null) != 0 ? 1 : 0;
        RuleNames.Rule(x.Markup, kind, template, parameter, flags, x.NullableText(null), markup =>
        {
            if (format != uint.MaxValue)
                markup.Attr("dxfId", format);
            markup.Attr("priority", priority);
        });
        for (var i = 0; i < formulas; i++)
        {
            if (x.ReadFormula(Place(template), x.Context.Origin.Row, x.Context.Origin.Column) is { } text)
                x.Later(markup => markup.Formula("formula", text));
        }
    }

    public static readonly Shape Format = new("conditionalFormatting", Brt.BeginConditionalFormatting, Brt.EndConditionalFormatting, x =>
    {
        x.Count("cfRule", null);
        x.Bool32("pivot");
        x.Context.Origin = x.Areas("sqref");
    }, Rule);

    // ----------------------------------------------------------------------------------------------------------------
    // Validations

    /// <summary>What applies to all validations of a sheet.</summary>
    static void Prompts(Exchange x, string child)
    {
        x.Flags(2, "disablePrompts -15");
        x.U32("xWindow");
        x.U32("yWindow");
        x.Skip(4);
        x.Count(child);
    }

    /// <summary>The namespace of a validation's list that is written into the validation, in the way of versions from 2013 on.</summary>
    const string ListNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac";

    const string ValidationFlags = "type/4=none|whole|decimal|list|date|time|textLength|custom errorStyle/3=stop|warning|information - allowBlank showDropDown"
        + " imeMode/8=noControl|on|off|disabled|hiragana|fullKatakana|halfKatakana|fullAlpha|halfAlpha|fullHangul|halfHangul showInputMessage showErrorMessage"
        + " operator/4=between|notBetween|equal|notEqual|greaterThan|lessThan|greaterThanOrEqual|lessThanOrEqual";

    static readonly string[] Messages = ["errorTitle", "error", "promptTitle", "prompt"];

    /// <summary>The place of a validation's formula: a list's values, or a value to compare with.</summary>
    static TokenPlace Place(Exchange x, int number) => number == 1 && x.Attribute("type") == "list" ? TokenPlace.List : TokenPlace.Validation;

    /// <summary>A validation's formula as markup has it.</summary>
    static string? Compared(Exchange x, int number) => x.Child(number == 1 ? "formula1" : "formula2") is { Value: var text } && !string.IsNullOrWhiteSpace(text) ? XString.Decode(text) : null;

    /// <summary>The bits of a validation; one says that a list stands in the validation itself, as one text ("a,b,c").</summary>
    static uint Bits(Exchange x) =>
        (uint)Exchange.Gather(x.Element, ValidationFlags) | (x.Attribute("type") == "list" && Compared(x, 1) is { } list && list.TrimStart().StartsWith('"') ? 0x80u : 0);

    /// <summary>What a validation allows and how it speaks.</summary>
    static void ReadValidation(Exchange x, uint bits) => Exchange.Say(x.Markup, bits, ValidationFlags);

    static readonly Shape Validation = new("dataValidation", Brt.DVal, 0, x =>
    {
        if (!x.Writes)
        {
            ReadValidation(x, x.U32(null));
            var corner = x.Areas("sqref");
            foreach (var message in Messages)
                x.NullableText(message);
            var one = x.More(4) ? x.ReadFormula(TokenPlace.Validation, corner.Row, corner.Column) : null;
            var two = x.More(4) ? x.ReadFormula(TokenPlace.Validation, corner.Row, corner.Column) : null;
            var listed = x.Aside(Brt.DValList)?.Text(null);
            x.Later(markup =>
            {
                if (listed != null)
                {
                    // The values of a list as newer versions write them, beside those for the older ones.
                    markup.Start("mc:AlternateContent").Attr("xmlns:x12ac", ListNamespace).Attr("xmlns:mc", Exchange.Namespace("mc"))
                        .Start("mc:Choice").Attr("Requires", "x12ac").Formula("x12ac:list", listed).End()
                        .Start("mc:Fallback").Formula("formula1", one ?? "").End().End();
                }
                else if (one != null)
                    markup.Formula("formula1", one);
                if (two != null)
                    markup.Formula("formula2", two);
            });
            return;
        }
        x.Put(4, Bits(x));
        var first = x.Areas("sqref");
        foreach (var message in Messages)
            x.NullableText(message);
        for (var i = 1; i <= 2; i++)
            x.Context.Put(x.Records, Compared(x, i), Place(x, i), first.Row, first.Column);
    })
    {
        Marked = 0x1000,
        Before = x =>
        {
            // The list as newer versions read it, beside the one for those before them.
            if (x.Element.Descendants(XName.Get("list", ListNamespace)).FirstOrDefault()?.Value is not { } list)
                return;
            Shape.Alternate(x.Records, 0xD);
            x.Records.Begin(Brt.DValList).Text(XString.Decode(list)).End();
            x.Records.Empty(Brt.ACEnd);
        },
    };

    public static readonly Shape Validations = new("dataValidations", Brt.BeginDVals, Brt.EndDVals, x => Prompts(x, "dataValidation"), Validation);

    // ----------------------------------------------------------------------------------------------------------------
    // The rules of Excel 2010

    /// <summary>The cells a rule is for, which markup names behind it.</summary>
    static readonly Action<Exchange> Cells = x =>
    {
        if (!x.Writes && x.Context.Areas is { } areas)
            x.Markup.TextElement("xm:sqref", areas);
        x.Context.Areas = null;
    };

    static List<RangeRef> Areas(Exchange x)
    {
        var areas = Exchange.Listed(x.Child("sqref")?.Value);
        x.Context.Origin = Exchange.Corner(areas);
        return areas;
    }

    /// <summary>The text of a formula of a record's header.</summary>
    static string Text(Exchange x, (byte[] Tokens, byte[] Extra) formula, TokenPlace place) => x.Context.Read(formula.Tokens, formula.Extra, place, x.Context.Origin.Row, x.Context.Origin.Column);

    static Shape NewPoint(bool icons) => new("x14:cfvo", Brt.CFVO14, 0, x =>
    {
        if (x.Writes)
        {
            var kind = Math.Max(1, Array.IndexOf(RuleNames.ValueObjects, x.Attribute("type") ?? "num"));
            var text = x.Child("f")?.Value;
            Value(x, kind, text, out var number, out var formula);
            if (formula)
                x.PutHeader(formulas: [(XString.Decode(text!), TokenPlace.Value)], origin: x.Context.Origin);
            else
                x.Header();
            x.Records.I32(kind).F64(number).I32(icons ? 1 : 0).I32(icons && x.Truth("gte", true) ? 1 : 0).I32(formula ? x.Context.Tokens!.Tokens.Length : 0);
            return;
        }
        var header = x.ReadHeader();
        var type = x.I32(null);
        var value = x.F64(null);
        var (saves, equal) = (x.I32(null) != 0, x.I32(null) != 0);
        x.Skip(4);
        x.Markup.Attr("type", RuleNames.ValueObject(type));
        if (saves && !equal)
            x.Markup.Attr("gte", "0");
        if (header.Formulas.Count > 0)
        {
            var text = Text(x, header.Formulas[0], TokenPlace.Value);
            x.Later(markup => markup.Formula("xm:f", text));
        }
        else if (type is 1 or 4 or 5)
            x.Later(markup => markup.TextElement("xm:f", Markup.Number(value)));
    });

    /// <summary>The colors of a bar or a scale, whose names come from what the record before them says.</summary>
    static readonly Shape NewColor = new("", Brt.Color14, 0, x =>
    {
        x.Header();
        var color = x.Bytes(8);
        StylesPart.Color(x.Markup, "x14:" + (x.Context.Colors is { Count: > 0 } names ? names.Dequeue() : "color"), color);
    });

    static Shape NewColorOf(string name) => new("x14:" + name, Brt.Color14, 0, x =>
    {
        x.Header();
        Exchange.PutColor(x.Records, x.Element, x.Context.Styles);
    })
    { Written = true };

    static readonly Shape NewScale = new("x14:colorScale", Brt.BeginColorScale14, Brt.EndColorScale14, x => x.Context.Colors = null, NewPoint(false), NewColorOf("color"), NewColor);

    const string BarFlags = "border !gradient ^negativeBarColorSameAsPositive ^!negativeBarBorderColorSameAsPositive -12";

    /// <summary>The colors a bar has by its flags: only these are in the file, in this order. A rule that adds to one of Excel 2007 leaves its own color to that.</summary>
    static IEnumerable<string> BarColors(ulong flags, bool fill, bool axis)
    {
        if (fill)
            yield return "fillColor";
        if ((flags & 1) != 0)
            yield return "borderColor";
        if ((flags & 4) != 0)
            yield return "negativeFillColor";
        if ((flags & 1) != 0 && (flags & 8) != 0)
            yield return "negativeBorderColor";
        if (axis)
            yield return "axisColor";
    }

    static readonly Shape NewBar = new("x14:dataBar", Brt.BeginDatabar14, Brt.EndDatabar14, x =>
    {
        x.Header();
        x.U8("minLength", 10);
        x.U8("maxLength", 90);
        if (x.Writes)
            x.Records.U8(x.Truth("showValue", true) && !((string?)x.Element.Parent?.Attribute("id") is { } id && x.Context.Bare.Contains(id)) ? 1 : 0);
        else
            x.Flags(1, "!showValue -7");
        if (x.Writes)
        {
            x.Flags(1, "direction/8=context|leftToRight|rightToLeft");
            x.Flags(1, "axisPosition/8=automatic|middle|none");
            x.Flags(2, BarFlags);
            return;
        }
        // Excel writes the attributes in another order than the record has them.
        var (direction, axis) = (x.U8(null), x.U8(null));
        var flags = x.Flags(2, "border !gradient -14");
        x.Markup.Attr("direction", direction switch { 1 => "leftToRight", 2 => "rightToLeft", _ => null }).Flag("negativeBarColorSameAsPositive", (flags & 4) == 0)
            .Flag("negativeBarBorderColorSameAsPositive", (flags & 8) == 0, true).Attr("axisPosition", axis switch { 1 => "middle", 2 => "none", _ => null });
        x.Context.Colors = new Queue<string>(BarColors(flags, x.Context.Own, axis != 2));
    }, NewPoint(false), NewColorOf("fillColor"), NewColorOf("borderColor"), NewColorOf("negativeFillColor"), NewColorOf("negativeBorderColor"), NewColorOf("axisColor"), NewColor)
    {
        Complete = bar =>
        {
            var copy = new XElement(bar);
            var colors = copy.Elements().Where(e => e.Name.LocalName.EndsWith("Color", StringComparison.Ordinal)).ToList();
            colors.ForEach(c => c.Remove());
            foreach (var name in BarColors(Exchange.Gather(bar, BarFlags), bar.Parent?.Attribute("priority") is { Value: not "-1" }, (string?)bar.Attribute("axisPosition") != "none"))
                copy.Add(colors.Find(c => c.Name.LocalName == name) ?? new XElement(bar.Name.Namespace + name, new XAttribute("auto", "1")));
            return copy;
        },
    };

    static readonly Shape Icon = new("x14:cfIcon", Brt.CFIcon, 0, x =>
    {
        x.Header();
        if (x.Writes)
        {
            var set = Array.IndexOf(RuleNames.IconSets, x.Attribute("iconSet"));
            x.Records.I32(set);
            if (set < 0)
                x.Records.I32(-1);
            else
                x.I32("iconId");
            return;
        }
        var (read, index) = (x.I32(null), x.I32(null));
        x.Markup.Attr("iconSet", read >= 0 && read < RuleNames.IconSets.Length ? RuleNames.IconSets[read] : "NoIcons").Attr("iconId", Math.Max(0, index));
    });

    static readonly Shape NewIcons = new("x14:iconSet", Brt.BeginIconSet14, Brt.EndIconSet14, x =>
    {
        x.Header();
        x.Flags(4, "iconSet/32,3" + RuleNames.IconValues);
        if (x.Writes)
        {
            x.Put(2, IconFlags(x, "custom ^!showValue reverse", "cfvo"));
            return;
        }
        var flags = x.U16(null);
        x.Markup.Flag("showValue", (flags & 2) == 0, true).Flag("reverse", (flags & 4) != 0).Flag("custom", (flags & 1) != 0);
    }, NewPoint(true), Icon);

    /// <summary>The format of a rule, which stands in the rule itself, as a list of one.</summary>
    static readonly Shape NewFormat = new("x14:dxf", Brt.BeginDXFs, Brt.EndDXFs, x =>
    {
        x.Header();
        if (x.Writes)
            x.Records.I32(1);
        else
            x.I32(null);
    }, new Shape("", Brt.DXF, 0, x =>
    {
        x.Header();
        var data = new Fields(x.Bytes(x.Left));
        StylesPart.DxfContent(x.Markup, ref data);
    }))
    {
        Inside = x =>
        {
            x.Records.Begin(Brt.DXF).I32(0);
            StyleRecords.Properties(x.Records, x.Element, x.Context);
            x.Records.End();
        },
    };

    static readonly Shape NewRule = new("x14:cfRule", Brt.BeginCFRule14, Brt.EndCFRule14, x =>
    {
        if (x.Writes)
        {
            var (kind, template, parameter, flags) = Kind(x);
            var formulas = new List<(string, TokenPlace)>();
            if (Calculates(kind, template))
            {
                foreach (var formula in Exchange.Children(x.Element).Where(e => e.Name.LocalName == "f").Take(3))
                    formulas.Add((XString.Decode(formula.Value), Place(template)));
            }
            var at = x.Records.Count;
            x.PutHeader(formulas: formulas, origin: x.Context.Origin);
            // One that adds to a rule of Excel 2007 has that rule's place among the others.
            var added = x.Attribute("priority") is null or "-1";
            x.Records.I32(kind).I32(added ? 0 : template).I32(added || x.Child("dxf") != null ? 0 : -1);
            x.I32("priority", -1);
            x.Records.I32(parameter).Zeros(8).U16(flags);
            // How long the formulas of the header are.
            at += 8;
            for (var i = 0; i < 3; i++)
            {
                var size = 0;
                if (i < formulas.Count)
                {
                    var (tokens, extra) = (x.Records.Get32(at + 4), x.Records.Get32(at + 8));
                    size = tokens;
                    at += 12 + tokens + extra;
                }
                x.Records.I32(size);
            }
            x.Records.I32(0).Bytes(Identity(x.Attribute("id"))).I32(1);
            return;
        }
        var header = x.ReadHeader();
        var (kind1, template1) = (x.I32(null), x.I32(null));
        x.Skip(4);
        var priority = x.I32(null);
        var parameter1 = x.I32(null);
        x.Skip(8);
        var bits = x.U16(null);
        x.Skip(16);
        var id = new Guid(x.Bytes(16));
        var named = x.I32(null) != 0;
        x.Context.Own = priority != -1;
        RuleNames.Rule(x.Markup, kind1, template1, parameter1, bits, null, priority == -1 ? null : m => m.Attr("priority", priority));
        if (named)
            x.Markup.Attr("id", id.ToString("B").ToUpperInvariant());
        foreach (var formula in header.Formulas)
        {
            var text = Text(x, formula, Place(template1));
            x.Later(markup => markup.Formula("xm:f", text));
        }
    }, NewScale, NewBar, NewIcons, NewFormat);

    static readonly Shape NewFormatting = new("x14:conditionalFormatting", Brt.BeginConditionalFormatting14, Brt.EndConditionalFormatting14, x =>
    {
        if (x.Writes)
            x.PutHeader(areas: Areas(x));
        else
        {
            x.Markup.Attr("xmlns:xm", Exchange.Namespace("xm"));
            var header = x.ReadHeader();
            (x.Context.Areas, x.Context.Origin) = (header.Areas, header.First);
        }
        x.Count("cfRule", null);
        x.Bool32("pivot");
    }, NewRule)
    { Last = Cells };

    public static readonly Shape NewFormattings = new Shape("x14:conditionalFormattings", Brt.BeginConditionalFormattings, Brt.EndConditionalFormattings, null, NewFormatting).Of(V14, "{78C0D931-6437-407d-A8EE-F0AAD7539E65}");

    static readonly Shape NewValidation = new("x14:dataValidation", Brt.DVal14, 0, x =>
    {
        if (x.Writes)
        {
            var areas = Areas(x);
            var formulas = new List<(string, TokenPlace)>();
            ulong flags = Bits(x);
            for (var i = 1; i <= 2; i++)
            {
                if (Compared(x, i) is not { } formula)
                    continue;
                formulas.Add((formula, Place(x, i)));
                flags |= 1u << 23 + i;
            }
            x.PutHeader(areas: areas, formulas: formulas, origin: x.Context.Origin);
            x.Put(4, flags);
            foreach (var message in Messages)
                x.NullableText(message);
            return;
        }
        var header = x.ReadHeader();
        x.Context.Origin = header.First;
        var bits = x.U32(null);
        ReadValidation(x, bits);
        foreach (var message in Messages)
            x.NullableText(message);
        var next = 0;
        for (var i = 1; i <= 2; i++)
        {
            if ((bits & 1u << 23 + i) == 0 || next >= header.Formulas.Count)
                continue;
            var (name, text) = ("x14:formula" + (i == 1 ? "1" : "2"), Text(x, header.Formulas[next++], TokenPlace.Validation));
            x.Later(markup => markup.Start(name).Formula("xm:f", text).End());
        }
        if (header.Areas is { } cells)
            x.Later(markup => markup.TextElement("xm:sqref", cells));
    })
    { Marked = 0x1000 };

    public static readonly Shape NewValidations = new Shape("x14:dataValidations", Brt.BeginDVals14, Brt.EndDVals14, x =>
    {
        x.Header();
        Prompts(x, "dataValidation");
        if (!x.Writes)
            x.Markup.Attr("xmlns:xm", Exchange.Namespace("xm"));
    }, NewValidation).Of(V14, "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}");

    // ----------------------------------------------------------------------------------------------------------------
    // Sparklines

    static readonly Shape Sparkline = new("x14:sparkline", Brt.Sparkline, 0, x =>
    {
        if (x.Writes)
        {
            // Its references are written as those of a name are: from the first cell of the sheet on.
            x.PutHeader(areas: Areas(x), formulas: x.Child("f")?.Value is { Length: > 0 } source ? [(XString.Decode(source), TokenPlace.Name)] : null);
            return;
        }
        var header = x.ReadHeader();
        x.Context.Origin = default;
        if (header.Formulas.Count > 0)
        {
            var text = Text(x, header.Formulas[0], TokenPlace.Name);
            x.Later(markup => markup.Formula("xm:f", text));
        }
        if (header.Areas is { } cell)
            x.Later(markup => markup.TextElement("xm:sqref", cell));
    });

    static readonly string[] SparklineColors = ["colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst", "colorLast", "colorHigh", "colorLow"];

    static readonly Shape SparklineGroup = new("x14:sparklineGroup", Brt.BeginSparklineGroup, Brt.EndSparklineGroup, x =>
    {
        if (x.Writes)
        {
            var dates = x.Child("f")?.Value;
            x.PutHeader(formulas: string.IsNullOrWhiteSpace(dates) ? null : [(XString.Decode(dates), TokenPlace.Name)]);
            var (least, most) = (x.Attribute("minAxisType") ?? "individual", x.Attribute("maxAxisType") ?? "individual");
            x.Put(2, Exchange.Gather(x.Element, "dateAxis displayEmptyCellsAs/2=zero|gap|span markers high low first last negative displayXAxis displayHidden -4 rightToLeft")
                | (most == "individual" ? 0x800u : 0) | (least == "individual" ? 0x1000u : 0) | (most == "group" ? 0x2000u : 0) | (least == "group" ? 0x4000u : 0));
            foreach (var name in SparklineColors)
                Exchange.PutColor(x.Records, x.Child(name), null, Exchange.Automatic);
            x.F64("manualMax");
            x.F64("manualMin");
            x.F64("lineWeight", 0.75);
            x.Flags(4, "type/32=line|column|stacked");
            return;
        }
        var header = x.ReadHeader();
        x.Context.Origin = default;
        var flags = x.U16(null);
        var colors = new byte[SparklineColors.Length][];
        for (var i = 0; i < colors.Length; i++)
            colors[i] = x.Bytes(8).ToArray();
        var custom = (Most: (flags & 0x2800) == 0, Least: (flags & 0x5000) == 0);
        var (largest, smallest) = (x.F64(null), x.F64(null));
        if (custom.Most)
            x.Markup.Attr("manualMax", largest);
        if (custom.Least)
            x.Markup.Attr("manualMin", smallest);
        x.F64("lineWeight", 0.75);
        x.Flags(4, "type/32=line|column|stacked");
        x.Markup.Flag("dateAxis", (flags & 1) != 0).Attr("displayEmptyCellsAs", (flags >> 1 & 3) switch { 1 => "gap", 2 => "span", _ => null }).Flag("markers", (flags & 8) != 0)
            .Flag("high", (flags & 0x10) != 0).Flag("low", (flags & 0x20) != 0).Flag("first", (flags & 0x40) != 0).Flag("last", (flags & 0x80) != 0).Flag("negative", (flags & 0x100) != 0)
            .Flag("displayXAxis", (flags & 0x200) != 0).Flag("displayHidden", (flags & 0x400) != 0)
            .Attr("minAxisType", custom.Least ? "custom" : (flags & 0x4000) != 0 ? "group" : null).Attr("maxAxisType", custom.Most ? "custom" : (flags & 0x2000) != 0 ? "group" : null)
            .Flag("rightToLeft", (flags & 0x8000) != 0);
        for (var i = 0; i < colors.Length; i++)
        {
            var (name, color) = ("x14:" + SparklineColors[i], colors[i]);
            // Without a color of its own an element has the bytes of none.
            if (color[0] >> 1 != 0 || color[1] != 64)
                x.Later(markup => StylesPart.Color(markup, name, color));
        }
        if (header.Formulas.Count > 0)
        {
            var text = Text(x, header.Formulas[0], TokenPlace.Name);
            x.Later(markup => markup.Formula("xm:f", text));
        }
    }, new Shape("x14:sparklines", Brt.BeginSparklines, Brt.EndSparklines, null, Sparkline))
    { Marked = 0x1002, Mark = "xr2:uid" };

    public static readonly Shape Sparklines = new Shape("x14:sparklineGroups", Brt.BeginSparklineGroups, Brt.EndSparklineGroups, x =>
    {
        if (!x.Writes)
            x.Markup.Attr("xmlns:xm", Exchange.Namespace("xm"));
    }, SparklineGroup).Of(V14, "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}");
}
