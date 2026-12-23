using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>The unit an axis counts its numbers in.</summary>
public sealed partial class ChartAxis
{
    static readonly (string Name, double Size)[] Units =
    [
        ("hundreds", 1e2), ("thousands", 1e3), ("tenThousands", 1e4), ("hundredThousands", 1e5), ("millions", 1e6), ("tenMillions", 1e7), ("hundredMillions", 1e8), ("billions", 1e9), ("trillions", 1e12), ("percentage", 0.01),
    ];

    static double? SizeOf(string? unit) => Array.FindIndex(Units, u => u.Name == unit) is >= 0 and var at ? Units[at].Size : null;

    XElement? UnitElement => Element.Element(Element.Name.Namespace + (Extended ? "units" : "dispUnits"));

    /// <summary>
    /// What the numbers at the axis are counted in: 1000 shows 5000 as 5. Null for the numbers themselves. The newer kinds of
    /// charts know hundreds, thousands and so on to billions, trillions, and hundredths for percentages.
    /// </summary>
    public double? DisplayUnit
    {
        get => UnitElement is not { } unit ? null : Extended ? SizeOf((string?)unit.Attribute("unit")) : SizeOf(Val(unit, "builtInUnit")) ?? Number(unit, "custUnit");
        set
        {
            if (Extended ? Values == null : Element.Name.LocalName != "valAx")
                throw new InvalidOperationException("Only an axis of values counts in units.");
            if (value is { } size && !(size > 0 && double.IsFinite(size)))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A unit is a number above 0.");
            var known = Array.FindIndex(Units, u => u.Size == value);
            if (Extended && value != null && known < 0)
                throw new InvalidOperationException("The newer kinds of charts count in hundreds, thousands, ten thousands and so on alone.");
            chart.Change(() =>
            {
                if (value is not { } wanted)
                {
                    UnitElement?.Remove();
                    return;
                }
                if (Extended)
                {
                    var made = UnitElement == null;
                    ExtendedXml.Set(Element, "units", "unit", Units[known].Name, ExtendedXml.Axis);
                    if (made)
                        UnitElement!.Add(new XElement(ExtendedXml.Cx + "unitsLabel"));
                    return;
                }
                var had = UnitElement;
                var unit = known >= 0 && Units[known].Name != "percentage" ? new XElement(C + "builtInUnit", new XAttribute("val", Units[known].Name)) : new XElement(C + "custUnit", new XAttribute("val", wanted.ToString("R", CultureInfo.InvariantCulture)));
                if (had != null)
                    had.Elements().First(e => e.Name.LocalName is "builtInUnit" or "custUnit").ReplaceWith(unit);
                else
                    Put(Element, new XElement(C + "dispUnits", unit, ChartMarkup.Parse(ChartMarkup.UnitLabel(Upright))), Axis);
            });
        }
    }

    /// <summary>Whether the unit is written beside the axis.</summary>
    public bool DisplayUnitLabel
    {
        get => UnitElement?.Element(Element.Name.Namespace + (Extended ? "unitsLabel" : "dispUnitsLbl")) != null;
        set
        {
            if (UnitElement is not { } unit)
                throw new InvalidOperationException("The axis counts in no units.");
            if (value == DisplayUnitLabel)
                return;
            chart.Change(() =>
            {
                if (!value)
                    unit.Elements().Where(e => e.Name.LocalName is "unitsLabel" or "dispUnitsLbl").Remove();
                else if (Extended)
                    unit.AddFirst(new XElement(ExtendedXml.Cx + "unitsLabel"));
                else
                    unit.Elements().First(e => e.Name.LocalName is "builtInUnit" or "custUnit").AddAfterSelf(ChartMarkup.Parse(ChartMarkup.UnitLabel(Upright)));
            });
        }
    }
}
