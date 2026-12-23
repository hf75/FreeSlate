using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// What a sheet does as Lotus 1-2-3 did: two options Excel keeps for each sheet.
public sealed partial class Worksheet
{
    /// <summary>
    /// Whether the sheet's formulas are calculated by the rules of Lotus 1-2-3 (Excel's "Transition formula evaluation",
    /// TransitionExpEval). A text counts as 0 wherever a number is asked for, also "5" and the texts and logical values of
    /// the ranges SUM, MEDIAN or STDEVP are given; a number where a text is asked for is #VALUE!; the numbers 1 and 0 and
    /// the logical values are equal; MOD has the sign of its first number; a text VLOOKUP looks for is found as it is written,
    /// or not at all; ~ before a criterion of a database says "not". Which rules hold depends on the sheet the formula
    /// stands on, not on those it reads. Set, the sheet's formulas wait for the next calculation.
    /// </summary>
    public bool LotusEvaluation
    {
        get => lotus ??= Compatible("transitionEvaluation");
        set
        {
            if (value == LotusEvaluation)
                return;
            SetCompatible("transitionEvaluation", value);
            if (HasCells)
                Workbook.Calculator.Demand(this, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1));
        }
    }

    /// <summary>
    /// Whether formulas may be typed into the sheet as Lotus 1-2-3 had them (Excel's "Transition formula entry",
    /// TransitionFormEntry): +A1+B1 for =A1+B1, @SUM(A1..A3) for =SUM(A1:A3), A1=1#AND#B1=2 for AND(A1=1,B1=2), counted
    /// from 0 where Lotus counted so (@VLOOKUP("a",A1..B3,1) for VLOOKUP("a",A1:B3,2)), and names of ranges become the cells
    /// they stand for. Dates and times are texts then: 1/2/2020 stays what it is. It is asked by
    /// <see cref="Enter(int, int, string)"/> and its like.
    /// </summary>
    public bool LotusEntry
    {
        get => Compatible("transitionEntry");
        set
        {
            if (value != LotusEntry)
                SetCompatible("transitionEntry", value);
        }
    }

    // Asked for every formula calculated: kept until the sheet's markup changes.
    bool? lotus;

    /// <summary>The attributes of a sheet's properties in the order of the format.</summary>
    internal static readonly string[] SheetPropertyAttributes = ["syncHorizontal", "syncVertical", "syncRef", "transitionEvaluation", "transitionEntry", "published", "codeName", "filterMode", "enableFormatConditionsCalculation"];

    bool Compatible(string name) => SheetSections.Flag(SheetSections.Find(this, "sheetPr"), name, false);

    void SetCompatible(string name, bool on) => SheetSections.Change(this, "sheetPr", properties =>
    {
        properties.SetAttributeValue(name, on ? "1" : null);
        properties.ReplaceAttributes(properties.Attributes().ToList().OrderBy(a => a.IsNamespaceDeclaration ? -1 : Array.IndexOf(SheetPropertyAttributes, a.Name.LocalName) is var at and >= 0 ? at : SheetPropertyAttributes.Length));
    });
}
