using System.Globalization;
using FreeSlate.Xlsx;

namespace FreeSlate;

/// <summary>When a workbook is calculated.</summary>
public enum CalculationMode
{
    /// <summary>After every change.</summary>
    Automatic,

    /// <summary>After every change, but data tables (what-if analysis) only when asked to: with <see cref="Workbook.Calculate"/>.</summary>
    AutomaticExceptTables,

    /// <summary>Only when asked to.</summary>
    Manual,
}

public sealed partial class Workbook
{
    /// <summary>The version of the calculation in the Excel that the engine's results are held against, as files name it (calcId).</summary>
    const int EngineVersion = 191029;

    /// <summary>
    /// When the workbook is to be calculated. The engine calculates only when told to: a program that works as Excel
    /// does calls <see cref="Recalculate"/> after every change, but for a workbook of <see cref="CalculationMode.Manual"/>,
    /// whose user asks for it. Excel takes the mode of the first workbook it opens for all.
    /// </summary>
    public CalculationMode CalculationMode
    {
        get => CalculationSetting("calcMode") switch
        {
            "manual" => CalculationMode.Manual,
            "autoNoTable" => CalculationMode.AutomaticExceptTables,
            _ => CalculationMode.Automatic,
        };
        set => SetCalculationSetting("calcMode", value switch
        {
            CalculationMode.Automatic => null,
            CalculationMode.AutomaticExceptTables => "autoNoTable",
            CalculationMode.Manual => "manual",
            _ => throw new ArgumentOutOfRangeException(nameof(value)),
        }, calculated: true);
    }

    /// <summary>
    /// Whether Excel calculates what waits before it saves the workbook: that of one calculated by hand, the data tables of
    /// one calculated but for these. The engine saves what the cells hold: a program that saves as Excel does calls
    /// <see cref="Calculate"/> first where this is so and <see cref="NeedsCalculation"/> says that something waits.
    /// </summary>
    public bool CalculatesBeforeSaving
    {
        get => CalculationSetting("calcOnSave") is not ("0" or "false");
        set => SetCalculationSetting("calcOnSave", value ? null : "0", calculated: true);
    }

    /// <summary>
    /// Whether the file asks the program that opens it next to calculate everything anew (fullCalcOnLoad). Excel does so
    /// with every workbook that is not calculated by hand, whatever the file says, and never with one that is (measured).
    /// </summary>
    public bool CalculatesOnOpening
    {
        get => CalculationSetting("fullCalcOnLoad") is "1" or "true";
        set => SetCalculationSetting("fullCalcOnLoad", value ? "1" : null, calculated: true);
    }

    /// <summary>Whether every calculation is one of the whole workbook, also after a small change (Excel's ForceFullCalculation).</summary>
    public bool CalculatesEverything
    {
        get => CalculationSetting("forceFullCalc") is "1" or "true";
        set => SetCalculationSetting("forceFullCalc", value ? "1" : null, calculated: true);
    }

    /// <summary>
    /// The version of the calculation that gave the workbook its values, as the file names it: 191029 for today's Excel,
    /// whose results the engine gives, 0 where the file does not say. A workbook the engine calculated as a whole is saved
    /// with that number.
    /// </summary>
    public int CalculationVersion => int.TryParse(CalculationSetting("calcId"), NumberStyles.None, CultureInfo.InvariantCulture, out var version) ? version : 0;

    /// <summary>
    /// Whether formulas wait to be calculated. Before the first calculation: where the file says that its values are not
    /// finished, asks to be calculated or was calculated by an older Excel than 2019, or where a cell or a format
    /// changed since it was opened. After it: where something changed that a formula reads, as exactly as the workbook
    /// follows its changes, which it does from the first <see cref="Recalculate"/> on. A formula calculated every time
    /// (NOW, RAND) waits only once something else does, as in Excel; the data tables of a workbook calculated but for these
    /// wait from a change of something they read to the next <see cref="Calculate"/>.
    /// </summary>
    public bool NeedsCalculation
    {
        get
        {
            if (calculator is { HasCalculated: true })
                return calculator.Waits();
            return (Revision != 0 || FormulasChanged || CalculationVersion < EngineVersion || CalculatesOnOpening || CalculationSetting("calcCompleted") is "0" or "false") && Calculator.Waits();
        }
    }

    /// <summary>
    /// What a changed workbook's file says about its values: that they are not finished where formulas of a workbook
    /// calculated by hand wait (measured: Excel writes calcCompleted="0" then), and by which version they were calculated.
    /// The workbook itself stays as it is: saving is no change that ends what can be done again.
    /// </summary>
    List<(string Name, string? Value)> Calculated()
    {
        var said = new List<(string, string?)>();
        if (Revision == 0)
            return said;
        var waits = NeedsCalculation;
        var unfinished = CalculationMode == CalculationMode.Manual && waits;
        if (CalculationSetting("calcCompleted") is "0" or "false" != unfinished)
            said.Add(("calcCompleted", unfinished ? "0" : null));
        if (!waits && calculator is { HasCalculated: true, Kept: 0 } && CalculationVersion < EngineVersion)
            said.Add(("calcId", EngineVersion.ToString(CultureInfo.InvariantCulture)));
        return said;
    }
}
