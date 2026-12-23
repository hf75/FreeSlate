namespace FreeSlate.Vba.Dialogs;

/// <summary>What a dialog, a frame or a page has as a holder of controls: its scroll bars, its zoom, and which control in it is the active one.</summary>
sealed class FormView(FormControl owner)
{
    internal int ScrollBars, KeepScrollBarsVisible = 3, VerticalScrollBarSide, Cycle, Zoom = 100, DrawBuffer = 32000;
    internal int TransitionEffect, TransitionPeriod;

    /// <summary>The size of what can be scrolled, and the place that stands at the left top, in hundredths of a millimeter.</summary>
    internal int ScrollWidth, ScrollHeight, ScrollLeft, ScrollTop;

    // Those of the designer, which has nothing to do with a dialog that runs.
    internal int DesignMode = -2, ShowToolbox = -2, ShowGridDots = -2, SnapToGrid = -2;
    internal double GridX = 6, GridY = 6;

    internal void Begin(FormControl.Designed from)
    {
        (ScrollBars, KeepScrollBarsVisible, VerticalScrollBarSide) = (from.Number("ScrollBars"), from.Number("KeepScrollBarsVisible", 3), from.Number("VerticalScrollBarSide"));
        (Cycle, Zoom, DrawBuffer) = (from.Number("Cycle"), from.Number("Zoom", 100), from.Number("DrawBuffer", 32000));
        (TransitionEffect, TransitionPeriod) = (from.Number("TransitionEffect"), from.Number("TransitionPeriod"));
        (ScrollWidth, ScrollHeight) = (FormControl.Measure(from.Points("ScrollWidth")), FormControl.Measure(from.Points("ScrollHeight")));
        (ScrollLeft, ScrollTop) = (FormControl.Measure(from.Points("ScrollLeft")), FormControl.Measure(from.Points("ScrollTop")));
    }

    /// <summary>Another zoom: the event tells the number, which the program may change (measured: it comes for the same number too).</summary>
    internal async ValueTask ZoomAsync(int value)
    {
        if (value < 10 || value > 400)
            throw FormErrors.Refused();
        Zoom = value;
        var arguments = new[] { VbaValue.Integer((short)value) };
        await owner.RaiseAsync("Zoom", arguments);
        Zoom = Math.Clamp(owner.Region.ToLong(arguments[^1]), 10, 400);
        owner.Show();
    }

    /// <summary>The method Scroll: a line, a page, to the beginning or the end, across and down.</summary>
    internal ValueTask ScrollAsync(int actionX, int actionY)
    {
        if (actionX is < 0 or > 6 || actionY is < 0 or > 6)
            throw VbaErrors.Invalid();
        var (width, height) = Inside;
        return ScrollAsync(Gone(actionX, ScrollLeft, width, ScrollWidth), Gone(actionY, ScrollTop, height, ScrollHeight), actionX, actionY, true);
    }

    /// <summary>Where a step leads: a line is 4 points (measured), a page the size of what is seen.</summary>
    static int Gone(int action, int at, int seen, int all) => action switch
    {
        1 => at - FormControl.Measure(4),
        2 => at + FormControl.Measure(4),
        3 => at - seen,
        4 => at + seen,
        5 => 0,
        6 => all,
        _ => at,
    };

    /// <summary>Its controls are others or stand otherwise.</summary>
    internal void Arranged() => owner.Show();

    /// <summary>The size of the inside in hundredths of a millimeter: without the border and without scroll bars that are shown (see FormSizes).</summary>
    internal (int Width, int Height) Inside => FormSizes.InsideMeasure(owner);

    /// <summary>
    /// Scrolls to a place, as far as there is something to scroll: the Scroll event tells what was asked for and lets the program change how far it goes
    /// (measured: a program that sets ScrollTop raises it with action 8, that of a property).
    /// </summary>
    /// <param name="isAsked">Whether it is the method Scroll: that tells both directions as they were asked for, though one leads nowhere (measured).</param>
    internal async ValueTask ScrollAsync(int left, int top, int actionX, int actionY, bool isAsked = false)
    {
        var (width, height) = Inside;
        var (askedX, askedY) = (FormControl.Points(left - ScrollLeft), FormControl.Points(top - ScrollTop));
        left = Math.Clamp(left, 0, Math.Max(0, ScrollWidth - width));
        top = Math.Clamp(top, 0, Math.Max(0, ScrollHeight - height));
        var (dx, dy) = (FormControl.Points(left - ScrollLeft), FormControl.Points(top - ScrollTop));
        if (dx == 0 && dy == 0)
            return;
        var (goesX, goesY) = (new ReturnValue(ReturnValue.OfSingle, FormControl.Single(dx)), new ReturnValue(ReturnValue.OfSingle, FormControl.Single(dy)));
        if (isAsked)
            await owner.RaiseAsync("Scroll", actionX, actionY, FormControl.Single(askedX), FormControl.Single(askedY), goesX, goesY);
        else
            await owner.RaiseAsync("Scroll", dx == 0 ? 0 : actionX, dy == 0 ? 0 : actionY, FormControl.Single(dx), FormControl.Single(dy), goesX, goesY);
        ScrollLeft += FormControl.Measure(goesX.Value.Number);
        ScrollTop += FormControl.Measure(goesY.Value.Number);
        owner.Show();
    }
}
