namespace FreeSlate.Vba.Dialogs;

/// <summary>The number of a scroll bar or a spin button, with its bounds and steps.</summary>
sealed class FormBar(FormControl owner)
{
    internal int Value, Min, Max, SmallChange = 1, LargeChange = 1, Delay = 50, Orientation = -1;
    internal bool IsProportional = true;

    internal void Begin(FormControl.Designed from)
    {
        (Min, Max, Value) = (from.Number("Min"), from.Number("Max", 32767), from.Number("Value"));
        (SmallChange, LargeChange, Delay, Orientation) = (from.Number("SmallChange", 1), from.Number("LargeChange", 1), from.Number("Delay", 50), from.Number("Orientation", -1));
        IsProportional = from.Yes("ProportionalThumb", true);
    }

    /// <summary>Whether it goes from left to right: where nothing says so, when it is wider than high.</summary>
    internal bool IsHorizontal => Orientation == -1 ? owner.Width > owner.Height : Orientation == 1;

    /// <summary>A number between two bounds that may stand either way round: a bar with a Min above its Max runs backwards.</summary>
    internal int Within(long value) => (int)Math.Clamp(value, Math.Min(Min, Max), Math.Max(Min, Max));

    /// <summary>A program gives it a number; error 380 for one that is out of its bounds.</summary>
    internal ValueTask SetAsync(int value) => Within(value) == value ? GoAsync(value) : throw FormErrors.Refused();

    internal async ValueTask GoAsync(int value)
    {
        if (value == Value)
            return;
        Value = value;
        owner.Changed();
        await owner.RaiseAsync("Change");
    }

    /// <summary>A bound changed: a number beyond it becomes the bound, which raises Change (measured).</summary>
    internal async ValueTask BoundAsync(int min, int max)
    {
        (Min, Max) = (min, max);
        owner.Show();
        await GoAsync(Within(Value));
    }

    /// <summary>One step up or down of a spin button: Change where the number changes, SpinUp or SpinDown in any case (measured).</summary>
    internal async ValueTask SpinAsync(bool up)
    {
        await GoAsync(Within((long)Value + (up == Max >= Min ? SmallChange : -(long)SmallChange)));
        await owner.RaiseAsync(up ? "SpinUp" : "SpinDown");
    }

    /// <summary>A step of a scroll bar towards its end or its beginning.</summary>
    internal ValueTask StepAsync(bool towardsEnd, bool page)
    {
        var step = (long)(page ? LargeChange : SmallChange);
        return GoAsync(Within(Value + (towardsEnd == Max >= Min ? step : -step)));
    }
}
