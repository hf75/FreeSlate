using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

sealed partial class Dialog
{
    internal bool IsLayingOut { get; private set; }

    internal void CloseList()
    {
    }

    internal ValueTask OpenListAsync(FormControl control) => default;

    // ---------------------------------------------------------------- the window as programs size it

    internal double OuterWidth => FormControl.Points(Root.Width) + FrameWidth;

    internal double OuterHeight => FormControl.Points(Root.Height) + FrameHeight;

    /// <summary>The least width Windows gives a window with a title (measured: 102 points for any less).</summary>
    const double LeastWidth = 102;

    internal void MoveTo(double left, double top)
    {
        (Left, Top) = (left, top);
        Placed(false);
    }

    internal ValueTask SizeAsync(double width, double height)
    {
        width = Math.Max(width, LeastWidth);
        height = Math.Max(height, FrameHeight);
        return Root.PlaceAsync(0, 0, FormControl.Measure(width - FrameWidth), FormControl.Measure(height - FrameHeight));
    }

    internal async ValueTask MoveAsync(VbaArguments a)
    {
        MoveTo(a.Has(0) ? a.Region.ToDouble(a[0]) : Left, a.Has(1) ? a.Region.ToDouble(a[1]) : Top);
        if (a.Has(2) || a.Has(3))
            await SizeAsync(a.Has(2) ? a.Region.ToDouble(a[2]) : OuterWidth, a.Has(3) ? a.Region.ToDouble(a[3]) : OuterHeight);
    }

    /// <summary>The control that was in the dialog from the beginning under a name, which is a member of the dialog.</summary>
    internal FormControl? Named(string name) => designed.GetValueOrDefault(name);

    readonly Dictionary<string, FormControl> designed = new(StringComparer.OrdinalIgnoreCase);

    void Remember()
    {
        foreach (var control in Root.All)
        {
            control.IsDesigned = true;
            designed.TryAdd(control.Name, control);
        }
    }
}
