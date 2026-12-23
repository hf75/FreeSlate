using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// Tab strips and multipages.
sealed partial class FormPainter
{
    /// <summary>The ground of a button that stands for the page in front (measured).</summary>
    const uint Pushed = 0x808080;

    /// <summary>
    /// The tabs and what they stand on: a raised page, on its side with the tabs those as they lie, the one in front two pixels larger all around and open to the page; or buttons
    /// without a page, the one in front pressed in and dark; or nothing (Style).
    /// </summary>
    void Tabs(FormControl control)
    {
        var tabs = control.Tabs!;
        Rect(left, top, width, height, FormColors.Of(control.BackColor));
        if (tabs.Style == 0)
        {
            var page = FormSizes.ClientOf(control).Within(-2);
            Rect(At(page.X), Down(page.Y), Size(page.Width), Size(page.Height), FormColors.Face);
            Raised(At(page.X), Down(page.Y), Size(page.Width), Size(page.Height));
        }
        var (places, hasArrows) = FormTabsLayout.Of(control);
        var room = hasArrows && FormTabsLayout.ArrowsOf(control) is var (back, _) ? tabs.Orientation >= 2 ? (width, Size(back.Y)) : (Size(back.X), height) : (width, height);
        Clipped(left, top, room.Item1, room.Item2, () =>
        {
            foreach (var place in places)
            {
                if (place.Tab != tabs.Front || tabs.Style == 1)
                    Tab(control, place, false);
            }
            // The one in front lies over its neighbors.
            foreach (var place in places)
            {
                if (place.Tab == tabs.Front && tabs.Style == 0)
                    Tab(control, place, true);
            }
        });
        if (hasArrows)
            TabArrows(control);
        if (tabs.FrontPage is { } front)
            Paint(front);
    }

    void Tab(FormControl control, FormTabPlace place, bool isFront)
    {
        var tabs = control.Tabs!;
        var (font, tab) = (Font(control), place.Tab);
        var cell = isFront ? place.Cell.Within(-2) : place.Cell;
        var (x, y, wide, high) = (At(cell.X), Down(cell.Y), At(cell.Right) - At(cell.X), Down(cell.Bottom) - Down(cell.Y));
        var text = font.Width(tab.Caption);
        var isDown = tabs.Style == 1 && tab == tabs.Front;
        if (tabs.Style == 1)
        {
            Rect(x, y, wide, high, isDown ? Pushed : FormColors.Face);
            if (isDown)
                Pressed(x, y, wide, high);
            else
                Raised(x, y, wide, high);
        }
        else
            Tongue(x, y, wide, high, tabs.Orientation);
        // The text stands in the middle, that of the tab in front two pixels higher, on whatever side the tabs are (measured).
        var inner = (X: At(place.Cell.X), Y: Down(place.Cell.Y), Width: At(place.Cell.Right) - At(place.Cell.X), Height: Down(place.Cell.Bottom) - Down(place.Cell.Y));
        var (textX, textY) = (inner.X + (int)Math.Floor((inner.Width - text) / 2.0) - 1, inner.Y + (int)Math.Floor((inner.Height - font.Height) / 2.0));
        if (isDown)
            (textX, textY) = (textX + 1, textY + 1);
        if (isFront)
            textY -= Size(2);
        var color = FormColors.Of(control.ForeColor);
        var letter = LetterIn(tab.Caption, tab.Accelerator);
        Clipped(x + Size(2), y + Size(2), wide - 2 * Size(2), high - 2 * Size(2), () =>
        {
            if (tab.IsUsable && control.IsEnabled)
            {
                Text(control, tab.Caption, textX, textY, color);
                Underscore(control, tab.Caption, textX, textY, color, letter);
                return;
            }
            Text(control, tab.Caption, textX + 1, textY + 1, FormColors.White);
            Text(control, tab.Caption, textX, textY, FormColors.Shadow);
        });
        if (tab == tabs.Front && control.HasFocus)
            Dotted(x + Size(3), y + Size(3), wide - 2 * Size(3), high - 2 * Size(3) + (tabs.Style == 0 && tabs.Orientation == 0 ? Size(1) : 0));
    }

    /// <summary>
    /// A tab: light on its left and upper lines, dark on the right and lower ones, its two outer corners cut by a pixel, and open to the side of the page (0 the tab is above it,
    /// 1 below, 2 at the left, 3 at the right).
    /// </summary>
    void Tongue(int x, int y, int wide, int high, int side)
    {
        const uint white = FormColors.White, light = FormColors.Light, dark = FormColors.Dark, shadow = FormColors.Shadow;
        Rect(x + 2, y + 2, wide - 4, high - 4, FormColors.Face);
        // Up to the page the ground goes on, and the lines at the sides with it.
        var (hasLeft, hasTop, hasRight, hasBottom) = (side != 3, side != 1, side != 2, side != 0);
        switch (side)
        {
            case 0:
                Rect(x + 2, y + high - 2, wide - 4, 2, FormColors.Face);
                break;
            case 1:
                Rect(x + 2, y, wide - 4, 2, FormColors.Face);
                break;
            case 2:
                Rect(x + wide - 2, y + 2, 2, high - 4, FormColors.Face);
                break;
            default:
                Rect(x, y + 2, 2, high - 4, FormColors.Face);
                break;
        }
        var (upper, lower) = (hasTop ? 2 : 0, hasBottom ? 2 : 0);
        var (before, behind) = (hasLeft ? 2 : 0, hasRight ? 2 : 0);
        if (hasTop)
        {
            Rect(x + before, y, wide - before - behind, 1, white);
            Rect(x + before, y + 1, wide - before - behind, 1, light);
        }
        if (hasLeft)
        {
            Rect(x, y + upper, 1, high - upper - lower, white);
            Rect(x + 1, y + upper, 1, high - upper - lower, light);
        }
        if (hasRight)
        {
            Rect(x + wide - 1, y + upper, 1, high - upper - lower, dark);
            Rect(x + wide - 2, y + upper, 1, high - upper - lower, shadow);
        }
        if (hasBottom)
        {
            Rect(x + before, y + high - 1, wide - before - behind, 1, dark);
            Rect(x + before, y + high - 2, wide - before - behind, 1, shadow);
        }
        if (hasTop && hasLeft)
            Rect(x + 1, y + 1, 1, 1, white);
        if (hasTop && hasRight)
            Rect(x + wide - 2, y + 1, 1, 1, dark);
        if (hasBottom && hasLeft)
            Rect(x + 1, y + high - 2, 1, 1, dark);
        if (hasBottom && hasRight)
            Rect(x + wide - 2, y + high - 2, 1, 1, dark);
    }

    void TabArrows(FormControl control)
    {
        var tabs = control.Tabs!;
        var (back, on) = FormTabsLayout.ArrowsOf(control);
        var isBeside = tabs.Orientation >= 2;
        void One(FormArea area, bool isBack)
        {
            var (x, y, wide, high) = (At(area.X), Down(area.Y), Size(area.Width), Size(area.Height));
            ButtonOf(control, x, y, wide, high, false);
            Arrow(x, y, wide, high, isBeside ? isBack ? Direction.Up : Direction.Down : isBack ? Direction.Left : Direction.Right, FormColors.Black, !isBack || tabs.First > 0);
        }

        One(back, true);
        One(on, false);
    }
}
