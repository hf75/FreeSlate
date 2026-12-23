namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// The pixels of places over the cells along one of the window's sides, as Excel reckons them for slicers: a place is a whole
/// number of EMU from where the cells begin, 9525 for a pixel at 100 percent, and its pixels are that times 96 * zoom / 914400
/// as a double. A box begins with the pixel its first side lies in and ends with the one its last side does. Where a side lies
/// between two pixels, the last digits of the double decide: at 60, 120 and 140 percent such a box begins a pixel earlier, at
/// 80, 130 and 160 percent it ends a pixel later. Measured with 15 boxes in pictures at 18 zooms from 50 to 400 percent.
/// </summary>
/// <param name="unit">How many of the window's pixels one at 100 percent is.</param>
/// <param name="origin">The pixel in which the cells of the pane begin.</param>
readonly struct ScreenPlaces(double unit, int origin)
{
    /// <summary>The EMU of a pixel at 100 percent.</summary>
    public const double Pixel = 9525;

    readonly double scale = 96 * unit / 914400;

    /// <summary>The place at so many of the window's pixels.</summary>
    public double Of(double pixels) => Math.Round((pixels - origin) / scale);

    /// <summary>The first pixel of what begins at a place.</summary>
    public int First(double place) => origin + (int)Math.Floor(place * scale);

    /// <summary>The pixel behind the last one of what ends at a place.</summary>
    public int End(double place) => origin + (int)Math.Ceiling(place * scale);

    // The room of a slicer's items is turned to pixels, those to a place, and that to pixels again: where the pixel's place is
    // rounded down it begins a pixel higher, where it is rounded up it ends a pixel lower (72 of 72 upper and 36 of 36 lower
    // sides found so at 18 zooms).

    /// <summary>The first pixel of a room for items that begins at a place.</summary>
    public int RoomFirst(double place) => First(Math.Round(Math.Floor(place * scale) / scale));

    /// <summary>The pixel behind the last one of a room for items that ends at a place.</summary>
    public int RoomEnd(double place) => End(Math.Round(Math.Ceiling(place * scale) / scale));
}
