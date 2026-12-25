namespace FreeSlate.Html;

/// <summary>
/// Where the bits of patterns lie that keep to the paper or to the pixels of the screen, and how large they are, in the
/// pixels of what is drawn. Excel lays patterns so: they do not become larger or smaller with the sheet and do not turn with a
/// shape (measured: tests/corpus/xlsx/print/c-chartpatterns, on paper at 47 to 130 %, in a window at 75 to 200 %).
/// </summary>
internal readonly record struct PatternGrid(double X, double Y, double Across, double Down)
{
    /// <summary>From the bits to the pixels.</summary>
    public Matrix Matrix => new(Across, 0, 0, Down, X, Y);

    /// <summary>The same bits as seen from another place.</summary>
    public PatternGrid From(double x, double y) => this with { X = X - x, Y = Y - y };
}
