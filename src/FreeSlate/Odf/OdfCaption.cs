namespace FreeSlate.Odf;

/// <summary>
/// How the line of a caption (draw:caption), or of a note beside its cell, leaves the box: from the middle of a side, or as far along it as the file says, with a knee half way to its
/// tip. It leaves to the left or the right, where nothing else is said, upwards or downwards, or as is nearer to the tip (all measured with LibreOffice 26.8, 28 places in three ways).
/// </summary>
/// <param name="Level">Whether it leaves to a side; null for the nearer one.</param>
/// <param name="Share">As much of the side lies before the place it leaves from.</param>
/// <param name="Far">Or that far along the side in points, where the file says a length.</param>
/// <param name="Gap">How far from the box it begins, in points.</param>
/// <param name="Knee">Whether it has a knee.</param>
readonly record struct OdfCaption(bool? Level, double Share, double? Far, double Gap, bool Knee)
{
    /// <summary>What a caption's look says, asked for by the names of its properties without their prefix.</summary>
    public static OdfCaption Of(Func<string, string?> said)
    {
        var escape = said("caption-escape");
        return new(said("caption-escape-direction") switch { "vertical" => false, "auto" => null, _ => true }, Math.Clamp(OdfUnits.Percent(escape) ?? 0.5, 0, 1),
            escape?.Contains('%') == false ? OdfUnits.Points(escape) : null, OdfUnits.Points(said("caption-gap")) ?? 0, said("caption-type") is not ("angled-line" or "straight-line"));
    }

    /// <summary>The points of the line from a box to its tip, all in points.</summary>
    public (double X, double Y)[] Line(double left, double top, double width, double height, (double X, double Y) tip)
    {
        var (share, far, gap) = (Share, Far, Gap);
        double Along(double from, double size) => from + (far is { } length ? Math.Clamp(length, 0, size) : size * share);
        (double X, double Y) aside = (tip.X < left + width / 2 ? left - gap : left + width + gap, Along(top, height)), away = (Along(left, width), tip.Y < top + height / 2 ? top - gap : top + height + gap);
        double Off((double X, double Y) from) => (from.X - tip.X) * (from.X - tip.X) + (from.Y - tip.Y) * (from.Y - tip.Y);
        var level = Level ?? Off(aside) <= Off(away);
        var begins = level ? aside : away;
        return Knee ? [begins, level ? ((begins.X + tip.X) / 2, begins.Y) : (begins.X, (begins.Y + tip.Y) / 2), tip] : [begins, tip];
    }
}
