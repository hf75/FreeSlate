using FreeSlate.Html;

namespace FreeSlate.Drawing;

/// <summary>
/// What an effect list draws (catalog: effect.*), in CSS pixels and the same for every backend, each effect on what the one
/// before leaves, as PowerPoint makes them (measured with decks of effects in pairs): the drawing takes its inner shadow, its
/// edges are softened and it is blurred; the glow grows from what that leaves, and that with its glow casts the outer shadow.
/// The shadow lies at the back, over it the glow, over it the drawing itself where Source is set. Blurs are Gaussians of the
/// standard deviations given (see SvgEffects for the measured constants).
/// </summary>
public sealed record EffectModel
{
    /// <summary>The drawing's own blur (a:blur).</summary>
    public double? Blur { get; init; }

    /// <summary>The box the blurred drawing is cut to (a:blur that does not grow), or null.</summary>
    public (double X, double Y, double W, double H)? BlurWithin { get; init; }

    /// <summary>Soft edges (a:softEdge): the silhouette of the drawing shrunk round by Erode and blurred, by whose alpha it fades.</summary>
    public (double Erode, double Sigma)? SoftEdge { get; init; }

    /// <summary>A glow (a:glow): the silhouette, opaque wherever it is not clear, grown round by Dilate, blurred and colored.</summary>
    public (double Dilate, double Sigma, RgbColor Color)? Glow { get; init; }

    /// <summary>Whether the glow is drawn (not where the shadow alone is, which the glow casts too).</summary>
    public bool GlowDrawn { get; init; } = true;

    /// <summary>An outer shadow (a:outerShdw, a:prstShdw): the silhouette with its glow blurred, moved and colored.</summary>
    public (double Dx, double Dy, double Sigma, RgbColor Color)? Shadow { get; init; }

    /// <summary>An inner shadow (a:innerShdw): what lies outside the silhouette blurred, moved and colored, kept within it.</summary>
    public (double Dx, double Dy, double Sigma, RgbColor Color)? InnerShadow { get; init; }

    /// <summary>Whether the drawing itself is drawn (not for a copy that casts outer effects behind it).</summary>
    public bool Source { get; init; } = true;

    /// <summary>Whether a shadow is cast by more than the drawing as it is: its glow, its blur or its soft edges.</summary>
    public bool CastsMore => Blur != null || SoftEdge != null || Glow != null;
}

/// <summary>
/// A reflection (a:reflection): a copy of the drawing under Transform, where Blurred blurred by Sigma, faded along the line
/// from From to To, its alpha going from FromAlpha to ToAlpha and kept beyond the ends; Id numbers its definitions in HTML.
/// </summary>
public sealed record ReflectionModel(int Id, Matrix Transform, bool Blurred, double Sigma, (double X, double Y) From, (double X, double Y) To,
    double FromAlpha, double ToAlpha)
{
    /// <summary>What of the drawing is reflected where not all of it is, in its own pixels: letters down to the line they are mirrored at.</summary>
    public (double X, double Y, double W, double H)? Cut { get; init; }
}
