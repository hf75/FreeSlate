namespace FreeSlate;

/// <summary>Shaped advances and script alignment points. Alignment points
/// are measured from the top in horizontal writing and the right edge in
/// upright vertical writing, in the same units as the reference area.</summary>
public readonly record struct PdfStructureGlyphMetrics(double HorizontalAdvance,double VerticalAdvance,
    double HorizontalAlignment,double VerticalAlignment,bool FullWidth=false,bool VerticalAlternate=false);

public readonly record struct PdfStructureGlyphPlacement(int Angle,bool UseVerticalForm,double Advance,
    PdfViewBox Bounds);

public sealed partial class PdfStructureStyle
{
    /// <summary>Position a glyph on its script's alignment baseline,
    /// taking both the selected orientation and progression into account.
    /// Baseline is the distance from the logical before edge.</summary>
    public PdfStructureGlyphPlacement Glyph(PdfViewBox area,PdfStructureGlyphMetrics glyph,
        double baseline,double start=0)
    {
        if (glyph.HorizontalAdvance<0 || glyph.VerticalAdvance<0 ||
            !double.IsFinite(glyph.HorizontalAdvance+glyph.VerticalAdvance+
            glyph.HorizontalAlignment+glyph.VerticalAlignment))
            throw new ArgumentOutOfRangeException(nameof(glyph));
        var mode=WritingMode;
        var (angle,vertical)=GlyphOrientation(glyph.FullWidth,glyph.VerticalAlternate);
        int turn=(angle+360)%360;
        bool sideways=!mode.Vertical || turn is 90 or 270;
        double inline=sideways ? glyph.HorizontalAdvance : glyph.VerticalAdvance;
        double block=sideways ? glyph.VerticalAdvance : glyph.HorizontalAdvance;
        double alignment=sideways ? glyph.HorizontalAlignment : glyph.VerticalAlignment;
        string origin=!mode.Vertical ? "Top" : turn is 180 or 270 ? "Left" : "Right";
        if (mode.Before!=origin) alignment=block-alignment;
        return new(angle,vertical,inline,mode.Rectangle(area,start,baseline-alignment,inline,block));
    }
}
