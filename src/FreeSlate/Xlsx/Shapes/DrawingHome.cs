using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>What drawings stand in, a workbook or a slide of a presentation: whose theme gives their colors, and whose parts hold their pictures.</summary>
interface IDrawingHome
{
    /// <summary>The colors of the theme.</summary>
    ColorContext DrawingColors { get; }

    /// <summary>The color a color is seen as, alpha first; null for one that is none of its own.</summary>
    uint? Seen(StyleColor color);

    /// <summary>The bytes of a picture a part names by a relationship; null where there is none.</summary>
    byte[]? PictureOf(string part, string relationship);

    /// <summary>Adds a picture for a part to name; gives the relationship. Called within a change.</summary>
    string AddPicture(string part, byte[] picture);
}
