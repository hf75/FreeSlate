using System.Xml.Linq;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>
/// The look of a shape in a SmartArt diagram. A change of it goes to the points the shape stands for, and the diagram is arranged anew. Excel lets macros change it on a protected sheet as well, unlike
/// the looks of all else there (measured: questions/vba/vbaexcel3/40-smartart).
/// </summary>
/// <param name="diagram">The diagram.</param>
/// <param name="id">The shape's id in it.</param>
sealed class DiagramShapePlace(SmartArtDiagram diagram, string id)
    : ShapePlace(diagram.Drawing.Home.Workbook, diagram.Parts.DataPart, () => Find(diagram, id), action => diagram.Change(d => Format(d, Find(diagram, id), action), true))
{
    static XElement Find(SmartArtDiagram diagram, string id) => diagram.Held.Shape(id) ?? throw new InvalidOperationException("The shape is there no longer.");

    static bool Format(Pptx.SmartArt.Diagram diagram, XElement shape, Action action)
    {
        diagram.Format(shape, _ => action());
        return true;
    }

    public override bool StaysSeen => true;
}

/// <summary>The look of a SmartArt diagram as a whole: the fill and the effects behind its shapes, and the line around them.</summary>
sealed class DiagramGround : FormatPlace
{
    readonly string part;

    public DiagramGround(SmartArtDiagram diagram) : this(diagram, new XElement?[1])
    {
    }

    /// <param name="diagram">The diagram.</param>
    /// <param name="changed">Holds the properties while they are changed.</param>
    DiagramGround(SmartArtDiagram diagram, XElement?[] changed) : base(diagram.Drawing.Home.Workbook, () => changed[0] ?? diagram.Held.Frame, () => changed[0] ?? throw new InvalidOperationException("Nothing is being changed."), action => diagram.Change(d =>
    {
        changed[0] = d.Frame;
        try
        {
            action();
            d.Frame = changed[0]!;
        }
        finally
        {
            changed[0] = null;
        }
        return true;
    }, true), Dml.ShapeOrder) => part = diagram.Parts.DataPart;

    public override string PicturePart => part;
}
