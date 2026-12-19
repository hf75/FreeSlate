namespace FreeSlate;

/// <summary>A node in K order, including content references. Index and Depth start
/// at zero. ParentIndex is null for a top-level structure element.</summary>
public readonly record struct PdfStructurePosition(
    int Index, int? ParentIndex, int Depth, PdfStructureElement Element);

public sealed partial class PdfDocument
{
    /// <summary>Enumerate the complete structure in preorder, without following
    /// reverse, role-map or cross-reference edges.</summary>
    public IEnumerable<PdfStructurePosition> StructurePreorder()
    {
        foreach (var (position,leaving) in WalkStructure(ExportedStructure.Roots))
            if (!leaving) yield return position;
    }

    // One suspended cursor per open ancestor. The hierarchy may consist of
    // thousands of distinct indirect objects even with very shallow PDF syntax.
    internal static IEnumerable<(PdfStructurePosition Position,bool Leaving)> WalkStructure(
        IEnumerable<PdfStructureElement> roots, Func<PdfStructureElement,bool>? omit = null)
    {
        var path = new Stack<(PdfStructurePosition Position,int Child)>();
        int index = 0;
        foreach (var root in roots)
        {
            if (omit?.Invoke(root) == true) continue;
            path.Push((new(index++,null,0,root),-1));
            while (path.TryPop(out var branch))
            {
                var (position,child) = branch;
                if (child < 0)
                {
                    yield return (position,false);
                    child = 0;
                }
                var children = position.Element.Children;
                while (child < children.Count && omit?.Invoke(children[child]) == true) child++;
                if (child == children.Count)
                {
                    yield return (position,true);
                    continue;
                }
                path.Push((position,child+1));
                path.Push((new(index++,position.Index,position.Depth+1,children[child]),-1));
            }
        }
    }
}
