using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Which parts of a formula were worked out in which order, for a user who looks at it step by step.
sealed partial class Evaluator
{
    /// <summary>A part of a formula with what it came to; and the cells it named, where their values are what it came to.</summary>
    internal readonly record struct Worked(Node Part, Value Value, Reference? Cells);

    /// <summary>
    /// The parts in the order they were worked out, while somebody asks for them; null in every other calculation. A
    /// part may stand there twice, first as the reference it is and then with the value taken from its cells.
    /// </summary>
    public List<Worked>? Trace;

    /// <summary>Notes what a part came to. What the formula of a name or the body of a LAMBDA does is theirs: the name and the call are one part of this formula.</summary>
    void Note(Node part, in Value value, Reference? cells = null)
    {
        if (lambdaDepth == 0 && nameDepth == 0)
            Trace!.Add(new Worked(part, value, cells));
    }

    Value Traced(Node node, State state, bool single)
    {
        var value = Part(node, state, single);
        Note(node, value);
        return value;
    }
}
