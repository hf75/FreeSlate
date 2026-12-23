namespace FreeSlate.Vba.Syntax;

/// <summary>
/// What the parser tells an editor of a module's lines beside the tree: places in the text, each the start of a token.
/// </summary>
sealed class LineMarks
{
    /// <summary>Words of the language that could be names elsewhere: Text in "Option Compare Text", String in "As String".</summary>
    public HashSet<int> Words { get; } = [];

    /// <summary>Names where they are declared.</summary>
    public HashSet<int> Declared { get; } = [];

    /// <summary>Labels and numbers of lines at the beginning of a line.</summary>
    public HashSet<int> Labels { get; } = [];

    /// <summary>The first argument of a call without parentheses: "Show (1), 2".</summary>
    public HashSet<int> Arguments { get; } = [];

    /// <summary>What the editor writes behind a token though nobody typed it: Then in "If a GoTo 10".</summary>
    public Dictionary<int, string> After { get; } = [];

    /// <summary>What it writes instead of a token: GoTo for "go to".</summary>
    public Dictionary<int, string> Instead { get; } = [];

    /// <summary>The sign between the two points of a line that is drawn: "a.Line (1, 2)-(3, 4)".</summary>
    public HashSet<int> Joins { get; } = [];

    /// <summary>What it leaves out.</summary>
    public HashSet<int> Dropped { get; } = [];
}
