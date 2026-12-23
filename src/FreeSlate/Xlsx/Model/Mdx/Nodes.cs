namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>A part of an expression in MDX.</summary>
abstract record Node(int Position);

sealed record NumberNode(ModelValue Value, int Position) : Node(Position);

sealed record TextNode(string Text, int Position) : Node(Position);

sealed record NullNode(int Position) : Node(Position);

/// <summary>What stands for something of the model, for one of its parts, or for a function without arguments: [Dates].[Year].&amp;[2023].Parent</summary>
sealed record PathNode(Segment[] Segments, int Position) : Node(Position);

/// <summary>A part of a path.</summary>
/// <param name="Text">The name, or the key of a member.</param>
/// <param name="Quoted">Whether it stood in brackets: then it is no word of the language.</param>
/// <param name="Key">Whether it is a member's key: &amp;[2023]; and <paramref name="Text"/> is null for the member of blank values, &amp; alone.</param>
readonly record struct Segment(string? Text, bool Quoted, bool Key, int Position);

/// <summary>{a, b}</summary>
sealed record SetNode(Node[] Items, int Position) : Node(Position);

/// <summary>(a, b), or (a), which is what stands in it.</summary>
sealed record TupleNode(Node[] Items, int Position) : Node(Position);

/// <summary>Function(a, , b); an argument left out is null.</summary>
sealed record CallNode(string Name, Node?[] Arguments, int Position) : Node(Position);

/// <summary>What stands behind another expression: x.Name, x.Item(2), x(2).</summary>
sealed record MemberNode(Node Of, string Name, Node?[]? Arguments, int Position) : Node(Position);

enum Operator
{
    Add,
    Subtract,
    Multiply,
    Divide,
    Power,
    Equal,
    Unequal,
    Less,
    LessOrEqual,
    Greater,
    GreaterOrEqual,
    Is,
    And,
    Or,
    Xor,
    Range,
}

sealed record BinaryNode(Operator Operator, Node Left, Node Right, int Position) : Node(Position);

sealed record NegateNode(Node Of, int Position) : Node(Position);

sealed record NotNode(Node Of, int Position) : Node(Position);

/// <summary>set AS [name]: the name stands for the set in all that is calculated within the same function.</summary>
sealed record NamedNode(Node Of, string Name, int Position) : Node(Position);

/// <summary>EXISTING set</summary>
sealed record ExistingNode(Node Of, int Position) : Node(Position);

/// <summary>CASE x WHEN … THEN … ELSE … END, or without x.</summary>
sealed record CaseNode(Node? Of, (Node When, Node Then)[] Cases, Node? Otherwise, int Position) : Node(Position);

/// <summary>What stands before SELECT: a member or a set that the query calls by a name.</summary>
sealed record Definition(bool Set, Segment[] Name, Node Formula, Dictionary<string, Node> Properties, int Position);

sealed record Axis(bool NonEmpty, Node Set, string[] Properties, Node? Having, int Number);

/// <summary>A query, or the part of one that stands in FROM (…).</summary>
/// <param name="Cube">What is asked: the name of a cube, or another query.</param>
sealed record Select(Definition[] Definitions, Axis[] Axes, string? Cube, Select? From, Node? Where, string[] CellProperties);
