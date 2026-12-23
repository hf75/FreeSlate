namespace FreeSlate.Mashup.Syntax;

/// <summary>A piece of a formula's text: an expression, a name, a type. Positions count characters from the start of the text.</summary>
public abstract class MashupNode
{
    /// <summary>Where the piece begins in the text of its document.</summary>
    public int Start { get; internal set; }

    /// <summary>Where it ends: the position after its last character.</summary>
    public int End { get; internal set; }

    /// <summary>The pieces it is made of, in the order of the text.</summary>
    public virtual IEnumerable<MashupNode> Children => [];

    /// <summary>The piece itself and everything in it, outer pieces before inner ones.</summary>
    public IEnumerable<MashupNode> All
    {
        get
        {
            // A stack of our own: formulas a program wrote may be nested thousands of times.
            var open = new Stack<MashupNode>();
            open.Push(this);
            while (open.TryPop(out var node))
            {
                yield return node;
                foreach (var child in node.Children.Reverse())
                    open.Push(child);
            }
        }
    }
}

/// <summary>A name as the text writes it: a step, a field, a parameter; without the marks of a quoted one.</summary>
public sealed class NameNode : MashupNode
{
    internal NameNode(string name, bool quoted) => (Name, Quoted) = (name, quoted);

    public string Name { get; }

    /// <summary>Whether the text writes it in quotes: #"Changed Type".</summary>
    public bool Quoted { get; }

    public override string ToString() => Name;
}

/// <summary>A piece of a formula that has a value.</summary>
public abstract class MashupExpression : MashupNode;

/// <summary>A number, a text, a logical value or null as the text writes it.</summary>
public sealed class LiteralExpression : MashupExpression
{
    internal LiteralExpression(MValue value) => Value = value;

    public MValue Value { get; }
}

/// <summary>Text its writer entered as code that is none (#!"…"): it has no value but an error.</summary>
public sealed class VerbatimExpression : MashupExpression
{
    internal VerbatimExpression(string text) => Text = text;

    public string Text { get; }
}

/// <summary>A name of a value: a step, a parameter, a query, a function of the library, also #date and its like, #shared and #sections.</summary>
public sealed class NameExpression : MashupExpression
{
    internal NameExpression(string name, bool inclusive, bool quoted) => (Name, IsInclusive, Quoted) = (name, inclusive, quoted);

    public string Name { get; }

    /// <summary>Whether the name may mean the very step it stands in (@f), as functions that call themselves need.</summary>
    public bool IsInclusive { get; }

    /// <summary>Whether the text writes it in quotes: #"Changed Type".</summary>
    public bool Quoted { get; }
}

/// <summary>A member of a section by both names: Section1!Query1.</summary>
public sealed class SectionNameExpression : MashupExpression
{
    internal SectionNameExpression(NameNode section, NameNode member) => (Section, Member) = (section, member);

    public NameNode Section { get; }
    public NameNode Member { get; }

    public override IEnumerable<MashupNode> Children => [Section, Member];
}

/// <summary>A list: {1, 2, 5..9}.</summary>
public sealed class ListExpression : MashupExpression
{
    internal ListExpression(IReadOnlyList<ListItemNode> items) => Items = items;

    public IReadOnlyList<ListItemNode> Items { get; }

    public override IEnumerable<MashupNode> Children => Items;
}

/// <summary>An item of a list, or a run of items from one value to another.</summary>
public sealed class ListItemNode : MashupNode
{
    internal ListItemNode(MashupExpression value, MashupExpression? to) => (Value, To) = (value, to);

    public MashupExpression Value { get; }

    /// <summary>The last value of a run (5..9); null for a single item.</summary>
    public MashupExpression? To { get; }

    public override IEnumerable<MashupNode> Children => To == null ? [Value] : [Value, To];
}

/// <summary>A record: [Price = 5, Name = "Ink"].</summary>
public sealed class RecordExpression : MashupExpression
{
    internal RecordExpression(IReadOnlyList<NamedExpression> fields) => Fields = fields;

    public IReadOnlyList<NamedExpression> Fields { get; }

    public override IEnumerable<MashupNode> Children => Fields;
}

/// <summary>A name with its expression: a field of a record, a step of a let.</summary>
public sealed class NamedExpression : MashupNode
{
    internal NamedExpression(NameNode name, MashupExpression value) => (Name, Value) = (name, value);

    public NameNode Name { get; }
    public MashupExpression Value { get; }

    public override IEnumerable<MashupNode> Children => [Name, Value];
}

/// <summary>A field of a record or a column of a table: x[Price], and [Price] alone, which is _[Price].</summary>
public sealed class FieldExpression : MashupExpression
{
    internal FieldExpression(MashupExpression? target, NameNode field, bool optional) => (Target, Field, IsOptional) = (target, field, optional);

    /// <summary>What has the field; null where the text leaves it out.</summary>
    public MashupExpression? Target { get; }

    public NameNode Field { get; }

    /// <summary>Whether a field that is not there gives null (x[Price]?) in place of an error.</summary>
    public bool IsOptional { get; }

    public override IEnumerable<MashupNode> Children => Target == null ? [Field] : [Target, Field];
}

/// <summary>Some fields of a record or columns of a table: x[[Price],[Name]].</summary>
public sealed class FieldsExpression : MashupExpression
{
    internal FieldsExpression(MashupExpression? target, IReadOnlyList<NameNode> fields, bool optional) => (Target, Fields, IsOptional) = (target, fields, optional);

    /// <summary>What has the fields; null where the text leaves it out.</summary>
    public MashupExpression? Target { get; }

    public IReadOnlyList<NameNode> Fields { get; }

    /// <summary>Whether fields that are not there become null in place of an error.</summary>
    public bool IsOptional { get; }

    public override IEnumerable<MashupNode> Children => Target == null ? Fields : Fields.Prepend<MashupNode>(Target);
}

/// <summary>An item of a list or a row of a table: x{0}, x{[Id = 5]}.</summary>
public sealed class ItemExpression : MashupExpression
{
    internal ItemExpression(MashupExpression target, MashupExpression selector, bool optional) => (Target, Selector, IsOptional) = (target, selector, optional);

    public MashupExpression Target { get; }
    public MashupExpression Selector { get; }

    /// <summary>Whether an item that is not there gives null (x{9}?) in place of an error.</summary>
    public bool IsOptional { get; }

    public override IEnumerable<MashupNode> Children => [Target, Selector];
}

/// <summary>A call of a function: f(1, 2).</summary>
public sealed class CallExpression : MashupExpression
{
    internal CallExpression(MashupExpression function, IReadOnlyList<MashupExpression> arguments) => (Function, Arguments) = (function, arguments);

    public MashupExpression Function { get; }
    public IReadOnlyList<MashupExpression> Arguments { get; }

    public override IEnumerable<MashupNode> Children => Arguments.Prepend(Function);
}

/// <summary>A function: (x as number, optional y) as number => x + 1.</summary>
public sealed class FunctionExpression : MashupExpression
{
    internal FunctionExpression(IReadOnlyList<ParameterNode> parameters, TypeNode? result, MashupExpression body) => (Parameters, Result, Body) = (parameters, result, body);

    public IReadOnlyList<ParameterNode> Parameters { get; }

    /// <summary>The type of the function's results; null where the text says none.</summary>
    public TypeNode? Result { get; }

    public MashupExpression Body { get; }

    public override IEnumerable<MashupNode> Children => Result == null ? [.. Parameters, Body] : [.. Parameters, Result, Body];
}

/// <summary>A parameter of a function or of the type of one.</summary>
public sealed class ParameterNode : MashupNode
{
    internal ParameterNode(NameNode name, TypeNode? type, bool optional) => (Name, Type, IsOptional) = (name, type, optional);

    public NameNode Name { get; }

    /// <summary>The type of the parameter; null where the text says none.</summary>
    public TypeNode? Type { get; }

    public bool IsOptional { get; }

    public override IEnumerable<MashupNode> Children => Type == null ? [Name] : [Name, Type];
}

/// <summary>A function of one parameter that has no name: each [Price] * 2.</summary>
public sealed class EachExpression : MashupExpression
{
    internal EachExpression(MashupExpression body) => Body = body;

    public MashupExpression Body { get; }

    public override IEnumerable<MashupNode> Children => [Body];
}

/// <summary>Steps and what comes out of them: let a = 1, b = a + 1 in b.</summary>
public sealed class LetExpression : MashupExpression
{
    internal LetExpression(IReadOnlyList<NamedExpression> steps, MashupExpression result) => (Steps, Result) = (steps, result);

    public IReadOnlyList<NamedExpression> Steps { get; }
    public MashupExpression Result { get; }

    public override IEnumerable<MashupNode> Children => [.. Steps, Result];
}

/// <summary>One of two expressions: if a then b else c.</summary>
public sealed class IfExpression : MashupExpression
{
    internal IfExpression(MashupExpression condition, MashupExpression then, MashupExpression otherwise) => (Condition, Then, Else) = (condition, then, otherwise);

    public MashupExpression Condition { get; }
    public MashupExpression Then { get; }
    public MashupExpression Else { get; }

    public override IEnumerable<MashupNode> Children => [Condition, Then, Else];
}

/// <summary>An error raised: error "No price".</summary>
public sealed class ErrorExpression : MashupExpression
{
    internal ErrorExpression(MashupExpression value) => Value = value;

    public MashupExpression Value { get; }

    public override IEnumerable<MashupNode> Children => [Value];
}

/// <summary>An expression whose errors are caught: try x, try x otherwise y, try x catch (e) => y.</summary>
public sealed class TryExpression : MashupExpression
{
    internal TryExpression(MashupExpression value, MashupExpression? otherwise, FunctionExpression? handler) => (Value, Otherwise, Catch) = (value, otherwise, handler);

    public MashupExpression Value { get; }

    /// <summary>What takes the place of an error; null where the text has none.</summary>
    public MashupExpression? Otherwise { get; }

    /// <summary>The function that is given the error; null where the text has none.</summary>
    public FunctionExpression? Catch { get; }

    public override IEnumerable<MashupNode> Children => Otherwise != null ? [Value, Otherwise] : Catch != null ? [Value, Catch] : [Value];
}

/// <summary>The operators of the language.</summary>
public enum MashupOperator
{
    Add, Subtract, Multiply, Divide, Combine, Equal, NotEqual, Less, LessOrEqual, Greater, GreaterOrEqual, And, Or, Coalesce, Meta, Not, Plus, Minus,
}

/// <summary>An operator before its operand: -x, +x, not x.</summary>
public sealed class UnaryExpression : MashupExpression
{
    internal UnaryExpression(MashupOperator op, MashupExpression operand) => (Operator, Operand) = (op, operand);

    public MashupOperator Operator { get; }
    public MashupExpression Operand { get; }

    public override IEnumerable<MashupNode> Children => [Operand];
}

/// <summary>An operator between two operands.</summary>
public sealed class BinaryExpression : MashupExpression
{
    internal BinaryExpression(MashupExpression left, MashupOperator op, MashupExpression right) => (Left, Operator, Right) = (left, op, right);

    public MashupExpression Left { get; }
    public MashupOperator Operator { get; }
    public MashupExpression Right { get; }

    public override IEnumerable<MashupNode> Children => [Left, Right];
}

/// <summary>A question for a value's type (x is number) or a claim about it (x as number).</summary>
public sealed class TypeTestExpression : MashupExpression
{
    internal TypeTestExpression(MashupExpression value, TypeNode type, bool claim) => (Value, Type, IsClaim) = (value, type, claim);

    public MashupExpression Value { get; }
    public TypeNode Type { get; }

    /// <summary>Whether it is "as", which raises an error for a value of another type, and not "is".</summary>
    public bool IsClaim { get; }

    public override IEnumerable<MashupNode> Children => [Value, Type];
}

/// <summary>A type as a value: type table [Id = number].</summary>
public sealed class TypeExpression : MashupExpression
{
    internal TypeExpression(TypeNode type) => Type = type;

    public TypeNode Type { get; }

    public override IEnumerable<MashupNode> Children => [Type];
}

/// <summary>An expression in parentheses.</summary>
public sealed class ParenthesizedExpression : MashupExpression
{
    internal ParenthesizedExpression(MashupExpression value) => Value = value;

    public MashupExpression Value { get; }

    public override IEnumerable<MashupNode> Children => [Value];
}

/// <summary>What its writer has still to write (...): it has no value but an error.</summary>
public sealed class MissingExpression : MashupExpression;

/// <summary>A type where the text names one.</summary>
public abstract class TypeNode : MashupNode;

/// <summary>A type the language has a word for: number, text, any.</summary>
public sealed class PrimitiveTypeNode : TypeNode
{
    internal PrimitiveTypeNode(MType type) => Type = type;

    public MType Type { get; }
}

/// <summary>A type whose values may be null too: nullable number.</summary>
public sealed class NullableTypeNode : TypeNode
{
    internal NullableTypeNode(TypeNode type) => Type = type;

    public TypeNode Type { get; }

    public override IEnumerable<MashupNode> Children => [Type];
}

/// <summary>The type of a list by that of its items: {number}.</summary>
public sealed class ListTypeNode : TypeNode
{
    internal ListTypeNode(TypeNode item) => Item = item;

    public TypeNode Item { get; }

    public override IEnumerable<MashupNode> Children => [Item];
}

/// <summary>The type of a record by its fields: [Id = number, optional Name = text, ...].</summary>
public sealed class RecordTypeNode : TypeNode
{
    internal RecordTypeNode(IReadOnlyList<FieldTypeNode> fields, bool open) => (Fields, IsOpen) = (fields, open);

    public IReadOnlyList<FieldTypeNode> Fields { get; }

    /// <summary>Whether a record of the type may have other fields too.</summary>
    public bool IsOpen { get; }

    public override IEnumerable<MashupNode> Children => Fields;
}

/// <summary>A field in the type of a record or a table.</summary>
public sealed class FieldTypeNode : MashupNode
{
    internal FieldTypeNode(NameNode name, TypeNode? type, bool optional) => (Name, Type, IsOptional) = (name, type, optional);

    public NameNode Name { get; }

    /// <summary>The type of the field; null where the text says none, which is any.</summary>
    public TypeNode? Type { get; }

    public bool IsOptional { get; }

    public override IEnumerable<MashupNode> Children => Type == null ? [Name] : [Name, Type];
}

/// <summary>The type of a table by that of its rows: table [Id = number].</summary>
public sealed class TableTypeNode : TypeNode
{
    internal TableTypeNode(TypeNode row) => Row = row;

    public TypeNode Row { get; }

    public override IEnumerable<MashupNode> Children => [Row];
}

/// <summary>The type of a function: function (x as number) as text.</summary>
public sealed class FunctionTypeNode : TypeNode
{
    internal FunctionTypeNode(IReadOnlyList<ParameterNode> parameters, TypeNode result) => (Parameters, Result) = (parameters, result);

    public IReadOnlyList<ParameterNode> Parameters { get; }
    public TypeNode Result { get; }

    public override IEnumerable<MashupNode> Children => [.. Parameters, Result];
}

/// <summary>An expression that gives a type: Int64.Type, (Type.ForRecord(…)).</summary>
public sealed class ExpressionTypeNode : TypeNode
{
    internal ExpressionTypeNode(MashupExpression value) => Value = value;

    public MashupExpression Value { get; }

    public override IEnumerable<MashupNode> Children => [Value];
}

/// <summary>A member of a section: [Description = "…"] shared Query1 = …;</summary>
public sealed class SectionMember : MashupNode
{
    internal SectionMember(RecordExpression? attributes, bool shared, NameNode name, MashupExpression value) => (Attributes, IsShared, Name, Value) = (attributes, shared, name, value);

    /// <summary>The record written before the member; null where there is none.</summary>
    public RecordExpression? Attributes { get; }

    public bool IsShared { get; }
    public NameNode Name { get; }
    public MashupExpression Value { get; }

    public override IEnumerable<MashupNode> Children => Attributes == null ? [Name, Value] : [Attributes, Name, Value];
}

/// <summary>A section: section Section1; and its members.</summary>
public sealed class SectionNode : MashupNode
{
    internal SectionNode(RecordExpression? attributes, NameNode? name, IReadOnlyList<SectionMember> members) => (Attributes, Name, Members) = (attributes, name, members);

    /// <summary>The record written before the section; null where there is none.</summary>
    public RecordExpression? Attributes { get; }

    public NameNode? Name { get; }
    public IReadOnlyList<SectionMember> Members { get; }

    public override IEnumerable<MashupNode> Children
    {
        get
        {
            if (Attributes != null)
                yield return Attributes;
            if (Name != null)
                yield return Name;
            foreach (var member in Members)
                yield return member;
        }
    }
}
