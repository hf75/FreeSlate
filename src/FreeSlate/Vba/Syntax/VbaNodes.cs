namespace FreeSlate.Vba.Syntax;

// The syntax tree of a module: what stands in the text, and where. Nothing here knows what a name means.

/// <summary>A piece of a program: where it stands in the module's text.</summary>
abstract class Node(int start, int end)
{
    public int Start { get; } = start;
    public int End { get; set; } = end;
}

// ---- Expressions

abstract class Expression(int start, int end) : Node(start, end);

/// <summary>A number, a text, a date, True, False, Empty, Null or Nothing.</summary>
sealed class LiteralExpression(int start, int end, VbaValue value) : Expression(start, end)
{
    public VbaValue Value { get; } = value;
}

/// <summary>A name standing alone, with the sign of a type behind it or in brackets.</summary>
sealed class NameExpression(int start, int end, string name, char suffix, bool bracketed = false) : Expression(start, end)
{
    public string Name { get; } = name;
    public char Suffix { get; } = suffix;
    public bool Bracketed { get; } = bracketed;
}

sealed class MeExpression(int start, int end) : Expression(start, end);

/// <summary>"a.b", ".b" in a With block (no target), "a!b" (a member looked up by a text).</summary>
sealed class MemberExpression(int start, int end, Expression? target, string name, char suffix, bool bang, int nameStart) : Expression(start, end)
{
    public Expression? Target { get; } = target;
    public string Name { get; } = name;
    public char Suffix { get; } = suffix;
    public bool Bang { get; } = bang;
    public int NameStart { get; } = nameStart;

    /// <summary>Whether the name stands in brackets: "Sheet1.[A2]" is what the object makes of the text where it has no member of that name.</summary>
    public bool Bracketed { get; init; }
}

/// <summary>"a(b, c)": a call, an element of an array, or an object's default member with arguments.</summary>
sealed class IndexExpression(int start, int end, Expression target, List<Argument> arguments) : Expression(start, end)
{
    public Expression Target { get; } = target;
    public List<Argument> Arguments { get; } = arguments;
}

/// <summary>An argument: its value (none where it was left out), a name before ":=", ByVal before it.</summary>
sealed class Argument(Expression? value, string? name = null, bool byValue = false, int nameStart = 0)
{
    public Expression? Value { get; } = value;
    public string? Name { get; } = name;
    public int NameStart { get; } = nameStart;
    public bool ByValue { get; } = byValue;
}

sealed class UnaryExpression(int start, int end, Operator op, Expression operand) : Expression(start, end)
{
    public Operator Operator { get; } = op;
    public Expression Operand { get; } = operand;
}

sealed class BinaryExpression(Operator op, Expression left, Expression right) : Expression(left.Start, right.End)
{
    public Operator Operator { get; } = op;
    public Expression Left { get; } = left;
    public Expression Right { get; } = right;

    /// <summary>For "&amp;": whether the text goes back to where its beginning came from, as in "s = s &amp; a &amp; b".</summary>
    public bool Grows { get; set; }
}

sealed class ParenthesizedExpression(int start, int end, Expression inner) : Expression(start, end)
{
    public Expression Inner { get; } = inner;
}

sealed class NewExpression(int start, int end, TypeReference type) : Expression(start, end)
{
    public TypeReference Type { get; } = type;
}

sealed class TypeOfExpression(int start, int end, Expression operand, TypeReference type) : Expression(start, end)
{
    public Expression Operand { get; } = operand;
    public TypeReference Type { get; } = type;
}

sealed class AddressOfExpression(int start, int end, Expression procedure) : Expression(start, end)
{
    public Expression Procedure { get; } = procedure;
}

enum Operator : byte
{
    None, Add, Subtract, Multiply, Divide, IntegerDivide, Modulo, Power, Concatenate,
    Equal, NotEqual, Less, Greater, LessOrEqual, GreaterOrEqual, Like, Is,
    Not, And, Or, Xor, Eqv, Imp, Negate, Plus,
}

/// <summary>The name of a type: "Long", "Range", "Excel.Range", "String * 8".</summary>
sealed class TypeReference(int start, int end, string? library, string name) : Node(start, end)
{
    public string? Library { get; } = library;
    public string Name { get; } = name;

    /// <summary>Whether "New" stands before it: the variable makes its object itself.</summary>
    public bool IsNew { get; init; }

    /// <summary>The length of a text of fixed length.</summary>
    public Expression? Length { get; init; }

    /// <summary>The word of a built-in type.</summary>
    public VbaWord Word { get; init; }

    /// <summary>Parentheses behind a function's type: it gives an array.</summary>
    public bool IsArray { get; set; }

    /// <summary>A name before the library's, the project's ("Project.Module.Type").</summary>
    public string? Project { get; init; }
}

// ---- Declarations

enum Access : byte { Default, Private, Public, Friend, Global }

/// <summary>A lower and an upper bound of an array; no lower one where Option Base decides.</summary>
sealed class Bounds(Expression? lower, Expression upper)
{
    public Expression? Lower { get; } = lower;
    public Expression Upper { get; } = upper;
}

/// <summary>A variable, a field of a type or a constant as declared.</summary>
sealed class Declarator(int start, int end, string name, char suffix) : Node(start, end)
{
    public string Name { get; } = name;
    public char Suffix { get; } = suffix;
    public int NameEnd { get; init; }

    /// <summary>The bounds of an array: null for none, empty for "()".</summary>
    public List<Bounds>? Bounds { get; init; }
    public TypeReference? Type { get; init; }
    public bool WithEvents { get; init; }

    /// <summary>What a constant is.</summary>
    public Expression? Value { get; init; }

    /// <summary>For ReDim: the variable where it is more than a name (a.b(5), or a With block's .b(5)).</summary>
    public Expression? Target { get; init; }
}

sealed class Parameter(int start, int end, string name, char suffix) : Node(start, end)
{
    public string Name { get; } = name;
    public char Suffix { get; } = suffix;
    public bool IsOptional { get; init; }
    public bool ByValue { get; init; }
    public bool SaysByRef { get; init; }
    public bool IsParamArray { get; init; }
    public bool IsArray { get; init; }
    public TypeReference? Type { get; init; }
    public Expression? Default { get; init; }
}

abstract class Declaration(int start, int end) : Node(start, end);

/// <summary>Option Explicit, Option Base 1, Option Compare Text, Option Private Module.</summary>
sealed class OptionDeclaration(int start, int end, VbaWord option, VbaWord compare = VbaWord.None, int number = 0) : Declaration(start, end)
{
    public VbaWord Option { get; } = option;
    public VbaWord Compare { get; } = compare;
    public int Number { get; } = number;
}

/// <summary>DefInt A-Z: the type of names that say none, by their first letter.</summary>
sealed class DefDeclaration(int start, int end, VbaWord word, List<(char From, char To)> letters) : Declaration(start, end)
{
    public VbaWord Word { get; } = word;
    public List<(char From, char To)> Letters { get; } = letters;
}

sealed class VariableDeclaration(int start, int end, Access access, List<Declarator> variables, bool isStatic = false) : Declaration(start, end)
{
    public Access Access { get; } = access;
    public List<Declarator> Variables { get; } = variables;
    public bool IsStatic { get; } = isStatic;
}

sealed class ConstantDeclaration(int start, int end, Access access, List<Declarator> constants) : Declaration(start, end)
{
    public Access Access { get; } = access;
    public List<Declarator> Constants { get; } = constants;
}

sealed class TypeDeclaration(int start, int end, Access access, string name, List<Declarator> fields) : Declaration(start, end)
{
    public Access Access { get; } = access;
    public string Name { get; } = name;
    public int NameStart { get; init; }
    public List<Declarator> Fields { get; } = fields;
}

sealed class EnumDeclaration(int start, int end, Access access, string name, List<Declarator> members) : Declaration(start, end)
{
    public Access Access { get; } = access;
    public string Name { get; } = name;
    public int NameStart { get; init; }
    public List<Declarator> Members { get; } = members;
}

sealed class ImplementsDeclaration(int start, int end, TypeReference type) : Declaration(start, end)
{
    public TypeReference Type { get; } = type;
}

sealed class EventDeclaration(int start, int end, Access access, string name, List<Parameter> parameters) : Declaration(start, end)
{
    public Access Access { get; } = access;
    public string Name { get; } = name;
    public int NameStart { get; init; }
    public List<Parameter> Parameters { get; } = parameters;
}

sealed class DeclareDeclaration(int start, int end, Access access, string name, bool isFunction) : Declaration(start, end)
{
    public Access Access { get; } = access;
    public string Name { get; } = name;
    public char Suffix { get; init; }
    public bool IsFunction { get; } = isFunction;
    public bool IsPtrSafe { get; init; }
    public bool IsCDecl { get; init; }
    public string Library { get; init; } = "";
    public string? Alias { get; init; }
    public List<Parameter> Parameters { get; init; } = [];
    public TypeReference? Type { get; init; }
}

/// <summary>Attribute name.VB_UserMemId = 0: what the editor does not show.</summary>
sealed class AttributeDeclaration(int start, int end, string? target, string name, List<VbaValue> values) : Declaration(start, end)
{
    public string? Target { get; } = target;
    public string Name { get; } = name;
    public List<VbaValue> Values { get; } = values;
}

enum ProcedureKind : byte { Sub, Function, PropertyGet, PropertyLet, PropertySet }

sealed class ProcedureDeclaration(int start, int end, Access access, ProcedureKind kind, string name) : Declaration(start, end)
{
    public Access Access { get; } = access;
    public ProcedureKind Kind { get; } = kind;
    public string Name { get; } = name;
    public char Suffix { get; init; }
    public bool IsStatic { get; init; }
    public List<Parameter> Parameters { get; init; } = [];
    public TypeReference? Type { get; init; }
    public Block Body { get; set; } = new([]);
    public List<AttributeDeclaration> Attributes { get; } = [];

    /// <summary>Where the line that begins it ends, where its name stands, and where the line that ends it begins.</summary>
    public int HeadEnd { get; init; }
    public int NameStart { get; init; }
    public int FootStart { get; set; }
}

// ---- Statements

sealed class Block(List<Statement> statements)
{
    public List<Statement> Statements { get; } = statements;
}

abstract class Statement(int start, int end) : Node(start, end)
{
    /// <summary>The blocks inside it.</summary>
    public virtual IEnumerable<Block> Blocks => [];
}

/// <summary>A label or a line's number before a statement.</summary>
sealed class LabelStatement(int start, int end, string name, bool isNumber) : Statement(start, end)
{
    public string Name { get; } = name;
    public bool IsNumber { get; } = isNumber;
}

/// <summary>Dim or Static in a procedure.</summary>
sealed class LocalStatement(VariableDeclaration declaration) : Statement(declaration.Start, declaration.End)
{
    public VariableDeclaration Declaration { get; } = declaration;
}

sealed class LocalConstantStatement(ConstantDeclaration declaration) : Statement(declaration.Start, declaration.End)
{
    public ConstantDeclaration Declaration { get; } = declaration;
}

sealed class ReDimStatement(int start, int end, bool preserve, List<Declarator> variables) : Statement(start, end)
{
    public bool Preserve { get; } = preserve;
    public List<Declarator> Variables { get; } = variables;
}

sealed class EraseStatement(int start, int end, List<Expression> variables) : Statement(start, end)
{
    public List<Expression> Variables { get; } = variables;
}

/// <summary>"a = b" and "Set a = b".</summary>
sealed class AssignStatement(int start, int end, Expression target, Expression value, bool isSet) : Statement(start, end)
{
    public Expression Target { get; } = target;
    public Expression Value { get; } = value;
    public bool IsSet { get; } = isSet;
}

/// <summary>A procedure or method called as a statement, its arguments without parentheses or, behind Call, in them.</summary>
sealed class CallStatement(int start, int end, Expression target, List<Argument> arguments, bool saysCall) : Statement(start, end)
{
    public Expression Target { get; } = target;
    public List<Argument> Arguments { get; } = arguments;
    public bool SaysCall { get; } = saysCall;

    /// <summary>Whether it is one of Basic's methods for printing and drawing, which mean nothing without an object.</summary>
    public bool IsDrawing { get; init; }

    /// <summary>For Print: whether there are signs between the values, which only an object of Basic's own understands.</summary>
    public bool HasSigns { get; init; }
}

/// <summary>A condition with what is done where it holds; no condition for Else.</summary>
sealed class IfClause(int start, Expression? condition, Block body)
{
    public int Start { get; } = start;
    public int ConditionEnd { get; init; }
    public Expression? Condition { get; } = condition;
    public Block Body { get; } = body;
}

sealed class IfStatement(int start, int end, List<IfClause> clauses, bool isLine) : Statement(start, end)
{
    public List<IfClause> Clauses { get; } = clauses;

    public override IEnumerable<Block> Blocks => Clauses.Select(c => c.Body);

    /// <summary>Whether it stands in one line, without End If.</summary>
    public bool IsLine { get; } = isLine;
    public int FootStart { get; init; }
}

/// <summary>One of the things a Case names: a value, a range (From To To), a comparison (Is &gt; Value).</summary>
sealed class CaseTest(Expression value, Expression? to, Operator comparison)
{
    public Expression Value { get; } = value;
    public Expression? To { get; } = to;
    public Operator Comparison { get; } = comparison;
}

sealed class CaseClause(int start, int headEnd, List<CaseTest>? tests, Block body)
{
    public int Start { get; } = start;
    public int HeadEnd { get; } = headEnd;

    /// <summary>What it names; null for Case Else.</summary>
    public List<CaseTest>? Tests { get; } = tests;
    public Block Body { get; } = body;
}

sealed class SelectStatement(int start, int end, Expression value, Block head, List<CaseClause> cases) : Statement(start, end)
{
    public Expression Value { get; } = value;

    /// <summary>The declarations before the first Case.</summary>
    public Block Head { get; } = head;
    public List<CaseClause> Cases { get; } = cases;
    public override IEnumerable<Block> Blocks => Cases.Select(c => c.Body).Prepend(Head);
    public int FootStart { get; init; }
}

sealed class ForStatement(int start, int end, Expression variable, Expression from, Expression to, Expression? step, Block body) : Statement(start, end)
{
    public Expression Variable { get; } = variable;
    public Expression From { get; } = from;
    public Expression To { get; } = to;
    public Expression? Step { get; } = step;
    public Block Body { get; } = body;
    public override IEnumerable<Block> Blocks => [Body];

    /// <summary>The variables Next names; an inner loop's Next may name this loop's too ("Next j, i").</summary>
    public Expression? NextVariable { get; set; }
    public int FootStart { get; set; }
    public int FootEnd { get; set; }
}

sealed class ForEachStatement(int start, int end, Expression variable, Expression group, Block body) : Statement(start, end)
{
    public Expression Variable { get; } = variable;
    public Expression Group { get; } = group;
    public Block Body { get; } = body;
    public override IEnumerable<Block> Blocks => [Body];
    public Expression? NextVariable { get; set; }
    public int FootStart { get; set; }
    public int FootEnd { get; set; }
}

/// <summary>Do … Loop with a condition at its beginning, at its end or none; While … Wend.</summary>
sealed class DoStatement(int start, int end, Expression? condition, bool isUntil, bool atEnd, bool isWhile, Block body) : Statement(start, end)
{
    public Expression? Condition { get; } = condition;
    public bool IsUntil { get; } = isUntil;
    public bool AtEnd { get; } = atEnd;
    public bool IsWhile { get; } = isWhile;
    public Block Body { get; } = body;
    public override IEnumerable<Block> Blocks => [Body];
    public int FootStart { get; init; }
}

sealed class WithStatement(int start, int end, Expression target, Block body) : Statement(start, end)
{
    public Expression Target { get; } = target;
    public Block Body { get; } = body;
    public override IEnumerable<Block> Blocks => [Body];
    public int FootStart { get; init; }
}

enum JumpKind : byte { GoTo, GoSub }

sealed class JumpStatement(int start, int end, JumpKind kind, string label) : Statement(start, end)
{
    public JumpKind Kind { get; } = kind;
    public string Label { get; } = label;
}

/// <summary>On n GoTo a, b, c.</summary>
sealed class OnJumpStatement(int start, int end, JumpKind kind, Expression selector, List<string> labels) : Statement(start, end)
{
    public JumpKind Kind { get; } = kind;
    public Expression Selector { get; } = selector;
    public List<string> Labels { get; } = labels;
}

enum OnErrorKind : byte { GoTo, ResumeNext, Off, Clear }

/// <summary>On Error GoTo label, Resume Next, GoTo 0 (off) and GoTo -1 (the error is done with).</summary>
sealed class OnErrorStatement(int start, int end, OnErrorKind kind, string label = "") : Statement(start, end)
{
    public OnErrorKind Kind { get; } = kind;
    public string Label { get; } = label;
}

/// <summary>Resume, Resume Next, Resume label.</summary>
sealed class ResumeStatement(int start, int end, bool next, string? label) : Statement(start, end)
{
    public bool Next { get; } = next;
    public string? Label { get; } = label;
}

/// <summary>What needs no more than its word: Return, Stop, End, Exit For …</summary>
enum PlainKind : byte { Return, Stop, End, ExitFor, ExitDo, ExitSub, ExitFunction, ExitProperty, Reset }

sealed class PlainStatement(int start, int end, PlainKind kind) : Statement(start, end)
{
    public PlainKind Kind { get; } = kind;
}

sealed class ErrorStatement(int start, int end, Expression number) : Statement(start, end)
{
    public Expression Number { get; } = number;
}

sealed class RaiseEventStatement(int start, int end, string name, List<Argument> arguments) : Statement(start, end)
{
    public string Name { get; } = name;
    public List<Argument> Arguments { get; } = arguments;
}

/// <summary>Mid(a, 2, 3) = b, MidB too.</summary>
sealed class MidStatement(int start, int end, Expression target, Expression from, Expression? length, Expression value, bool bytes) : Statement(start, end)
{
    public Expression Target { get; } = target;
    public Expression From { get; } = from;
    public Expression? Length { get; } = length;
    public Expression Value { get; } = value;
    public bool Bytes { get; } = bytes;
}

/// <summary>LSet a = b and RSet a = b.</summary>
sealed class AlignStatement(int start, int end, Expression target, Expression value, bool right) : Statement(start, end)
{
    public Expression Target { get; } = target;
    public Expression Value { get; } = value;
    public bool Right { get; } = right;
}

/// <summary>A piece of what Print writes: a value, Spc(n), Tab or Tab(n), and the sign behind it (';', ',' or '\0').</summary>
sealed class PrintItem(PrintItemKind kind, Expression? value, char sign)
{
    public PrintItemKind Kind { get; } = kind;
    public Expression? Value { get; } = value;
    public char Sign { get; set; } = sign;
}

enum PrintItemKind : byte { Value, Spc, Tab, Nothing }

/// <summary>Debug.Print and Print #; Write #.</summary>
sealed class PrintStatement(int start, int end, Expression? file, List<PrintItem> items, bool isWrite) : Statement(start, end)
{
    /// <summary>The number of the file; null for Debug.</summary>
    public Expression? File { get; } = file;
    public List<PrintItem> Items { get; } = items;
    public bool IsWrite { get; } = isWrite;

    /// <summary>Whether it says Print without a file and without an object: "Print 5", "? 5".</summary>
    public bool IsPlain { get; init; }
}

sealed class AssertStatement(int start, int end, Expression condition) : Statement(start, end)
{
    public Expression Condition { get; } = condition;
}

sealed class OpenStatement(int start, int end, Expression path, Expression file) : Statement(start, end)
{
    public Expression Path { get; } = path;
    public Expression File { get; } = file;
    public VbaWord Mode { get; init; } = VbaWord.Random;
    public VbaFileAccess Access { get; init; }

    /// <summary>What others may not do meanwhile: Lock Read, Lock Write, Lock Read Write, Shared.</summary>
    public VbaFileAccess Lock { get; init; }
    public Expression? Length { get; init; }
}

[Flags]
enum VbaFileAccess : byte { None, Read, Write, ReadWrite }

sealed class CloseStatement(int start, int end, List<Expression> files) : Statement(start, end)
{
    public List<Expression> Files { get; } = files;
}

/// <summary>What the statements with one file and a few expressions do: Seek, Lock, Unlock, Width, Get, Put, Line Input, Name.</summary>
enum FileKind : byte { Seek, Lock, Unlock, Width, Get, Put, LineInput, Input, Rename }

sealed class FileStatement(int start, int end, FileKind kind, Expression file, List<Expression?> arguments) : Statement(start, end)
{
    public FileKind Kind { get; } = kind;
    public Expression File { get; } = file;
    public List<Expression?> Arguments { get; } = arguments;
}

/// <summary>Attribute lines in a procedure, and what was not understood: nothing is done.</summary>
sealed class EmptyStatement(int start, int end) : Statement(start, end);

/// <summary>A module's text as a tree.</summary>
sealed class ModuleSyntax
{
    public required string Text { get; init; }
    public required List<VbaToken> Tokens { get; init; }
    public required List<int> LineStarts { get; init; }
    public List<Declaration> Declarations { get; } = [];
    public List<ProcedureDeclaration> Procedures { get; } = [];
    public List<VbaCompileError> Errors { get; } = [];

    /// <summary>Where the line a place is on ends, the lines joined to it with " _" included.</summary>
    public int LineEndOf(int position)
    {
        var (low, high) = (0, Tokens.Count - 1);
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (Tokens[middle].End < position)
                low = middle + 1;
            else
                high = middle;
        }
        while (low < Tokens.Count && Tokens[low].Kind != VbaTokenKind.EndOfLine)
            low++;
        return position == VbaCompileError.AtTheEnd || low >= Tokens.Count ? int.MaxValue : Tokens[low].Start;
    }

    /// <summary>The line, from 0, a place in the text is on.</summary>
    public int LineOf(int position)
    {
        var line = LineStarts.BinarySearch(position);
        return line >= 0 ? line : ~line - 1;
    }
}
