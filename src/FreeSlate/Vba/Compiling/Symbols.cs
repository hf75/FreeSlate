using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>Something a program gives a name: a variable, a constant, a procedure, a type.</summary>
abstract class Symbol(string name, Access access, int start, int end)
{
    public string Name { get; } = name;
    public Access Access { get; } = access;

    /// <summary>Where its declaration stands in the module's text.</summary>
    public int Start { get; } = start;
    public int End { get; } = end;

    public ProgramModule? Module { get; set; }
}

/// <summary>Where a variable lives.</summary>
enum Storage : byte
{
    /// <summary>In the frame of its procedure.</summary>
    Local,

    /// <summary>In the frame, a place of the caller's.</summary>
    Reference,

    /// <summary>With its module: one for the whole run.</summary>
    Module,

    /// <summary>With each object of its class.</summary>
    Field,
}

sealed class VariableSymbol(string name, Access access, DataType type, Storage storage, int index, int start, int end) : Symbol(name, access, start, end)
{
    public DataType Type { get; set; } = type;
    public Storage Storage { get; } = storage;
    public int Index { get; set; } = index;

    /// <summary>For a variable of a module as declared, before types are known.</summary>
    public Declarator? Syntax { get; init; }

    /// <summary>Whether procedures of the module handle events of what it holds.</summary>
    public bool WithEvents { get; init; }

    /// <summary>Static in a procedure: the name of the procedure for the debugger.</summary>
    public Procedure? StaticIn { get; init; }

    /// <summary>The number the module gives the procedures that handle its events, by the event's name.</summary>
    public Dictionary<string, Procedure>? Handlers { get; set; }

    /// <summary>A For Each around goes over what it holds: an array cannot be replaced meanwhile.</summary>
    public bool IsWalked { get; set; }

    /// <summary>The loop variable of a For around: no other loop may take it.</summary>
    public int LoopDepth { get; set; }
}

/// <summary>A constant or a member of an enumeration; its value is worked out when it is first asked for.</summary>
sealed class ConstantSymbol(string name, Access access, Declarator syntax) : Symbol(name, access, syntax.Start, syntax.NameEnd)
{
    public Declarator Syntax { get; } = syntax;
    public EnumSymbol? Enum { get; init; }

    /// <summary>The member of the enumeration before it: one more than that is what a member without a value is.</summary>
    public ConstantSymbol? Before { get; init; }

    public VbaValue Value { get; set; }
    public DataType Type { get; set; } = DataType.Variant;
    public bool IsKnown { get; set; }
    public bool IsAsked { get; set; }
}

sealed class EnumSymbol(string name, Access access, EnumDeclaration syntax) : Symbol(name, access, syntax.Start, syntax.End)
{
    public List<ConstantSymbol> Members { get; } = [];
}

sealed class TypeSymbol(string name, Access access, TypeDeclaration syntax, RecordType type) : Symbol(name, access, syntax.Start, syntax.End)
{
    public TypeDeclaration Syntax { get; } = syntax;
    public RecordType Type { get; } = type;
    public bool IsBound { get; set; }
    public bool IsBinding { get; set; }
}

sealed class EventSymbol(string name, EventDeclaration syntax) : Symbol(name, Access.Public, syntax.Start, syntax.End)
{
    public EventDeclaration Syntax { get; } = syntax;
    public VbaParameter[] Parameters { get; set; } = [];
}

sealed class DeclareSymbol(string name, Access access, DeclareDeclaration syntax) : Symbol(name, access, syntax.Start, syntax.End)
{
    public DeclareDeclaration Syntax { get; } = syntax;
    public VbaParameter[] Parameters { get; set; } = [];
    public DataType Result { get; set; } = DataType.Empty;
    public VbaDeclaration Declaration { get; set; } = null!;
}

/// <summary>The procedures of one name: a Sub or a Function, or the up to three of a property.</summary>
sealed class ProcedureGroup(string name, Access access, int start, int end) : Symbol(name, access, start, end)
{
    public Procedure? Get { get; set; }
    public Procedure? Let { get; set; }
    public Procedure? Set { get; set; }

    /// <summary>The Sub or Function.</summary>
    public Procedure? Call { get; set; }

    public Procedure First => (Call ?? Get ?? Let ?? Set)!;

    /// <summary>The most a caller sees of the property: a public Get beside a private Let shows itself alone.</summary>
    public bool IsProperty => Call == null;
}
