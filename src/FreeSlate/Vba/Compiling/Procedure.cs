using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>A procedure of the program: its parameters and, once it was compiled, the machine's code for it.</summary>
sealed class Procedure
{
    public required string Name { get; init; }
    public required ProgramModule Module { get; init; }
    public required ProcedureKind Kind { get; init; }
    public ProcedureDeclaration? Syntax { get; init; }

    public Access Access { get; init; }

    public VbaParameter[] Parameters { get; set; } = [];

    /// <summary>What it gives; Empty for what gives nothing.</summary>
    public DataType Result { get; set; } = DataType.Empty;

    public bool IsFunction => Kind is ProcedureKind.Function or ProcedureKind.PropertyGet;

    /// <summary>How many arguments a call has to give at least.</summary>
    public int Required { get; set; }

    public bool HasParamArray => Parameters.Length > 0 && Parameters[^1].IsParamArray;

    // ---- What the compiler makes

    public bool IsCompiled { get; set; }

    /// <summary>What is wrong with it: a procedure with errors is refused when it is called.</summary>
    public List<VbaCompileError> Errors { get; } = [];

    /// <summary>Other modules it needs, and the statement that names each first: what is wrong with their declarations stops it as well.</summary>
    public Dictionary<ProgramModule, int> Uses { get; } = [];

    public Instruction[] Code = [];

    /// <summary>What instructions name by a number: constants, and procedures, members, types, variables of modules.</summary>
    public VbaValue[] Constants = [];
    public object[] Links = [];

    /// <summary>The slots of a frame: what it gives, the object, the parameters, the variables, then what expressions need.</summary>
    public int FrameSize { get; set; }

    /// <summary>The first slot behind the parameters, and what the slots from there on hold at the beginning.</summary>
    public int FirstLocal { get; set; }
    public VbaValue[] Locals { get; set; } = [];

    /// <summary>The variables that need something of their own made for each call: arrays and user-defined types.</summary>
    public (int Slot, DataType Type)[] Made { get; set; } = [];

    public VbaValue ResultInitial;

    /// <summary>Where the statements begin in the code, in its order.</summary>
    public StatementPlace[] Statements { get; set; } = [];

    /// <summary>
    /// Where the parts of an If and the cases of a Select end, in the order of the code: "Resume Next" goes on there, behind the whole block, after an error in the last statement of a part.
    /// </summary>
    public int[] PartEnds { get; set; } = [];

    /// <summary>Where the program goes on behind a statement, "Resume Next": at the next one, or where the part of the block ends that it stands in.</summary>
    public int Behind(int statement)
    {
        var next = statement + 1 < Statements.Length ? Statements[statement + 1].Code : Code.Length - 1;
        var from = statement < 0 ? 0 : Statements[statement].Code;
        foreach (var end in PartEnds)
        {
            if (end > from)
                return Math.Min(end, next);
        }
        return next;
    }

    /// <summary>Where the numbers some lines have begin to count, in the order of the code.</summary>
    public (int Code, int Number)[] Lines { get; set; } = [];

    /// <summary>The number of the last line before an instruction that has one, whether the program came by it or not; 0 for none.</summary>
    public int LineAt(int pc)
    {
        var number = 0;
        foreach (var line in Lines)
        {
            if (line.Code > pc)
                break;
            number = line.Number;
        }
        return number;
    }

    /// <summary>Whether some of them are marked, so that the machine looks there whether it stands.</summary>
    public bool IsArmed { get; set; }

    /// <summary>The variables a debugger shows.</summary>
    public VariableSymbol[] Variables { get; set; } = [];

    /// <summary>The constants declared in it.</summary>
    public ConstantSymbol[] LocalConstants { get; set; } = [];

    /// <summary>The first slot of the values of expressions: nothing is in them where a statement begins.</summary>
    public int FirstTemp { get; set; }

    /// <summary>The slots of variables that may hold objects, counted down where the procedure ends.</summary>
    public int[] Counted { get; set; } = [];

    /// <summary>The slots in which For Each keeps what it goes over: arrays are locked until the loop is left.</summary>
    public int[] Walks { get; set; } = [];

    /// <summary>The index of the statement an instruction belongs to; -1 before the first.</summary>
    public int StatementAt(int pc)
    {
        var (low, high) = (0, Statements.Length - 1);
        while (low <= high)
        {
            var middle = (low + high) / 2;
            if (Statements[middle].Code <= pc)
                low = middle + 1;
            else
                high = middle - 1;
        }
        return high;
    }

    public override string ToString() => Module.Name + "." + Name;
}

/// <summary>A statement: where its code begins, and where it stands in the text.</summary>
readonly record struct StatementPlace(int Code, int Start, int End);
