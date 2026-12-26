using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>Where a value is and of which type: a slot of the frame, or a constant where the number is below 0.</summary>
/// <param name="IsFresh">Whether it was made just now and is nobody else's: an array in it need not be copied.</param>
/// <param name="IsPlain">Whether it is no object and no array for sure, though its type is Variant: what operators give.</param>
/// <param name="IsKept">Whether an array in it may be one an object keeps, though a call gave it: a Collection's item.</param>
readonly record struct Operand(int Slot, DataType Type, bool IsFresh = false, bool IsPlain = false, bool IsKept = false)
{
    public bool IsConstant => Slot < 0;

    /// <summary>Whether an array in it is to be copied when it goes to a variable or a parameter.</summary>
    public bool IsShared => !IsFresh || IsKept;
}

/// <summary>
/// Makes the machine's code for one procedure. Slots of a frame are, in this order: the result, the object, the parameters, the
/// variables, and what expressions need while they are worked out; those last have large numbers until it is known how many
/// variables there are.
/// </summary>
sealed partial class ProcedureCompiler
{
    /// <summary>The number of the first slot for expressions, before the slots are laid out.</summary>
    const int TempBase = 1 << 24;

    /// <summary>The slots every frame begins with: what the procedure gives, and its object.</summary>
    public const int ResultSlot = 0, MeSlot = 1, FirstParameter = 2;

    /// <summary>The slots every frame ends with: the values of objects an instruction needs, see <see cref="Execution"/>.</summary>
    const int SpareSlots = 2;

    readonly Program program;
    readonly ProgramModule module;
    readonly Procedure procedure;

    readonly List<Instruction> code = [];
    readonly List<VbaValue> constants = [];
    readonly List<object> links = [];
    readonly Dictionary<object, int> linkNumbers = new(ReferenceEqualityComparer.Instance);
    readonly List<StatementPlace> statements = [];
    readonly List<int> partEnds = [];
    readonly List<(int Code, int Number)> lines = [];

    readonly Dictionary<string, VariableSymbol> variables = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, ConstantSymbol> localConstants = new(StringComparer.OrdinalIgnoreCase);
    readonly List<DataType> locals = [];
    readonly List<VariableSymbol> shown = [];

    /// <summary>The slots in which For Each keeps what it goes over.</summary>
    readonly List<int> walks = [];

    /// <summary>The slots no name leads to.</summary>
    readonly List<int> hidden = [];

    readonly int firstTemp;
    int top, highest;

    ProcedureCompiler(Procedure procedure, int firstTemp = TempBase)
    {
        (this.procedure, module, program, this.firstTemp) = (procedure, procedure.Module, procedure.Module.Program, firstTemp);
        top = highest = firstTemp;
    }

    bool Counts => program.Counts;

    int FirstLocal => isLine ? lineBase + 1 : FirstParameter + procedure.Parameters.Length;

    // ---- A module

    /// <summary>Makes the code of all procedures of a module.</summary>
    public static void Compile(ProgramModule module)
    {
        Check(module);
        foreach (var procedure in module.Procedures)
            Compile(procedure);
    }

    /// <summary>Makes the code of a procedure, once.</summary>
    public static void Compile(Procedure procedure)
    {
        if (!procedure.IsCompiled)
            procedure.Module.For(procedure, static p => new ProcedureCompiler(p).Compile());
    }

    /// <summary>What has to be known of a module before anything in it runs.</summary>
    public static void Check(ProgramModule module)
    {
        if (module.IsChecked)
            return;
        module.IsChecked = true;
        CheckInterfaces(module);
    }

    /// <summary>Finds for each procedure of the interfaces a class implements the one that does it: "IShape_Area".</summary>
    static void CheckInterfaces(ProgramModule module)
    {
        foreach (var (syntax, type) in module.Implemented)
        {
            if (type is not ProgramModule contract)
                continue;
            var map = module.Maps[contract] = [];
            foreach (var wanted in contract.Procedures)
            {
                if (wanted.Access != Access.Public)
                    continue;
                if (Implementation(wanted.Name, wanted.Kind) is not { } found)
                    continue;
                if (found.Kind != wanted.Kind || !found.Result.Equals(wanted.Result) || !VbaParameter.AreSame(found.Parameters, wanted.Parameters, withDefaults: true))
                    Mismatch(found, wanted.Name);
                map[wanted] = found;
            }
            // A public variable is a property: Get and Let, or Get and Set with a ByVal parameter for one of an object's type, or all three, with ByRef parameters, for a Variant.
            foreach (var variable in contract.Variables)
            {
                if (variable.Access != Access.Public || variable.Syntax == null)
                    continue;
                var held = variable.Type.IsNew ? DataType.Of(variable.Type.Class!) : variable.Type;
                if (Implementation(variable.Name, ProcedureKind.PropertyGet) is not { } get)
                    continue;
                if (!get.Result.Equals(held) || get.Parameters.Length > 0)
                    Mismatch(get, variable.Name);
                if (held.IsVariant || !held.IsObject)
                    CheckSetter(ProcedureKind.PropertyLet);
                else if (Named(variable.Name, ProcedureKind.PropertyLet) is { } unasked)
                    Mismatch(unasked, variable.Name);
                if (held.IsVariant || held.IsObject)
                    CheckSetter(ProcedureKind.PropertySet);

                void CheckSetter(ProcedureKind kind)
                {
                    if (Implementation(variable.Name, kind) is { } setter && (setter.Parameters is not [var value] || !value.Type.Equals(held) || value.IsByRef != held.IsVariant || value.IsOptional))
                        Mismatch(setter, variable.Name);
                }
            }

            Procedure? Named(string member, ProcedureKind kind)
            {
                var name = contract.Name + "_" + member;
                return module.Procedures.Find(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase) && (p.Kind == kind || p.Kind is ProcedureKind.Sub or ProcedureKind.Function && kind is ProcedureKind.Sub or ProcedureKind.Function));
            }

            // The name of a member with an underscore is none that can be implemented (measured).
            Procedure? Implementation(string member, ProcedureKind kind)
            {
                if (!member.Contains('_') && Named(member, kind) is { } found)
                    return found;
                module.Note(VbaErrorCode.MissingImplementation, syntax, contract.Name + "_" + member);
                return null;
            }

            void Mismatch(Procedure found, string member) => module.Note(VbaErrorCode.EventMismatch, found.Syntax!.NameStart, found.Syntax.NameStart + found.Name.Length, member);
        }
    }

    // ---- A procedure

    void Compile()
    {
        var syntax = procedure.Syntax!;
        for (var i = 0; i < procedure.Parameters.Length; i++)
        {
            var parameter = procedure.Parameters[i];
            var isPlace = parameter.IsByRef && !parameter.Type.IsArray && !parameter.Type.IsRecord;
            Declare(new VariableSymbol(parameter.Name, Access.Private, parameter.Type, isPlace ? Storage.Reference : Storage.Local, FirstParameter + i, syntax.Parameters[i].Start, syntax.Parameters[i].End) { Module = module }, syntax.Parameters[i]);
        }
        if (procedure.IsFunction && !variables.ContainsKey(procedure.Name))
            variables.Add(procedure.Name, new VariableSymbol(procedure.Name, Access.Private, procedure.Result, Storage.Local, ResultSlot, syntax.NameStart, syntax.NameStart + syntax.Name.Length) { Module = module });
        CollectLabels(syntax.Body);
        // The line that declares the procedure is the first one a debugger stands at.
        Begin(syntax.Start, Math.Max(syntax.Start, syntax.HeadEnd));
        if (!Counts)
            Emit(Op.None);
        CompileBlock(syntax.Body);
        Begin(syntax.FootStart, Math.Max(syntax.FootStart, syntax.End));
        Emit(Op.Return);
        PatchLabels();
        Finish(procedure);
    }

    /// <summary>Lays out the frame and hands the code over.</summary>
    void Finish(Procedure target)
    {
        var first = FirstLocal + locals.Count;
        foreach (ref var instruction in System.Runtime.InteropServices.CollectionsMarshal.AsSpan(code))
        {
            if (instruction.A >= TempBase)
                instruction.A += first - TempBase;
            if (instruction.B >= TempBase)
                instruction.B += first - TempBase;
            if (instruction.C >= TempBase)
                instruction.C += first - TempBase;
            if (instruction.Op == Op.Sweep)
                (instruction.A, instruction.B) = (first, highest - TempBase);
        }
        target.FirstTemp = first;
        target.FrameSize = first + highest - TempBase + SpareSlots;
        FinishFrame(target);
        target.ResultInitial = target.Result.Kind == VbaKind.Empty || target.Result.IsArray || target.Result.IsRecord ? default : target.Result.Initial;
        if (target.Result.IsArray || target.Result.IsRecord)
            target.Made = [.. target.Made, (ResultSlot, target.Result)];
        if (Counts)
        {
            // What For Each and With hold goes first, then the parameters and variables. (Excel goes through them by its table of names, "b" before "c" but "q" before "b": here it is
            // the order of the declarations.)
            target.Counted = [.. hidden.Where(slot => locals[slot - FirstLocal].HoldsObjects),
                .. target.Parameters.Select((p, i) => (Slot: FirstParameter + i, p.Type, p.IsByRef)).Where(p => !p.IsByRef)
                    .Concat(locals.Select((type, i) => (Slot: FirstLocal + i, Type: type, false)).Where(l => !hidden.Contains(l.Slot)))
                    .Where(v => v.Type.HoldsObjects).Select(v => v.Slot)];
        }
        target.Variables = [.. shown];
        target.LocalConstants = [.. localConstants.Values];
        target.IsCompiled = true;
    }

    /// <summary>What the code of a procedure and of a line have in common.</summary>
    void FinishFrame(Procedure target)
    {
        target.FirstLocal = FirstLocal;
        target.Locals = [.. locals.Select(t => t.IsArray || t.IsRecord ? default : t.Initial)];
        target.Made = [.. locals.Select((type, i) => (FirstLocal + i, type)).Where(l => l.type.IsArray || l.type.IsRecord)];
        target.Walks = [.. walks];
        target.Code = [.. code];
        target.Constants = [.. constants];
        target.Links = [.. links];
        target.Statements = [.. statements];
        target.PartEnds = [.. partEnds];
        target.Lines = [.. lines];
    }

    void Note(VbaErrorCode code, Node node, string? detail = null) => module.Note(code, node, detail);

    /// <summary>
    /// Office reads the arguments of a call before it looks at what is called, and a value before what takes it, and tells the first error it finds (measured: "Nope y" and "Two y, z, w" complain of y,
    /// "y = Nope(1)" of Nope). Errors that were noted since a number of them, before a place in the text, are found behind that.
    /// </summary>
    void FindBehind(int noted, int before, int end)
    {
        if (module.Errors.Count == noted)
            return;
        // Those that come to stand at the same place keep their order.
        VbaCompileError[] found = [.. module.Errors.Skip(noted).OrderBy(e => e.FoundAt)];
        for (var i = 0; i < found.Length; i++)
            module.Errors[noted + i] = found[i].Start < before && found[i].FoundAt < end ? found[i] with { FoundAt = end } : found[i];
    }

    void FindBehind(int noted, List<Argument> arguments, bool all = false)
    {
        if (module.Errors.Count > noted && arguments.Find(a => a.Value != null)?.Value is { } first && arguments.FindLast(a => a.Value != null)?.Value is { } last)
            FindBehind(noted, all ? int.MaxValue : first.Start, last.End);
    }

    // ---- Emitting

    void Emit(Op op, int a = 0, int b = 0, int c = 0, int d = 0) => code.Add(new Instruction(op, a, b, c, d));

    /// <summary>The number of a place in the code to come.</summary>
    int Here => code.Count;

    /// <summary>A jump whose target is not known yet: <see cref="Land"/> says it.</summary>
    int EmitJump(Op op, int b = 0, int c = 0, int d = 0)
    {
        code.Add(new Instruction(op, 0, b, c, d));
        return code.Count - 1;
    }

    /// <summary>The jump at a place goes here.</summary>
    void Land(int jump) => Land(jump, Here);

    void Land(int jump, int target)
    {
        var instruction = code[jump];
        if (instruction.Op is Op.ForTest)
            instruction.B = target;
        else if (instruction.Op is Op.EachNext)
            instruction.C = target;
        else
            instruction.A = target;
        code[jump] = instruction;
    }

    int Link(object link)
    {
        if (linkNumbers.TryGetValue(link, out var number))
            return number;
        links.Add(link);
        linkNumbers.Add(link, links.Count - 1);
        return links.Count - 1;
    }

    Operand Constant(VbaValue value, DataType? type = null)
    {
        for (var i = 0; i < constants.Count && i < 64; i++)
        {
            if (constants[i].kind == value.kind && constants[i].bits == value.bits && constants[i].high == value.high && constants[i].scale == value.scale && Equals(constants[i].o, value.o))
                return new Operand(~i, type ?? DataType.Of(value.kind));
        }
        constants.Add(value);
        return new Operand(~(constants.Count - 1), type ?? DataType.Of(value.kind));
    }

    /// <summary>A statement begins here: errors, Resume and a debugger go by it.</summary>
    void Begin(int start, int end)
    {
        if (statements.Count > 0 && statements[^1].Code == Here)
            statements.RemoveAt(statements.Count - 1);
        statements.Add(new StatementPlace(Here, start, end));
        // Between two statements no expression holds an object: here those nobody holds any more end.
        if (Counts)
            Emit(Op.Sweep);
    }

    /// <summary>
    /// The word that ends a loop begins a statement of its own, unless the whole loop stands in one line: "Resume Next" leaves "For i = 1 To 3: Fails: Next" after the first round, and goes on with it
    /// where anything stands between Fails and Next, or in lines of its own (measured).
    /// </summary>
    void BeginFoot(int loop, int start, int end)
    {
        if (!IsOneLine(loop, start))
            Begin(start, end);
    }

    /// <summary>Whether two places of the text stand in one line, which may go on behind a "_".</summary>
    bool IsOneLine(int from, int to) => module.Syntax.LineEndOf(from) >= to;

    /// <summary>A part of an If or a Select ends here, and what follows jumps over the others.</summary>
    int EndPart()
    {
        partEnds.Add(Here);
        return EmitJump(Op.Jump);
    }

    // ---- Slots

    /// <summary>A new slot for a value while an expression is worked out.</summary>
    int Temp()
    {
        var slot = top++;
        highest = Math.Max(highest, top);
        return slot;
    }

    int Temps(int count)
    {
        var slot = top;
        top += count;
        highest = Math.Max(highest, top);
        return slot;
    }

    bool IsTemp(int slot) => slot >= firstTemp;

    /// <summary>A slot among the variables that no name leads to: what a loop or With keeps.</summary>
    int Hidden(DataType? type = null, int count = 1)
    {
        var slot = FirstLocal + locals.Count;
        for (var i = 0; i < count; i++)
        {
            locals.Add(type ?? DataType.Variant);
            hidden.Add(slot + i);
        }
        CheckLine();
        return slot;
    }

    // ---- Variables

    void Declare(VariableSymbol symbol, Node place)
    {
        if (!variables.TryAdd(symbol.Name, symbol) || localConstants.ContainsKey(symbol.Name))
            Note(VbaErrorCode.DuplicateDeclaration, place, symbol.Name);
        shown.Add(symbol);
    }

    VariableSymbol AddLocal(string name, DataType type, Node place)
    {
        var symbol = new VariableSymbol(name, Access.Private, type, Storage.Local, FirstLocal + locals.Count, place.Start, place.End) { Module = module };
        locals.Add(type);
        CheckLine();
        Declare(symbol, place);
        return symbol;
    }

    /// <summary>What a name means in the procedure: a symbol, a member of a library or a type; null for one nobody knows.</summary>
    object? Find(string name)
    {
        if (variables.TryGetValue(name, out var variable))
            return variable;
        if (localConstants.TryGetValue(name, out var constant))
            return constant;
        if (module.Names.TryGetValue(name, out var symbol))
            return module.Doubled.Contains(name) ? new[] { symbol, symbol } : symbol;
        if (module.BaseType?.Find(name) is { } member)
            return member;
        var found = program.FindGlobal(name, module);
        if (IsType(found))
            return null;
        module.Use((found as Symbol)?.Module ?? found as ProgramModule);
        return found;
    }

    /// <summary>Whether something is a type and nothing else: where a value is wanted its name is one nobody knows ("x = Collection"). A module of functions and an enumeration are more.</summary>
    static bool IsType(object? found) => found is VbaType { IsModule: false } or DataType or ProgramModule { IsClass: true, Source.HasDefaultInstance: false };
}
