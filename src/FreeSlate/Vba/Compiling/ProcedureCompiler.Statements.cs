using FreeSlate.Vba.Library;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

/// <summary>What ReDim makes of a Variant: an array of a type, the one it has already where the statement says none and keeps the elements.</summary>
sealed record VariantBounds(DataType Element, bool SaysType, bool Preserves);

sealed partial class ProcedureCompiler
{
    /// <summary>Where labels stand in the code; -1 for one that is still to come.</summary>
    readonly Dictionary<string, int> labels = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The jumps to labels: the instruction, or the place in a list of them.</summary>
    readonly List<(int Instruction, int[]? List, int Index, string Label)> jumps = [];

    /// <summary>The jumps out of the loops around, the innermost last.</summary>
    readonly List<(bool IsFor, List<int> Exits)> loops = [];

    // ---- Labels

    void CollectLabels(Block block)
    {
        foreach (var statement in block.Statements)
        {
            if (statement is LabelStatement label && !labels.TryAdd(label.Name, -1))
                Note(VbaErrorCode.LabelTwice, label, label.Name);
            foreach (var inner in statement.Blocks)
                CollectLabels(inner);
        }
    }

    bool Knows(string label, Node place)
    {
        if (labels.ContainsKey(label))
            return true;
        Note(VbaErrorCode.LabelNotDefined, place, label);
        module.Errors[^1] = module.Errors[^1] with { FoundAt = VbaCompileError.AtTheEnd };
        return false;
    }

    /// <summary>An instruction that names a place by a label, which may come later.</summary>
    void EmitTo(Op op, string label, Node place, int b = 0, bool inB = false)
    {
        if (!Knows(label, place))
            return;
        jumps.Add((Here, null, inB ? 1 : 0, label));
        Emit(op, 0, b);
    }

    void PatchLabels()
    {
        foreach (var (at, list, index, label) in jumps)
        {
            var target = labels[label];
            if (list != null)
                list[index] = target;
            else
            {
                var instruction = code[at];
                if (index == 1)
                    instruction.B = target;
                else
                    instruction.A = target;
                code[at] = instruction;
            }
        }
    }

    // ---- Statements

    void CompileBlock(Block block)
    {
        if (block.Statements.Count > 0 && !System.Runtime.CompilerServices.RuntimeHelpers.TryEnsureSufficientExecutionStack())
        {
            Note(VbaErrorCode.TooComplex, block.Statements[0]);
            return;
        }
        foreach (var statement in block.Statements)
        {
            CompileStatement(statement);
            top = firstTemp;
        }
    }

    void CompileStatement(Statement statement)
    {
        module.At = statement.Start;
        switch (statement)
        {
            case EmptyStatement:
                return;
            case LabelStatement label:
                if (Here == 0)
                    Emit(Op.None);
                labels[label.Name] = Here;
                // Of a line's number Erl knows the last sixteen bits: line 99999 is 34463.
                if (label.IsNumber && int.TryParse(label.Name, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var number))
                    lines.Add((Here, number & 0xFFFF));
                return;
            case LocalStatement local:
                CompileLocals(local.Declaration);
                return;
            case LocalConstantStatement constants:
                CompileConstants(constants.Declaration);
                return;
            case IfStatement choice:
                CompileIf(choice);
                return;
            case SelectStatement select:
                CompileSelect(select);
                return;
            case ForStatement loop:
                CompileFor(loop);
                return;
            case ForEachStatement loop:
                CompileForEach(loop);
                return;
            case DoStatement loop:
                CompileDo(loop);
                return;
            case WithStatement with:
                CompileWith(with);
                return;
        }
        Begin(statement.Start, statement.End);
        switch (statement)
        {
            case AssignStatement { IsSet: false } assign:
                CompileLet(assign);
                break;
            case AssignStatement assign:
                CompileSet(assign);
                break;
            case CallStatement call:
                CompileCall(call);
                break;
            case ReDimStatement redim:
                foreach (var variable in redim.Variables)
                {
                    CompileReDim(variable, redim.Preserve);
                    top = firstTemp;
                }
                break;
            case EraseStatement erase:
                foreach (var variable in erase.Variables)
                {
                    var array = Load(Locate(variable));
                    if (!array.Type.IsArray && !array.Type.IsVariant)
                        Note(VbaErrorCode.ExpectedArray, variable, (variable as NameExpression)?.Name);
                    Emit(Op.Erase, array.Slot);
                    top = firstTemp;
                }
                break;
            case JumpStatement { Kind: JumpKind.GoTo } jump:
                EmitTo(Op.JumpBack, jump.Label, jump);
                break;
            case JumpStatement jump:
                EmitTo(Op.GoSub, jump.Label, jump);
                break;
            case OnJumpStatement jump:
                CompileOnJump(jump);
                break;
            case OnErrorStatement { Kind: OnErrorKind.GoTo } handler:
                EmitTo(Op.OnError, handler.Label, handler);
                break;
            case OnErrorStatement handler:
                Emit(Op.OnError, handler.Kind switch { OnErrorKind.ResumeNext => -1, OnErrorKind.Clear => -2, _ => 0 });
                break;
            case ResumeStatement { Label: { } label } resume:
                EmitTo(Op.Resume, label, resume, inB: true);
                if (labels.ContainsKey(label))
                    code[^1] = code[^1] with { A = 2 };
                break;
            case ResumeStatement resume:
                Emit(Op.Resume, resume.Next ? 1 : 0);
                break;
            case PlainStatement plain:
                CompilePlain(plain);
                break;
            case ErrorStatement error:
                Emit(Op.Raise, ReadAs(error.Number, DataType.Long).Slot);
                break;
            case RaiseEventStatement raised:
                CompileRaiseEvent(raised);
                break;
            case MidStatement mid:
                CompileMid(mid);
                break;
            case AlignStatement align:
                CompileAlign(align);
                break;
            case AssertStatement assert:
                Emit(Op.Assert, 0, Read(assert.Condition).Slot);
                break;
            default:
                CompileFile(statement);
                break;
        }
    }

    void CompilePlain(PlainStatement plain)
    {
        switch (plain.Kind)
        {
            case PlainKind.Return:
                Emit(Op.ReturnSub);
                break;
            case PlainKind.Stop:
                Emit(Op.Stop);
                break;
            case PlainKind.End:
                Emit(Op.End);
                break;
            case PlainKind.ExitSub:
                Exit(procedure.Kind == ProcedureKind.Sub, VbaErrorCode.ExitSubOutside);
                break;
            case PlainKind.ExitFunction:
                Exit(procedure.Kind == ProcedureKind.Function, VbaErrorCode.ExitFunctionOutside);
                break;
            case PlainKind.ExitProperty:
                Exit(procedure.Kind is ProcedureKind.PropertyGet or ProcedureKind.PropertyLet or ProcedureKind.PropertySet, VbaErrorCode.ExitPropertyOutside);
                break;
            case PlainKind.ExitFor or PlainKind.ExitDo:
                var isFor = plain.Kind == PlainKind.ExitFor;
                var loop = loops.FindLastIndex(l => l.IsFor == isFor);
                if (loop < 0)
                    Note(isFor ? VbaErrorCode.ExitForOutside : VbaErrorCode.ExitDoOutside, plain);
                else
                    loops[loop].Exits.Add(EmitJump(Op.Jump));
                break;
            case PlainKind.Reset:
                CallFile("CloseFiles", plain, []);
                break;
        }

        void Exit(bool fits, VbaErrorCode otherwise)
        {
            if (!fits)
                Note(otherwise, plain);
            Emit(Op.Return);
        }
    }

    // ---- Declarations

    void CompileLocals(VariableDeclaration declaration)
    {
        var isStatic = declaration.IsStatic || procedure.Syntax?.IsStatic == true;
        foreach (var variable in declaration.Variables)
        {
            var type = module.TypeOf(variable.Name, variable.Suffix, variable.Type, variable.Bounds, variable, FindLocal);
            if (variable.WithEvents)
                Note(VbaErrorCode.OnlyInObjectModule, variable);
            if (isStatic && module.Statics.TryGetValue(variable, out var kept))
            {
                module.BindStatic(kept, type);
                Declare(kept, variable);
            }
            else
                AddLocal(variable.Name, type, variable);
        }
    }

    void CompileConstants(ConstantDeclaration declaration)
    {
        foreach (var constant in declaration.Constants)
        {
            var symbol = new ConstantSymbol(constant.Name, Access.Private, constant) { Module = module };
            program.Evaluate(symbol, FindLocal);
            if (variables.ContainsKey(constant.Name) || !localConstants.TryAdd(constant.Name, symbol))
                Note(VbaErrorCode.DuplicateDeclaration, constant, constant.Name);
        }
    }

    void CompileReDim(Declarator variable, bool preserve)
    {
        Place place;
        if (variable.Target is { } target and not NameExpression)
            place = Locate(target);
        else if (Find(variable.Name) is VariableSymbol known)
            place = LocateVariable(known);
        else if (Find(variable.Name) is { } other and not (GlobalMember or VbaTypeMember or VbaType or VbaLibrary or VbaValue or VbaEnumeration))
        {
            LocateFound(other, new NameExpression(variable.Start, variable.NameEnd, variable.Name, variable.Suffix), variable.Name, variable.Suffix, false);
            return;
        }
        else
        {
            // ReDim declares a name nobody knows yet, under Option Explicit too.
            var element = variable.Type != null ? program.FindType(variable.Type, module) : variable.Suffix != '\0' ? ProgramModule.BySuffix(variable.Suffix) : module.Untyped(variable.Name);
            place = LocateVariable(AddLocal(variable.Name, DataType.ArrayOf(element), variable));
        }
        if (place.Kind == PlaceKind.None)
            return;
        // Of an object's member no array can be made, not even of a Collection's, whose names are looked up when it runs.
        if (place.Call is { } member)
        {
            Note(member.Name is { Length: > 0 } && member.Object is { Type: { IsVariant: true } or { IsObject: true, Class: null } } ? VbaErrorCode.InvalidReDim : VbaErrorCode.MemberNotFound, variable, variable.Name);
            return;
        }
        var type = place.Type;
        if (!type.IsArray && !type.IsVariant)
        {
            Note(VbaErrorCode.ExpectedArray, variable, variable.Name);
            return;
        }
        if (type.Bounds != null)
        {
            Note(VbaErrorCode.ArrayAlreadyDimensioned, variable);
            return;
        }
        var given = variable.Type != null ? program.FindType(variable.Type, module) : variable.Suffix != '\0' ? ProgramModule.BySuffix(variable.Suffix) : null;
        if (given != null && type.IsArray && !given.Equals(type.Element!))
            Note(VbaErrorCode.DataTypeChange, variable);
        var bounds = variable.Bounds!;
        if (bounds.Count is 0 or > 60)
        {
            Note(bounds.Count == 0 ? VbaErrorCode.ExpectedExpression : VbaErrorCode.TooManyDimensions, variable);
            return;
        }
        var array = Load(place);
        var first = Temps(bounds.Count * 2);
        for (var i = 0; i < bounds.Count; i++)
        {
            if (bounds[i].Lower is { } lower)
                ReadInto(lower, DataType.Long, first + 2 * i);
            else
                Emit(Op.Move, first + 2 * i, Constant(module.LowerBound).Slot);
            ReadInto(bounds[i].Upper, DataType.Long, first + 2 * i + 1);
        }
        if (type.IsArray)
        {
            Emit(Op.Dimension, preserve ? 1 : 0, array.Slot, first, bounds.Count);
            return;
        }
        // A Variant gets an array; it is one of Variants where nothing is said.
        var made = Temp();
        Emit(Op.Move, made, array.Slot);
        links.Add(new VariantBounds(given ?? DataType.Variant, given != null, preserve));
        Emit(Op.DimensionVariant, links.Count - 1, made, first, bounds.Count);
        StoreRaw(place, made);
    }

    // ---- Assignments and calls

    void CompileLet(AssignStatement assign)
    {
        var noted = module.Errors.Count;
        Assign(assign);
        FindBehind(noted, assign.Value.Start, assign.Value.End);
    }

    void Assign(AssignStatement assign)
    {
        // That nothing can be assigned to what a function gives is said before its arguments are looked at: "One(1) = 5". ("One()(1) = 5" is fine where it gives an array.)
        if (assign.Target is IndexExpression { Target: NameExpression { Bracketed: false } named } && !variables.ContainsKey(named.Name) && Find(named.Name) is ProcedureGroup { Call: { IsFunction: true, Result: var given } } && !MayBeObject(given))
        {
            Read(assign.Value);
            Note(VbaErrorCode.AssignToFunction, assign.Target);
            return;
        }
        MarkGrowth(assign.Target, assign.Value);
        // A variable of the procedure takes the value right where it is worked out.
        if (assign.Target is NameExpression)
        {
            var variable = Locate(assign.Target);
            if (variable is { Kind: PlaceKind.Slot, Type.IsObject: false, Type.IsArray: false, Type.IsRecord: false })
                wanted = (variable.A, variable.Type);
            var known = assign.Value is LiteralExpression or UnaryExpression && !MayBeObject(variable.Type) && !variable.Type.IsArray && !variable.Type.IsRecord ? ReadAs(assign.Value, variable.Type) : Read(assign.Value);
            EmitLet(variable, known, assign.Target, assign.Value);
            return;
        }
        // The value is worked out before what stands left of the sign; a variable that is a Variant is read behind it.
        if (IsLate(assign.Value, assign.Target))
        {
            var target = Locate(assign.Target);
            EmitLet(target, Read(assign.Value), assign.Target, assign.Value);
            return;
        }
        var value = Read(assign.Value);
        if (!value.IsConstant && !IsTemp(value.Slot) && MayCall(assign.Target))
        {
            var kept = Temp();
            Emit(Op.Move, kept, value.Slot);
            value = value with { Slot = kept };
        }
        EmitLet(Locate(assign.Target), value, assign.Target, assign.Value);
    }

    void CompileSet(AssignStatement assign)
    {
        var noted = module.Errors.Count;
        AssignObject(assign);
        FindBehind(noted, assign.Value.Start, assign.Value.End);
    }

    void AssignObject(AssignStatement assign)
    {
        var value = Read(assign.Value);
        if (!value.IsConstant && !IsTemp(value.Slot) && MayCall(assign.Target))
        {
            var kept = Temp();
            Emit(Op.Move, kept, value.Slot);
            value = value with { Slot = kept };
        }
        EmitSet(Locate(assign.Target), value, assign.Target, assign.Value);
    }

    void CompileCall(CallStatement call)
    {
        var noted = module.Errors.Count;
        Call(call);
        FindBehind(noted, call.Arguments);
    }

    void Call(CallStatement call)
    {
        if (call.IsDrawing && call.Target is NameExpression)
        {
            Note(VbaErrorCode.MethodWithoutObject, call);
            Discard(call.Arguments, DataType.Variant);
            return;
        }
        var place = Locate(call.Target, isCalled: true);
        if (call.HasSigns && place.Call?.Object is { } printer)
            CallFile("NeedObject", call, [printer]);
        if (place.Kind == PlaceKind.None)
        {
            Discard(call.Arguments, DataType.Variant);
            return;
        }
        if (place.Kind != PlaceKind.Call)
        {
            Discard(call.Arguments, DataType.Variant);
            // "[a b]" alone is worked out, and that is all.
            if (call.Target is NameExpression { Bracketed: true } && place.Variable == null && !place.IsConstant && call.Arguments.Count == 0 || call.Target is MemberExpression { Bracketed: true } && place.Kind == PlaceKind.Value)
                return;
            // A library's constant is a property for Office, a constant of the program is none.
            if (place.IsConstant)
                Note(VbaErrorCode.InvalidUseOfProperty, call.Target);
            else
                Note(place.Variable != null || call.Target is NameExpression ? VbaErrorCode.ExpectedProcedure : VbaErrorCode.Syntax, call.Target, call.Target is NameExpression name ? name.Name : place.Variable?.Name);
            return;
        }
        var target = place.Call!;
        if (target.Arguments == null)
            target.Arguments = call.Arguments;
        else if (call.Arguments.Count > 0)
        {
            Note(VbaErrorCode.ExpectedEndOfStatement, call.Arguments[0].Value ?? (Node)call);
            return;
        }
        // A property alone is no statement: neither one of the program's nor the library's Date and Time.
        if (target.Member is { DeclaringType.IsModule: true } own && (own.Kinds & VbaMemberKinds.Method) == 0 && (own.Find(VbaMemberKinds.Let) != null || own.Result.IsObject))
        {
            Note(VbaErrorCode.InvalidUseOfProperty, call.Target, own.Name);
            return;
        }
        if (target.Group is { Call: null } property)
        {
            Note(VbaErrorCode.InvalidUseOfProperty, call.Target, property.Name);
            Discard(target.Arguments, DataType.Variant);
            return;
        }
        EmitCall(target, VbaMemberKinds.Method | VbaMemberKinds.Get, isStatement: true);
    }

    // ---- Choices

    void CompileIf(IfStatement choice)
    {
        var ends = new List<int>();
        var next = -1;
        for (var i = 0; i < choice.Clauses.Count; i++)
        {
            var clause = choice.Clauses[i];
            if (next >= 0)
                Land(next);
            next = -1;
            if (clause.Condition is { } condition)
            {
                Begin(clause.Start, Math.Max(clause.ConditionEnd, condition.End));
                next = JumpUnless(condition);
                top = firstTemp;
            }
            CompileBlock(clause.Body);
            if (i < choice.Clauses.Count - 1)
                ends.Add(EndPart());
        }
        if (next >= 0)
            Land(next);
        foreach (var end in ends)
            Land(end);
    }

    void CompileSelect(SelectStatement select)
    {
        Begin(select.Start, select.Value.End);
        var read = Read(select.Value);
        if (!NoValue(read, select.Value))
        {
            CheckNothing(read, select.Value);
            if (read.Type.IsObject && DefaultAsks(read.Type))
                Note(VbaErrorCode.ArgumentNotOptional, select.Value);
        }
        var type = MayBeObject(read.Type) || read.Type.Kind is VbaKind.Empty or VbaKind.Null ? DataType.Variant : read.Type.FixedLength > 0 ? DataType.Text : read.Type;
        var value = new Operand(Hidden(type), type, false, true);
        if (MayBeObject(read.Type) && !read.IsPlain)
            Emit(Op.Value, value.Slot, read.Slot, read.Type.IsObject ? 2 : 0);
        else
            Emit(Op.Move, value.Slot, read.Slot);
        top = firstTemp;
        // With an error in the value it goes on behind the whole of it, but with the cases where all stands in one line (measured).
        var ends = new List<int>();
        if (!IsOneLine(select.Start, select.FootStart))
        {
            var known = EmitJump(Op.Jump);
            Begin(select.FootStart, select.End);
            ends.Add(EmitJump(Op.Jump));
            Land(known);
        }
        CompileBlock(select.Head);
        var next = new List<int>();
        for (var i = 0; i < select.Cases.Count; i++)
        {
            var clause = select.Cases[i];
            foreach (var jump in next)
                Land(jump);
            next.Clear();
            if (clause.Tests != null)
            {
                Begin(clause.Start, clause.HeadEnd);
                var hits = new List<int>();
                for (var j = 0; j < clause.Tests.Count; j++)
                {
                    var test = clause.Tests[j];
                    var misses = new List<int>();
                    if (test.To != null)
                    {
                        misses.Add(JumpUnlessPair(Operator.GreaterOrEqual, value, test.Value));
                        misses.Add(JumpUnlessPair(Operator.LessOrEqual, value, test.To));
                    }
                    else
                        misses.Add(JumpUnlessPair(test.Comparison == Operator.None ? Operator.Equal : test.Comparison, value, test.Value));
                    top = firstTemp;
                    if (j == clause.Tests.Count - 1)
                        next.AddRange(misses);
                    else
                    {
                        hits.Add(EmitJump(Op.Jump));
                        foreach (var miss in misses)
                            Land(miss);
                    }
                }
                foreach (var hit in hits)
                    Land(hit);
            }
            CompileBlock(clause.Body);
            if (i < select.Cases.Count - 1)
                ends.Add(EndPart());
        }
        foreach (var jump in next)
            Land(jump);
        foreach (var end in ends)
            Land(end);
    }

    /// <summary>
    /// Where the value of a Select Case does not fit a test. The test is made one of the value's type, where that is declared: with an Integer of 2 "Case 2.4" fits, "Case 40000"
    /// is an overflow.
    /// </summary>
    int JumpUnlessPair(Operator op, Operand left, Expression expression)
    {
        Operand right;
        if (left.Type.Kind == VbaKind.Single && Known(expression) is { kind: VbaKind.Double, Number: > float.MaxValue or < float.MinValue } large)
            right = Constant(new VbaValue { kind = VbaKind.Single, bits = BitConverter.DoubleToInt64Bits(large.Number > 0 ? double.PositiveInfinity : double.NegativeInfinity) }, DataType.Of(VbaKind.Single));
        else if (!left.Type.IsVariant)
            right = ReadAs(expression, left.Type);
        else
            right = Read(expression);
        if (NoValue(right, expression))
            return EmitJump(Op.Jump);
        CheckNothing(right, expression);
        var quick = MayBeObject(left.Type) || MayBeObject(right.Type) ? Op.None : Quick(op, left.Type, right.Type, DataType.Boolean);
        if (quick != Op.None)
            return EmitJump(quick == Op.CompareL ? Op.JumpUnlessL : Op.JumpUnlessD, left.Slot, right.Slot, (int)op);
        return EmitJump(Op.JumpIfNot, EmitPair(op, left, right, null).Slot);
    }

    void CompileOnJump(OnJumpStatement jump)
    {
        var selector = ReadAs(jump.Selector, DataType.Long);
        var places = new int[jump.Labels.Count];
        for (var i = 0; i < places.Length; i++)
        {
            if (Knows(jump.Labels[i], jump))
                jumps.Add((0, places, i, jump.Labels[i]));
        }
        links.Add(places);
        Emit(Op.JumpTo, links.Count - 1, selector.Slot, jump.Kind == JumpKind.GoSub ? 1 : 0);
    }

    // ---- Loops

    void CompileFor(ForStatement loop)
    {
        Begin(loop.Start, (loop.Step ?? loop.To).End);
        var place = Locate(loop.Variable);
        var type = place.Type;
        if (place.Kind is PlaceKind.Value or PlaceKind.Call or PlaceKind.FieldOf)
            Note(place.Kind == PlaceKind.Value ? VbaErrorCode.ExpectedVariable : VbaErrorCode.VariableRequired, loop.Variable);
        else if (!type.IsVariant && (type.IsArray || type.IsRecord || type.IsObject || type.Kind is VbaKind.String or VbaKind.Boolean))
        {
            Note(VbaErrorCode.TypeMismatch, loop.Variable);
            type = DataType.Variant;
        }
        CheckInUse(place, loop.Variable);
        // What it counts to and by how much is worked out once, before the variable gets its first value, and kept when all of it is known: with an
        // error in it and "On Error Resume Next" the body runs once, for the limit is 0 then.
        var limit = Hidden(type, 2);
        var first = Temps(3);
        ReadBound(loop.From, first);
        ReadBound(loop.To, first + 1);
        if (loop.Step != null)
            ReadBound(loop.Step, first + 2);
        if (type.IsVariant)
            Emit(Op.ForReady, first, loop.Step != null ? 1 : 0, limit);
        else
        {
            Emit(Op.Move, limit, first + 1);
            if (loop.Step != null)
                Emit(Op.Move, limit + 1, first + 2);
        }
        var single = loop.Step == null ? 2 : 0;
        StoreRaw(place, first);
        top = firstTemp;
        var isSlot = place.Kind == PlaceKind.Slot;
        var test = Here;
        var current = isSlot ? place.A : Load(place).Slot;
        Emit(Op.ForTest, current, 0, limit, single);
        var body = Here;
        top = firstTemp;
        loops.Add((true, []));
        if (place.Variable != null)
            place.Variable.LoopDepth++;
        CompileBlock(loop.Body);
        if (place.Variable != null)
            place.Variable.LoopDepth--;
        CheckNext(loop.NextVariable, loop.Variable);
        BeginFoot(loop.Start, loop.FootStart, loop.FootEnd);
        if (isSlot && type.Kind is VbaKind.Long or VbaKind.Integer)
            Emit(Op.ForNextL, current, body, limit, single | (type.Kind == VbaKind.Integer ? 1 : 0));
        else if (isSlot && type.Kind == VbaKind.Double)
            Emit(Op.ForNextD, current, body, limit, single);
        else
        {
            if (!isSlot)
                place = Locate(loop.Variable);
            var value = isSlot ? place.A : Temp();
            if (!isSlot)
                Emit(Op.Move, value, Load(place).Slot);
            Emit(Op.ForAdd, value, 0, limit, single | (type.IsVariant ? 0 : 1));
            if (!isSlot)
                StoreRaw(place, value);
            Emit(Op.JumpBack, test);
        }
        Land(test + (isSlot ? 0 : FindTest(test)));
        EndLoop();

        // A bound is of the variable's type; for a Variant all three have one that is found when they are known.
        void ReadBound(Expression expression, int slot)
        {
            if (!type.IsVariant)
            {
                ReadInto(expression, type, slot);
                return;
            }
            var mark = top;
            var value = Read(expression);
            NoValue(value, expression);
            if (MayBeObject(value.Type) && !value.IsPlain)
                Emit(Op.Value, slot, value.Slot, value.Type.IsObject ? 2 : 1);
            else
                Emit(Op.Move, slot, value.Slot);
            top = mark;
        }

        int FindTest(int from)
        {
            var at = from;
            while (code[at].Op != Op.ForTest)
                at++;
            return at - from;
        }
    }

    void CheckInUse(Place place, Node variable)
    {
        if (place.Variable is { LoopDepth: > 0 })
            Note(VbaErrorCode.ForVariableInUse, variable);
    }

    /// <summary>Next may name the variable of its loop, and no other.</summary>
    void CheckNext(Expression? next, Expression variable)
    {
        if (next == null || (next is NameExpression a && variable is NameExpression b ? a.Name.Equals(b.Name, StringComparison.OrdinalIgnoreCase) : next.GetType() == variable.GetType()))
            return;
        // A name nobody knows is that error first.
        if (next is not NameExpression { Bracketed: false } name || Find(name.Name) != null || !module.IsExplicit)
            Note(VbaErrorCode.InvalidNextVariable, next);
        else
            Note(VbaErrorCode.VariableNotDefined, next, name.Name);
    }

    void EndLoop()
    {
        foreach (var exit in loops[^1].Exits)
            Land(exit);
        loops.RemoveAt(loops.Count - 1);
        top = firstTemp;
    }

    void CompileForEach(ForEachStatement loop)
    {
        Begin(loop.Start, loop.Group.End);
        var place = Locate(loop.Variable);
        CheckInUse(place, loop.Variable);
        var source = Locate(loop.Group);
        var group = Load(source);
        if (place.Kind is PlaceKind.Value or PlaceKind.Call or PlaceKind.FieldOf)
            Note(place.Kind == PlaceKind.Value ? VbaErrorCode.ExpectedVariable : VbaErrorCode.VariableRequired, loop.Variable);
        else if (group.Type.IsArray && !place.Type.IsVariant)
            Note(VbaErrorCode.ForEachArrayVariable, loop.Variable);
        else if (!MayBeObject(place.Type))
            Note(VbaErrorCode.ForEachVariable, loop.Variable);
        if (!group.Type.IsArray && !MayBeObject(group.Type))
            Note(VbaErrorCode.ForEachGroup, loop.Group);
        else if (place.Type.IsVariant && group.Type.Element is { } element && (element.IsRecord || element.FixedLength > 0))
            Note(VbaErrorCode.ForEachTypeArray, loop.Group);
        // The slot behind that of the walk is for what it goes over, where only it has that: what a call gave lives until the procedure ends or comes here again.
        var walk = Hidden(count: 2);
        walks.Add(walk);
        Emit(Op.Move, walk, Constant(VbaValue.Empty).Slot);
        Emit(Op.EachStart, walk, group.Slot, group.IsFresh ? 1 : 0);
        top = firstTemp;
        var direct = place.Kind == PlaceKind.Slot && place.Type.IsVariant && !Counts;
        var none = Take();
        var body = Here;
        loops.Add((true, []));
        if (place.Variable != null)
            place.Variable.LoopDepth++;
        var walked = place.Variable != source.Variable && source.Variable is { Type.IsVariant: true, IsWalked: false } ? source.Variable : null;
        if (walked != null)
            walked.IsWalked = true;
        CompileBlock(loop.Body);
        if (walked != null)
            walked.IsWalked = false;
        if (place.Variable != null)
            place.Variable.LoopDepth--;
        CheckNext(loop.NextVariable, loop.Variable);
        // Next takes the next item itself: where the walk did not begin, for there was an error, the body ran once and this is error 92.
        BeginFoot(loop.Start, loop.FootStart, loop.FootEnd);
        var end = Take();
        Emit(Op.JumpBack, body);
        // Behind the last item the variable is empty.
        Land(none);
        Land(end);
        if (!direct)
            Store(Constant(place.Type.IsObject ? VbaValue.Nothing : VbaValue.Empty).Slot);
        EndLoop();
        Emit(Op.Release, walk);

        int Take()
        {
            var item = direct ? place.A : Temp();
            Emit(Op.EachNext, item, walk);
            var at = Here - 1;
            if (!direct)
                Store(item);
            top = firstTemp;
            return at;
        }

        void Store(int item)
        {
            if (place.Kind is not (PlaceKind.Slot or PlaceKind.Reference or PlaceKind.Module or PlaceKind.Field))
                place = Locate(loop.Variable);
            if (place.Type.IsObject)
                EmitSet(place, new Operand(item, DataType.Variant, true), loop.Variable, loop.Variable);
            else if (place.Kind == PlaceKind.Slot)
                Emit(Counts ? Op.MoveCounted : Op.Move, place.A, item);
            else
                StoreRaw(place, item);
        }
    }

    void CompileDo(DoStatement loop)
    {
        var start = Here;
        var exit = -1;
        if (loop.Condition != null && !loop.AtEnd)
        {
            Begin(loop.Start, loop.Condition.End);
            exit = loop.IsUntil ? JumpWhere(loop.Condition) : JumpUnless(loop.Condition);
            top = firstTemp;
        }
        else
            Begin(loop.Start, loop.Start + 2);
        loops.Add((false, []));
        CompileBlock(loop.Body);
        BeginFoot(loop.Start, loop.FootStart, loop.End);
        if (loop.Condition != null && loop.AtEnd)
        {
            exit = loop.IsUntil ? JumpWhere(loop.Condition) : JumpUnless(loop.Condition);
            top = firstTemp;
        }
        Emit(Op.JumpBack, start);
        if (exit >= 0)
            Land(exit);
        EndLoop();
    }

    /// <summary>Jumps where a condition holds.</summary>
    int JumpWhere(Expression condition)
    {
        var value = Worth(Read(condition));
        NoValue(value, condition);
        return EmitJump(Op.JumpIf, value.Slot);
    }

    void CompileWith(WithStatement with)
    {
        Begin(with.Start, with.Target.End);
        var target = ReadTarget(with.Target);
        var type = target.Type;
        if (type.IsArray || !type.IsRecord && !MayBeObject(type))
            Note(VbaErrorCode.WithObject, with.Target);
        var kept = new Operand(Hidden(type.IsRecord ? DataType.Variant : type), type);
        if (type.IsRecord)
            Emit(Op.Move, kept.Slot, target.Slot);
        else if (type.IsVariant && !Counts)
            // What is no object is an error only where a member of it is asked for.
            Emit(Op.Move, kept.Slot, target.Slot);
        else
            Emit(Counts ? Op.SetCounted : Op.SetObject, kept.Slot, target.Slot, -1, type.IsVariant ? 2 : 0);
        top = firstTemp;
        withs.Add(kept);
        CompileBlock(with.Body);
        withs.RemoveAt(withs.Count - 1);
        Begin(with.FootStart, with.End);
        Emit(Op.Release, kept.Slot);
    }

    // ---- Events

    void CompileRaiseEvent(RaiseEventStatement raised)
    {
        if (module.Events.GetValueOrDefault(raised.Name) is not { } known)
        {
            Note(VbaErrorCode.EventNotFound, raised, raised.Name);
            Discard(raised.Arguments, DataType.Variant);
            return;
        }
        if (Match(known.Parameters, known.Parameters.Length, raised.Arguments, raised) is not { } matched)
        {
            Discard(raised.Arguments, DataType.Variant);
            return;
        }
        var counter = Temp();
        Emit(Op.Move, counter, Constant(0).Slot);
        var first = Temps(matched.Length);
        for (var i = 0; i < matched.Length; i++)
            EmitArgument(known.Parameters[i], matched[i]!, first + i);
        Temps(FirstParameter + matched.Length);
        Emit(Op.RaiseEvent, first, Link(known), counter, matched.Length);
    }

    // ---- Texts

    void CompileMid(MidStatement mid)
    {
        var place = AsVariable(Locate(mid.Target));
        if (place.Type.Kind is not (VbaKind.String or VbaKind.Variant) || place.Kind is PlaceKind.Value)
        {
            Note(place.Kind == PlaceKind.Value ? VbaErrorCode.ExpectedVariable : VbaErrorCode.TypeMismatch, mid.Target);
            return;
        }
        if (!IsVariable(place, mid.Target))
            return;
        var numbers = Temps(2);
        ReadInto(mid.From, DataType.Long, numbers);
        if (mid.Length != null)
            ReadInto(mid.Length, DataType.Long, numbers + 1);
        else
            Emit(Op.Move, numbers + 1, Constant(VbaValue.Missing).Slot);
        var value = ReadAs(mid.Value, DataType.Text);
        var text = Temp();
        var there = Coerce(Load(place), DataType.Text, mid.Target);
        Emit(Op.Move, text, there.Slot);
        Emit(Op.StoreMid, text, value.Slot, numbers, mid.Bytes ? 1 : 0);
        EmitLet(place, new Operand(text, DataType.Text, true), mid.Target, mid.Value);
    }

    /// <summary>Whether a variable of a type is nothing but its bytes: no object, no Variant, no text or array that stands elsewhere. Only such types can be copied into another with LSet.</summary>
    static bool IsData(DataType type) => type.IsArray ? type.Bounds != null && IsData(type.Element!) : type.IsRecord ? type.Record!.Fields.TrueForAll(f => IsData(f.Type)) : !type.IsObject && !type.IsVariant && (type.Kind != VbaKind.String || type.FixedLength > 0);

    void CompileAlign(AlignStatement align)
    {
        var place = AsVariable(Locate(align.Target));
        if (place.Type.IsRecord)
        {
            // LSet copies the bytes of one user-defined type into another.
            var source = Read(align.Value);
            if (align.Right)
                Note(VbaErrorCode.TextRequired, align.Target);
            else if (!source.Type.IsRecord || source.Type.Record != place.Type.Record && !(IsData(source.Type) && IsData(place.Type)))
                Note(VbaErrorCode.TypeMismatch, align.Value);
            else if (source.Type.Record == place.Type.Record)
                Emit(Op.CopyRecord, Load(place).Slot, source.Slot);
            else
                CallFile("CopyBytes", align, [Load(place), source]);
            return;
        }
        if (place.Type.Kind is not (VbaKind.String or VbaKind.Variant) || place.Kind is PlaceKind.Value)
        {
            Note(VbaErrorCode.TextRequired, align.Target);
            return;
        }
        if (!IsVariable(place, align.Target))
            return;
        var value = ReadAs(align.Value, DataType.Text);
        var there = Coerce(Load(place), DataType.Text, align.Target);
        var text = Temp();
        Emit(Op.Move, text, there.Slot);
        Emit(Op.Align, text, value.Slot, align.Right ? 1 : 0);
        EmitLet(place, new Operand(text, DataType.Text, true), align.Target, align.Value);
    }

    // ---- Files and printing: statements that are calls

    /// <summary>Calls one of the functions behind the statements for files; they take values and convert them themselves.</summary>
    Operand CallFile(string name, Node place, Operand[] arguments)
    {
        var member = FileStatements.Module.Find(name) ?? throw new InvalidOperationException(name);
        var frame = Temps(FirstParameter + arguments.Length);
        for (var i = 0; i < arguments.Length; i++)
            Emit(Op.Move, frame + FirstParameter + i, arguments[i].Slot);
        Emit(Op.CallLibrary, frame, Link(member), (int)VbaMemberKinds.Method, arguments.Length);
        top = frame + 1;
        return new Operand(frame, member.Result, true, true);
    }

    Operand Whole(Expression? expression) => expression == null ? Constant(VbaValue.Missing) : ReadAs(expression, DataType.Long);

    void CompileFile(Statement statement)
    {
        switch (statement)
        {
            case PrintStatement print:
                // Only a form or the immediate window has something to print on without a file.
                if (print.IsPlain && !isLine)
                    Note(VbaErrorCode.MethodWithoutObject, print);
                CompilePrint(print);
                break;
            case OpenStatement open:
                CallFile("OpenFile", open, [ReadAs(open.Path, DataType.Text), ReadAs(open.File, DataType.Integer), Constant((int)open.Mode), Constant((int)open.Access), Constant((int)open.Lock), Whole(open.Length)]);
                break;
            case CloseStatement close:
                if (close.Files.Count == 0)
                    CallFile("CloseFiles", close, []);
                foreach (var file in close.Files)
                {
                    CallFile("CloseFiles", close, [ReadAs(file, DataType.Integer)]);
                    top = firstTemp;
                }
                break;
            case FileStatement file:
                CompileFile(file);
                break;
            default:
                Note(VbaErrorCode.Syntax, statement);
                break;
        }
    }

    /// <summary>
    /// Whether something can be read into a place; else that is noted. (A place nobody knows was noted already.) The public variable of an object is a property to others, and none.
    /// </summary>
    bool IsVariable(Place place, Expression expression)
    {
        if (place.Kind is not (PlaceKind.None or PlaceKind.Value or PlaceKind.Call or PlaceKind.FieldOf))
            return true;
        if (place.Kind != PlaceKind.None)
            Note(VbaErrorCode.VariableRequired, expression);
        return false;
    }

    /// <summary>Whether a variable of a type is an object, or a user-defined type with one in it: such are not written to files.</summary>
    static bool HoldsObject(DataType type) => type.IsArray ? HoldsObject(type.Element!) : type.IsObject || type.IsRecord && type.Record!.Fields.Exists(f => HoldsObject(f.Type));

    /// <summary>All values are worked out before the first is printed (measured): what a function called among them prints itself stands before them, and nothing is printed where one fails.</summary>
    void CompilePrint(PrintStatement print)
    {
        var member = FileStatements.Module.Find(print.IsWrite ? "WriteItems" : "PrintItems")!;
        var items = print.Items;
        var count = 2 + 2 * items.Count;
        var frame = Temps(FirstParameter + count);
        var next = frame + FirstParameter;
        // Whether the file is open is looked at before the values are.
        var file = print.File == null ? Constant(VbaValue.Missing) : ReadAs(print.File, DataType.Integer);
        Put(file);
        if (print.File != null)
        {
            var mark = top;
            CallFile("NeedFile", print, [new Operand(next - 1, DataType.Integer)]);
            top = mark;
        }
        Put(Constant(items.Count == 0 || items[^1].Sign == '\0'));
        foreach (var item in items)
        {
            Put(Constant((int)item.Kind | item.Sign << 8));
            var value = item.Value == null ? Constant(VbaValue.Missing) : item.Kind == PrintItemKind.Value ? Plain(Read(item.Value)) : ReadAs(item.Value, DataType.Integer);
            if (item.Value != null)
                NoValue(value, item.Value);
            Put(value);
        }
        Emit(Op.CallLibrary, frame, Link(member), (int)VbaMemberKinds.Method, count);
        top = frame;

        void Put(Operand operand)
        {
            Emit(Op.Move, next++, operand.Slot);
            top = frame + FirstParameter + count;
        }
    }

    void CompileFile(FileStatement statement)
    {
        if (statement.Kind == FileKind.Rename)
        {
            CallFile("RenameFile", statement, [ReadAs(statement.File, DataType.Text), ReadAs(statement.Arguments[0]!, DataType.Text)]);
            return;
        }
        var number = ReadAs(statement.File, DataType.Integer);
        if (!number.IsConstant)
        {
            var kept = Hidden(DataType.Integer);
            Emit(Op.Move, kept, number.Slot);
            number = number with { Slot = kept };
        }
        var arguments = statement.Arguments;
        switch (statement.Kind)
        {
            case FileKind.Seek:
                var target = Read(arguments[0]!);
                if (!NoValue(target, arguments[0]!))
                    CallFile("SeekFile", statement, [number, Plain(target)]);
                break;
            case FileKind.Width:
                CallFile("SetWidth", statement, [number, ReadAs(arguments[0]!, DataType.Long)]);
                break;
            case FileKind.Lock or FileKind.Unlock:
                CallFile("LockFile", statement, [number, Whole(arguments.ElementAtOrDefault(0)), Whole(arguments.ElementAtOrDefault(1)), Constant(statement.Kind == FileKind.Unlock)]);
                break;
            case FileKind.LineInput:
            {
                var line = CallFile("ReadLine", statement, [number]);
                var place = AsVariable(Locate(arguments[0]!));
                if (IsVariable(place, arguments[0]!))
                {
                    if (place.Type.Kind is not (VbaKind.String or VbaKind.Variant))
                        Note(VbaErrorCode.TypeMismatch, arguments[0]!);
                    else
                        EmitLet(place, line, arguments[0]!, statement);
                }
                break;
            }
            case FileKind.Input:
                foreach (var argument in arguments)
                {
                    top = firstTemp;
                    var place = AsVariable(Locate(argument!));
                    if (!IsVariable(place, argument!))
                        continue;
                    if (place.Type.IsRecord || place.Type.IsObject)
                    {
                        Note(VbaErrorCode.TypeMismatch, argument!);
                        continue;
                    }
                    // Of an array Office says nothing before it runs: then nothing that is read is one.
                    if (place.Type.IsArray)
                    {
                        CallFile("ReadItem", statement, [number, Constant((int)VbaKind.Array)]);
                        continue;
                    }
                    // One that takes any value is Empty where nothing is left to read.
                    if (place.Type.IsVariant)
                        EmitLet(place, Constant(default), argument!, statement);
                    var item = CallFile("ReadItem", statement, [number, Constant((int)place.Type.Kind)]);
                    EmitLet(place, item, argument!, statement);
                }
                break;
            case FileKind.Get or FileKind.Put:
            {
                var position = arguments[0] == null ? Constant(VbaValue.Missing) : Plain(Read(arguments[0]!));
                var place = Locate(arguments[1]!);
                if (statement.Kind == FileKind.Get)
                    place = AsVariable(place);
                if (statement.Kind == FileKind.Get && !IsVariable(place, arguments[1]!))
                    break;
                // An array of objects is refused when it runs.
                if (!(place.Type.IsArray && place.Type.Element!.IsObject) && HoldsObject(place.Type))
                {
                    Note(VbaErrorCode.InvalidUseOfObject, arguments[1]!);
                    break;
                }
                var slot = Temp();
                if (place.Type.IsArray || place.Type.IsRecord || statement.Kind == FileKind.Put || !Refer(place, slot))
                    Emit(Op.Move, slot, Load(place).Slot);
                CallFile(statement.Kind == FileKind.Get ? "GetItem" : "PutItem", statement, [number, position, new Operand(slot, DataType.Variant), Constant((int)(place.Type.IsVariant || place.Type.Kind is VbaKind.Empty or VbaKind.Null ? RecordForm.Variant : place.Type.FixedLength > 0 || place.Type.Bounds != null ? RecordForm.Fixed : RecordForm.Plain))]);
                break;
            }
        }
    }
}
