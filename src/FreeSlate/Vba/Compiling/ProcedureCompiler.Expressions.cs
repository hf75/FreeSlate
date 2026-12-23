using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

sealed partial class ProcedureCompiler
{
    /// <summary>Where the expression that is worked out next should put what it gives, if it is of the type there.</summary>
    (int Slot, DataType Type)? wanted;

    /// <summary>The slot for what an operator gives: the variable it is for, where nothing has to be done to it on the way.</summary>
    int Target((int Slot, DataType Type)? into, DataType result)
    {
        if (into is { } place && !result.IsObject && !result.IsArray && !result.IsRecord && (place.Type.IsVariant && !Counts || place.Type.Kind == result.Kind && place.Type.FixedLength == 0 && !place.Type.IsVariant))
            return place.Slot;
        return Temp();
    }

    /// <summary>Works out an expression and says where its value is: a variable's own slot, a constant, or a slot for it alone.</summary>
    Operand Read(Expression expression)
    {
        var into = wanted;
        wanted = null;
        if (!System.Runtime.CompilerServices.RuntimeHelpers.TryEnsureSufficientExecutionStack())
        {
            Note(VbaErrorCode.TooComplex, expression);
            return Constant(VbaValue.Empty);
        }
        switch (expression)
        {
            case LiteralExpression literal:
                return Constant(literal.Value);
            case NameExpression or MemberExpression or IndexExpression or MeExpression:
                return Load(Locate(expression));
            case ParenthesizedExpression parenthesized:
            {
                // Parentheses make a value of an object: "f (range)" hands on what is in the cell.
                var inner = Read(parenthesized.Inner);
                return inner.Type.IsObject && parenthesized.Inner is NewExpression ? Worth(inner, expression) : MayBeObject(inner.Type) ? Plain(inner) : inner;
            }
            case UnaryExpression unary:
                return ReadUnary(unary, into);
            case BinaryExpression binary:
                return ReadBinary(binary, into);
            case NewExpression made:
                return ReadNew(made);
            case TypeOfExpression typeOf:
                return ReadTypeOf(typeOf);
            case AddressOfExpression:
                Note(VbaErrorCode.InvalidUseOfAddressOf, expression);
                return Constant(0);
            default:
                Note(VbaErrorCode.Syntax, expression);
                return Constant(VbaValue.Empty);
        }
    }

    static bool MayBeObject(DataType type) => type.IsVariant || type.IsObject;

    /// <summary>What an object's default member gives; every other value as it is.</summary>
    Operand Plain(Operand value)
    {
        if (!MayBeObject(value.Type) || value.IsPlain)
            return value;
        var slot = Temp();
        Emit(Op.Value, slot, value.Slot, value.Type.IsObject ? 2 : 0);
        return new Operand(slot, DataType.Variant, value.IsFresh, true, value.IsKept);
    }

    /// <summary>An operand whose type is an object's as what that is worth: of Nothing that is error 91, of a Variant that holds Nothing it is for the operator to say.</summary>
    Operand Worth(Operand value) => value.Type.IsObject && !IsNothing(value) ? Plain(value) : value;

    /// <summary>The same where an operator, a typed variable or a parameter needs the value: a class whose default member cannot do without arguments, as Collection's Item, has none.</summary>
    Operand Worth(Operand value, Node place)
    {
        if (!value.Type.IsObject || IsNothing(value) || !DefaultAsks(value.Type))
            return Worth(value);
        Note(VbaErrorCode.ArgumentNotOptional, place);
        return Constant(0);
    }

    static bool DefaultAsks(DataType type) => type.Class switch
    {
        VbaType host => host.Default?.ParameterList is { } parameters && Array.Exists(parameters, p => !p.IsOptional && !p.IsParamArray),
        ProgramModule own => (own.DefaultMember?.Get ?? own.DefaultMember?.Call)?.Parameters is { } parameters && Array.Exists(parameters, p => !p.IsOptional && !p.IsParamArray),
        _ => false,
    };

    /// <summary>Whether it is the word Nothing.</summary>
    bool IsNothing(Operand value) => value.IsConstant && constants[~value.Slot].IsNothing;

    /// <summary>Works an expression out as one of a type, as an assignment to a variable of it does.</summary>
    Operand ReadAs(Expression expression, DataType type)
    {
        if (expression is LiteralExpression or UnaryExpression { Operand: LiteralExpression } && !type.IsVariant && !type.IsObject && !type.IsArray && !type.IsRecord && type.FixedLength == 0 && Known(expression) is { } value && (type.Kind != VbaKind.String || value.kind is VbaKind.Integer or VbaKind.Long or VbaKind.LongLong))
        {
            // As a text "1.5" and "True" are written as the region of the run says: that is not known here.
            try
            {
                return Constant(VbaRegion.English.Convert(value, type.Kind), type);
            }
            catch (VbaException)
            {
                // It fails when the program runs, as every other value that does not fit.
            }
        }
        wanted = null;
        return Coerce(Read(expression), type, expression);
    }

    static VbaValue? Known(Expression expression)
    {
        try
        {
            return expression switch
            {
                LiteralExpression { Value: { kind: not (VbaKind.String or VbaKind.Object or VbaKind.Null) } value } => value,
                UnaryExpression { Operator: Operator.Negate, Operand: LiteralExpression { Value: { kind: not (VbaKind.String or VbaKind.Object or VbaKind.Null) } value } } => VbaOperators.Negate(value, true, VbaRegion.English),
                _ => (VbaValue?)null,
            };
        }
        catch (VbaException)
        {
            return null;
        }
    }

    /// <summary>Works an expression out into a slot, as one of a type.</summary>
    void ReadInto(Expression expression, DataType type, int slot)
    {
        var mark = top;
        var literal = expression is LiteralExpression;
        Operand value;
        if (!literal && type.FixedLength == 0)
        {
            wanted = (slot, type);
            value = Coerce(Read(expression), type, expression, slot);
        }
        else
            value = ReadAs(expression, type);
        if (value.Slot != slot)
            Emit(Op.Move, slot, value.Slot);
        top = Math.Max(mark, slot + 1 <= mark ? mark : slot + 1);
    }

    /// <summary>Makes a value one of a type; what never can become one is an error.</summary>
    Operand Coerce(Operand value, DataType type, Node place, int into = -1)
    {
        var from = value.Type;
        if (type.IsVariant)
            return value;
        if (type.IsObject)
            return CoerceObject(value, type, place, into);
        // An array of bytes is a text where one is needed: "s = b".
        if (IsNothing(value))
        {
            Note(VbaErrorCode.InvalidUseOfObject, place);
            return Constant(type.IsArray || type.IsRecord ? VbaValue.Empty : type.Initial, type);
        }
        if ((from.IsArray || type.IsArray || from.IsRecord || type.IsRecord) && !(from.IsBytes && type.Kind == VbaKind.String))
        {
            if (from.IsVariant && type.IsArray || type.IsRecord && from.Record == type.Record && type.Record != null || type.IsArray && from.IsArray && from.Element!.Kind == type.Element!.Kind)
                return value;
            Note(VbaErrorCode.TypeMismatch, place);
            return Constant(type.IsArray || type.IsRecord ? VbaValue.Empty : type.Initial, type);
        }
        if (type.FixedLength > 0)
        {
            var fitted = into >= 0 ? into : Temp();
            var text = from.Kind == VbaKind.String ? value : Converted(value, DataType.Text, -1, place);
            Emit(Op.Fit, fitted, text.Slot, type.FixedLength);
            return new Operand(fitted, type, true);
        }
        if (from.Kind == type.Kind)
            return value;
        return Converted(value, type, into, place);
    }

    Operand Converted(Operand value, DataType type, int into, Node place)
    {
        var slot = into >= 0 ? into : Temp();
        value = Worth(value, place);
        Emit(Op.Convert, slot, value.Slot, (int)type.Kind);
        return new Operand(slot, type, true);
    }

    Operand CoerceObject(Operand value, DataType type, Node place, int into)
    {
        var from = value.Type;
        if (IsNothing(value))
            return value;
        if (!from.IsObject && !from.IsVariant)
        {
            Note(VbaErrorCode.TypeMismatch, place);
            return value;
        }
        if (from.IsObject && (type.Class == null || from.Class == type.Class))
            return value;
        // Whether an object is one of the class is known when the program runs: what a variable of another class holds may be both.
        var slot = into >= 0 ? into : Temp();
        Emit(Op.SetObject, slot, value.Slot, type.Class == null ? -1 : Link(type.Class));
        return new Operand(slot, type);
    }

    // ---- Operators

    Operand ReadUnary(UnaryExpression unary, (int, DataType)? into)
    {
        if (Known(unary) is { } known)
            return Constant(known);
        var operand = Read(unary.Operand);
        if (operand.Type.IsArray && unary.Operator == Operator.Not)
        {
            // "Not Not a" is how programs ask whether an array has elements yet.
            var said = Temp();
            Emit(Op.NotArray, said, operand.Slot);
            return new Operand(said, DataType.Of(VbaKind.LongLong), true);
        }
        if (NoValue(operand, unary.Operand))
            return operand;
        CheckNothing(operand, unary.Operand);
        if (unary.Operator == Operator.Plus)
            return Plain(operand);
        operand = Worth(operand, unary.Operand);
        var type = operand.Type;
        var result = MayBeObject(type) ? DataType.Variant
            : unary.Operator == Operator.Not ? type.Kind is VbaKind.Boolean or VbaKind.Byte or VbaKind.Integer or VbaKind.LongLong ? type : type.Kind == VbaKind.Null ? DataType.Null : DataType.Long
            : type.Kind switch { VbaKind.Boolean or VbaKind.Byte or VbaKind.Empty => DataType.Integer, VbaKind.String => DataType.Double, _ => type };
        var slot = Target(into, result);
        Emit(unary.Operator == Operator.Not ? Op.Not : Op.Negate, slot, operand.Slot, 0, result.IsVariant ? 0 : 1);
        return new Operand(slot, result, true, true);
    }

    /// <summary>Whether something stands in an expression that has no value there: an array, a user-defined type.</summary>
    bool NoValue(Operand operand, Node place)
    {
        if (!operand.Type.IsArray && !operand.Type.IsRecord)
            return false;
        Note(VbaErrorCode.TypeMismatch, place);
        return true;
    }

    Operand ReadBinary(BinaryExpression binary, (int, DataType)? into)
    {
        // Sums and chains of "&" go to the left as deep as they are long: they are worked out one after the other.
        if (binary.Left is not BinaryExpression)
            return ReadPair(binary, IsLate(binary.Left, binary.Right) ? null : Read(binary.Left), into);
        var chain = new Stack<BinaryExpression>();
        Expression first = binary;
        while (first is BinaryExpression next)
        {
            chain.Push(next);
            first = next.Left;
        }
        Operand? value = IsLate(first, chain.Peek().Right) ? null : Read(first);
        while (chain.TryPop(out var step))
            value = ReadPair(step, value, chain.Count == 0 ? into : null);
        return value!.Value;
    }

    /// <summary>
    /// Whether an operand is read behind a call beside it: a variable, a field or an element that is a Variant is, so that "v + Change(v)" sees what the call made of v; one of
    /// a type of its own is not.
    /// </summary>
    bool IsLate(Expression operand, Expression beside)
    {
        while (operand is ParenthesizedExpression inner)
            operand = inner.Inner;
        return PeekType(operand) is { IsVariant: true } && MayCall(beside) && !MayCall(operand);
    }

    /// <summary>Both operands; the left one may be known already, null where it is to be read last.</summary>
    (Operand Left, Operand Right) ReadBoth(BinaryExpression binary, Operand? known)
    {
        if (known is not { } left)
        {
            var second = Read(binary.Right);
            return (Read(binary.Left), second);
        }
        // Any other variable that the right side may change is read before that.
        if (!left.IsConstant && !IsTemp(left.Slot) && MayCall(binary.Right))
        {
            var kept = Temp();
            Emit(Op.Move, kept, left.Slot);
            left = left with { Slot = kept };
        }
        return (left, Read(binary.Right));
    }

    Operand ReadPair(BinaryExpression binary, Operand? known, (int, DataType)? into)
    {
        var (left, right) = ReadBoth(binary, known);
        if (NoValue(left, binary.Left) || NoValue(right, binary.Right))
            return Constant(0);
        if (binary.Operator == Operator.Is)
        {
            if (!MayBeObject(left.Type) || !MayBeObject(right.Type))
                Note(VbaErrorCode.TypeMismatch, MayBeObject(left.Type) ? binary.Right : binary.Left);
            var same = Target(into, DataType.Boolean);
            Emit(Op.Is, same, left.Slot, right.Slot);
            return new Operand(same, DataType.Boolean, true);
        }
        CheckNothing(left, binary.Left);
        CheckNothing(right, binary.Right);
        return EmitPair(binary.Operator, Worth(left, binary.Left), Worth(right, binary.Right), into, binary.Grows);
    }

    /// <summary>Marks the operators of "s = s &amp; a &amp; b": what a loop joins to a text so is not to cost the whole text each time.</summary>
    static void MarkGrowth(Expression target, Expression value)
    {
        if (value is not BinaryExpression { Operator: Operator.Concatenate or Operator.Add } last)
            return;
        var first = last;
        while (first.Left is BinaryExpression { Operator: Operator.Concatenate or Operator.Add } inner)
            first = inner;
        if (!AreSame(target, first.Left))
            return;
        for (var one = last; ; one = (BinaryExpression)one.Left)
        {
            one.Grows = true;
            if (one == first)
                return;
        }

        // It is only about speed: that "a(f())" may be another element each time does not matter.
        static bool AreSame(Expression a, Expression b) => (a, b) switch
        {
            (NameExpression x, NameExpression y) => x.Name.Equals(y.Name, StringComparison.OrdinalIgnoreCase),
            (MemberExpression x, MemberExpression y) => x.Name.Equals(y.Name, StringComparison.OrdinalIgnoreCase) && (x.Target == null && y.Target == null || x.Target != null && y.Target != null && AreSame(x.Target, y.Target)),
            (IndexExpression x, IndexExpression y) => AreSame(x.Target, y.Target),
            (MeExpression, MeExpression) => true,
            _ => false,
        };
    }

    /// <summary>Nothing is no operand of anything but Is.</summary>
    void CheckNothing(Operand operand, Node place)
    {
        if (IsNothing(operand))
            Note(VbaErrorCode.InvalidUseOfObject, place);
    }

    Operand EmitPair(Operator op, Operand left, Operand right, (int, DataType)? into, bool grows = false)
    {
        var (x, y) = (left.Type, right.Type);
        // An object stands for the value of its default member: the machine asks for it where it meets one.
        if (MayBeObject(x) || MayBeObject(y))
            return EmitVariants(op, left, right, into, grows);
        var result = ResultOf(op, x.Kind, y.Kind);
        var slot = Target(into, result);
        var quick = Quick(op, x, y, result);
        if (quick != Op.None)
            Emit(quick, slot, left.Slot, right.Slot, quick is Op.CompareL or Op.CompareD ? (int)op : 0);
        // Two texts are joined by "+" as by "&".
        else if (op == Operator.Concatenate || op == Operator.Add && x.Kind == VbaKind.String && y.Kind == VbaKind.String)
            Emit(Op.Concatenate, slot, left.Slot, right.Slot, grows ? Execution.Growing : 0);
        else
            Emit(IsComparison(op) ? Op.Compare : Op.Binary, slot, left.Slot, right.Slot, (int)op | 256 | (IsComparison(op) ? 1024 : 0) | (module.ComparesText ? 512 : 0));
        return new Operand(slot, result, true);
    }

    Operand EmitVariants(Operator op, Operand left, Operand right, (int, DataType)? into, bool grows)
    {
        var known = MayBeObject(left.Type) ? right.Type : left.Type;
        // A Variant beside something that is a number for sure gives no Null only where the Variant is none.
        var result = op == Operator.Concatenate && !MayBeObject(known) && known.Kind != VbaKind.Null ? DataType.Text : DataType.Variant;
        var slot = Target(into, result);
        var quick = op switch { Operator.Add => Op.Add, Operator.Subtract => Op.Subtract, Operator.Multiply => Op.Multiply, Operator.Concatenate => Op.Concatenate, _ => IsComparison(op) ? Op.Compare : Op.Binary };
        var declared = !IsComparison(op) ? 0 : MayBeObject(left.Type) ? MayBeObject(right.Type) ? 0 : 1024 : 256;
        Emit(quick, slot, left.Slot, right.Slot, (int)op | (module.ComparesText ? 512 : 0) | declared | (grows && quick == Op.Concatenate ? Execution.Growing : 0));
        return new Operand(slot, result, true, true);
    }

    static bool IsComparison(Operator op) => op is Operator.Equal or Operator.NotEqual or Operator.Less or Operator.Greater or Operator.LessOrEqual or Operator.GreaterOrEqual;

    /// <summary>The instruction for two numbers of known types, None where there is no quick one.</summary>
    static Op Quick(Operator op, DataType x, DataType y, DataType result)
    {
        // Double with any number a double holds: Decimal and Currency are read otherwise.
        var doubles = (x.Kind is VbaKind.Double || y.Kind is VbaKind.Double) && IsPlainNumber(x.Kind) && IsPlainNumber(y.Kind);
        switch (op)
        {
            case Operator.Add or Operator.Subtract or Operator.Multiply:
                var by = (int)op - (int)Operator.Add;
                if (doubles)
                    return (Op)((int)Op.AddD + by);
                return result.Kind switch { VbaKind.Long => (Op)((int)Op.AddL + by), VbaKind.Integer => (Op)((int)Op.AddI + by), _ => Op.None };
            case Operator.Divide:
                return result.Kind == VbaKind.Double && IsPlainNumber(x.Kind) && IsPlainNumber(y.Kind) ? Op.DivideD : Op.None;
            case Operator.IntegerDivide:
                return result.Kind == VbaKind.Long && x.IsWhole && y.IsWhole ? Op.IntegerDivideL : Op.None;
            case Operator.Modulo:
                return result.Kind == VbaKind.Long && x.IsWhole && y.IsWhole ? Op.ModuloL : Op.None;
        }
        if (!IsComparison(op))
            return Op.None;
        // A Boolean beside a Byte and a Single beside a Double are compared as the narrower of the two.
        if (x.Kind != y.Kind && (x.Kind is VbaKind.Boolean or VbaKind.Byte && y.Kind is VbaKind.Boolean or VbaKind.Byte || x.Kind is VbaKind.Single or VbaKind.Double && y.Kind is VbaKind.Single or VbaKind.Double))
            return Op.None;
        return x.IsWhole && y.IsWhole ? Op.CompareL : IsPlainNumber(x.Kind) && IsPlainNumber(y.Kind) ? Op.CompareD : Op.None;
    }

    static bool IsPlainNumber(VbaKind kind) => kind is VbaKind.Double or VbaKind.Single or VbaKind.Long or VbaKind.Integer or VbaKind.Byte or VbaKind.Boolean;

    /// <summary>The type an operator gives for operands of declared types.</summary>
    static DataType ResultOf(Operator op, VbaKind x, VbaKind y)
    {
        if (x == VbaKind.Null || y == VbaKind.Null)
            return DataType.Variant;
        if (op == Operator.Concatenate)
            return DataType.Text;
        if (op == Operator.Power)
            return DataType.Double;
        if (IsComparison(op) || op == Operator.Like)
            return DataType.Boolean;
        if (op is Operator.Add && x == VbaKind.String && y == VbaKind.String)
            return DataType.Text;
        if (x == VbaKind.Empty || y == VbaKind.Empty || x == VbaKind.Error || y == VbaKind.Error)
            return DataType.Variant;
        if (op is Operator.Add or Operator.Subtract or Operator.Multiply or Operator.Divide)
        {
            if (x == VbaKind.Decimal || y == VbaKind.Decimal)
                return DataType.Of(VbaKind.Decimal);
            var single = x == VbaKind.Single && y is VbaKind.Single or VbaKind.Integer or VbaKind.Byte or VbaKind.Boolean || y == VbaKind.Single && x is VbaKind.Integer or VbaKind.Byte or VbaKind.Boolean;
            if (op == Operator.Divide)
                return single ? DataType.Of(VbaKind.Single) : DataType.Double;
            if (op != Operator.Multiply && (x == VbaKind.Date || y == VbaKind.Date))
                return op == Operator.Subtract && x == y ? DataType.Double : DataType.Of(VbaKind.Date);
            if (x == VbaKind.Currency || y == VbaKind.Currency)
            {
                var other = x == VbaKind.Currency ? y : x;
                return op != Operator.Multiply || other is VbaKind.Currency or VbaKind.Byte or VbaKind.Integer or VbaKind.Long or VbaKind.LongLong or VbaKind.Boolean ? DataType.Of(VbaKind.Currency) : DataType.Double;
            }
            if (single)
                return DataType.Of(VbaKind.Single);
            if (!IsWhole(x) || !IsWhole(y))
                return DataType.Double;
            return x == VbaKind.Byte && y == VbaKind.Byte ? DataType.Of(VbaKind.Byte) : Widest(x, y);
        }
        // Whole numbers: \ Mod And Or Xor Eqv Imp.
        if (x == VbaKind.Boolean && y == VbaKind.Boolean && op is not (Operator.IntegerDivide or Operator.Modulo) || x == VbaKind.Boolean && y == VbaKind.String && op is Operator.IntegerDivide or Operator.Modulo)
            return DataType.Boolean;
        if (x == VbaKind.Byte && y == VbaKind.Byte)
            return DataType.Of(VbaKind.Byte);
        return IsWhole(x) && IsWhole(y) ? Widest(x, y) : x == VbaKind.LongLong || y == VbaKind.LongLong ? DataType.Of(VbaKind.LongLong) : DataType.Long;

        static bool IsWhole(VbaKind kind) => kind is VbaKind.Byte or VbaKind.Integer or VbaKind.Long or VbaKind.LongLong or VbaKind.Boolean;

        static DataType Widest(VbaKind x, VbaKind y) =>
            x == VbaKind.LongLong || y == VbaKind.LongLong ? DataType.Of(VbaKind.LongLong) : x == VbaKind.Long || y == VbaKind.Long ? DataType.Long : DataType.Integer;
    }

    /// <summary>Whether working out an expression may change a variable: a call may.</summary>
    bool MayCall(Expression expression) => expression switch
    {
        LiteralExpression or MeExpression or NewExpression => false,
        NameExpression name => Find(name.Name) is not (VariableSymbol { Type.IsNew: false } or ConstantSymbol or VbaValue or null),
        ParenthesizedExpression inner => MayCall(inner.Inner),
        UnaryExpression unary => MayCall(unary.Operand),
        BinaryExpression binary => MayCall(binary.Left) || MayCall(binary.Right),
        MemberExpression { Bang: false, Target: { } target } when PeekType(target) is { IsRecord: true } => MayCall(target),
        IndexExpression { Target: NameExpression name } index when Find(name.Name) is var found && (found is VariableSymbol { Type.IsArray: true } || found is VbaTypeMember member && IsSimple(member))
            => index.Arguments.Exists(a => a.Value != null && MayCall(a.Value)),
        _ => true,
    };

    static bool IsSimple(VbaTypeMember member) => IsStandard(member) && Simple.Contains(member.Name);

    /// <summary>Whether it is a function of the library VBA.</summary>
    static bool IsStandard(VbaTypeMember member) => member.DeclaringType is { IsModule: true } module && module.Library == Library.VbaStandard.Library;

    /// <summary>
    /// Functions Excel's compiler works out in place, so that they are no calls (measured by which of two failing arguments is reported: "f(CLng("x"), 1 / 0)" is error 11, "f(Hex("x"), 1 / 0)" 13).
    /// CDec is a call.
    /// </summary>
    static readonly HashSet<string> Simple = new(StringComparer.OrdinalIgnoreCase)
    {
        "Abs", "CBool", "CByte", "CCur", "CDate", "CDbl", "CInt", "CLng", "CLngLng", "CLngPtr", "CSng", "CStr", "CVErr", "CVar", "Fix", "Int", "Len", "LenB", "Sgn", "LBound", "UBound", "StrComp",
    };

    /// <summary>New: an object in a slot of its own, or in that of the argument it is for.</summary>
    Operand ReadNew(NewExpression made, int slot = -1, int kind = 0)
    {
        var type = program.FindType(made.Type, module);
        if (type.Class == null)
        {
            // An unknown name has been noted.
            if (!type.IsVariant)
                Note(VbaErrorCode.NewInvalid, made.Type);
            return Constant(VbaValue.Nothing);
        }
        program.CheckCreatable(type.Class, made.Type, module);
        if (slot < 0)
            slot = Temp();
        Emit(Op.New, slot, Link(type.Class), 0, kind);
        return new Operand(slot, type, true);
    }

    Operand ReadTypeOf(TypeOfExpression typeOf)
    {
        var operand = Read(typeOf.Operand);
        var type = program.FindType(typeOf.Type, module);
        if (operand.Type.IsRecord)
            return Constant(VbaValue.Boolean(operand.Type.Record == type.Record));
        if (!MayBeObject(operand.Type))
            Note(VbaErrorCode.TypeMismatch, typeOf.Operand);
        var slot = Temp();
        Emit(Op.TypeOf, slot, operand.Slot, type.Class == null ? -1 : Link(type.Class));
        return new Operand(slot, DataType.Boolean, true);
    }

    // ---- Conditions

    /// <summary>Jumps where a condition does not hold; the jump lands where <see cref="Land(int)"/> says.</summary>
    int JumpUnless(Expression condition)
    {
        if (condition is BinaryExpression binary && IsComparison(binary.Operator))
        {
            var (left, right) = ReadBoth(binary, IsLate(binary.Left, binary.Right) ? null : Read(binary.Left));
            if (!NoValue(left, binary.Left) && !NoValue(right, binary.Right))
            {
                CheckNothing(left, binary.Left);
                CheckNothing(right, binary.Right);
                var quick = MayBeObject(left.Type) || MayBeObject(right.Type) ? Op.None : Quick(binary.Operator, left.Type, right.Type, DataType.Boolean);
                if (quick != Op.None)
                    return EmitJump(quick == Op.CompareL ? Op.JumpUnlessL : Op.JumpUnlessD, left.Slot, right.Slot, (int)binary.Operator);
                var holds = EmitPair(binary.Operator, Worth(left, binary.Left), Worth(right, binary.Right), null);
                return EmitJump(Op.JumpIfNot, holds.Slot);
            }
        }
        if (condition is UnaryExpression { Operator: Operator.Not } not && StaticType(not.Operand) == VbaKind.Boolean)
            return EmitJump(Op.JumpIf, Read(not.Operand).Slot);
        var value = Worth(Read(condition));
        NoValue(value, condition);
        return EmitJump(Op.JumpIfNot, value.Slot);
    }

    /// <summary>The kind of a variable or a comparison, None (Empty) for what would have to be worked out.</summary>
    VbaKind StaticType(Expression expression) => expression switch
    {
        ParenthesizedExpression inner => StaticType(inner.Inner),
        NameExpression name when Find(name.Name) is VariableSymbol variable => variable.Type.Kind,
        _ => VbaKind.Empty,
    };
}
