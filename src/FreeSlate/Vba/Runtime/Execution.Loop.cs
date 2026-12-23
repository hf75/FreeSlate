using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

sealed partial class Execution
{
    /// <summary>What an operand names: a slot of the frame, or a constant where it is below 0.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    static ref VbaValue At(ref VbaValue slots, VbaValue[] constants, int operand) =>
        ref operand >= 0 ? ref Unsafe.Add(ref slots, operand) : ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(constants), ~operand);

    /// <summary>A number of a plain type (whole, Single, Double, Date, Boolean) as a Double.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    static double Real(in VbaValue value) => value.kind is VbaKind.Double or VbaKind.Single or VbaKind.Date ? BitConverter.Int64BitsToDouble(value.bits) : value.bits;

    /// <summary>Whether two values are numbers whose sum is a Double for sure, and quickly made: a Double, and one or a whole number beside it.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    static bool AreReal(VbaKind a, VbaKind b) => a == VbaKind.Double && b is VbaKind.Double or VbaKind.Integer or VbaKind.Long || b == VbaKind.Double && a is VbaKind.Integer or VbaKind.Long;

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    static void Put(ref VbaValue slot, double number)
    {
        if (!double.IsFinite(number))
            throw VbaErrors.Overflowed();
        slot.kind = VbaKind.Double;
        slot.bits = BitConverter.DoubleToInt64Bits(number);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    static void Put(ref VbaValue slot, VbaKind kind, long bits)
    {
        slot.kind = kind;
        slot.bits = bits;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    static void PutLong(ref VbaValue slot, long number)
    {
        if ((int)number != number)
            throw VbaErrors.Overflowed();
        slot.kind = VbaKind.Long;
        slot.bits = number;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    static void PutInteger(ref VbaValue slot, long number)
    {
        if ((short)number != number)
            throw VbaErrors.Overflowed();
        slot.kind = VbaKind.Integer;
        slot.bits = number;
    }

    static bool Holds(int op, long a, long b) => (Operator)op switch
    {
        Operator.Equal => a == b, Operator.NotEqual => a != b, Operator.Less => a < b, Operator.Greater => a > b, Operator.LessOrEqual => a <= b, _ => a >= b,
    };

    static bool Holds(int op, double a, double b) => (Operator)op switch
    {
        Operator.Equal => a == b, Operator.NotEqual => a != b, Operator.Less => a < b, Operator.Greater => a > b, Operator.LessOrEqual => a <= b, _ => a >= b,
    };

    /// <summary>
    /// Runs the instructions from where the innermost frame stands until the run ends, has to wait, or its time is up. An error comes out as
    /// an exception; <see cref="Execute"/> looks who handles it.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    Halt Loop()
    {
    enter:
        ref var now = ref frames[count - 1];
        var procedure = now.Procedure;
        var code = procedure.Code;
        var constants = procedure.Constants;
        var links = procedure.Links;
        ref var slots = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(stack.Slots), now.Base);
        var pc = now.Pc;
        Instruction i;
        int spare;
        if (now.HasPending)
        {
            now.HasPending = false;
            i = now.Pending;
            at = pc;
            goto again;
        }
    next:
        i = code[pc++];
        at = pc;
    again:
        switch (i.Op)
        {
            case Op.None:
                goto next;

            // ---- Values and variables

            case Op.Move:
                Unsafe.Add(ref slots, i.A) = At(ref slots, constants, i.B);
                goto next;
            case Op.Value:
            {
                // Given to a function of a library, Nothing stays what it is: most say error 91 of it, Int, Fix, Abs and Round error 13.
                ref var from = ref At(ref slots, constants, i.B);
                if (from.kind == VbaKind.Object && (from.o != null || i.C != 1))
                    goto resolveFirst;
                Unsafe.Add(ref slots, i.A) = from;
                goto next;
            }
            case Op.Let:
            {
                ref var from = ref At(ref slots, constants, i.B);
                if (from.kind == VbaKind.Object)
                    goto resolveFirst;
                Unsafe.Add(ref slots, i.A) = from.kind == VbaKind.Array && i.C == 0 ? VbaValue.Array(Unsafe.As<VbaArray>(from.o!).Copy()) : from;
                goto next;
            }
            case Op.CopyValue:
            {
                ref var from = ref At(ref slots, constants, i.B);
                Unsafe.Add(ref slots, i.A) = from.kind == VbaKind.Array ? VbaValue.Array(Unsafe.As<VbaArray>(from.o!).Copy()) : from;
                goto next;
            }
            case Op.SetObject:
            {
                ref var from = ref At(ref slots, constants, i.B);
                CheckObject(from, i.C < 0 ? null : links[i.C], i.D);
                Unsafe.Add(ref slots, i.A) = from;
                goto next;
            }
            case Op.Convert:
            {
                ref var from = ref At(ref slots, constants, i.B);
                ref var to = ref Unsafe.Add(ref slots, i.A);
                var kind = (VbaKind)i.C;
                if (from.kind == kind)
                    to = from;
                else if (kind == VbaKind.Double && from.kind is VbaKind.Long or VbaKind.Integer)
                    Put(ref to, VbaKind.Double, BitConverter.DoubleToInt64Bits(from.bits));
                else if (kind == VbaKind.Long && from.kind == VbaKind.Integer)
                    Put(ref to, VbaKind.Long, from.bits);
                else if (from.kind == VbaKind.Object)
                    goto resolveFirst;
                else
                    to = region.Convert(from, kind);
                goto next;
            }
            case Op.Fit:
                Unsafe.Add(ref slots, i.A) = VbaValue.RawText(Fit(At(ref slots, constants, i.B), i.C));
                goto next;
            case Op.LoadModule:
                Unsafe.Add(ref slots, i.A) = Unsafe.As<VbaValue[]>(links[i.B])[i.C];
                goto next;
            case Op.StoreModule:
                if (i.D != 0)
                    machine.Replace(ref Unsafe.As<VbaValue[]>(links[i.B])[i.C], At(ref slots, constants, i.A));
                else
                    Unsafe.As<VbaValue[]>(links[i.B])[i.C] = At(ref slots, constants, i.A);
                goto next;
            case Op.LoadField:
                Unsafe.Add(ref slots, i.A) = Unsafe.As<VbaInstance>(Unsafe.Add(ref slots, ProcedureCompiler.MeSlot).o!).Fields[i.C];
                goto next;
            case Op.StoreField:
                if (i.D != 0)
                    machine.Replace(ref Unsafe.As<VbaInstance>(Unsafe.Add(ref slots, ProcedureCompiler.MeSlot).o!).Fields[i.C], At(ref slots, constants, i.A));
                else
                    Unsafe.As<VbaInstance>(Unsafe.Add(ref slots, ProcedureCompiler.MeSlot).o!).Fields[i.C] = At(ref slots, constants, i.A);
                goto next;
            case Op.LoadFieldOf:
            {
                var made = InstanceOf(Unsafe.Add(ref slots, i.B));
                if (made.Class == links[i.D])
                {
                    ref var to = ref Unsafe.Add(ref slots, i.A);
                    to = made.Fields[i.C];
                    // To others the variable is a property: an array in it is a copy, and what is put into that is lost ("c.List(1) = 5").
                    if (to.kind == VbaKind.Array)
                        to.high = 1;
                    goto next;
                }
                now.Pc = pc;
                GetImplemented(made, (ProgramModule)links[i.D], i.C, now.Base + i.A);
                goto enter;
            }
            case Op.StoreFieldOf:
            {
                var made = InstanceOf(Unsafe.Add(ref slots, i.A));
                var type = links[i.D >> 1];
                if (made.Class == type)
                {
                    if ((i.D & 1) != 0)
                        machine.Replace(ref made.Fields[i.C], At(ref slots, constants, i.B));
                    else
                        made.Fields[i.C] = At(ref slots, constants, i.B);
                    goto next;
                }
                now.Pc = pc;
                LetImplemented(made, (ProgramModule)type, i.C, At(ref slots, constants, i.B));
                goto enter;
            }
            case Op.LoadReference:
            {
                ref var place = ref Unsafe.Add(ref slots, i.B);
                Unsafe.Add(ref slots, i.A) = place.kind == VbaKind.Reference ? ByReference.Load(place) : place;
                goto next;
            }
            case Op.StoreReference:
            {
                ref var place = ref Unsafe.Add(ref slots, i.A);
                if (place.kind == VbaKind.Reference && place.high == (int)VbaKind.Object && At(ref slots, constants, i.B).kind != VbaKind.Object)
                {
                    now.Pc = pc;
                    if (LetThrough(ByReference.Load(place).AsObject, At(ref slots, constants, i.B)) == Step.Waits)
                        return Halt.Waiting;
                    goto enter;
                }
                if (i.D != 0)
                    machine.Replace(ref place, At(ref slots, constants, i.B));
                else if (place.kind == VbaKind.Reference)
                    ByReference.Store(place, At(ref slots, constants, i.B));
                else
                    place = At(ref slots, constants, i.B);
                goto next;
            }
            case Op.ReferToSlot:
            {
                ref var place = ref Unsafe.Add(ref slots, i.B);
                ref var to = ref Unsafe.Add(ref slots, i.A);
                to = place.kind == VbaKind.Reference ? place : ByReference.To(stack, now.Base + i.B, (VbaKind)i.C);
                if (i.B >= procedure.FirstTemp)
                    to.scale = 1;
                goto next;
            }
            case Op.ReferToModule:
                Unsafe.Add(ref slots, i.A) = ByReference.To(Unsafe.As<VbaValue[]>(links[i.B]), i.C, (VbaKind)i.D);
                goto next;
            case Op.ReferToField:
                Unsafe.Add(ref slots, i.A) = ByReference.To(Unsafe.As<VbaInstance>(Unsafe.Add(ref slots, ProcedureCompiler.MeSlot).o!).Fields, i.C, (VbaKind)i.D);
                goto next;
            case Op.ReferToRecordField:
                Unsafe.Add(ref slots, i.A) = ByReference.To(Unsafe.Add(ref slots, i.B).RecordValue.fields, i.C, (VbaKind)i.D);
                goto next;
            case Op.ReferToElement:
            {
                var array = Unsafe.As<VbaArray>(Unsafe.Add(ref slots, i.B).o!);
                Unsafe.Add(ref slots, i.A) = array.Refer(PositionOf(array, ref Unsafe.Add(ref slots, i.C), i.D));
                goto next;
            }
            case Op.StoreWithEvents:
                Listen(i.A < 0 ? null : InstanceOf(Unsafe.Add(ref slots, i.A)), Unsafe.As<ProgramModule>(links[i.D]), i.C, At(ref slots, constants, i.B));
                goto next;

            // ---- Records and arrays

            case Op.LoadRecordField:
                Unsafe.Add(ref slots, i.A) = Unsafe.Add(ref slots, i.B).RecordValue.fields[i.C];
                goto next;
            case Op.StoreRecordField:
                if (i.D != 0)
                    machine.Replace(ref Unsafe.Add(ref slots, i.A).RecordValue.fields[i.C], At(ref slots, constants, i.B));
                else
                    Unsafe.Add(ref slots, i.A).RecordValue.fields[i.C] = At(ref slots, constants, i.B);
                goto next;
            case Op.CopyRecord:
                CopyRecord(Unsafe.Add(ref slots, i.A).RecordValue, At(ref slots, constants, i.B).RecordValue);
                goto next;
            case Op.CopyArray:
            {
                ref var from = ref At(ref slots, constants, i.B);
                if (from.kind == VbaKind.Object)
                    goto resolveFirst;
                CopyArray(Unsafe.As<VbaArray>(Unsafe.Add(ref slots, i.A).o!), from, i.C != 0);
                goto next;
            }
            case Op.LoadElement:
            {
                var array = Unsafe.As<VbaArray>(Unsafe.Add(ref slots, i.B).o!);
                var position = array.Position((int)At(ref slots, constants, i.C).bits);
                ref var to = ref Unsafe.Add(ref slots, i.A);
                if (array.type.Kind == VbaKind.Double)
                    Put(ref to, VbaKind.Double, BitConverter.DoubleToInt64Bits(Unsafe.As<double[]>(array.data)[position]));
                else if (array.type.Kind == VbaKind.Long)
                    Put(ref to, VbaKind.Long, Unsafe.As<int[]>(array.data)[position]);
                else
                    to = array.Get(position);
                goto next;
            }
            case Op.LoadElements:
            {
                var array = Unsafe.As<VbaArray>(Unsafe.Add(ref slots, i.B).o!);
                Unsafe.Add(ref slots, i.A) = array.Get(PositionOf(array, ref Unsafe.Add(ref slots, i.C), i.D));
                goto next;
            }
            case Op.StoreElement:
            {
                var array = Unsafe.As<VbaArray>(Unsafe.Add(ref slots, i.A).o!);
                var position = array.Position((int)At(ref slots, constants, i.C).bits);
                ref var from = ref At(ref slots, constants, i.B);
                if (array.type.Kind == VbaKind.Double)
                    Unsafe.As<double[]>(array.data)[position] = from.Number;
                else if (array.type.Kind == VbaKind.Long)
                    Unsafe.As<int[]>(array.data)[position] = (int)from.bits;
                else if (from.kind != VbaKind.Object && array.IsObjectsPlace(position))
                {
                    now.Pc = pc;
                    if (LetThrough(array.Get(position).AsObject, from) == Step.Waits)
                        return Halt.Waiting;
                    goto enter;
                }
                else
                {
                    if (i.D != 0)
                        machine.Exchange(array.Get(position), from);
                    array.SetRaw(position, from);
                }
                goto next;
            }
            case Op.StoreElements:
            {
                var array = Unsafe.As<VbaArray>(Unsafe.Add(ref slots, i.A).o!);
                var position = PositionOf(array, ref Unsafe.Add(ref slots, i.C), i.D & 0xFF);
                ref var from = ref At(ref slots, constants, i.B);
                if (i.D > 0xFF)
                    machine.Exchange(array.Get(position), from);
                array.SetRaw(position, from);
                goto next;
            }
            case Op.Dimension:
                Dimension(Unsafe.As<VbaArray>(Unsafe.Add(ref slots, i.B).o!), ref Unsafe.Add(ref slots, i.C), i.D, i.A != 0);
                goto next;
            case Op.DimensionVariant:
                DimensionVariant(ref Unsafe.Add(ref slots, i.B), (VariantBounds)links[i.A], ref Unsafe.Add(ref slots, i.C), i.D);
                goto next;
            case Op.Erase:
                Erase(Unsafe.Add(ref slots, i.A));
                goto next;
            case Op.MakeArray:
                Unsafe.Add(ref slots, i.A) = VbaValue.Array(VbaArray.Of(MemoryMarshal.CreateReadOnlySpan(ref Unsafe.Add(ref slots, i.B), i.C)));
                goto next;

            // ---- Operators

            case Op.AddL:
                PutLong(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B).bits + At(ref slots, constants, i.C).bits);
                goto next;
            case Op.SubtractL:
                PutLong(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B).bits - At(ref slots, constants, i.C).bits);
                goto next;
            case Op.MultiplyL:
                PutLong(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B).bits * At(ref slots, constants, i.C).bits);
                goto next;
            case Op.IntegerDivideL:
            {
                var by = At(ref slots, constants, i.C).bits;
                if (by == 0)
                    throw VbaErrors.Raise(VbaErrors.DivisionByZero);
                PutLong(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B).bits / by);
                goto next;
            }
            case Op.ModuloL:
            {
                var by = At(ref slots, constants, i.C).bits;
                if (by == 0)
                    throw VbaErrors.Raise(VbaErrors.DivisionByZero);
                PutLong(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B).bits % by);
                goto next;
            }
            case Op.AddI:
                PutInteger(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B).bits + At(ref slots, constants, i.C).bits);
                goto next;
            case Op.SubtractI:
                PutInteger(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B).bits - At(ref slots, constants, i.C).bits);
                goto next;
            case Op.MultiplyI:
                PutInteger(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B).bits * At(ref slots, constants, i.C).bits);
                goto next;
            case Op.AddD:
                Put(ref Unsafe.Add(ref slots, i.A), Real(At(ref slots, constants, i.B)) + Real(At(ref slots, constants, i.C)));
                goto next;
            case Op.SubtractD:
                Put(ref Unsafe.Add(ref slots, i.A), Real(At(ref slots, constants, i.B)) - Real(At(ref slots, constants, i.C)));
                goto next;
            case Op.MultiplyD:
                Put(ref Unsafe.Add(ref slots, i.A), Real(At(ref slots, constants, i.B)) * Real(At(ref slots, constants, i.C)));
                goto next;
            case Op.DivideD:
            {
                var (x, by) = (Real(At(ref slots, constants, i.B)), Real(At(ref slots, constants, i.C)));
                if (by == 0)
                    throw x == 0 ? VbaErrors.Overflowed() : VbaErrors.Raise(VbaErrors.DivisionByZero);
                Put(ref Unsafe.Add(ref slots, i.A), x / by);
                goto next;
            }
            case Op.Add:
            {
                ref var x = ref At(ref slots, constants, i.B);
                ref var y = ref At(ref slots, constants, i.C);
                if (AreReal(x.kind, y.kind))
                    Put(ref Unsafe.Add(ref slots, i.A), Real(x) + Real(y));
                else if (x.kind == VbaKind.Object && x.o != null)
                    goto resolveFirst;
                else if (y.kind == VbaKind.Object && y.o != null)
                    goto resolveSecond;
                else
                    Unsafe.Add(ref slots, i.A) = VbaOperators.Add(x, y, false, region);
                goto next;
            }
            case Op.Subtract:
            {
                ref var x = ref At(ref slots, constants, i.B);
                ref var y = ref At(ref slots, constants, i.C);
                if (AreReal(x.kind, y.kind))
                    Put(ref Unsafe.Add(ref slots, i.A), Real(x) - Real(y));
                else if (x.kind == VbaKind.Object && x.o != null)
                    goto resolveFirst;
                else if (y.kind == VbaKind.Object && y.o != null)
                    goto resolveSecond;
                else
                    Unsafe.Add(ref slots, i.A) = VbaOperators.Binary(Operator.Subtract, x, y, false, region, false);
                goto next;
            }
            case Op.Multiply:
            {
                ref var x = ref At(ref slots, constants, i.B);
                ref var y = ref At(ref slots, constants, i.C);
                if (AreReal(x.kind, y.kind))
                    Put(ref Unsafe.Add(ref slots, i.A), Real(x) * Real(y));
                else if (x.kind == VbaKind.Object && x.o != null)
                    goto resolveFirst;
                else if (y.kind == VbaKind.Object && y.o != null)
                    goto resolveSecond;
                else
                    Unsafe.Add(ref slots, i.A) = VbaOperators.Binary(Operator.Multiply, x, y, false, region, false);
                goto next;
            }
            case Op.Binary:
            {
                ref var x = ref At(ref slots, constants, i.B);
                ref var y = ref At(ref slots, constants, i.C);
                if (x.kind == VbaKind.Object && x.o != null)
                    goto resolveFirst;
                if (y.kind == VbaKind.Object && y.o != null)
                    goto resolveSecond;
                Unsafe.Add(ref slots, i.A) = VbaOperators.Binary((Operator)(i.D & 0xFF), x, y, (i.D & 256) != 0, region, (i.D & 512) != 0);
                goto next;
            }
            case Op.Compare:
            {
                ref var x = ref At(ref slots, constants, i.B);
                ref var y = ref At(ref slots, constants, i.C);
                if (x.kind == VbaKind.Object && x.o != null)
                    goto resolveFirst;
                if (y.kind == VbaKind.Object && y.o != null)
                    goto resolveSecond;
                if (x.kind == y.kind && x.kind is VbaKind.Double)
                    Put(ref Unsafe.Add(ref slots, i.A), VbaKind.Boolean, Holds(i.D & 0xFF, x.Number, y.Number) ? -1 : 0);
                else if (x.kind == y.kind && x.kind is VbaKind.Long or VbaKind.Integer)
                    Put(ref Unsafe.Add(ref slots, i.A), VbaKind.Boolean, Holds(i.D & 0xFF, x.bits, y.bits) ? -1 : 0);
                else
                    Unsafe.Add(ref slots, i.A) = VbaOperators.Compare((Operator)(i.D & 0xFF), x, y, (Declared)((i.D >> 8 & 1) | (i.D >> 9 & 2)), region, (i.D & 512) != 0);
                goto next;
            }
            case Op.CompareL:
                Put(ref Unsafe.Add(ref slots, i.A), VbaKind.Boolean, Holds(i.D, At(ref slots, constants, i.B).bits, At(ref slots, constants, i.C).bits) ? -1 : 0);
                goto next;
            case Op.CompareD:
                Put(ref Unsafe.Add(ref slots, i.A), VbaKind.Boolean, Holds(i.D, Real(At(ref slots, constants, i.B)), Real(At(ref slots, constants, i.C))) ? -1 : 0);
                goto next;
            case Op.Concatenate:
            {
                ref var x = ref At(ref slots, constants, i.B);
                ref var y = ref At(ref slots, constants, i.C);
                if (x.kind == VbaKind.Object && x.o != null)
                    goto resolveFirst;
                if (y.kind == VbaKind.Object && y.o != null)
                    goto resolveSecond;
                Unsafe.Add(ref slots, i.A) = x.kind == VbaKind.String && y.kind == VbaKind.String ? VbaValue.RawText((i.D & Growing) != 0 ? GrownText.Join(x.o, y.o) : VbaOperators.Join(x.o, y.o)) : VbaOperators.Concatenate(x, y, region, (i.D & Growing) != 0);
                goto next;
            }
            case Op.Not:
            {
                ref var x = ref At(ref slots, constants, i.B);
                if (x.kind == VbaKind.Boolean)
                    Put(ref Unsafe.Add(ref slots, i.A), VbaKind.Boolean, ~x.bits);
                else if (x.kind == VbaKind.Object && x.o != null)
                    goto resolveFirst;
                else
                    Unsafe.Add(ref slots, i.A) = VbaOperators.Not(x, region);
                goto next;
            }
            case Op.NotArray:
                Unsafe.Add(ref slots, i.A) = NotOf(At(ref slots, constants, i.B));
                goto next;
            case Op.Negate:
            {
                ref var x = ref At(ref slots, constants, i.B);
                if (x.kind == VbaKind.Double)
                    Put(ref Unsafe.Add(ref slots, i.A), VbaKind.Double, BitConverter.DoubleToInt64Bits(-x.Number));
                else if (x.kind == VbaKind.Object && x.o != null)
                    goto resolveFirst;
                else
                    Unsafe.Add(ref slots, i.A) = VbaOperators.Negate(x, i.D != 0, region);
                goto next;
            }
            case Op.Is:
                Put(ref Unsafe.Add(ref slots, i.A), VbaKind.Boolean, Same(At(ref slots, constants, i.B), At(ref slots, constants, i.C)) ? -1 : 0);
                goto next;
            case Op.TypeOf:
                Put(ref Unsafe.Add(ref slots, i.A), VbaKind.Boolean, IsOf(At(ref slots, constants, i.B), i.C < 0 ? null : links[i.C]) ? -1 : 0);
                goto next;

            // ---- Where it goes on

            case Op.Jump:
                pc = i.A;
                goto next;
            case Op.JumpBack:
                pc = i.A;
                if (--budget >= 0)
                    goto next;
                goto look;
            case Op.JumpIf:
            {
                ref var x = ref At(ref slots, constants, i.B);
                if (x.kind == VbaKind.Object)
                    goto resolveFirst;
                if (x.kind == VbaKind.Boolean ? x.bits != 0 : IsTrue(x))
                    pc = i.A;
                goto next;
            }
            case Op.JumpIfNot:
            {
                ref var x = ref At(ref slots, constants, i.B);
                if (x.kind == VbaKind.Object)
                    goto resolveFirst;
                if (!(x.kind == VbaKind.Boolean ? x.bits != 0 : IsTrue(x)))
                    pc = i.A;
                goto next;
            }
            case Op.JumpUnlessL:
                if (!Holds(i.D, At(ref slots, constants, i.B).bits, At(ref slots, constants, i.C).bits))
                    pc = i.A;
                goto next;
            case Op.JumpUnlessD:
                if (!Holds(i.D, Real(At(ref slots, constants, i.B)), Real(At(ref slots, constants, i.C))))
                    pc = i.A;
                goto next;
            case Op.JumpTo:
            {
                var places = (int[])links[i.A];
                var which = At(ref slots, constants, i.B).bits;
                if (which is < 0 or > 255)
                    throw VbaErrors.Invalid();
                if (which == 0 || which > places.Length)
                    goto next;
                if (i.C != 0)
                    PushReturn(ref now, pc);
                pc = places[which - 1];
                goto next;
            }
            case Op.ForReady:
                StartFor(ref Unsafe.Add(ref slots, i.A), i.B != 0, ref Unsafe.Add(ref slots, i.C));
                goto next;
            case Op.ForTest:
                if (IsBeyond(Unsafe.Add(ref slots, i.A), Unsafe.Add(ref slots, i.C), i.D != 0 ? One : Unsafe.Add(ref slots, i.C + 1)))
                    pc = i.B;
                goto next;
            case Op.ForAdd:
                if (Unsafe.Add(ref slots, i.C + 1).IsMissing)
                    throw VbaErrors.Raise(VbaErrors.LoopNotReady);
                Unsafe.Add(ref slots, i.A) = Advance(Unsafe.Add(ref slots, i.A), (i.D & 2) != 0 ? One : Unsafe.Add(ref slots, i.C + 1), (i.D & 1) != 0);
                goto next;
            case Op.ForNextL:
            {
                ref var value = ref Unsafe.Add(ref slots, i.A);
                var step = (i.D & 2) != 0 ? 1 : Unsafe.Add(ref slots, i.C + 1).bits;
                var following = value.bits + step;
                if ((i.D & 1) != 0 ? (short)following != following : (int)following != following)
                    throw VbaErrors.Overflowed();
                value.bits = following;
                if (step >= 0 ? following > Unsafe.Add(ref slots, i.C).bits : following < Unsafe.Add(ref slots, i.C).bits)
                    goto next;
                pc = i.B;
                if (--budget >= 0)
                    goto next;
                goto look;
            }
            case Op.ForNextD:
            {
                ref var value = ref Unsafe.Add(ref slots, i.A);
                var step = i.D != 0 ? 1 : Unsafe.Add(ref slots, i.C + 1).Number;
                var following = value.Number + step;
                Put(ref value, following);
                if (step >= 0 ? following > Unsafe.Add(ref slots, i.C).Number : following < Unsafe.Add(ref slots, i.C).Number)
                    goto next;
                pc = i.B;
                if (--budget >= 0)
                    goto next;
                goto look;
            }
            case Op.Unlocked:
                if (Unsafe.Add(ref slots, i.A).o is VbaArray { locks: > 0 })
                    throw VbaErrors.Raise(VbaErrors.ArrayLocked);
                goto next;
            case Op.EachStart:
                now.Pc = pc;
                StartEach(At(ref slots, constants, i.B), now.Base + i.A, i.C != 0);
                goto enter;
            case Op.EachNext:
                if (NextOf(ref Unsafe.Add(ref slots, i.B), ref Unsafe.Add(ref slots, i.A)))
                    goto next;
                pc = i.C;
                goto next;

            // ---- Calls

            case Op.Call:
            {
                now.Pc = pc;
                Enter(Unsafe.As<Procedure>(links[i.B]), now.Base + i.A, -1);
                if (i.C != 0)
                    frames[count - 1].Order = PlaceOf(now.Base + i.C, i.D);
                if (--budget >= 0)
                    goto enter;
                pc = 0;
                now = ref frames[count - 1];
                goto look;
            }
            case Op.CallMethod:
            {
                now.Pc = pc;
                var called = Unsafe.As<Procedure>(links[i.B]);
                var made = InstanceOf(Unsafe.Add(ref slots, i.A + ProcedureCompiler.MeSlot));
                if (made.Class != called.Module)
                    called = Implementation(made, called);
                Enter(called, now.Base + i.A, -1);
                if (i.C != 0)
                    frames[count - 1].Order = PlaceOf(now.Base + i.C, i.D);
                if (--budget >= 0)
                    goto enter;
                pc = 0;
                now = ref frames[count - 1];
                goto look;
            }
            case Op.CallHost:
                now.Pc = pc;
                if (CallHost(Unsafe.As<VbaTypeMember>(links[i.B]), (VbaMemberKinds)i.C, now.Base + i.A, i.D))
                    goto enter;
                return Halt.Waiting;
            case Op.CallLibrary:
                now.Pc = pc;
                if (Invoke(Unsafe.As<VbaTypeMember>(links[i.B]), (VbaMemberKinds)i.C, null, now.Base + i.A, i.D))
                    goto enter;
                return Halt.Waiting;
            case Op.CallLate:
                now.Pc = pc;
                if (CallLate(i, now.Base) == Step.Waits)
                    return Halt.Waiting;
                goto enter;
            case Op.CallDefault:
                now.Pc = pc;
                if (CallDefault(i, now.Base) == Step.Waits)
                    return Halt.Waiting;
                goto enter;
            case Op.CallDeclared:
                now.Pc = pc;
                if (CallDeclared((DeclareSymbol)links[i.B], now.Base + i.A, i.D))
                    goto enter;
                return Halt.Waiting;
            case Op.Evaluate:
                Unsafe.Add(ref slots, i.A) = Evaluate(i.B < 0 ? null : ObjectOf(At(ref slots, constants, i.B)), (string)links[i.C]);
                goto next;
            case Op.New:
                now.Pc = pc;
                if (Make((IObjectType)links[i.B], ref Unsafe.Add(ref slots, i.A), false, PlaceOf(now.Base + i.A, i.D)))
                    goto enter;
                goto next;
            case Op.EnsureNew:
                if (Unsafe.Add(ref slots, i.A).o != null)
                    goto next;
                now.Pc = pc;
                if (Make((IObjectType)links[i.B], ref Unsafe.Add(ref slots, i.A), i.D != 0))
                    goto enter;
                goto next;
            case Op.DefaultInstance:
            {
                now.Pc = pc;
                var type = (ProgramModule)links[i.B];
                if (type.DefaultInstance is { IsTerminated: false } there)
                {
                    Unsafe.Add(ref slots, i.A) = VbaValue.Object(there);
                    goto next;
                }
                var entered = Make(type, ref Unsafe.Add(ref slots, i.A), true);
                type.DefaultInstance = (VbaInstance)Unsafe.Add(ref slots, i.A).o!;
                if (entered)
                    goto enter;
                goto next;
            }
            case Op.Global:
                Unsafe.Add(ref slots, i.A) = VbaValue.Object(machine.GlobalOf((VbaLibrary)links[i.B]));
                goto next;
            case Op.RaiseEvent:
                now.Pc = pc;
                if (NextHandler((EventSymbol)links[i.B], ref Unsafe.Add(ref slots, i.C), now.Base + i.A, i.D))
                    goto enter;
                goto next;
            case Op.Return:
                now.Pc = pc;
                if (Leave())
                    return Halt.Done;
                goto enter;
            case Op.GoSub:
                PushReturn(ref now, pc);
                pc = i.A;
                goto next;
            case Op.ReturnSub:
                if (now.GoSubs == 0)
                    throw VbaErrors.Raise(VbaErrors.ReturnWithoutGoSub);
                now.GoSubs--;
                pc = goSubs[--goSubCount];
                goto next;

            // ---- Errors and the rest

            case Op.OnError:
                SetHandler(ref now, i.A);
                goto next;
            case Op.Resume:
                pc = Resume(ref now, i.A, i.B);
                goto next;
            case Op.Raise:
                throw RaiseNumber((int)At(ref slots, constants, i.A).bits);
            case Op.Stop:
                now.Pc = pc;
                stands = VbaPauseReason.Stop;
                return Halt.Paused;
            case Op.End:
                throw new ProgramEnded();
            case Op.Assert:
            {
                ref var x = ref At(ref slots, constants, i.B);
                if (x.kind == VbaKind.Object)
                    goto resolveFirst;
                if (IsTrue(x))
                    goto next;
                now.Pc = pc;
                stands = VbaPauseReason.Assert;
                return Halt.Paused;
            }
            case Op.StoreMid:
                StoreMid(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B), Unsafe.Add(ref slots, i.C), Unsafe.Add(ref slots, i.C + 1), i.D != 0);
                goto next;
            case Op.Align:
                Align(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B), i.C != 0);
                goto next;

            // ---- With objects counted

            case Op.MoveCounted:
                machine.Replace(ref Unsafe.Add(ref slots, i.A), At(ref slots, constants, i.B));
                goto next;
            case Op.LetCounted:
            {
                ref var from = ref At(ref slots, constants, i.B);
                if (from.kind == VbaKind.Object)
                    goto resolveFirst;
                machine.Replace(ref Unsafe.Add(ref slots, i.A), from.kind == VbaKind.Array && i.C == 0 ? VbaValue.Array(Unsafe.As<VbaArray>(from.o!).Copy()) : from);
                goto next;
            }
            case Op.SetCounted:
            {
                ref var from = ref At(ref slots, constants, i.B);
                CheckObject(from, i.C < 0 ? null : links[i.C], i.D);
                machine.Replace(ref Unsafe.Add(ref slots, i.A), from);
                goto next;
            }
            case Op.Release:
                Release(ref Unsafe.Add(ref slots, i.A));
                goto next;
            case Op.Sweep:
                MemoryMarshal.CreateSpan(ref Unsafe.Add(ref slots, i.A), i.B).Clear();
                if (now.LetGo is not { IsEmpty: false })
                    goto next;
                // After Class_Terminate it comes here again, until nothing is left to end.
                now.Pc = pc - 1;
                if (Sweep())
                    goto enter;
                goto next;

            default:
                if ((i.Op & Op.Pause) == 0)
                    throw new InvalidOperationException($"The machine does not know {i.Op}.");
                if (StandsHere(pc - 1))
                {
                    now.Pc = pc - 1;
                    return Halt.Paused;
                }
                i.Op &= ~Op.Pause;
                goto again;
        }

    resolveFirst:
        // An object where a value is needed stands for what its default member gives: that comes into one of the frame's spare slots, and
        // the instruction is done with it. The member may be a procedure of the program, or have to wait.
        spare = procedure.FrameSize - 1;
        {
            var target = (VbaObject?)At(ref slots, constants, i.B).o;
            var isVariant = i.B < procedure.FirstTemp && !(i.Op == Op.Value && i.C == 2);
            i.B = spare;
            now.Pending = i;
            now.HasPending = true;
            now.Pc = pc;
            if (StartDefault(target, now.Base + spare, !isVariant) == Step.Waits)
                return Halt.Waiting;
            goto enter;
        }
    resolveSecond:
        spare = procedure.FrameSize - 2;
        {
            var target = (VbaObject?)At(ref slots, constants, i.C).o;
            var isVariant = i.C < procedure.FirstTemp;
            i.C = spare;
            now.Pending = i;
            now.HasPending = true;
            now.Pc = pc;
            if (StartDefault(target, now.Base + spare, !isVariant) == Step.Waits)
                return Halt.Waiting;
            goto enter;
        }
    look:
        // Once in a while it looks whether it should stop or let others work.
        now.Pc = pc;
        at = pc;
        if (Look())
            return Halt.Sliced;
        goto enter;
    }
}
