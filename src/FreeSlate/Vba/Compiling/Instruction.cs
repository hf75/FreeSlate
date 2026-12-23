namespace FreeSlate.Vba.Compiling;

/// <summary>
/// What the machine does. "A" is the slot of the frame a result goes to where nothing else is said; operands at B and C are slots, or
/// constants where they are below 0. L, I, D and S stand for Long, Integer, Double and String.
/// </summary>
enum Op : ushort
{
    /// <summary>Nothing is done.</summary>
    None,

    // ---- Values and variables

    /// <summary>A = B, as it is.</summary>
    Move,

    /// <summary>A = the plain value of B: what the default member gives where it is an object.</summary>
    Value,

    /// <summary>A = B for a Variant: the plain value, an array copied unless C is 1.</summary>
    Let,

    /// <summary>A = B, an array copied, an object as it is.</summary>
    CopyValue,

    /// <summary>A = the object B, checked against the class of link C, if there is one (-1 for none).</summary>
    SetObject,

    /// <summary>A = B converted to the kind C.</summary>
    Convert,

    /// <summary>A = B as a text of the fixed length C.</summary>
    Fit,

    /// <summary>A = variable C of the variables in link B; the other way round, D 1 where objects are counted.</summary>
    LoadModule, StoreModule,

    /// <summary>A = variable C of the object the procedure belongs to; the other way round.</summary>
    LoadField, StoreField,

    /// <summary>A = variable C of the object in B, declared as one of the class of link D; another class may implement it.</summary>
    LoadFieldOf,

    /// <summary>Variable C of the object in A = B; D is twice the number of the class's link, and 1 more where objects are counted.</summary>
    StoreFieldOf,

    /// <summary>A = what the parameter B refers to; the place of parameter A = B.</summary>
    LoadReference, StoreReference,

    /// <summary>A = a reference to slot B, whose variable has the kind C.</summary>
    ReferToSlot,

    /// <summary>A = a reference to variable C of link B, of the kind D.</summary>
    ReferToModule,

    /// <summary>A = a reference to the object's variable C, of the kind D.</summary>
    ReferToField,

    /// <summary>A = a reference to field C of the record in B, of the kind D.</summary>
    ReferToRecordField,

    /// <summary>A = a reference to the element of array B at the indices from slot C on, D of them.</summary>
    ReferToElement,

    /// <summary>The variable C of the object in A or of the module, declared WithEvents, takes the object B; link D names the module.</summary>
    StoreWithEvents,

    // ---- Records and arrays

    /// <summary>A = field C of the record in B.</summary>
    LoadRecordField,

    /// <summary>Field C of the record in A = B.</summary>
    StoreRecordField,

    /// <summary>The record in A takes the fields of the one in B.</summary>
    CopyRecord,

    /// <summary>The array in A takes a copy of the elements of the one in B, or, with C 1, those themselves.</summary>
    CopyArray,

    /// <summary>A = the array B's element at index C.</summary>
    LoadElement,

    /// <summary>A = the array B's element at the indices from slot C on, D of them.</summary>
    LoadElements,

    /// <summary>Array A's element at index C = B.</summary>
    StoreElement,

    /// <summary>Array A's element at the indices from slot C on, D of them, = B; 256 is added to D where objects are counted.</summary>
    StoreElements,

    /// <summary>The array in B gets bounds: D pairs of a lower and an upper one from slot C on; A is 1 to keep the elements.</summary>
    Dimension,

    /// <summary>Like that where B is a Variant: it gets an array as link A says.</summary>
    DimensionVariant,

    /// <summary>Erase of the array in A.</summary>
    Erase,

    /// <summary>A = an array of Variants of the C values from slot B on.</summary>
    MakeArray,

    // ---- Operators

    AddL, SubtractL, MultiplyL, IntegerDivideL, ModuloL, AddI, SubtractI, MultiplyI, AddD, SubtractD, MultiplyD, DivideD,

    /// <summary>A = B with C by the operator D for values of any type; with 256 added to D both operands are of declared types; with 512 texts are compared as Option Compare Text says.</summary>
    Binary,

    /// <summary>A = whether the comparison D of B and C holds, for values of any type; with 256 added to D the left one is of a declared type, with 1024 the right one; with 512 texts are compared as Option Compare Text says.</summary>
    Compare,

    /// <summary>A = B with C where either is a Variant, likely with a number in it.</summary>
    Add, Subtract, Multiply,

    /// <summary>A = whether the comparison D of B and C holds.</summary>
    CompareL, CompareD,

    /// <summary>A = B &amp; C.</summary>
    Concatenate,

    /// <summary>A = Not B, -B; D 1 where B is of a declared type.</summary>
    Not, Negate,

    /// <summary>Not of an array: -1 where it has no elements yet, any other number where it has.</summary>
    NotArray,


    /// <summary>A = whether B and C are one object.</summary>
    Is,

    /// <summary>A = whether the object in B is of the class of link C.</summary>
    TypeOf,

    // ---- Where it goes on

    Jump,

    /// <summary>Back to the beginning of a loop: counts as a step.</summary>
    JumpBack,

    /// <summary>To A where B holds; where it does not hold. Null does not.</summary>
    JumpIf, JumpIfNot,

    /// <summary>To A where the comparison D of B and C does not hold.</summary>
    JumpUnlessL, JumpUnlessD,

    /// <summary>To the B-th of the places in link A, counted from 1; on where there is none. With C 1 it comes back at Return.</summary>
    JumpTo,

    /// <summary>For with a Variant: the three values from slot A on, where it begins, ends and, with B 1, by how much it goes on, get one type; the last two go to C and C + 1.</summary>
    ForReady,

    /// <summary>For: to B where the value in A is beyond the limit in C, by the step in C + 1; with D 2 the step is 1.</summary>
    ForTest,

    /// <summary>Next: the value in A goes on by the step in C + 1; D has 1 where its variable has a type of its own, 2 where the step is 1.</summary>
    ForAdd,

    /// <summary>Next for a Long or an Integer in slot A: one step on; back to B where another round follows. D has 1 for an Integer, 2 where the step is 1.</summary>
    ForNextL,

    /// <summary>Next for a Double; D has 2 where the step is 1.</summary>
    ForNextD,

    /// <summary>Error 10 where A holds an array a loop goes over.</summary>
    Unlocked,

    /// <summary>For Each: A holds how far a loop over B is; C is 1 where B is nobody's, and then the slot behind A holds it.</summary>
    EachStart,

    /// <summary>A = the next of what B goes over; to C where there is none.</summary>
    EachNext,

    // ---- Calls

    /// <summary>Calls the procedure of link B with a frame at slot A. What it gives is the argument for slot C of another call, where that is not 0; D as for New.</summary>
    Call,

    /// <summary>Calls the procedure of link B of the object in A + 1, or the one that implements it there.</summary>
    CallMethod,

    /// <summary>Calls the host's member of link B: the object in A + 1, D arguments behind it, for what the kinds in C say.</summary>
    CallHost,

    /// <summary>Calls a function of a library: the member of link B with D arguments from A + 2 on; C as for a host's member.</summary>
    CallLibrary,

    /// <summary>Calls a member by its name: the site of link B, the object in A + 1, D arguments behind it.</summary>
    CallLate,

    /// <summary>What a value in A + 1 gives with D arguments behind it: an array's element, or an object's default member; the site of link B.</summary>
    CallDefault,

    /// <summary>Calls a procedure of a system's library: the declaration of link B with D arguments from A + 2 on.</summary>
    CallDeclared,

    /// <summary>A = the value of a name in brackets, link C, for the object in B; with B -1 for the application.</summary>
    Evaluate,

    /// <summary>A = a new object of the class of link B. D is 1 for the argument of a Variant, 2 for one of a ParamArray: see <see cref="Execution.PlaceOf(int, int)"/>.</summary>
    New,

    /// <summary>The variable in A, declared "As New", gets an object of the class of link B where it has none; D 1 where objects are counted.</summary>
    EnsureNew,

    /// <summary>A = the one object of the class of link B, made where there is none.</summary>
    DefaultInstance,

    /// <summary>A = the global object of the library of link B.</summary>
    Global,

    /// <summary>Calls the next procedure that handles the event of link B; slot C counts them, D arguments stand from A on and the frame behind them.</summary>
    RaiseEvent,

    /// <summary>The procedure ends; A 1 for Exit.</summary>
    Return,

    /// <summary>GoSub to A; Return from it.</summary>
    GoSub, ReturnSub,

    // ---- Errors and the rest

    /// <summary>On Error: errors go to A; 0 for none, -1 for the next statement, -2 to be done with the one there is.</summary>
    OnError,

    /// <summary>Resume: A 0 the statement of the error, 1 the next one, 2 the place at B.</summary>
    Resume,

    /// <summary>Raises the error of the number in A.</summary>
    Raise,


    Stop, End,

    /// <summary>Debug.Assert: stands where B does not hold.</summary>
    Assert,

    /// <summary>Puts text B into the text A from place C on, no more than the characters in C + 1; D 1 for bytes.</summary>
    StoreMid,

    /// <summary>A = B aligned to the length of the text in A; with C 1 from the right.</summary>
    Align,

    // ---- With objects counted

    /// <summary>What Move, Let and SetObject do, where the object in A is counted down and the one in B up.</summary>
    MoveCounted, LetCounted, SetCounted,

    /// <summary>What the hidden slot A holds is held no longer.</summary>
    Release,

    /// <summary>
    /// Between two statements in a program that counts: objects nobody holds end here. The B slots from A on, which expressions used,
    /// hold nothing any more.
    /// </summary>
    Sweep,

    /// <summary>An instruction with this bit set begins a statement where the machine may stand.</summary>
    Pause = 0x8000,
}

/// <summary>An instruction of the machine.</summary>
struct Instruction(Op op, int a = 0, int b = 0, int c = 0, int d = 0)
{
    public Op Op = op;
    public ushort D = (ushort)d;
    public int A = a, B = b, C = c;

    public override readonly string ToString() => $"{Op} {A}, {B}, {C}, {D}";
}
