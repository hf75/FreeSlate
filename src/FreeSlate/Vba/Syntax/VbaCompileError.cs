namespace FreeSlate.Vba.Syntax;

/// <summary>What is wrong with a program, one name for each thing Office's editor refuses.</summary>
public enum VbaErrorCode : byte
{
    None,

    // The text itself
    Syntax, InvalidCharacter, Overflow, NameTooLong, TooManyLineContinuations, Expected, ExpectedExpression, ExpectedEndOfStatement, ExpectedName, ExpectedVariable, InvalidTypeCharacter,
    ParameterlessAttribute,

    // Blocks
    BlockIfWithoutEndIf, EndIfWithoutBlockIf, ElseWithoutIf, ForWithoutNext, NextWithoutFor, DoWithoutLoop, LoopWithoutDo, WhileWithoutWend, WendWithoutWhile, WithWithoutEndWith, EndWithWithoutWith,
    SelectWithoutEndSelect, EndSelectWithoutSelect, CaseWithoutSelect, CaseElseWithoutSelect, StatementBeforeCase, InvalidNextVariable, ExpectedEndSub, ExpectedEndFunction, ExpectedEndProperty,
    ExitForOutside, ExitDoOutside, ExitSubOutside, ExitFunctionOutside, ExitPropertyOutside, InvalidOutsideProcedure, InvalidInsideProcedure, OnlyCommentsAfterEnd, InvalidInsideType, InvalidInsideEnum,
    EmptyType, EmptyEnum, TypeWithoutEnd, EnumWithoutEnd, ConditionalIf, ConditionalElse, ConditionalEndIf, ConditionalConstant,

    // Declarations
    DuplicateDeclaration, DuplicateOption, OptionAfterDeclarations, DefTypeAfterDeclarations, DuplicateDefType, AmbiguousName, UnknownType, ConstantRequired, InvalidConstantType, InvalidOptionalType, ParamArrayInvalid, ParamArrayWithOptional,
    ArgumentRequiredForProperty, PropertiesDiffer, InvalidEventName, OnlyInObjectModule, InvalidPublicMember, PrivateTypeInPublic, WithEventsType, NoEvents, EventNotFound, EventMismatch, InvalidProcedureName, InvalidAttribute,
    InvalidImplements, MissingImplementation, CircularType, TypeNotForward, ArrayByValue, TypeByValue, NewInvalid, FixedStringInvalid, FixedLength, RangeInvalid, TooManyDimensions, ArrayAlreadyDimensioned, DataTypeChange, VariableTooLarge,
    TooManyLocals, OptionalWithoutParameter, ModuleNotType, PtrSafeRequired, TypeCannotBeNothing,

    // Names and members
    VariableNotDefined, ProcedureNotDefined, LabelNotDefined, LabelTwice, MemberNotFound, InvalidQualifier, QualifierNotCollection, InvalidReDim, InvalidReference, ModuleNotVariable, ProjectNotVariable, EnumNotVariable, TypeNotVariable, ExpectedProcedure, ExpectedArray,
    ExpectedFunction, InvalidMe, NotCreatable, UnknownLibraryMember, ExternalNameNotDefined,

    // Types and calls
    TypeMismatch, ByRefMismatch, ArgumentCount, ArgumentNotOptional, NamedArgumentNotFound, NamedArgumentTwice, NamedWithParamArray, InvalidArgumentSyntax, AssignToConstant, AssignToArray, AssignToReadOnly, ReadWriteOnly, AssignToFunction,
    ObjectRequired, SetNotAllowed, InvalidUseOfObject, InvalidUseOfAddressOf, ForVariableInUse, ForEachVariable, ForEachArrayVariable, ForEachGroup, WithObject, TypeToVariant, ArrayDimensionCount, WrongKindOfDefault, NullInvalid,
    ProcedureTooLarge, TooComplex, VariableRequired, MethodWithoutObject, ArrayOrTypeExpected, InvalidUseOfProperty, ProjectNotType, ForEachTypeArray,
    TextRequired, NotInObjectModule, DivisionByZero, ConditionalElseIf, ConstantTwice, TooManyParameters, CircularConstant,
}

/// <summary>
/// What is wrong with a program and where, found before it runs. A module has as many as there are: an editor marks them all, where
/// Office stops at the first.
/// </summary>
/// <param name="Module">The module's name.</param>
/// <param name="Code">What is wrong, for a program.</param>
/// <param name="Message">What is wrong, for the user, in English.</param>
/// <param name="Start">Where it stands in the module's text (<see cref="VbaModule.Code"/>).</param>
/// <param name="Length">How long the piece of text is that is meant; at least one character where there is one.</param>
/// <param name="Line">The line, from 0.</param>
/// <param name="Column">The character of the line, from 0.</param>
public sealed record VbaCompileError(string Module, VbaErrorCode Code, string Message, int Start, int Length, int Line, int Column)
{
    /// <summary>Where Office comes upon it: what a block lacks shows at the end of its procedure, not where the block begins.</summary>
    internal int FoundAt { get; init; } = Start;

    /// <summary>Whether the text cannot be read there. Office reads a line before it looks at what is in it.</summary>
    internal bool IsSyntax { get; init; }

    /// <summary>Whether its line is none the language has: Office's editor shows it in red and leaves it as it was typed.</summary>
    internal bool IsUnread { get; init; }

    internal static bool MakesUnread(VbaErrorCode code) => code is VbaErrorCode.Syntax or VbaErrorCode.InvalidCharacter or VbaErrorCode.Overflow or VbaErrorCode.NameTooLong or VbaErrorCode.TooManyLineContinuations
        or VbaErrorCode.Expected or VbaErrorCode.ExpectedExpression or VbaErrorCode.ExpectedEndOfStatement or VbaErrorCode.ExpectedName or VbaErrorCode.ExpectedVariable or VbaErrorCode.InvalidTypeCharacter
        or VbaErrorCode.ParameterlessAttribute or VbaErrorCode.InvalidArgumentSyntax or VbaErrorCode.OnlyInObjectModule or VbaErrorCode.TooManyDimensions or VbaErrorCode.TooManyParameters or VbaErrorCode.InvalidOptionalType
        or VbaErrorCode.OptionalWithoutParameter or VbaErrorCode.ParamArrayInvalid or VbaErrorCode.ParamArrayWithOptional or VbaErrorCode.ArrayByValue or VbaErrorCode.ArgumentRequiredForProperty
        or VbaErrorCode.ConditionalConstant or VbaErrorCode.TooComplex;

    /// <summary>Whether it is the module's, though it stands in a procedure.</summary>
    internal bool IsOfModule { get; init; }

    /// <summary>What Office finds when the procedure is at its end: labels nobody declared.</summary>
    internal const int AtTheEnd = int.MaxValue;

    /// <summary>
    /// The errors in the order in which Office would come upon them, for it says the first only: line by line, in each what cannot be read before anything else (measured with some 150 procedures
    /// that have two errors each).
    /// </summary>
    internal static VbaCompileError[] InOrder(IEnumerable<VbaCompileError> errors, ModuleSyntax module) => [.. errors.OrderBy(e => e.Order(module))];

    internal (int Line, bool, int FoundAt) Order(ModuleSyntax module) => (module.LineEndOf(FoundAt), !IsSyntax, FoundAt);

    public override string ToString() => $"{Module}, line {Line + 1}: {Message}";
}

/// <summary>What the errors say.</summary>
static class VbaMessages
{
    public static string Of(VbaErrorCode code, string? detail = null) => (code switch
    {
        VbaErrorCode.Syntax => "This is no statement of the language.",
        VbaErrorCode.InvalidCharacter => "The language does not have this sign.",
        VbaErrorCode.Overflow => "The number is too large for its type.",
        VbaErrorCode.NameTooLong => "A name has at most 255 characters.",
        VbaErrorCode.TooManyLineContinuations => "At most 24 lines can be joined to one.",
        VbaErrorCode.Expected => "Expected: {0}.",
        VbaErrorCode.ExpectedExpression => "An expression is expected here.",
        VbaErrorCode.ExpectedEndOfStatement => "The statement should end here.",
        VbaErrorCode.ExpectedName => "A name is expected here.",
        VbaErrorCode.ExpectedVariable => "A variable is expected here.",
        VbaErrorCode.InvalidTypeCharacter => "The sign behind the name does not fit its type.",
        VbaErrorCode.ParameterlessAttribute => "An attribute needs a value.",
        VbaErrorCode.BlockIfWithoutEndIf => "This If has no End If.",
        VbaErrorCode.EndIfWithoutBlockIf => "This End If ends no If.",
        VbaErrorCode.ElseWithoutIf => "This Else belongs to no If.",
        VbaErrorCode.ForWithoutNext => "This For has no Next.",
        VbaErrorCode.NextWithoutFor => "This Next ends no For.",
        VbaErrorCode.DoWithoutLoop => "This Do has no Loop.",
        VbaErrorCode.LoopWithoutDo => "This Loop ends no Do.",
        VbaErrorCode.WhileWithoutWend => "This While has no Wend.",
        VbaErrorCode.WendWithoutWhile => "This Wend ends no While.",
        VbaErrorCode.WithWithoutEndWith => "This With has no End With.",
        VbaErrorCode.EndWithWithoutWith => "This End With ends no With.",
        VbaErrorCode.SelectWithoutEndSelect => "This Select Case has no End Select.",
        VbaErrorCode.EndSelectWithoutSelect => "This End Select ends no Select Case.",
        VbaErrorCode.CaseWithoutSelect => "This Case stands outside of a Select Case.",
        VbaErrorCode.CaseElseWithoutSelect => "This Case Else stands outside of a Select Case.",
        VbaErrorCode.StatementBeforeCase => "Between Select Case and the first Case no statement can stand.",
        VbaErrorCode.InvalidNextVariable => "Next names another variable than its For.",
        VbaErrorCode.ExpectedEndSub => "The procedure has no End Sub.",
        VbaErrorCode.ExpectedEndFunction => "The function has no End Function.",
        VbaErrorCode.ExpectedEndProperty => "The property has no End Property.",
        VbaErrorCode.ExitForOutside => "Exit For stands outside of a For loop.",
        VbaErrorCode.ExitDoOutside => "Exit Do stands outside of a Do loop.",
        VbaErrorCode.ExitSubOutside => "Exit Sub stands in no Sub.",
        VbaErrorCode.ExitFunctionOutside => "Exit Function stands in no Function.",
        VbaErrorCode.ExitPropertyOutside => "Exit Property stands in no Property.",
        VbaErrorCode.InvalidOutsideProcedure => "This can stand in a procedure only.",
        VbaErrorCode.InvalidInsideProcedure => "This cannot stand in a procedure.",
        VbaErrorCode.OnlyCommentsAfterEnd => "Behind the first procedure only procedures and comments can stand.",
        VbaErrorCode.InvalidInsideType => "In a Type only its fields can stand.",
        VbaErrorCode.InvalidInsideEnum => "In an Enum only its members can stand.",
        VbaErrorCode.EmptyType => "A Type needs a field.",
        VbaErrorCode.EmptyEnum => "An Enum needs a member.",
        VbaErrorCode.TypeWithoutEnd => "This Type has no End Type.",
        VbaErrorCode.EnumWithoutEnd => "This Enum has no End Enum.",
        VbaErrorCode.ConditionalIf => "This #If has no #End If.",
        VbaErrorCode.ConditionalElse => "This #Else or #ElseIf belongs to no #If.",
        VbaErrorCode.ConditionalEndIf => "This #End If ends no #If.",
        VbaErrorCode.ConditionalConstant => "A constant of conditional compilation is no such value.",
        VbaErrorCode.DuplicateDeclaration => "The name {0} is declared here already.",
        VbaErrorCode.DuplicateOption => "The option is set already.",
        VbaErrorCode.OptionAfterDeclarations => "Options stand before all declarations.",
        VbaErrorCode.DefTypeAfterDeclarations => "This stands before all other declarations.",
        VbaErrorCode.DuplicateDefType => "A letter has a type already.",
        VbaErrorCode.AmbiguousName => "The name {0} means several things.",
        VbaErrorCode.UnknownType => "There is no type {0}.",
        VbaErrorCode.ConstantRequired => "A constant is needed here.",
        VbaErrorCode.InvalidConstantType => "No constant can have this type.",
        VbaErrorCode.InvalidOptionalType => "An optional parameter cannot have this type.",
        VbaErrorCode.ParamArrayInvalid => "ParamArray stands before the last parameter, an array of Variant.",
        VbaErrorCode.ParamArrayWithOptional => "A procedure has either optional parameters or a ParamArray.",
        VbaErrorCode.ArgumentRequiredForProperty => "Property Let and Property Set need a parameter for the value.",
        VbaErrorCode.PropertiesDiffer => "The procedures of the property {0} do not fit each other.",
        VbaErrorCode.InvalidEventName => "An event's name has no underscore.",
        VbaErrorCode.OnlyInObjectModule => "This can stand in a class only.",
        VbaErrorCode.InvalidPublicMember => "A class cannot have constants, texts of fixed length, arrays, types or Declare statements that are public.",
        VbaErrorCode.PrivateTypeInPublic => "A class cannot show a type of a standard module or of a private class.",
        VbaErrorCode.WithEventsType => "WithEvents needs the name of a class.",
        VbaErrorCode.NoEvents => "The type {0} has no events.",
        VbaErrorCode.EventNotFound => "There is no event {0}.",
        VbaErrorCode.EventMismatch => "The procedure does not have the parameters of the event or the interface {0}.",
        VbaErrorCode.InvalidProcedureName => "A procedure cannot have the name {0}.",
        VbaErrorCode.InvalidAttribute => "This word cannot stand in a procedure.",
        VbaErrorCode.InvalidImplements => "Implements needs the name of a class.",
        VbaErrorCode.MissingImplementation => "The class has to have {0}.",
        VbaErrorCode.CircularType => "The type {0} holds itself.",
        VbaErrorCode.CircularConstant => "The constant {0} depends on itself.",
        VbaErrorCode.TooManyParameters => "A procedure has at most 60 parameters.",
        VbaErrorCode.TypeNotForward => "The type {0} is used before it is declared.",
        VbaErrorCode.ArrayByValue => "An array is given ByRef.",
        VbaErrorCode.TypeByValue => "A user-defined type is given ByRef.",
        VbaErrorCode.NewInvalid => "New cannot stand here.",
        VbaErrorCode.FixedStringInvalid => "A text of fixed length cannot stand here.",
        VbaErrorCode.FixedLength => "A text of fixed length has 1 to 65526 characters.",
        VbaErrorCode.RangeInvalid => "The upper bound is below the lower.",
        VbaErrorCode.TooManyDimensions => "An array has at most 60 dimensions.",
        VbaErrorCode.ArrayAlreadyDimensioned => "The array has its bounds already.",
        VbaErrorCode.DataTypeChange => "ReDim cannot change the type of the elements.",
        VbaErrorCode.VariableTooLarge => "A variable of a fixed size is too large.",
        VbaErrorCode.TooManyLocals => "The procedure has too many variables.",
        VbaErrorCode.OptionalWithoutParameter => "Behind an optional parameter all others are optional.",
        VbaErrorCode.ModuleNotType => "The module {0} is no type.",
        VbaErrorCode.PtrSafeRequired => "A Declare statement needs PtrSafe.",
        VbaErrorCode.TypeCannotBeNothing => "This type cannot stand here.",
        VbaErrorCode.VariableNotDefined => "The variable {0} is not declared.",
        VbaErrorCode.ProcedureNotDefined => "There is no Sub or Function {0}.",
        VbaErrorCode.LabelNotDefined => "There is no label {0} in the procedure.",
        VbaErrorCode.LabelTwice => "The label {0} is there already.",
        VbaErrorCode.MemberNotFound => "There is no member {0}.",
        VbaErrorCode.InvalidQualifier => "What stands before the dot has no members.",
        VbaErrorCode.QualifierNotCollection => "What stands before the exclamation mark has no items.",
        VbaErrorCode.InvalidReDim => "ReDim cannot be used here.",
        VbaErrorCode.InvalidReference => "A dot without an object stands outside of a With.",
        VbaErrorCode.ModuleNotVariable => "{0} is a module, where a variable or a procedure is needed.",
        VbaErrorCode.ProjectNotVariable => "{0} is a project or a library, where a variable or a procedure is needed.",
        VbaErrorCode.EnumNotVariable => "{0} is an Enum, where a variable or a procedure is needed.",
        VbaErrorCode.TypeNotVariable => "{0} is a type, where a variable or a procedure is needed.",
        VbaErrorCode.ExpectedProcedure => "{0} is a variable, where a procedure is needed.",
        VbaErrorCode.ExpectedArray => "{0} is no array.",
        VbaErrorCode.ExpectedFunction => "{0} gives no value.",
        VbaErrorCode.InvalidMe => "There is no Me in a standard module.",
        VbaErrorCode.NotCreatable => "No program can make an object of the type {0}.",
        VbaErrorCode.UnknownLibraryMember => "The library has no {0}.",
        VbaErrorCode.ExternalNameNotDefined => "The host knows no {0}.",
        VbaErrorCode.TypeMismatch => "The types do not fit.",
        VbaErrorCode.ByRefMismatch => "A variable given ByRef has to have the type of the parameter.",
        VbaErrorCode.ArgumentCount => "There are too many arguments, or a value is given to a property that takes none.",
        VbaErrorCode.ArgumentNotOptional => "The argument {0} is missing.",
        VbaErrorCode.NamedArgumentNotFound => "There is no parameter {0}.",
        VbaErrorCode.NamedArgumentTwice => "The parameter {0} is given twice.",
        VbaErrorCode.NamedWithParamArray => "A procedure with a ParamArray takes no arguments by name.",
        VbaErrorCode.InvalidArgumentSyntax => "Behind an argument with a name all others have names.",
        VbaErrorCode.AssignToConstant => "A constant keeps its value.",
        VbaErrorCode.AssignToArray => "An array of fixed size takes no other array.",
        VbaErrorCode.AssignToReadOnly => "The property {0} can only be read.",
        VbaErrorCode.ReadWriteOnly => "The property {0} can only be set.",
        VbaErrorCode.AssignToFunction => "Nothing can be assigned to what this gives.",
        VbaErrorCode.ObjectRequired => "An object is needed here.",
        VbaErrorCode.VariableRequired => "A variable is needed here, no expression.",
        VbaErrorCode.SetNotAllowed => "Set is for objects.",
        VbaErrorCode.InvalidUseOfObject => "An object or Nothing cannot stand here.",
        VbaErrorCode.InvalidUseOfAddressOf => "AddressOf stands before an argument and names a procedure of a standard module.",
        VbaErrorCode.ForVariableInUse => "A For loop around this one has the variable already.",
        VbaErrorCode.ForEachVariable => "The variable of For Each is a Variant or an object.",
        VbaErrorCode.ForEachArrayVariable => "The variable of For Each over an array is a Variant.",
        VbaErrorCode.ForEachGroup => "For Each goes over an array or a collection.",
        VbaErrorCode.WithObject => "With needs an object, a user-defined type or a Variant.",
        VbaErrorCode.TypeToVariant => "Only a type of a public class module can become a Variant.",
        VbaErrorCode.ArrayDimensionCount => "The array has another number of dimensions.",
        VbaErrorCode.WrongKindOfDefault => "The default value does not fit the type.",
        VbaErrorCode.NullInvalid => "Null cannot stand here.",
        VbaErrorCode.ProcedureTooLarge => "The procedure is too large.",
        VbaErrorCode.TooComplex => "The expression is too complex.",
        VbaErrorCode.MethodWithoutObject => "Print needs an object or a file.",
        VbaErrorCode.ArrayOrTypeExpected => "An array of the parameter's type is needed here, or a user-defined type.",
        VbaErrorCode.InvalidUseOfProperty => "The property {0} cannot be used so: it stands alone, or Set is not for it.",
        VbaErrorCode.DivisionByZero => "A constant is divided by zero.",
        VbaErrorCode.ConditionalElseIf => "An #ElseIf stands behind an #If or another #ElseIf.",
        VbaErrorCode.ConstantTwice => "The constant {0} of conditional compilation is set already.",
        VbaErrorCode.TextRequired => "LSet and RSet put a text into a variable for texts; LSet also puts one user-defined type into another.",
        VbaErrorCode.NotInObjectModule => "This cannot stand in a class.",
        VbaErrorCode.ProjectNotType => "{0} is a project or a library, where a type is needed.",
        VbaErrorCode.ForEachTypeArray => "For Each cannot go over an array of a user-defined type or of texts of fixed length.",
        _ => code.ToString(),
    }).Replace("{0}", detail ?? "this");
}
