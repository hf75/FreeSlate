using FreeSlate.Vba.Syntax;
using static FreeSlate.Vba.Syntax.VbaErrorCode;

namespace XlsxCheck.Vba;

/// <summary>What the compiler of a German Excel says, and which of the engine's errors mean the same: the engine tells some things apart that Excel has one message for.</summary>
static class CompileMessages
{
    const string Head = "failed: Fehler beim Kompilieren: ";

    static readonly Dictionary<string, VbaErrorCode[]> Codes = new()
    {
        ["Syntaxfehler"] = [Syntax, InvalidCharacter, Overflow, Expected, ExpectedExpression, ExpectedEndOfStatement, ExpectedName, ExpectedVariable, InvalidArgumentSyntax, OnlyInObjectModule, TooManyLineContinuations, NameTooLong,
            InvalidTypeCharacter, ParameterlessAttribute],
        ["Typen unverträglich"] = [TypeMismatch],
        ["Argument ist nicht optional"] = [ArgumentNotOptional],
        ["Argumenttyp ByRef unverträglich"] = [ByRefMismatch],
        ["Variable nicht definiert"] = [VariableNotDefined],
        ["Methode oder Datenobjekt nicht gefunden"] = [MemberNotFound, UnknownLibraryMember],
        ["Function oder Variable erwartet"] = [ExpectedFunction],
        ["Falsche Anzahl an Argumenten oder ungültige Zuweisung zu einer Eigenschaft"] = [ArgumentCount],
        ["Objekt erforderlich"] = [ObjectRequired],
        ["Ungültiger Bezeichner"] = [InvalidQualifier],
        ["Mehrfachdeklaration im aktuellen Gültigkeitsbereich"] = [DuplicateDeclaration],
        ["Erwartet: Datenfeld"] = [ExpectedArray],
        ["Unzulässige Verwendung eines Objekts"] = [InvalidUseOfObject],
        ["Unzulässige Verwendung einer Eigenschaft"] = [ReadWriteOnly],
        ["Sub oder Function nicht definiert"] = [ProcedureNotDefined],
        ["Keine Zuweisung an Datenfeld möglich"] = [AssignToArray],
        ["Benutzerdefinierter Typ nicht definiert"] = [UnknownType],
        ["Sprungmarke nicht definiert"] = [LabelNotDefined],
        ["Funktionsaufruf auf der linken Seite der Zuweisung muß den Typ Variant oder Object zurückgeben"] = [AssignToFunction],
        ["Variable oder Prozedur anstelle eines Moduls erwartet"] = [ModuleNotVariable],
        ["Sub, Function oder Property erwartet"] = [ExpectedProcedure],
        ["Prozedur anstelle einer Variablen erwartet"] = [ExpectedProcedure],
        ["Next ohne For"] = [NextWithoutFor],
        ["Else ohne If"] = [ElseWithoutIf],
        ["Benanntes Argument nicht gefunden"] = [NamedArgumentNotFound],
        ["Zuweisung zu einer Konstanten nicht zulässig"] = [AssignToConstant],
        ["With-Objekt muß einen benutzerdefinierten Typ oder den Typ Object oder Variant haben"] = [WithObject],
        ["Unzulässiger oder nicht ausreichend definierter Verweis"] = [InvalidReference],
        ["Loop ohne Do"] = [LoopWithoutDo],
        ["Falsche Anzahl an Dimensionen"] = [ArrayDimensionCount],
        ["Case ohne Select Case"] = [CaseWithoutSelect],
        ["Bereich ohne Werte"] = [RangeInvalid],
        ["Variable oder Prozedur anstelle eines Projekts erwartet"] = [ProjectNotVariable],
        ["Unzulässige Verwendung des Schlüsselworts Me"] = [InvalidMe],
        ["Ungültiger Verweis auf Next-Steuervariable"] = [InvalidNextVariable],
        ["Nur benutzerdefinierte Typen, die in öffentlichen Objektmodulen definiert sind, können in den oder aus dem Typ Variant umgewandelt werden oder an eine zur Laufzeit auflösbare Funktion weitergeleitet werden."] = [TypeToVariant],
        ["Mehrdeutiger Name"] = [AmbiguousName],
        ["For Each-Steuervariable bei Datenfeldern muß vom Typ Variant sein"] = [ForEachArrayVariable],
        ["For Each kann nur zum Durchlaufen einer Auflistung oder eines Datenfeldes verwendet werden"] = [ForEachGroup],
        ["Datenfeld bereits dimensioniert"] = [ArrayAlreadyDimensioned],
        ["Benanntes Argument bereits angegeben"] = [NamedArgumentTwice],
        ["Zuweisung an schreibgeschützte Eigenschaft nicht möglich"] = [AssignToReadOnly],
        ["While ohne Wend"] = [WhileWithoutWend],
        ["Wend ohne While"] = [WendWithoutWhile],
        ["Unzulässige Verwendung des Schlüsselworts New"] = [NewInvalid, NotCreatable],
        ["Unzulässige Verwendung des AddressOf-Operators"] = [InvalidUseOfAddressOf],
        ["Select Case ohne End Select"] = [SelectWithoutEndSelect],
        ["Konstanter Ausdruck erforderlich"] = [ConstantRequired],
        ["If-Block ohne End If"] = [BlockIfWithoutEndIf],
        ["For-Steuervariable wird bereits verwendet"] = [ForVariableInUse],
        ["For ohne Next"] = [ForWithoutNext],
        ["Exit Sub nicht zulässig in Function oder Property"] = [ExitSubOutside],
        ["Exit Property nicht zulässig in Function oder Sub"] = [ExitPropertyOutside],
        ["Exit For nicht innerhalb von For...Next"] = [ExitForOutside],
        ["Exit Do nicht innerhalb von Do...Loop"] = [ExitDoOutside],
        ["End With ohne With"] = [EndWithWithoutWith],
        ["End With erwartet"] = [WithWithoutEndWith],
        ["End Select ohne Select Case"] = [EndSelectWithoutSelect],
        ["End If ohne If-Block"] = [EndIfWithoutBlockIf],
        ["Ein Modul hat einen unzulässigen Typ"] = [ModuleNotType],
        ["Do ohne Loop"] = [DoWithoutLoop],
        ["Datentyp von Datenfeldelementen kann nicht geändert werden"] = [DataTypeChange],
        ["Case Else außerhalb von Select Case"] = [CaseElseWithoutSelect],
        ["Argument in ParamArray kann kein benanntes Argument sein"] = [NamedWithParamArray],
        ["Anweisungen und Zeilenmarken zwischen Select Case und erstem Vorkommen von Case unzulässig"] = [StatementBeforeCase],
    };

    /// <summary>Whether Excel's answer and an error of the engine's say the same.</summary>
    public static bool Same(string excel, VbaErrorCode code)
    {
        if (!excel.StartsWith(Head, StringComparison.Ordinal))
            return false;
        var said = excel[Head.Length..];
        // Behind a colon may stand the name that is meant: "Mehrdeutiger Name: F".
        return Codes.TryGetValue(said, out var codes) ? codes.Contains(code) : Codes.TryGetValue(said.Split(": ")[0], out codes) && codes.Contains(code);
    }
}
