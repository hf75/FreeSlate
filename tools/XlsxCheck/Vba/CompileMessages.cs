using FreeSlate.Vba.Syntax;
using static FreeSlate.Vba.Syntax.VbaErrorCode;

namespace XlsxCheck.Vba;

/// <summary>What the compiler of a German Excel says, and which of the engine's errors mean the same: the engine tells some things apart that Excel has one message for.</summary>
static class CompileMessages
{
    const string Head = "failed: Fehler beim Kompilieren: ";

    /// <summary>What Excel has one word for in a standard module; of a class it says what it expected ("Erwartet: Bezeichner").</summary>
    static readonly VbaErrorCode[] Unread =
    [
        Syntax, InvalidCharacter, Overflow, Expected, ExpectedExpression, ExpectedEndOfStatement, ExpectedName, ExpectedVariable, InvalidArgumentSyntax, OnlyInObjectModule, TooManyLineContinuations, NameTooLong, InvalidTypeCharacter,
        ParameterlessAttribute, TooManyDimensions, TooManyParameters, InvalidOptionalType, OptionalWithoutParameter, ParamArrayInvalid, ParamArrayWithOptional, ArrayByValue, ArgumentRequiredForProperty, ConditionalConstant,
    ];

    static readonly Dictionary<string, VbaErrorCode[]> Codes = new()
    {
        ["Syntaxfehler"] = Unread,
        ["Typen unverträglich"] = [TypeMismatch],
        ["Argument ist nicht optional"] = [ArgumentNotOptional],
        ["Argumenttyp ByRef unverträglich"] = [ByRefMismatch],
        ["Variable nicht definiert"] = [VariableNotDefined],
        ["Methode oder Datenobjekt nicht gefunden"] = [MemberNotFound, UnknownLibraryMember],
        ["Function oder Variable erwartet"] = [ExpectedFunction],
        ["Falsche Anzahl an Argumenten oder ungültige Zuweisung zu einer Eigenschaft"] = [ArgumentCount],
        ["Objekt erforderlich"] = [ObjectRequired],
        ["Ungültiger Bezeichner"] = [InvalidQualifier],
        ["Bezeichner muß eine Auflistung angeben"] = [QualifierNotCollection],
        ["ReDim ungültig"] = [InvalidReDim],
        ["Mehrfachdeklaration im aktuellen Gültigkeitsbereich"] = [DuplicateDeclaration, LabelTwice],
        ["Erwartet: Datenfeld"] = [ExpectedArray, ExpectedEndOfStatement],
        ["Unzulässige Verwendung eines Objekts"] = [InvalidUseOfObject],
        ["Unzulässige Verwendung einer Eigenschaft"] = [ReadWriteOnly, InvalidUseOfProperty],
        ["Sub oder Function nicht definiert"] = [ProcedureNotDefined],
        ["Keine Zuweisung an Datenfeld möglich"] = [AssignToArray],
        ["Benutzerdefinierter Typ nicht definiert"] = [UnknownType],
        ["Sprungmarke nicht definiert"] = [LabelNotDefined],
        ["Funktionsaufruf auf der linken Seite der Zuweisung muß den Typ Variant oder Object zurückgeben"] = [AssignToFunction],
        ["Variable oder Prozedur anstelle eines Moduls erwartet"] = [ModuleNotVariable, EnumNotVariable],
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
        ["Dieser Typ der Automatisierung wird in Visual Basic nicht unterstützt."] = [ModuleNotType],
        ["Benutzerdefinierter Typ anstelle eines Projekts erwartet"] = [ProjectNotType],
        ["Unverträglicher Typ: Datenfeld oder benutzerdefinierter Typ erwartet"] = [ArrayOrTypeExpected],
        ["For Each darf nicht für Datenfelder eines benutzerdefinierten Typs oder mit fester Zeichenfolgenlänge verwendet werden"] = [ForEachTypeArray],
        ["Methode ohne geeignetes Objekt nicht zulässig"] = [MethodWithoutObject],
        ["Variable erforderlich - Zuweisung an diesen Ausdruck nicht möglich"] = [VariableRequired],
        ["Objektverweisvariable oder Variable eines benutzerdefinierten Typs, die einen Objektverweis enthält, unterstützt Get oder Put nicht"] = [InvalidUseOfObject],
        ["LSet nur für Zeichenfolgen und benutzerdefinierten Typen zulässig"] = [TextRequired],
        ["RSet nur für Zeichenfolgen zulässig"] = [TextRequired],
        ["Nach End Sub, End Function oder End Property können nur Kommentare stehen"] = [OnlyCommentsAfterEnd],
        ["Sie müssen einen # If-Block mit # EndIf abschließen"] = [ConditionalIf],
        ["Ein öffentlicher benutzerdefinierter Typ kann nicht innerhalb eines Objektmoduls definiert werden"] = [InvalidPublicMember],
        ["Konstanten, Zeichenfolgen fester Länge, benutzerdefinierte Datenfelder und Declare-Anweisungen sind als Public-Elemente von Objektmodulen nicht zugelassen."] = [InvalidPublicMember],
        ["Option Private-Modul ist einem Objektmodul nicht zulässig."] = [NotInObjectModule],
        ["Das Objekt löst keine Automatisierungsereignisse aus"] = [NoEvents],
        ["Ereignisse für das angegebene Objekt können nicht verarbeitet werden."] = [WithEventsType],
        ["Ungültiger Ereignisname"] = [InvalidEventName],
        ["Ereignis nicht gefunden"] = [EventNotFound],
        ["Schlechte Schnittstelle für Implementierung"] = [InvalidImplements],
        ["Keine gültige Schnittstelle für 'Implements'"] = [InvalidImplements],
        ["Deklaration der Prozedur entspricht nicht der Beschreibung eines Ereignisses oder einer Prozedur mit demselben Namen"] = [EventMismatch],
        ["Do ohne Loop"] = [DoWithoutLoop],
        ["Datentyp von Datenfeldelementen kann nicht geändert werden"] = [DataTypeChange],
        ["Case Else außerhalb von Select Case"] = [CaseElseWithoutSelect],
        ["Argument in ParamArray kann kein benanntes Argument sein"] = [NamedWithParamArray],
        ["Anweisungen und Zeilenmarken zwischen Select Case und erstem Vorkommen von Case unzulässig"] = [StatementBeforeCase],
        ["Überlauf"] = [Overflow],
        ["Unzulässige Verwendung von Null"] = [NullInvalid],
        ["Division durch Null"] = [DivisionByZero],
        ["Ungültiger Datentyp für Konstante"] = [InvalidConstantType],
        ["Enum ohne Elemente nicht möglich"] = [EmptyEnum],
        ["In Aufzählung ungültig"] = [InvalidInsideEnum, EnumWithoutEnd],
        ["Benutzerdefinierter Typ ohne Elemente nicht zulässig"] = [EmptyType],
        ["Anweisung innerhalb eines Type-Blocks ungültig"] = [InvalidInsideType, TypeWithoutEnd],
        ["Wechselseitige Abhängigkeit von Modulen"] = [CircularType, CircularConstant],
        ["Vorwärtsverweis auf benutzerdefinierten Typ"] = [TypeNotForward],
        ["Ungültige Länge für Zeichenfolge fester Länge"] = [FixedLength],
        ["Option-Anweisung mehrfach vorhanden"] = [DuplicateOption],
        ["Außerhalb einer Prozedur ungültig"] = [InvalidOutsideProcedure],
        ["Deftyp-Anweisungen müssen vor den Deklarationen stehen"] = [DefTypeAfterDeclarations],
        ["Mehrfache Verwendung der Deftyp-Anweisung"] = [DuplicateDefType],
        ["Nur in Objektmodul zulässig"] = [OnlyInObjectModule],
        ["Ungültiges Zeichen"] = [InvalidCharacter],
        ["Ungültiger optionaler Parametertyp"] = [InvalidOptionalType],
        ["Benutzerdefinierter Typ kann nicht als Wert (ByVal) übergeben werden"] = [TypeByValue],
        ["Typkennzeichen entspricht nicht deklariertem Datentyp"] = [InvalidTypeCharacter],
        ["Definition mehrfach vorhanden"] = [ConstantTwice],
        ["Ein # Else-Abschnitt muß auf einen # If-Abschnitt folgen"] = [ConditionalElse],
        ["# ElseIf, # Else oder # EndIf muß auf einen # If-Abschnitt folgen"] = [ConditionalEndIf],
        ["# ElseIf muß auf # If oder # ElseIf folgen. Anschließend muß # Else oder # EndIf folgen"] = [ConditionalElseIf],
        // Of a line with too many joined to it only the first are read here: the function's end is not found behind them. Its editor does not take the line at all.
        ["End Function erwartet"] = [ExpectedEndFunction, TooManyLineContinuations],
        ["End Sub erwartet"] = [ExpectedEndSub],
        ["End Property erwartet"] = [ExpectedEndProperty],
    };

    /// <summary>Whether Excel's answer and an error of the engine's say the same.</summary>
    public static bool Same(string excel, VbaErrorCode code)
    {
        if (!excel.StartsWith(Head, StringComparison.Ordinal))
            return false;
        var said = excel[Head.Length..];
        if (Codes.TryGetValue(said, out var codes))
            return codes.Contains(code);
        // These name the member or the parameter that is meant.
        if (said.StartsWith("In diesem Objektmodul muß ", StringComparison.Ordinal))
            return code == MissingImplementation;
        if (said.StartsWith("Private Enum-Typen und benutzerdefinierte Typen können nicht ", StringComparison.Ordinal))
            return code == PrivateTypeInPublic;
        if (said.StartsWith("Definitionen von Property-Prozeduren für dieselbe Eigenschaft sind inkonsistent", StringComparison.Ordinal))
            return code == PropertiesDiffer;
        if (said.StartsWith("Der Code in diesem Projekt muss für die Verwendung auf 64-Bit-Systemen aktualisiert werden", StringComparison.Ordinal))
            return code == PtrSafeRequired;
        // Behind a colon may stand the name that is meant: "Mehrdeutiger Name: F".
        var head = said.Split(": ")[0];
        return head == "Erwartet" ? Unread.Contains(code) : Codes.TryGetValue(head, out codes) && codes.Contains(code);
    }
}
