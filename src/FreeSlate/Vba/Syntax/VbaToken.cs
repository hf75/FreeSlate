namespace FreeSlate.Vba.Syntax;

/// <summary>What a piece of a program's text is, as an editor colors it.</summary>
public enum VbaTokenKind : byte
{
    /// <summary>The end of a line, or of several joined by " _".</summary>
    EndOfLine,

    /// <summary>A name of the program's own or of a library.</summary>
    Name,

    /// <summary>A word of the language.</summary>
    Keyword,

    Number,
    Text,
    Date,

    /// <summary>A sign: operators, commas, parentheses.</summary>
    Sign,

    /// <summary>A name in brackets: a range or a formula for the host ([A1:B2]), or a name that is none otherwise.</summary>
    Bracketed,

    Comment,

    /// <summary>What can stand in no program: a sign the language does not have, a number too large.</summary>
    Bad,
}

/// <summary>A piece of a program's text: where it stands and what it is.</summary>
public readonly struct VbaToken
{
    internal VbaToken(VbaTokenKind kind, int start, int length, VbaWord word = VbaWord.None, char suffix = '\0', object? value = null, bool spaced = false) =>
        (Kind, Start, Length, Word, Suffix, Value, Spaced) = (kind, start, length, word, suffix, value, spaced);

    /// <summary>Where it begins in the text.</summary>
    public int Start { get; }

    public int Length { get; }

    public VbaTokenKind Kind { get; }

    /// <summary>The word of the language it spells, also where it is a name there (Text, Name); None for all others.</summary>
    internal VbaWord Word { get; }

    /// <summary>The sign behind a name that tells its type (a% is an Integer), '\0' without one; for a sign the sign itself.</summary>
    internal char Suffix { get; }

    /// <summary>What a number, a text or a date is.</summary>
    internal object? Value { get; }

    /// <summary>Whether a blank stands before it in its line: "f .a" gives f what the With block's object has, "f.a" is a member of f.</summary>
    internal bool Spaced { get; }

    internal int End => Start + Length;

    internal bool Is(VbaWord word) => Word == word;

    internal bool Is(char sign) => Kind == VbaTokenKind.Sign && Suffix == sign;
}

/// <summary>The words of the language. Those before <see cref="Access"/> are no names of a program's own, those from there on mean something in their place only.</summary>
enum VbaWord : byte
{
    None,
    Abs, AddressOf, And, Any, Array, As, Attribute, Boolean, ByRef, Byte, ByVal, Call, Case, CBool, CByte, CCur, CDate, CDbl, CDec, CDecl, CInt, Circle, CLng, CLngLng, CLngPtr, Close, Const, CSng, CStr, Currency, CVar, CVErr, Date, Debug, Decimal, Declare, DefBool, DefByte, DefCur, DefDate,
    DefDbl, DefDec, DefInt, DefLng, DefLngLng, DefLngPtr, DefObj, DefSng, DefStr, DefVar, Dim, Do, DoEvents, Double, Each, Else, ElseIf, Empty, End, EndIf, Enum, Eqv, Erase, Event,
    Exit, False, Fix, For, Friend, Function, Get, Global, GoSub, GoTo, If, Imp, Implements, In, Input, InputB, Int, Integer, Is, LBound, Len, LenB, Let, Like, Lock, Long, LongLong,
    LongPtr, Loop, LSet, Me, Mod, New, Next, Not, Nothing, Null, On, Open, Option, Optional, Or, ParamArray, Preserve, Print, Private, PSet, Public, Put, RaiseEvent,
    ReDim, Rem, Resume, Return, RSet, Scale, Seek, Select, Set, Sgn, Shared, Single, Spc, Static, Stop, String, Sub, Tab, Then, To, True, Type, TypeOf, UBound, Unlock, Until, Variant,
    Wend, While, With, WithEvents, Write, Xor,

    Access, Alias, Append, Assert, Base, Binary, Compare, Database, Error, Explicit, Lib, Line, Mid, MidB, Module, Name, Object, Output, Property, PtrSafe, Random, Read, Reset, Step, Text,
    Width,
}

/// <summary>How the words are written.</summary>
static class VbaWords
{
    static readonly string[] Spelled = Enum.GetNames<VbaWord>();
    static readonly Dictionary<string, VbaWord>.AlternateLookup<ReadOnlySpan<char>> ByText = Table().GetAlternateLookup<ReadOnlySpan<char>>();

    static Dictionary<string, VbaWord> Table()
    {
        var words = new Dictionary<string, VbaWord>(Spelled.Length, StringComparer.OrdinalIgnoreCase);
        for (var i = 1; i < Spelled.Length; i++)
            words.Add(Spelled[i], (VbaWord)i);
        return words;
    }

    public static VbaWord Find(ReadOnlySpan<char> text) => text.Length is >= 2 and <= 10 && ByText.TryGetValue(text, out var word) ? word : VbaWord.None;

    /// <summary>Whether no name of a program's own can be spelled so.</summary>
    public static bool IsReserved(VbaWord word) => word is > VbaWord.None and < VbaWord.Access;

    public static string Text(VbaWord word) => Spelled[(int)word];
}
