namespace FreeSlate.Vba;

/// <summary>
/// An error of a running program: what Err tells of it. An object of the host throws it to raise an error in the program that
/// called it, which may handle it (On Error); one nobody handles comes out of <see cref="VbaMachine"/>'s Run.
/// </summary>
public sealed class VbaException : Exception
{
    public VbaException(int number, string? description = null, string? source = null, string helpFile = "", int helpContext = 0, Exception? inner = null)
        : base(description ?? VbaErrors.Text(number), inner)
    {
        Number = number;
        ErrorSource = source;
        HelpFile = helpFile;
        HelpContext = helpContext;
    }

    /// <summary>The error's number: 13 for a type mismatch.</summary>
    public int Number { get; }

    /// <summary>What Err.Source tells; null for the project's name.</summary>
    public string? ErrorSource { get; }

    public string HelpFile { get; }

    public int HelpContext { get; }

    /// <summary>Where the program stood when nobody handled the error: procedures with their lines, the innermost first.</summary>
    public IReadOnlyList<VbaPlace> Places { get; internal set; } = [];
}

/// <summary>A place in a program: a module's name, a procedure's and a line of the module, from 0.</summary>
public readonly record struct VbaPlace(string Module, string Procedure, int Line)
{
    public override string ToString() => $"{Module}.{Procedure}, line {Line + 1}";
}

/// <summary>The errors of the language and its library by number.</summary>
static class VbaErrors
{
    public const int ReturnWithoutGoSub = 3, InvalidCall = 5, Overflow = 6, OutOfMemory = 7, Subscript = 9, ArrayLocked = 10, DivisionByZero = 11, TypeMismatch = 13, StringSpace = 14, TooComplex = 16, CannotContinue = 17,
        Interrupted = 18, ResumeWithoutError = 20, StackSpace = 28, NotDefined = 35, BadFileName = 52, FileNotFound = 53, BadFileMode = 54, FileOpen = 55, DeviceError = 57, FileExists = 58, BadRecordLength = 59, DiskFull = 61,
        PastEnd = 62, BadRecordNumber = 63, TooManyFiles = 67, DeviceUnavailable = 68, PermissionDenied = 70, DiskNotReady = 71, RenameAcross = 74, PathAccess = 75, PathNotFound = 76, ObjectNotSet = 91, LoopNotReady = 92,
        BadPattern = 93, InvalidNull = 94, CannotSink = 96, ObjectRequired = 424, CannotCreate = 429, NoSuchClass = 432, NoSuchMember = 438, Automation = 440, NoNamedArguments = 446, ArgumentNotOptional = 449,
        WrongArgumentCount = 450, NoSuchElement = 451, NoSuchNamedArgument = 448, KeyExists = 457, CannotReadProperty = 394, CannotSetProperty = 383, NoAutomation = 430, NoDefault = 443, NoSuchAction = 445, ApplicationDefined = 1004;

    /// <summary>What Err.Description and Error$ say, in English as the language's documentation names the errors.</summary>
    static readonly Dictionary<int, string> Texts = new()
    {
        [3] = "Return without GoSub", [5] = "Invalid procedure call or argument", [6] = "Overflow", [7] = "Out of memory", [9] = "Subscript out of range", [10] = "This array is fixed or temporarily locked",
        [11] = "Division by zero", [13] = "Type mismatch", [14] = "Out of string space", [16] = "Expression too complex", [17] = "Can't perform requested operation", [18] = "User interrupt occurred",
        [20] = "Resume without error", [28] = "Out of stack space", [35] = "Sub or Function not defined", [47] = "Too many code resource or DLL application clients", [48] = "Error in loading DLL",
        [49] = "Bad DLL calling convention", [51] = "Internal error", [52] = "Bad file name or number", [53] = "File not found", [54] = "Bad file mode", [55] = "File already open", [57] = "Device I/O error",
        [58] = "File already exists", [59] = "Bad record length", [61] = "Disk full", [62] = "Input past end of file", [63] = "Bad record number", [67] = "Too many files", [68] = "Device unavailable",
        [70] = "Permission denied", [71] = "Disk not ready", [74] = "Can't rename with different drive", [75] = "Path/File access error", [76] = "Path not found", [91] = "Object variable or With block variable not set",
        [92] = "For loop not initialized", [93] = "Invalid pattern string", [94] = "Invalid use of Null", [96] = "Unable to sink events of object because the object is already firing events to the maximum number of event receivers that it supports",
        [97] = "Can not call friend function on object which is not an instance of defining class", [98] = "A property or method call cannot include a reference to a private object, either as an argument or as a return value",
        [321] = "Invalid file format", [322] = "Can't create necessary temporary file", [325] = "Invalid format in resource file", [380] = "Invalid property value", [381] = "Invalid property array index",
        [382] = "Set not supported at runtime", [383] = "Set not supported (read-only property)", [385] = "Need property array index", [387] = "Set not permitted", [393] = "Get not supported at runtime",
        [394] = "Get not supported (write-only property)", [422] = "Property not found", [423] = "Property or method not found", [424] = "Object required", [429] = "ActiveX component can't create object",
        [430] = "Class does not support Automation or does not support expected interface", [432] = "File name or class name not found during Automation operation", [438] = "Object doesn't support this property or method",
        [440] = "Automation error", [442] = "Connection to type library or object library for remote process has been lost. Press OK for dialog to remove reference.", [443] = "Automation object does not have a default value",
        [445] = "Object doesn't support this action", [446] = "Object doesn't support named arguments", [447] = "Object doesn't support current locale setting", [448] = "Named argument not found",
        [449] = "Argument not optional", [450] = "Wrong number of arguments or invalid property assignment", [451] = "Property let procedure not defined and property get procedure did not return an object",
        [452] = "Invalid ordinal", [453] = "Specified DLL function not found", [454] = "Code resource not found", [455] = "Code resource lock error", [457] = "This key is already associated with an element of this collection",
        [458] = "Variable uses an Automation type not supported in Visual Basic", [459] = "Object or class does not support the set of events", [460] = "Invalid clipboard format", [461] = "Method or data member not found",
        [462] = "The remote server machine does not exist or is unavailable", [463] = "Class not registered on local machine", [481] = "Invalid picture", [482] = "Printer error", [735] = "Can't save file to TEMP",
        [744] = "Search text not found", [746] = "Replacements too long",
    };

    /// <summary>The errors of objects the system has numbers for, by those a program sees (measured, Err.Raise of each): 0x80070057 is error 5.</summary>
    static readonly Dictionary<uint, int> Results = new()
    {
        [0x80004001] = 445, [0x80004002] = 430, [0x80004004] = 287, [0x80070005] = 70, [0x8007000E] = 7, [0x80070057] = 5, [0x800706BA] = 462, [0x80020001] = 438, [0x80020003] = 438, [0x80020004] = 448, [0x80020005] = 13,
        [0x80020006] = 438, [0x80020007] = 446, [0x80020008] = 458, [0x8002000A] = 6, [0x8002000B] = 9, [0x8002000C] = 447, [0x8002000D] = 10, [0x8002000E] = 450, [0x8002000F] = 449, [0x80028017] = 461, [0x80028CA0] = 13,
        [0x80028CA1] = 9, [0x80028CA2] = 57, [0x80028CA3] = 322, [0x80030002] = 432, [0x80030003] = 76, [0x80030004] = 67, [0x80030005] = 70, [0x80030008] = 7, [0x80030050] = 58, [0x80030070] = 61, [0x80030100] = 70,
        [0x80040112] = 429, [0x80040154] = 429, [0x800401E3] = 429, [0x800401E6] = 432, [0x800401EA] = 432, [0x800401F3] = 429,
    };

    /// <summary>The number a program sees for the one of the system's: 0x800A0005 and 0x80070057 are error 5; others stay what they are.</summary>
    public static int Seen(int number) => number >= 0 ? number : (uint)number >> 16 == 0x800A ? number & 0xFFFF : Results.GetValueOrDefault((uint)number, number);

    /// <summary>The file with help for the errors of the language: Err.HelpFile names it with the folder it stands in, which a program here does not have.</summary>
    public const string HelpFile = "VbLR6.chm";

    /// <summary>The topic of an error in that file.</summary>
    public static int Topic(int number, bool isDescribed) => number < 0 ? 1000440 : isDescribed || Texts.ContainsKey(number) ? 1000000 + number : NoTopic;

    /// <summary>The topic for errors that are none of the language's, those of a library's objects for example.</summary>
    public const int NoTopic = 1000095;

    /// <summary>What says the same for every number the library has no words for.</summary>
    public const string Undefined = "Application-defined or object-defined error";

    public static string Text(int number) => Texts.GetValueOrDefault(number < 0 ? Automation : number, Undefined);

    public static VbaException Raise(int number) => new(number);

    public static VbaException Mismatch() => new(TypeMismatch);

    public static VbaException Overflowed() => new(Overflow);

    public static VbaException Invalid() => new(InvalidCall);
}
