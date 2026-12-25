using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// An object of Excel as macros see it. Each of Excel's types has a class of this kind, which holds what it stands for (a workbook, a sheet, some cells) and
/// calls the engine for all it does. Its description ends with "t.Inherits(Shared)", which gives it the members all of Excel's objects have:
/// <code>
/// sealed class NameObject(DefinedName name, Workbook book) : BookPart(book)
/// {
///     public static readonly VbaType Described = VbaType.Of&lt;NameObject&gt;("Name", t =>
///     {
///         t.Get("Index As Long", o => …);
///         …
///         t.Inherits(Shared);
///     });
///
///     public override VbaType Type => Described;
///     public override object Identity => name;
/// }
/// </code>
/// </summary>
abstract class ExcelObject : VbaObject
{
    /// <summary>What Creator gives: the four letters XCEL as a number.</summary>
    public const int Creator = 0x5843454C;

    /// <summary>The members all objects have.</summary>
    public static readonly VbaType Shared = VbaType.Of<ExcelObject>("ExcelObject", t =>
    {
        t.Get("Application As Application", o => o.Excel.Object);
        t.Get("Creator As XlCreator", _ => Creator);
        t.Get("Parent As Object", o => o.Parent);
    });

    /// <summary>The application the object belongs to.</summary>
    public abstract ExcelApplication Excel { get; }

    /// <summary>
    /// By what the application keeps the values of properties that change nothing else (<see cref="Descriptions.Kept{T}"/>). Objects Excel makes anew each time a macro asks for them (a window, a range:
    /// "ActiveWindow Is ActiveWindow" is False) have themselves for an identity and say here what they stand for.
    /// </summary>
    public virtual object KeptBy => Identity;

    /// <summary>What a property that changes nothing else was set to; the value it has at first where nobody did.</summary>
    internal VbaValue Kept(string name, VbaValue first) => Excel.KeptOf(KeptBy).TryGetValue(name, out var value) ? value : first;

    /// <summary>Sets it, and tells the host of the application where it is the application's.</summary>
    internal void Keep(string name, VbaValue value)
    {
        Excel.KeptOf(KeptBy)[name] = value;
        Excel.Told(this, name);
    }

    /// <summary>The object it is a part of; the application where a class says nothing else.</summary>
    public virtual VbaObject? Parent => Excel.Object;
}

/// <summary>An object of a workbook, whose parent is the workbook where a class says nothing else. When the workbook is closed, its members raise an error, as those of Excel's objects do.</summary>
abstract class BookPart(Workbook book) : ExcelObject
{
    readonly ExcelApplication excel = ExcelApplication.Of(book);

    /// <summary>The workbook, whether it is still open or not.</summary>
    protected Workbook Origin { get; } = book;

    /// <exception cref="VbaException">The workbook is closed.</exception>
    public Workbook Book => Origin.Application == excel ? Origin : throw ExcelErrors.Gone();

    public override ExcelApplication Excel => excel;

    public override VbaObject? Parent => new WorkbookObject(Book);
}

/// <summary>
/// An object of a sheet, whose parent is the sheet where a class says nothing else. When the sheet is deleted, its members raise an error. The shapes drawn in a chart are on a sheet of their own that no
/// workbook lists (<see cref="Shapes.ChartCanvas"/>): the chart stands for it.
/// </summary>
abstract class SheetPart(Worksheet sheet) : BookPart(sheet.Workbook)
{
    /// <summary>The sheet, whether it is still there or not.</summary>
    protected Worksheet OriginSheet { get; } = sheet;

    /// <exception cref="VbaException">The sheet was deleted, or its workbook is closed.</exception>
    public Worksheet Sheet => Exists ? OriginSheet : throw ExcelErrors.Gone();

    /// <summary>Whether the sheet is still there and its workbook open.</summary>
    public bool Exists => Origin.Application == Excel && (OriginSheet.Canvas is { } canvas ? canvas.IsThere : Origin.Sheets.Contains(OriginSheet));

    public override VbaObject? Parent => Excel.ObjectOf(Sheet);

    /// <summary>Whether the object is the sheet itself, not something on it: a sheet copied "Before" another names that by it.</summary>
    public virtual bool IsSheet => false;
}

/// <summary>The errors Excel's objects raise.</summary>
static class ExcelErrors
{
    /// <summary>What Excel says where it says nothing particular.</summary>
    public const string Undefined = "Application-defined or object-defined error";

    /// <summary>Error 1004 with a text.</summary>
    public static VbaException Failed(string text = Undefined) => new(1004, text);

    /// <summary>Error 1004: a property does not take the value.</summary>
    public static VbaException CannotSet(string property, string type) => new(1004, $"Unable to set the {property} property of the {type} class");

    /// <summary>Error 1004: a property has no value now, or a collection nothing of the name.</summary>
    public static VbaException CannotGet(string property, string type) => new(1004, $"Unable to get the {property} property of the {type} class");

    /// <summary>Error 1004: a method did not do what it was called for.</summary>
    public static VbaException MethodFailed(string method, string type) => new(1004, $"{method} method of {type} class failed");

    /// <summary>Error 1004 of a member that is called for the application or a range: "Method 'Range' of object '_Global' failed".</summary>
    public static VbaException ObjectFailed(string method, string type) => new(1004, $"Method '{method}' of object '_{type}' failed");

    /// <summary>Error 9: a collection has nothing at the place, or of the name.</summary>
    public static VbaException OutOfRange() => new(9);

    /// <summary>Error 13: the value is of a type the member cannot take.</summary>
    public static VbaException Mismatch() => new(13);

    /// <summary>Error 5: the value is none the member can take.</summary>
    public static VbaException Invalid() => new(5);

    /// <summary>What the object stood for is there no longer: the workbook was closed, the sheet deleted (measured: -2147221080).</summary>
    public static VbaException Gone() => new(-2147221080, "Automation error: what the object stands for is there no longer.");

    /// <summary>What was deleted by itself is there no longer: a name, a shape (measured: 424).</summary>
    public static VbaException Deleted() => new(424);

    /// <summary>Error 438: the object has no such member (a chart sheet has no cells).</summary>
    public static VbaException NoSuchMember() => new(438);

    /// <summary>Error 440: a part of a chart that is not of the kind the member is for (the scale of an axis of categories; measured).</summary>
    public static VbaException NotForIt() => DrawingErrors.Failed();

    /// <summary>Error 445, naming what is not done.</summary>
    public static VbaException NotDone(string what) => new(445, $"Object doesn't support this action: {what}.");
}

/// <summary>Reads arguments of members.</summary>
static class ArgumentReading
{
    /// <summary>An argument as a truth value, or what it is where it was left out.</summary>
    public static bool Flag(this VbaArguments arguments, int index, bool otherwise) => arguments.Has(index) ? arguments[index].ToBoolean() : otherwise;

    /// <summary>An argument as a whole number, or what it is where it was left out.</summary>
    public static int Whole(this VbaArguments arguments, int index, int otherwise) => arguments.Has(index) ? arguments[index].ToInt32() : otherwise;

    /// <summary>An argument as a number, or what it is where it was left out.</summary>
    public static double Number(this VbaArguments arguments, int index, double otherwise) => arguments.Has(index) ? arguments[index].ToDouble() : otherwise;

    /// <summary>An argument as a text, or what it is where it was left out.</summary>
    [return: NotNullIfNotNull(nameof(otherwise))]
    public static string? Text(this VbaArguments arguments, int index, string? otherwise = null) => arguments.Has(index) ? arguments[index].ToText() : otherwise;

    /// <summary>An argument that has to be a range.</summary>
    /// <exception cref="VbaException">Error 13: it is none.</exception>
    public static RangeObject Range(this VbaArguments arguments, int index) => arguments.Object<RangeObject>(index) ?? throw ExcelErrors.Mismatch();

    /// <summary>An argument that is a range where one is given; null where it was left out or is Nothing.</summary>
    /// <exception cref="VbaException">Error 13: it is something else.</exception>
    public static RangeObject? RangeOrNull(this VbaArguments arguments, int index) => arguments.Object<RangeObject>(index);

    /// <summary>
    /// The place, from 0, an index means in a collection: a number counts from 1, a text is a name, for which case does not count.
    /// </summary>
    /// <param name="index">The index a macro gives.</param>
    /// <param name="count">How many there are.</param>
    /// <param name="name">The name of the one at a place.</param>
    /// <returns>-1 where there is none.</returns>
    public static int Place(VbaValue index, int count, Func<int, string?>? name = null)
    {
        if (index.AsObject is { } holder)
            index = holder.GetDefault();
        if (index.IsText)
        {
            var text = index.ToText();
            for (var i = 0; name != null && i < count; i++)
            {
                if (string.Equals(name(i), text, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            return -1;
        }
        var place = index.ToInt32() - 1;
        return (uint)place < (uint)count ? place : -1;
    }
}

/// <summary>Ways of describing members that many of Excel's types have alike.</summary>
static class Descriptions
{
    /// <summary>
    /// What a collection has: Count, Item, the same as default member, and For Each over all.
    /// </summary>
    /// <param name="t">The description.</param>
    /// <param name="item">The type of what is in it.</param>
    /// <param name="count">How many there are.</param>
    /// <param name="find">What an index means, with the error where there is nothing.</param>
    /// <param name="each">What For Each goes over; all there are at its beginning where it is left out, so that the loop may delete them.</param>
    /// <param name="index">The name of the parameter.</param>
    public static void Collection<T>(this VbaTypeBuilder<T> t, string item, Func<T, int> count, Func<T, VbaValue, VbaValue> find, Func<T, IEnumerable<VbaValue>>? each = null, string index = "Index") where T : class
    {
        t.Get("Count As Long", o => count(o));
        t.Get($"Item({index}) As {item}", (o, a) => find(o, a[0]));
        t.Get($"_Default({index}) As {item}", (o, a) => find(o, a[0]));
        t.Hide("_Default");
        t.Default("_Default");
        t.Each(each ?? (o => Enumerable.Range(1, count(o)).Select(i => find(o, i)).ToArray()));
    }

    /// <summary>Optional parameters with a number, as members have them that take up to thirty arguments: "[Arg3], [Arg4], …".</summary>
    public static string Numbered(string name, int first, int last) =>
        string.Join(", ", Enumerable.Range(first, last - first + 1).Select(i => string.Create(CultureInfo.InvariantCulture, $"[{name}{i}]")));

    /// <summary>
    /// A property that keeps what it is given and changes nothing else: there is no window, printer or user here it could tell anything
    /// (<see cref="VbaSupport.Harmless"/>). The application tells its host of the change.
    /// </summary>
    public static void Kept<T>(this VbaTypeBuilder<T> t, string signature, VbaValue first) where T : ExcelObject =>
        t.Kept(signature, first, static o => o.Excel.KeptOf(o.KeptBy), static (o, name) => o.Excel.Told(o, name));

    /// <summary>Several such properties of one type that have the same value at first.</summary>
    /// <param name="t">The description.</param>
    /// <param name="names">Their names, with commas between.</param>
    /// <param name="type">Their type: "Boolean".</param>
    /// <param name="first">The value.</param>
    public static void Kept<T>(this VbaTypeBuilder<T> t, string names, string type, VbaValue first) where T : ExcelObject
    {
        foreach (var name in names.Split(',', StringSplitOptions.TrimEntries))
            t.Kept($"{name} As {type}", first);
    }
}

/// <summary>
/// An object that stands for a part of the application: its lists, the options of something. There is one of each kind; Excel makes it anew each time a macro asks for it.
/// </summary>
abstract class ApplicationPart(ExcelApplication excel) : ExcelObject
{
    public override ExcelApplication Excel => excel;

    public override object KeptBy => Type;
}

/// <summary>The members of an enumeration of the engine with the numbers Excel's constants have for them.</summary>
sealed class Choices<T>(params (T Value, int Number)[] pairs) where T : notnull
{
    /// <summary>The number of a member; Null for one Excel has no constant for.</summary>
    public VbaValue Of(T value)
    {
        foreach (var (known, number) in pairs)
        {
            if (EqualityComparer<T>.Default.Equals(known, value))
                return number;
        }
        return VbaValue.Null;
    }

    /// <summary>The member a number means; false for one Excel does not know.</summary>
    public bool TryGet(VbaValue number, out T value)
    {
        var wanted = number.ToInt32();
        foreach (var (known, other) in pairs)
        {
            if (other == wanted)
            {
                value = known;
                return true;
            }
        }
        value = default!;
        return false;
    }

    /// <summary>The member a number means.</summary>
    /// <exception cref="VbaException">Error 1004: the property does not take the number.</exception>
    public T Get(VbaValue number, string property, string type) => TryGet(number, out var value) ? value : throw ExcelErrors.CannotSet(property, type);
}

/// <summary>Values of cells and values of programs.</summary>
static class CellValues
{
    /// <summary>What a cell's value is to a program: a Double, a String, a Boolean, an error value (2007 for #DIV/0!), or Empty.</summary>
    public static VbaValue Of(in CellValue value) => value.Kind switch
    {
        ValueKind.Number => VbaValue.Double(value.Number),
        ValueKind.Text => VbaValue.Text(value.Text),
        ValueKind.Logical => VbaValue.Boolean(value.Logical),
        ValueKind.Error => VbaValue.Error(2000 + (int)value.Error),
        _ => default,
    };

    /// <summary>Values by row and column as an array of Variants that counts from 1, as Range.Value gives it.</summary>
    public static VbaValue Of(CellValue[,] values)
    {
        int rows = values.GetLength(0), columns = values.GetLength(1);
        var array = new VbaArray(VbaKind.Variant, (1, rows), (1, columns));
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
                array[r + 1, c + 1] = Of(values[r, c]);
        }
        return array;
    }

    /// <summary>Some values as an array of Variants that counts from 1, as Excel gives lists.</summary>
    public static VbaValue List(IReadOnlyList<VbaValue> values)
    {
        var array = new VbaArray(VbaKind.Variant, (1, values.Count));
        for (var i = 0; i < values.Count; i++)
            array[i + 1] = values[i];
        return array;
    }

    /// <summary>
    /// What a value of a program is as the value of a formula: numbers of all types, dates and amounts are numbers, CVErr an error, Null and what
    /// cannot be a value #VALUE!. An object is worth its default member.
    /// </summary>
    public static CellValue From(VbaValue value)
    {
        switch (value.Kind)
        {
            case VbaKind.Empty:
                return CellValue.Empty;
            case VbaKind.String:
                return value.ToText();
            case VbaKind.Boolean:
                return value.ToBoolean();
            case VbaKind.Error:
                return ErrorOf(value.ErrorNumber);
            case VbaKind.Null or VbaKind.Array or VbaKind.Record:
                return CellError.Value;
            case VbaKind.Object:
                return value.AsObject is { } held ? From(held.GetDefault()) : CellError.Value;
            default:
                var number = value.ToDouble();
                return double.IsFinite(number) ? number : CellError.Number;
        }
    }

    /// <summary>The error value of a number of CVErr (2042 for #N/A); #VALUE! for others.</summary>
    public static CellError ErrorOf(int number) => number is >= 2000 and < 2100 && Enum.IsDefined((CellError)(number - 2000)) ? (CellError)(number - 2000) : CellError.Value;
}
