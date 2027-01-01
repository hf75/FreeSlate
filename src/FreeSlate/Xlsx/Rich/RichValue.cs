using System.Globalization;
using FreeSlate.Html;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx;

/// <summary>What a rich value is: what a cell can hold beside a number, a text, a logical value and an error.</summary>
public enum RichKind
{
    /// <summary>A thing with fields, such as a city with its name, its country and its population; the cell shows its text.</summary>
    Entity,
    /// <summary>An entity one of Excel's services keeps up to date (stocks, geography): it stays as the file has it.</summary>
    LinkedEntity,
    /// <summary>A picture in the cell, kept in the workbook.</summary>
    Picture,
    /// <summary>A picture in the cell that is named by its address on the web, as the function IMAGE gives it.</summary>
    WebPicture,
    /// <summary>A link: an address and the text shown for it.</summary>
    Link,
    /// <summary>A number that brings its own number format.</summary>
    FormattedNumber,
    /// <summary>A number, a text or a logical value that has fields of its own.</summary>
    Annotated,
    /// <summary>Several values in rows and columns, as the field of an entity: a formula that reads the field spills them.</summary>
    Array,
    /// <summary>An error value with what is known about it (the field #FIELD! misses).</summary>
    Error,
    /// <summary>What newer versions of Excel or its services put into cells and the engine keeps as it is.</summary>
    Other,
}

/// <summary>A field of a rich value: a name and a value, which may be a rich value again.</summary>
/// <param name="Name">The name, of 1 to 255 characters; formulas find it in either case.</param>
public sealed record RichField(string Name, CellValue Value)
{
    /// <summary>
    /// Whether formulas read the field: =A1.Name gives #FIELD! for one they do not. They read none whose name begins with
    /// a character of the first 256 that is no plain letter or digit ("Größe" they do, "Öl" and "#1" not).
    /// </summary>
    public bool InFormulas { get; init; } = true;

    /// <summary>Whether the field is offered where a formula is written and where a list is sorted, filtered or searched.</summary>
    public bool InLists { get; init; } = true;

    /// <summary>Whether the card of the value shows the field.</summary>
    public bool OnCard { get; init; } = true;

    /// <summary>
    /// The number format the field is shown in, in the notation of files; null for none. A cell in General takes it when
    /// a formula that reads the field is typed into it, as it takes the format of a cell the formula names.
    /// </summary>
    public string? NumberFormat { get; init; }

    public static implicit operator RichField((string Name, CellValue Value) field) => new(field.Name, field.Value);
}

/// <summary>
/// A rich value: an entity with fields, a picture in a cell, a link, a number with its own format, several values.
/// A cell holds it as its value (<see cref="CellValue.Rich"/>): programs that know nothing of it see its
/// <see cref="Basic"/> value, #VALUE! for all that is no number, text or logical value, which is also what the file
/// writes into the cell for them. Formulas pass it on (=A1), read its fields (=A1.Population) and calculate with the
/// number, text or logical value it stands for; other rich values give them #VALUE!.
/// A rich value never changes; a cell is given another one.
/// </summary>
public sealed class RichValue : IEquatable<RichValue>
{
    /// <summary>The most levels of values within values: deeper ones a file has are read as #VALUE!.</summary>
    internal const int Deepest = 64;

    /// <param name="items">
    /// A value for each key of the structure: a double, a string, a bool, a CellError, a RichValue, a RichArray or a
    /// PropertyBag, as the type of the key asks for it.
    /// </param>
    internal RichValue(RichStructure structure, object[] items, CellValue? basic = null, CellPicture? picture = null)
    {
        Structure = structure;
        Items = items;
        Basic = basic ?? (structure.Type == RichStructure.PythonType ? this[RichStructure.PythonBasic] : null) switch
        {
            double number => number,
            string text => text,
            bool logical => logical,
            _ => CellValue.From(CellError.Value),
        };
        Picture = picture;
        foreach (var item in items)
            Depth = Math.Max(Depth, 1 + (item is RichValue inner ? inner.Depth : item is RichArray array ? array.Depth : 0));
        if (!Met && Kind is not (RichKind.FormattedNumber or RichKind.Annotated or RichKind.Error))
            Met = true;
    }

    /// <summary>
    /// Whether there has been a rich value that is no number, text, logical value or error: until there is one, the
    /// functions need not be shielded from them (see Evaluator.Invoke), which costs each call a look at its arguments.
    /// </summary>
    internal static volatile bool Met;

    internal RichStructure Structure { get; }
    internal object[] Items { get; }

    /// <summary>How many levels of values the value has.</summary>
    internal int Depth { get; }

    public RichKind Kind => Structure.Kind;

    /// <summary>The name files give the value's type: _entity, _localImage, _webimage, _hyperlink.</summary>
    public string TypeName => Structure.Type;

    /// <summary>
    /// The value it stands for where rich values are not known: the number of a formatted one, the number, text or
    /// logical value of one with fields, the error of an error; #VALUE! for the others.
    /// </summary>
    public CellValue Basic { get; }

    /// <summary>The error a cell with the value has in a file for those who do not know the real one: #REF! where another program may not be started, #VALUE! for all others (measured).</summary>
    internal CellError Older => Kind == RichKind.Error && Items is [10.0, 38.0] ? CellError.Reference : Basic.IsError ? Basic.Error : CellError.Value;

    /// <summary>Whether it is the error of Python code: Excel shows a word of its own for the numbers 1 to 5 of what is behind it (measured).</summary>
    internal bool IsPythonError => Kind == RichKind.Error && this["errorType"] is 18.0 && this["subType"] is >= 1.0 and <= 5.0;

    /// <summary>
    /// The text a cell shows for an entity or a link, "" for a value that has none: a picture, and an entity its maker
    /// gave no text (a cell shows Excel's word for a record then).
    /// </summary>
    public string Text => (TypeName == RichStructure.PythonType ? this[RichStructure.PythonClass] as string : Kind == RichKind.Link ? this["Text"] as string ?? this["Address"] as string : Core[RichStructure.DisplayString] as string) ?? "";

    /// <summary>The name of the picture Excel shows before the text of an entity ("City"), null for none: Excel shows its picture for anything then.</summary>
    public string? Icon => Core[RichStructure.Icon] as string;

    /// <summary>The number format of a number that brings one, in the notation of files; null for others.</summary>
    public string? NumberFormat => Formats?.Self;

    /// <summary>The value's own number format, read once; null for none and for what is none.</summary>
    internal NumberFormat? ShownFormat => NumberFormat is not { } code ? null : shownFormat ??= Xlsx.Formats.NumberFormat.TryParse(code, out var format) ? format : null;

    NumberFormat? shownFormat;

    /// <summary>The picture of a cell with one; null for other values.</summary>
    public CellPicture? Picture { get; }

    /// <summary>The address of a link; null for other values.</summary>
    public string? Address => Kind == RichKind.Link ? this["Address"] as string ?? "" : null;

    /// <summary>The error an error value is; null for other values.</summary>
    public CellError? Error => Kind == RichKind.Error ? Basic.Error : null;

    /// <summary>The name of the field #FIELD! says is not there (Mayor for =A2.Mayor); null for other values.</summary>
    public string? MissingField => Kind == RichKind.Error ? this["field"] as string : null;

    /// <summary>The number by which Excel's help tells the reasons of an error apart; null where the value has none.</summary>
    public int? ErrorDetail => Kind == RichKind.Error && this["subType"] is double number && Math.Abs(number) < int.MaxValue ? (int)number : null;

    /// <summary>
    /// Whether the value is one a cell shows #UNKNOWN! for (measured): several values, which only fields hold, and what is
    /// none of the kinds the engine knows and has no text.
    /// </summary>
    internal bool IsUnknown => Kind == RichKind.Array || Kind == RichKind.Other && Basic.Kind == ValueKind.Error && Text.Length == 0;

    /// <summary>Whether an error value says nothing beside which error it is.</summary>
    internal bool IsPlainError => Kind == RichKind.Error && Structure.Keys.Length <= 2 && this["subType"] is null or 0.0;

    /// <summary>How many rows the values of an array have; 1 for other values.</summary>
    public int Rows => Values?.Rows ?? 1;

    /// <summary>How many columns the values of an array have; 1 for other values.</summary>
    public int Columns => Values?.Columns ?? 1;

    /// <summary>One of the values of an array, by its row and column from zero; another value is its only one itself.</summary>
    public CellValue this[int row, int column]
    {
        get
        {
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual((uint)row, (uint)Rows, nameof(row));
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual((uint)column, (uint)Columns, nameof(column));
            return Values is { } values ? Shown(values.Items[row * values.Columns + column]) : CellValue.From(this);
        }
    }

    /// <summary>The values of an array value.</summary>
    internal RichArray? Values => Kind == RichKind.Array ? this["array"] as RichArray : null;

    /// <summary>The value that has the text and the fields: that of an entity a service keeps lies in a value of its own ([MS-XLSX] 2.6.186, %cvi).</summary>
    RichValue Core => Kind == RichKind.LinkedEntity && this["%cvi"] is RichValue core ? core : this;

    /// <summary>The value of a key as it is kept, null where the value has no such key.</summary>
    internal object? this[string key] => Structure.Find(key) is >= 0 and var at && at < Items.Length ? Items[at] : null;

    // ---------------------------------------------------------------- fields

    /// <summary>
    /// The fields in the order the value's maker gave them, else in that of the file: those formulas can name, whether or
    /// not they are shown (see <see cref="RichField"/>). Keys that say how the value is shown are none.
    /// </summary>
    public IReadOnlyList<RichField> Fields => fields ??= Core is var core && core != this ? core.Fields : [.. Order().Select(Field)];

    IReadOnlyList<RichField>? fields;

    IEnumerable<int> Order()
    {
        var named = new bool[Items.Length];
        if ((this[RichStructure.Display] as PropertyBag)?["^Order"] is object[] order)
        {
            foreach (var name in order.OfType<string>())
            {
                if (Structure.Find(name) is >= 0 and var at && at < named.Length && !named[at] && Structure.IsField(at))
                {
                    named[at] = true;
                    yield return at;
                }
            }
        }
        for (var i = 0; i < Items.Length; i++)
        {
            if (!named[i] && Structure.IsField(i) && Structure.Find(Structure.Keys[i].Name) == i)
                yield return i;
        }
    }

    RichField Field(int at)
    {
        var name = Structure.Keys[at].Name;
        return new RichField(name, Shown(Items[at]))
        {
            InFormulas = IsRead(at), InLists = Flag(name, "ShowInAutoComplete"), OnCard = Flag(name, "ShowInCardView"), NumberFormat = Formats?.Of(name),
        };
    }

    bool Flag(string key, string flag) => (this[RichStructure.Flags] as PropertyBag)?[key] is not PropertyBag flags || flags[flag] is not false;

    /// <summary>
    /// The value of a field as a formula reads it, found by its name in either case; #FIELD! where the value has no such
    /// field or one that formulas do not read.
    /// </summary>
    public CellValue Field(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return Core is var core && core.Place(name) is >= 0 and var at ? Shown(core.Items[at]) : CellValue.From(CellError.Field);
    }

    /// <summary>Whether the value has a field of a name that formulas read.</summary>
    public bool HasField(string name) => Core.Place(name) >= 0;

    /// <summary>
    /// The value of a field as sorts and filters find it (measured): also one that formulas do not read, but none that is kept out of
    /// lists and none whose name begins with #; filters ask for just the letters of its name. Null where there is none.
    /// </summary>
    internal CellValue? Listed(string name, bool exact)
    {
        var core = Core;
        if (name.StartsWith('#') || core.Structure.Find(name) is not (>= 0 and var at) || at >= core.Items.Length || !core.Structure.IsField(at))
            return null;
        var key = core.Structure.Keys[at].Name;
        if (exact && key != name || !core.Flag(key, "ShowInAutoComplete"))
            return null;
        return Shown(core.Items[at]);
    }

    /// <summary>The number format a field is shown in, null for none and where there is no such field.</summary>
    internal string? FormatOf(string name) => Core is var core && core.Place(name) is >= 0 and var at ? core.Formats?.Of(core.Structure.Keys[at].Name) : null;

    /// <summary>The place of a field formulas read, -1 for none.</summary>
    int Place(string name) => Structure.Find(name) is >= 0 and var at && at < Items.Length && Structure.IsField(at) && IsRead(at) ? at : -1;

    bool IsRead(int at) => Structure.Keys[at].Name is var name && RichStructure.IsReadable(name) && Flag(name, "ShowInDotNotation");

    /// <summary>The number formats of the value and of its fields; null where it has none.</summary>
    PropertyFormats? Formats => this[RichStructure.Format] is PropertyBag bag ? new PropertyFormats(bag) : null;

    readonly record struct PropertyFormats(PropertyBag Bag)
    {
        public string? Self => (Bag["_Self"] as RichStyle)?.ShownFormat;
        public string? Of(string key) => Bag[key] is RichStyle style ? style.NumberFormat ?? style.ShownFormat : null;
    }

    /// <summary>An item as the value of a cell; what no cell can hold is #UNKNOWN!, as Excel shows it (measured).</summary>
    internal static CellValue Shown(object item) => item switch
    {
        string text => CellValue.From(text),
        double number => CellValue.From(number),
        bool logical => CellValue.From(logical),
        CellError error => CellValue.From(error),
        RichValue rich => CellValue.From(rich),
        _ => CellValue.From(CellError.Unknown),
    };

    // ---------------------------------------------------------------- values a program makes

    /// <summary>
    /// An entity: a text for the cell to show and fields that formulas read, in the order its card shows them. The
    /// value of a field may be an entity again, an array or a picture.
    /// </summary>
    /// <param name="icon">The name of the picture Excel shows before the text ("City"), null for its picture for anything.</param>
    public static RichValue Entity(string text, IEnumerable<RichField> fields, string? icon = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(fields);
        return RichMaker.Make(RichStructure.EntityType, null, text, [.. fields], icon);
    }

    /// <summary>An entity: a text for the cell to show and fields that formulas read: Entity("Berlin", ("Country", "Germany"), ("Population", 3_700_000)).</summary>
    public static RichValue Entity(string text, params RichField[] fields) => Entity(text, (IEnumerable<RichField>)fields);

    /// <summary>A number, a text or a logical value with fields of its own: it is calculated with as the value it is, and formulas read its fields.</summary>
    public static RichValue Annotated(CellValue value, params RichField[] fields)
    {
        ArgumentNullException.ThrowIfNull(fields);
        if (value.Kind is not (ValueKind.Number or ValueKind.Text or ValueKind.Logical))
            throw new ArgumentException("Only a number, a text or a logical value can be given fields of its own.", nameof(value));
        return RichMaker.Make(RichStructure.AnnotatedType, value.Plain, null, fields, null);
    }

    /// <summary>A number that brings its number format, in the notation of files ("0.00", "yyyy-mm-dd"): a cell in General shows it in that.</summary>
    /// <exception cref="FormatException">The code is no number format.</exception>
    public static RichValue Formatted(double number, string format)
    {
        ArgumentNullException.ThrowIfNull(format);
        if (!double.IsFinite(number))
            throw new ArgumentException("The number is none a cell can hold.", nameof(number));
        Xlsx.Formats.NumberFormat.Taken(format);
        return new RichValue(RichStructure.FormattedNumber, [new PropertyBag(["_Self"], [new RichStyle(format, format)])], CellValue.From(number));
    }

    /// <summary>Several values in rows and columns, for the field of an entity: a formula that reads the field spills them.</summary>
    public static RichValue Array(CellValue[,] values)
    {
        ArgumentNullException.ThrowIfNull(values);
        var (rows, columns) = (values.GetLength(0), values.GetLength(1));
        if (rows == 0 || columns == 0)
            throw new ArgumentException("An array has at least one row and one column.", nameof(values));
        if (rows > Grid.Rows || columns > Grid.Columns)
            throw new ArgumentException("An array has at most as many rows and columns as a sheet.", nameof(values));
        var items = new object[checked(rows * columns)];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
                items[r * columns + c] = RichMaker.Item(values[r, c]);
        }
        return RichMaker.Checked(new RichValue(RichStructure.ArrayStructure, [new RichArray(rows, columns, items)]));
    }

    /// <summary>A link: an address and the text a cell shows for it.</summary>
    public static RichValue Link(string address, string? text = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        return new RichValue(RichStructure.Link, [address, string.IsNullOrEmpty(text) ? address : text]);
    }

    /// <summary>
    /// A picture for a cell, which the workbook keeps: the bytes of a PNG, JPEG, GIF, BMP or TIFF file, or of an icon (.ico), whose largest picture becomes a PNG.
    /// <see cref="Worksheet.InsertPictureInCell(string, byte[], string)"/> puts one into a cell.
    /// </summary>
    /// <param name="description">What a screen reader says in the picture's place, and what the cell is sorted and searched by.</param>
    /// <exception cref="ArgumentException">The bytes are no such picture.</exception>
    public static RichValue FromPicture(byte[] picture, string description = "")
    {
        ArgumentNullException.ThrowIfNull(picture);
        ArgumentNullException.ThrowIfNull(description);
        if (!CellPicture.IsPicture(picture))
            throw new ArgumentException("The bytes are no picture a cell takes: PNG, JPEG, GIF, BMP or TIFF.", nameof(picture));
        return RichMaker.FromFile(new CellPicture(null, null, Ico.IsIco(picture) ? Ico.ToPng(picture) ?? picture : picture) { Description = description });
    }

    /// <summary>
    /// A picture from the web as the function IMAGE gives one: its address, with the picture as it was fetched, which the workbook
    /// keeps, too. Without one the cell shows nothing.
    /// </summary>
    /// <param name="height">The height in pixels for <see cref="PictureSizing.Custom"/>; null for the one that goes with the width.</param>
    /// <param name="width">The width in pixels for <see cref="PictureSizing.Custom"/>; null for the one that goes with the height.</param>
    public static RichValue FromWeb(string address, byte[]? picture = null, string description = "", PictureSizing sizing = PictureSizing.Fit, double? height = null, double? width = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ArgumentNullException.ThrowIfNull(description);
        if (picture != null && !CellPicture.IsPicture(picture))
            throw new ArgumentException("The bytes are no picture a cell takes: PNG, JPEG, GIF, BMP, TIFF, WebP or an icon.", nameof(picture));
        if (picture != null && Ico.IsIco(picture))
            picture = Ico.ToPng(picture) ?? picture;
        if (!Enum.IsDefined(sizing) || (sizing == PictureSizing.Custom) != (height != null || width != null))
            throw new ArgumentException("A height or a width goes with a sizing of its own, and only with that.", nameof(sizing));
        foreach (var size in new[] { height, width })
        {
            if (size is { } given && !(given >= 0 && double.IsFinite(given)))
                throw new ArgumentOutOfRangeException(nameof(height), given, "A size is given in pixels, from 0 on.");
        }
        return RichMaker.FromWeb(new CellPicture(null, null, picture) { Address = address, Description = description, Sizing = sizing, Height = height, Width = width }, RichMaker.Standalone);
    }

    // ---------------------------------------------------------------- comparing

    /// <summary>
    /// Whether two rich values are the same: the same kind with the same fields and values. How they are shown (their
    /// text, icon, formats, the order of their fields) does not count, as Excel compares them.
    /// </summary>
    public bool Equals(RichValue? other) => other != null && RichComparer.Same(this, other);

    public override bool Equals(object? other) => Equals(other as RichValue);

    /// <summary>
    /// Whether a cell that holds the value holds the other one too, with all that is shown of it: what a formula gives
    /// each time anew (a picture from the web, a number with its format, an error) is the same by what it says.
    /// </summary>
    internal bool Shows(RichValue other) => ReferenceEquals(this, other)
        || (Kind is RichKind.FormattedNumber or RichKind.Error && NumberFormat == other.NumberFormat || Kind == RichKind.WebPicture && Picture!.LooksAs(other.Picture)) && Equals(other);

    public override int GetHashCode() => hash != 0 ? hash : hash = RichComparer.Hash(this) | 1;

    int hash;

    public static bool operator ==(RichValue? left, RichValue? right) => left is null ? right is null : left.Equals(right);
    public static bool operator !=(RichValue? left, RichValue? right) => !(left == right);

    /// <summary>The value's text; for one without, what it is.</summary>
    public override string ToString() => Kind switch
    {
        RichKind.FormattedNumber or RichKind.Annotated or RichKind.Error => Basic.ToString(),
        RichKind.Picture or RichKind.WebPicture => Picture?.Description ?? "",
        RichKind.Array => string.Create(CultureInfo.InvariantCulture, $"{{{Rows}x{Columns}}}"),
        _ => Text,
    };
}
