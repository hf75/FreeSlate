using FreeSlate.Vba;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The properties of looks that stand at the object itself: number format, alignment, protection. Ranges, styles, what Find looks for and what is shown have
/// them alike. What a property does not take raises error 1004; Null changes nothing (measured).
/// </summary>
static class LookProperties
{
    internal static readonly Choices<HorizontalAlignment> Across = new((HorizontalAlignment.General, 1), (HorizontalAlignment.Left, -4131), (HorizontalAlignment.Center, -4108), (HorizontalAlignment.Right, -4152),
        (HorizontalAlignment.Fill, 5), (HorizontalAlignment.Justify, -4130), (HorizontalAlignment.CenterContinuous, 7), (HorizontalAlignment.Distributed, -4117),
        // The numbers of the oldest macros.
        (HorizontalAlignment.Left, 2), (HorizontalAlignment.Center, 3), (HorizontalAlignment.Right, 4), (HorizontalAlignment.Justify, 6), (HorizontalAlignment.Distributed, 8));

    internal static readonly Choices<VerticalAlignment> Down = new((VerticalAlignment.Top, -4160), (VerticalAlignment.Center, -4108), (VerticalAlignment.Bottom, -4107), (VerticalAlignment.Justify, -4130),
        (VerticalAlignment.Distributed, -4117), (VerticalAlignment.Top, 1), (VerticalAlignment.Center, 2), (VerticalAlignment.Bottom, 3), (VerticalAlignment.Justify, 4), (VerticalAlignment.Distributed, 5));

    static readonly Choices<int> Orders = new((0, -5002), (1, -5003), (2, -5004));

    /// <summary>Describes the properties.</summary>
    /// <param name="t">The type that has them.</param>
    /// <param name="look">Whose look it is.</param>
    /// <param name="typed">Whether they have types of their own, as those of a style have, and are not Variants.</param>
    /// <param name="readOnly">Whether they are only read.</param>
    public static void Describe<T>(VbaTypeBuilder<T> t, Func<T, LookTarget> look, bool typed = false, bool readOnly = false) where T : ExcelObject
    {
        Property("NumberFormat", "String", l => l.Read(f => f.NumberFormat, code => NumberFormat.AmericanOf(code, l.Book.Culture)), (l, value) => Number(value, code => NumberFormat.FiledAmerican(code, l.Book.Culture)));
        Property("NumberFormatLocal", "String", l => l.Read(f => f.NumberFormat, code => LocalOf(code, l.Book.Culture)), (l, value) => Number(value, code => NumberFormat.FromLocal(code, l.Book.Culture)));
        Property("HorizontalAlignment", "XlHAlign", l => l.Read(f => f.Horizontal, a => Across.Of(a)), (_, value) => new FormatChange { Horizontal = Of(Across, value) });
        Property("VerticalAlignment", "XlVAlign", l => l.Read(f => f.Vertical, a => Down.Of(a)), (_, value) => new FormatChange { Vertical = Of(Down, value) });
        Property("WrapText", "Boolean", l => l.Read(f => f.WrapText), (_, value) => new FormatChange { WrapText = value.ToBoolean() });
        Property("ShrinkToFit", "Boolean", l => l.Read(f => f.ShrinkToFit), (_, value) => new FormatChange { ShrinkToFit = value.ToBoolean() });
        Property("AddIndent", "Boolean", l => l.Read(f => f.JustifyLastLine), (_, value) => new FormatChange { JustifyLastLine = value.ToBoolean() });
        Property("IndentLevel", "Long", l => l.Read(f => f.Indent, steps => steps), (_, value) => value.ToInt32() switch
        {
            // Less than nothing changes nothing, without an error (measured).
            < 0 => null,
            > 250 => throw ExcelErrors.Failed(),
            var steps => new FormatChange { Indent = steps },
        });
        Property("Orientation", "XlOrientation", l => l.Read(f => f.Rotation, turn => turn switch { 0 => -4128, 90 => -4171, -90 => -4170, 255 => -4166, _ => turn }), (_, value) => new FormatChange { TextRotation = Turn(value) });
        Property("ReadingOrder", null, l => l.Read(f => f.ReadingOrder, order => Orders.Of(order)), (_, value) => new FormatChange { ReadingOrder = Orders.TryGet(value, out var order) ? order : throw ExcelErrors.Failed() }, "ReadingOrder As Long");
        Property("Locked", "Boolean", l => l.Read(f => f.Locked), (_, value) => new FormatChange { Locked = value.ToBoolean() });
        Property("FormulaHidden", "Boolean", l => l.Read(f => f.FormulaHidden), (_, value) => new FormatChange { FormulaHidden = value.ToBoolean() });

        void Property(string name, string? type, Func<LookTarget, VbaValue> get, Func<LookTarget, VbaValue, FormatChange?> change, string? signature = null)
        {
            signature ??= typed ? $"{name} As {type}" : name;
            if (readOnly)
                t.Get(signature, o => get(look(o)));
            else
                t.Property(signature, o => get(look(o)), (o, value) => Set(look(o), name, value, change));
        }
    }

    static void Set(LookTarget look, string name, VbaValue value, Func<LookTarget, VbaValue, FormatChange?> change)
    {
        if (value.IsNull)
        {
            look.Forget(name);
            return;
        }
        FormatChange? made;
        try
        {
            made = change(look, value);
        }
        catch (VbaException)
        {
            throw ExcelErrors.CannotSet(name, look.Kind);
        }
        if (made != null)
            look.Change(made);
    }

    static T Of<T>(Choices<T> choices, VbaValue value) where T : notnull => choices.TryGet(value, out var chosen) ? chosen : throw ExcelErrors.Failed();

    /// <summary>A number format by the code a macro gives; an empty one is General (measured).</summary>
    static FormatChange Number(VbaValue value, Func<string, string?> filed)
    {
        // A truth value is no format, but a number is (measured).
        var code = value.Kind == VbaKind.Boolean ? throw ExcelErrors.Failed() : value.ToText();
        return new FormatChange { NumberFormat = code.Length == 0 ? "General" : filed(code) ?? throw ExcelErrors.Failed() };
    }

    /// <summary>A number format as the user's Excel writes it.</summary>
    public static string LocalOf(string code, Culture culture) => NumberFormat.BuiltInId(code) is > 0 and var id ? NumberFormat.BuiltInLocal(id, culture) : NumberFormat.ToLocal(code, culture);

    /// <summary>An angle from -90 to 90 degrees, or one of the four directions macros have names for.</summary>
    static int Turn(VbaValue value) => (int)value.ToDouble() switch
    {
        -4128 => 0,
        -4166 or 255 => 255,
        -4171 => 90,
        -4170 => -90,
        >= -90 and <= 90 and var turn => turn,
        _ => throw ExcelErrors.Failed(),
    };
}
