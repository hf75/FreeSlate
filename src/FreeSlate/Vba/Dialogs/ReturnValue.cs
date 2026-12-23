namespace FreeSlate.Vba.Dialogs;

/// <summary>What an event hands to a program so that it can answer: "Cancel = True" sets the value of such an object (MSForms.ReturnBoolean).</summary>
sealed class ReturnValue(VbaType type, VbaValue value) : VbaObject
{
    public static readonly VbaType OfInteger = Described("ReturnInteger", "Long"), OfBoolean = Described("ReturnBoolean", "Boolean"), OfText = Described("ReturnString", "String"),
        OfSingle = Described("ReturnSingle", "Single"), OfEffect = Described("ReturnEffect", "fmDropEffect");

    static VbaType Described(string name, string value) => VbaType.Of<ReturnValue>(name, t =>
    {
        t.Property("Value As " + value, o => o.Value, (o, v) => o.Value = v);
        t.Default("Value");
    });

    public VbaValue Value { get; private set; } = value;

    /// <summary>Whether the program said True.</summary>
    public bool IsTrue => Value.bits != 0;

    /// <summary>The number, that of a key as a rule.</summary>
    public int Number => (int)Value.bits;

    public override VbaType Type => type;
}
