using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba;

/// <summary>An object of a class module or a form of the program: the values of its variables, and for a form the host's object behind it.</summary>
sealed class VbaInstance : VbaObject
{
    internal VbaInstance(ProgramModule type, VbaMachine machine)
    {
        (Class, Machine) = (type, machine);
        machine.PrepareStatics(type);
        Fields = [.. type.Initial];
        for (var i = 0; i < Fields.Length; i++)
        {
            // Arrays and records are each object's own.
            if (Fields[i].kind is VbaKind.Array or VbaKind.Record)
                Fields[i] = type.Variables[i].Type.Initial;
        }
    }

    public ProgramModule Class { get; }

    public VbaMachine Machine { get; }

    public VbaValue[] Fields { get; }

    /// <summary>For a form: the host's object, whose members are the form's too.</summary>
    public VbaObject? Base { get; set; }

    /// <summary>Class_Terminate has run or runs.</summary>
    public bool IsTerminated { get; set; }

    public override VbaType Type => Base?.Type ?? NoMembers;

    static readonly VbaType NoMembers = VbaType.Of<VbaInstance>("Object", _ => { });

    public override string TypeName => Class.Name;

    public override object Identity => this;

    /// <summary>Whether it is of a class: its own, or one it implements.</summary>
    public bool Is(IObjectType type) => ReferenceEquals(type, Class) || Class.Implemented.Exists(i => ReferenceEquals(i.Type, type)) || type is VbaType host && Implements(host);

    public bool Implements(VbaType type) => Class.Implemented.Exists(i => ReferenceEquals(i.Type, type)) || Class.BaseType?.Is(type) == true;

    internal override bool HasDefault => Class.DefaultMember != null || Class.DefaultVariable != null || Base?.HasDefault == true;

    internal override VbaValue GetDefault() => Machine.GetDefault(this);

    internal override void Released(VbaMachine machine) => machine.Terminate(this);
}
