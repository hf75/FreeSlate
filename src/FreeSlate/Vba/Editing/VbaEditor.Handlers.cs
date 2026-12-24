using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

/// <summary>An event a module can handle: what Office's editor offers in the lists over the text of a module.</summary>
/// <param name="Name">Its name: "Change".</param>
/// <param name="Parameters">What the procedure that handles it takes: "ByVal Target As Range".</param>
public sealed record VbaEventHandler(string Name, string Parameters);

// The procedures that handle events.
public sealed partial class VbaEditor
{
    /// <summary>
    /// The events of something a module can hear, with what their procedures take: of the document or the dialog itself ("Worksheet", "UserForm"), of a control in it, of a variable declared
    /// WithEvents, of the class ("Class": Initialize and Terminate). Empty where the module knows nothing of the name that has events.
    /// </summary>
    public IReadOnlyList<VbaEventHandler> EventsOf(VbaModule module, string source)
    {
        ArgumentNullException.ThrowIfNull(source);
        return Heard(module, source).Events;
    }

    /// <summary>
    /// Writes the empty procedure that handles an event at the end of a module, as Office's editor does when somebody chooses it in the lists over the text.
    /// </summary>
    /// <returns>The line of the text that declares it, from 0.</returns>
    /// <exception cref="InvalidOperationException">There is no such event, or the module handles it already.</exception>
    public int AddHandler(VbaModule module, string source, string eventName)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(eventName);
        var (name, events) = Heard(module, source);
        var found = events.FirstOrDefault(e => e.Name.Equals(eventName, StringComparison.OrdinalIgnoreCase)) ?? throw new InvalidOperationException($"{module.Name} hears no event {eventName} of {source}.");
        var procedure = name + "_" + found.Name;
        if (Procedures(module).Any(p => p.Name.Equals(procedure, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException($"{module.Name} has a procedure {procedure} already.");
        var before = module.Code.TrimEnd('\r', '\n', ' ', '\t');
        var head = before.Length == 0 ? "" : before + "\r\n\r\n";
        module.Code = head + $"Private Sub {procedure}({found.Parameters})\r\n\r\nEnd Sub\r\n";
        return head.Count(c => c == '\n');
    }

    (string Name, IReadOnlyList<VbaEventHandler> Events) Heard(VbaModule module, string source)
    {
        ArgumentNullException.ThrowIfNull(module);
        var made = machine.Make(m => Read(m).Syntax).Modules.Find(m => m.Source == module);
        if (made == null || made.IsStandard)
            return (source, []);
        if (module.Kind == VbaModuleKind.Class && source.Equals("Class", StringComparison.OrdinalIgnoreCase))
            return ("Class", [new("Initialize", ""), new("Terminate", "")]);
        if (made.BaseType is { } own && own.EventName.Equals(source, StringComparison.OrdinalIgnoreCase))
            return (own.EventName, Of(own));
        if (made.Variables.Find(v => v.WithEvents && v.Name.Equals(source, StringComparison.OrdinalIgnoreCase)) is { } variable)
            return (variable.Name, Of(variable.Type.Class));
        return made.BaseType?.Find(source) is { } member ? (member.Name, Of(member.Result.Class)) : (source, []);

        static IReadOnlyList<VbaEventHandler> Of(IObjectType? type) => type switch
        {
            VbaType known => [.. known.RaisedEvents.Where(e => !e.IsHidden).Select(e => new VbaEventHandler(e.Name, Declared(e.ParameterList)))],
            ProgramModule written => [.. written.Events.Values.Select(e => new VbaEventHandler(e.Name, Declared(e.Parameters)))],
            _ => [],
        };
    }

    /// <summary>Parameters as Office's editor writes them: ByVal is said, ByRef is not, and what Microsoft Forms has is named with its library.</summary>
    static string Declared(IReadOnlyList<VbaParameter> parameters) => string.Join(", ", parameters.Select(p =>
        (p.IsByRef ? "" : "ByVal ") + p.Name + (p.Type.IsArray ? "()" : "") + " As " + (p.Type.Class is VbaType { Library.Name: "MSForms" } ? "MSForms." : "") + (p.Type.IsArray ? p.Type.Element!.Name : p.TypeName)));
}
