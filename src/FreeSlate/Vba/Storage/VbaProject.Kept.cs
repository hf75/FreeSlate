using FreeSlate.Opc;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

// What a project holds at a moment: to tell whether it changed since it was read, and to put it back (see History of workbooks).
public sealed partial class VbaProject
{
    /// <summary>What a project holds at a moment. Two moments between which nothing changed share it.</summary>
    internal sealed class Kept
    {
        public required (string Name, string Description, string Constants, string HelpFile, int HelpContextId, string Id) Texts { get; init; }
        public required int CodePage { get; init; }
        public required Protected Protection { get; init; }
        public required VbaReference[] References { get; init; }
        public required List<KeptModule> Modules { get; init; }

        public bool Same(Kept other) =>
            Texts == other.Texts && CodePage == other.CodePage && Protection == other.Protection && References.AsSpan().SequenceEqual(other.References)
            && Modules.Count == other.Modules.Count && Modules.Zip(other.Modules).All(p => p.First.Same(p.Second));
    }

    internal sealed record KeptModule(VbaModule Module, string Name, string Code, string Description, int HelpContextId, bool HasDefaultInstance, bool IsExposed, bool IsReadOnly,
        (string Name, string Value)[] Head, VbaSource.Hidden[] Lines, CompoundStorage? Designer)
    {
        /// <summary>Whether the text the file has of the module is the same.</summary>
        public bool SameText(KeptModule other) =>
            Module == other.Module && Name == other.Name && Code == other.Code && Description == other.Description && HelpContextId == other.HelpContextId
            && HasDefaultInstance == other.HasDefaultInstance && IsExposed == other.IsExposed && Head.AsSpan().SequenceEqual(other.Head) && Lines.AsSpan().SequenceEqual(other.Lines);

        public bool Same(KeptModule other) =>
            SameText(other) && IsReadOnly == other.IsReadOnly && (Designer == null ? other.Designer == null : other.Designer != null && Designer.Same(other.Designer));
    }

    /// <summary>What the project holds now; the state from before where it is the same.</summary>
    internal Kept Take(Kept? before)
    {
        var kept = new Kept
        {
            Texts = (Name, Description, Constants, HelpFile, HelpContextId, id), CodePage = codePage, Protection = protection, References = [.. references],
            Modules = modules.Select(m => new KeptModule(m, m.Name, m.Code, m.Description, m.HelpContextId, m.HasDefaultInstance, m.IsExposed, m.IsReadOnly, [.. m.Head], m.Lines, m.Designer)).ToList(),
        };
        return before != null && kept.Same(before) ? before : kept;
    }

    /// <summary>What the project holds now that its file does not say; null where that says it all, and the state from before where it is the same.</summary>
    internal Kept? Changes(Kept? before)
    {
        var now = Take(before ?? origin?.Kept);
        return origin != null && (now == origin.Kept || now.Same(origin.Kept)) ? null : now;
    }

    /// <summary>Gives the project what it held at a moment, or what its file says (null); its modules stay the same objects.</summary>
    internal void Restore(Kept? kept)
    {
        kept ??= origin?.Kept;
        if (kept == null)
            return;
        (name, Description, Constants, HelpFile, HelpContextId, id) = kept.Texts;
        (codePage, protection) = (kept.CodePage, kept.Protection);
        references.Clear();
        references.AddRange(kept.References);
        modules.Clear();
        foreach (var module in kept.Modules)
        {
            module.Module.Restore(module);
            modules.Add(module.Module);
        }
    }
}

public sealed partial class VbaModule
{
    internal void Restore(VbaProject.KeptModule kept)
    {
        name = kept.Name;
        if (Code != kept.Code)
            Code = kept.Code;
        if (!Lines.AsSpan().SequenceEqual(kept.Lines))
            Take(kept.Lines);
        Head.Clear();
        Head.AddRange(kept.Head);
        (Description, HelpContextId, HasDefaultInstance, IsExposed, IsReadOnly, Designer) = (kept.Description, kept.HelpContextId, kept.HasDefaultInstance, kept.IsExposed, kept.IsReadOnly, kept.Designer);
    }
}
