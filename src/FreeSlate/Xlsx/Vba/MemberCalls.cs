using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Calls of members of the objects macros see, from the engine itself: what does the same work under another name goes the same way as a macro would.</summary>
static class MemberCalls
{
    /// <summary>Calls a member of an object, which may take its time.</summary>
    public static async ValueTask<VbaValue> Do(VbaObject target, string member, params VbaValue[] given)
    {
        const VbaMemberKinds kinds = VbaMemberKinds.Method | VbaMemberKinds.Get;
        var known = target.Type.Need(member, kinds);
        var arguments = known.Arrange(given);
        return known.Find(kinds)!.Invoke(target, new VbaArguments(null, arguments, 0, arguments.Length), out var result, out var waiting) ? result : await waiting;
    }

    /// <summary>Gives a property of an object a value.</summary>
    public static ValueTask Put(VbaObject target, string member, VbaValue value) => PutAt(target, member, value);

    /// <summary>Gives a property that takes arguments a value, as HasAxis(1, 2) = True.</summary>
    public static async ValueTask PutAt(VbaObject target, string member, VbaValue value, params VbaValue[] given)
    {
        const VbaMemberKinds kinds = VbaMemberKinds.Let | VbaMemberKinds.Set;
        var known = target.Type.Need(member, kinds);
        VbaValue[] arguments = [.. known.Arrange(given, 1)[..^1], value];
        if (!known.Find(kinds)!.Invoke(target, new VbaArguments(null, arguments, 0, arguments.Length), out _, out var waiting))
            await waiting;
    }

    /// <summary>What a member gives, as the object it is.</summary>
    public static VbaObject Part(VbaObject target, string member, params VbaValue[] given) => target.Call(member, given).AsObject ?? throw ExcelErrors.Failed();
}
