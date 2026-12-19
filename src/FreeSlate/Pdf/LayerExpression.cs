namespace FreeSlate.Pdf;

// 8.11.2.2. An expression can be an indirect graph. Complete every
// reachable operand for validation, memoize shared subexpressions, and
// distinguish an ignored intent from a group in the OFF state.
sealed partial class PdfFile
{
    sealed class ExpressionFrame(object?[] row,string op)
    {
        internal readonly object?[] Items = row;
        internal int Next = 1;
        internal bool? Result;
        internal void Combine(bool? item)
        {
            if (item is not bool on) return;
            Result = op switch { "Not" => !on, "Or" => (Result ?? false) || on, _ => (Result ?? true) && on };
        }
    }

    bool ValidIntentName(string name,bool config) => name is "View" or "Design" ||
        config && name == "All" || Version == "2.0" && PdfDeveloperRegistry.Classify(name,true) == "Second";

    internal bool TryLayerExpression(object value,Func<Dict,bool> member, Func<Dict,bool?> state,
        Action<int> charge,out bool? visible)
    {
        visible = null;
        if (value is not object?[] root) return false;
        Dictionary<object?[],bool?> done = [];
        Stack<ExpressionFrame> stack = [];
        HashSet<object?[]> path = [];

        bool Begin(object?[] row)
        {
            charge(row.Length+1);
            if (row.Length < 2 || !path.Add(row)) return false;
            string op = Name(row[0]);
            if (op is not ("And" or "Or" or "Not") || op == "Not" && row.Length != 2) return false;
            stack.Push(new(row,op));
            return true;
        }

        if (!Begin(root)) return false;
        while (stack.TryPeek(out var frame))
        {
            if (frame.Next == frame.Items.Length)
            {
                stack.Pop();
                path.Remove(frame.Items);
                done.Add(frame.Items,frame.Result);
                if (stack.TryPeek(out var parent)) parent.Combine(frame.Result);
                else visible = frame.Result;
                continue;
            }
            switch (Resolve(frame.Items[frame.Next++]))
            {
                case Dict group when member(group):
                    frame.Combine(state(group));
                    break;
                case object?[] nested:
                    if (done.TryGetValue(nested,out var cached)) frame.Combine(cached);
                    else if (!Begin(nested)) return false;
                    break;
                default: return false;
            }
        }
        return true;
    }
}

sealed partial class Interpreter
{
    bool IsGroup(Dict group) => file.Name(group.Get("Type")) == "OCG" &&
        (hidden.Registered == null || hidden.Registered.ContainsKey(group));

    bool? GroupState(Dict group) => hidden.Ignored.Contains(group) ? null : !hidden.Contains(group);

    int visibilityWork = 2_000_000;
    void VisibilityCharge(int count)
    {
        if ((visibilityWork -= count) < 0)
            throw new InvalidDataException("Optional content expression limit.");
    }

    bool? MembershipState(Dict membership)
    {
        if (file.Resolve(membership.Get("VE")) is { } expression)
            return file.TryLayerExpression(expression,IsGroup,GroupState,VisibilityCharge,out var visible)
                ? visible : null;
        if (file.Resolve(membership.Get("OCGs")) is not { } groups) return null;
        string policy = file.Name(membership.Get("P"),"AnyOn");
        if (policy is not ("AllOn" or "AnyOn" or "AllOff" or "AnyOff")) return null;
        bool any = policy is "AnyOn" or "AnyOff", invert = policy is "AllOff" or "AnyOff";
        bool? result = null;
        foreach (var member in groups as object?[] ?? [groups])
        {
            VisibilityCharge(1);
            if (file.Resolve(member) is not { } entry) continue;
            if (entry is not Dict group || !IsGroup(group)) return null;
            if (GroupState(group) is not bool on) continue;
            bool next = on != invert;
            result = any ? (result ?? false) || next : (result ?? true) && next;
        }
        return result;
    }
}
