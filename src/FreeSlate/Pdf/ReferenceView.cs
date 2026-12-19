using FreeSlate.Html;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal object?[] ReferenceIdentifiers => Array(trailer.Get("ID"));
}

// Bind only newly copied resources. No virtual number enters the file index
// and no original object, font cache or layer configuration is changed.
sealed class ReferenceView
{
    internal readonly Dictionary<Dict,Dict> Forms = [];
    internal readonly Dictionary<Dict,bool> Layers = [];

    internal void Bind(ObjectPlan plan,CancellationToken token)
    {
        object? Direct(object? item) => item is Reference reference
            ? plan.Added[reference.Id-plan.First] : item;
        Stack<object> pending = [];
        HashSet<object> visited = new(ReferenceEqualityComparer.Instance);
        void Visit(object? item)
        {
            if (item is Dict or object?[] && visited.Add(item)) pending.Push(item);
        }
        foreach (var form in Forms.Values) Visit(form.Get("Resources"));
        while (pending.TryPop(out var item))
        {
            token.ThrowIfCancellationRequested();
            if (item is Dict dictionary)
                foreach (var key in dictionary.Keys.ToArray())
                    Visit(dictionary[key]=Direct(dictionary[key]));
            else if (item is object?[] array)
                for (int i=0;i<array.Length;i++) Visit(array[i]=Direct(array[i]));
        }
    }
}

sealed partial class Interpreter
{
    // Use the ordinary stored normal appearance and the same fit calculation
    // as on the original page. A snapshot contains no widgets or actions.
    internal (Dict Stream, Matrix Map)? PrintedAppearance(Dict annotation)
    {
        string type = file.Name(annotation.Get("Subtype"));
        int flags = (int)file.Num(annotation.Get("F"));
        if ((flags & 6) != 4 || (flags & 1) != 0 && !KnownAnnotation(type) || type == "Popup" ||
            !Visible(annotation.Get("OC")) ||
            file.Rectangle(annotation.Get("Rect")) is not [var x, var y, var r, var t] || r <= x || t <= y)
            return null;
        var normal = file.Dictionary(file.Dictionary(annotation.Get("AP"))?.Get("N"));
        bool button = type == "Widget" && file.Name(Inherited(annotation,"FT")) == "Btn";
        string key = file.Name(annotation.Get("AS"));
        if (button && file.Resolve(annotation.Get("AS")) is not string) key = file.Name(Inherited(annotation,"V"));
        var appearance = SelectAppearance(normal,key,button) ?? file.Dictionary(normal?.Get("Off"));
        if (appearance == null || !Visible(appearance.Get("OC")) ||
            AppearanceMap(appearance,x,y,r-x,t-y) is not { } map) return null;
        return (appearance,map);
    }
}
