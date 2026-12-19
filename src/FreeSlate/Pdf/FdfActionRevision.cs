using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class FdfComposer
    {
        void FieldActions(FieldNode node,PdfFdfField attr)
        {
            if (!localActions)
                throw new NotSupportedException("FDF action overrides require separate approval.");
            if (input.Resolve(attr.Data.Get("A")) is { } primary)
            {
                if (node.Widgets.Count==0) throw new InvalidDataException("FDF activation requires a widget.");
                var action=LocalAction(primary);
                foreach (var widget in node.Widgets)
                {
                    Charge();
                    WidgetChange(widget)["A"]=action;
                }
            }
            if (input.Dictionary(attr.Data.Get("AA")) is not { } additional) return;
            foreach (var (eventName,raw) in additional)
            {
                Charge();
                if (input.Resolve(raw)==null) continue;
                var action=LocalAction(raw);
                void Attach(Dict owner)
                {
                    Charge();
                    var patch=WidgetChange(owner);
                    var aa=WidgetDictionary(owner,patch,"AA");
                    aa[eventName]=action;
                    patch["AA"]=aa;
                }
                if (eventName is "K" or "F" or "V" or "C") Attach(node.Body);
                else if (eventName is "E" or "X" or "D" or "U" or "Fo" or "Bl" or "PO" or "PC" or "PV" or "PI")
                {
                    if (node.Widgets.Count==0) throw new InvalidDataException("FDF event requires a widget.");
                    foreach (var widget in node.Widgets) Attach(widget);
                }
                else throw new InvalidDataException("Invalid FDF field action trigger.");
            }
        }

        // Rebuild local operands from their typed values. Never copy action
        // dictionaries wholesale, even below an approved Next action.
        readonly HashSet<Dict> actionPath=[];
        readonly Dictionary<Dict,Reference> localCopies=[];
        Reference LocalAction(object? raw,int depth=0)
        {
            Charge();
            if (depth>64 || input.Dictionary(raw) is not { Stream:null } source ||
                input.Resolve(source.Get("Type")) is not (null or "Action") || !actionPath.Add(source))
                throw new InvalidDataException("Invalid or cyclic FDF action.");
            if (localCopies.TryGetValue(source,out var id))
            {
                actionPath.Remove(source);
                return id;
            }
            string kind=input.Name(source.Get("S"));
            var result=new Dict { ["S"]=kind };
            object FieldName(object? operand)
            {
                Charge();
                if (input.Resolve(operand) is not byte[] name || name.Length>131074 ||
                    (remainingNames-=name.Length)<0)
                    throw new InvalidDataException("Expected a bounded local FDF target name.");
                string text=input.Text(name);
                if (!names.ContainsKey(text)) throw new InvalidDataException("Unknown FDF action field.");
                return PdfFile.TextBytes(text);
            }
            switch (kind)
            {
                case "Named":
                    if (input.Resolve(source.Get("N")) is not ("NextPage" or "PrevPage" or "FirstPage" or "LastPage"))
                        throw new NotSupportedException("Unknown local FDF navigation action.");
                    result["N"]=input.Name(source.Get("N"));
                    break;
                case "Hide":
                    var operand=input.Resolve(source.Get("T"));
                    result["T"]=operand is object?[] { Length:>0 } fields
                        ? fields.Select(FieldName).ToArray() : FieldName(operand);
                    if (input.Resolve(source.Get("H")) is { } hide)
                        result["H"]=hide is bool ? hide : throw new InvalidDataException("Invalid FDF Hide setting.");
                    break;
                case "ResetForm":
                    if (input.Resolve(source.Get("Fields")) is { } selected)
                        result["Fields"]=selected is object?[] targets ? targets.Select(FieldName).ToArray() :
                            throw new InvalidDataException("Invalid FDF ResetForm fields.");
                    if (input.Resolve(source.Get("Flags")) is { } flags)
                        result["Flags"]=flags is double value && value is 0 or 1 && input.IsInteger(flags)
                            ? flags : throw new InvalidDataException("Invalid FDF ResetForm flags.");
                    break;
                default: throw new NotSupportedException("The FDF action is outside the approved local actions.");
            }
            if (input.Resolve(source.Get("Next")) is { } next)
            {
                if (next is object?[] list)
                {
                    Charge(list.Length);
                    result["Next"]=list.Select(item=>(object)LocalAction(item,depth+1)).ToArray();
                }
                else result["Next"]=LocalAction(next,depth+1);
            }
            actionPath.Remove(source);
            return localCopies[source]=plan.Add(result);
        }
    }
}
