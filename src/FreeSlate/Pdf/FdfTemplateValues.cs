using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class FdfComposer
    {
        readonly Dictionary<(PdfDocument,string),string> defaultFonts=[];
        Dict? mergedFonts;
        int nextFont;

        // A DA program copied from another document must use the destination
        // form's font namespace. Rewrite only actual Tf operands.
        void DefaultAppearance(PdfDocument doc,Dict source,Dict body,Dict form,Dict? acro)
        {
            var file=doc.file;
            var donor=file.Dictionary(file.Catalog.Get("AcroForm"));
            var raw=source.Get("DA") ?? donor?.Get("DA");
            if (file.Resolve(raw) is not byte[] original) return;
            if (doc==target)
            {
                if (source.Get("DA")!=null) body["DA"]=original;
                return;
            }
            if (original.Length>65536) throw new InvalidDataException("FDF default appearance limit.");
            var donorFonts=file.Dictionary(file.Dictionary(donor?.Get("DR"))?.Get("Font"));
            var lex=new Lexer(original);
            using var output=new MemoryStream();
            int start=0,from=0,to=0;
            string? name=null;
            bool size=false;
            while (true)
            {
                Charge();
                lex.Skip();
                if (lex.Peek<0) break;
                int at=lex.Position;
                var value=lex.Read(false);
                if (value is string font)
                {
                    name=font;
                    from=at;
                    to=lex.Position;
                    size=false;
                }
                else if (name!=null && value is double && !size) size=true;
                else
                {
                    if (value is Keyword { Value:"Tf" })
                    {
                        if (name==null || !size || donorFonts?.Get(name) is not { } fontRef)
                            throw new InvalidDataException("Unresolved FDF template default font.");
                        if (!defaultFonts.TryGetValue((doc,name),out var local))
                        {
                            if (mergedFonts==null)
                            {
                                var res=ObjectPlan.Copy(target.file.Dictionary(acro?.Get("DR")));
                                form["DR"]=res;
                                mergedFonts=ObjectPlan.Copy(target.file.Dictionary(res.Get("Font")));
                                res["Font"]=mergedFonts;
                            }
                            do { local=FormattableString.Invariant($"Fdf{++nextFont}"); } while (mergedFonts.ContainsKey(local));
                            defaultFonts[(doc,name)]=local;
                            mergedFonts[local]=Copy(doc,fontRef);
                        }
                        output.Write(original.AsSpan(start,from-start));
                        output.Write(Encoding.ASCII.GetBytes("/"+local));
                        start=to;
                    }
                    name=null;
                    size=false;
                }
            }
            output.Write(original.AsSpan(start));
            body["DA"]=output.ToArray();
        }

        void ApplyAttributes(string name,FieldNode node,PdfFdfField attr)
        {
            if (attr.FileValue!=null)
                throw new NotSupportedException("A file selection requires separate approval.");
            bool icon=attr.HasAppearance || attr.AppearanceReferences.Count!=0 || attr.IconFit!=null;
            if (!node.Terminal && (attr.Values!=null || attr.RichText!=null || attr.Options!=null ||
                attr.WidgetFlags.Present || icon || attr.HasActions))
                throw new InvalidDataException("Expected a terminal FDF field.");
            if (attr.Values!=null || attr.RichText!=null) values[name]=attr with { Name=name };
            if (attr.FieldFlags.Present)
            {
                int old=node.Flags ?? (node.Original ?
                    unchecked((int)(long)target.file.Num(target.file.FieldAttribute(node.Body,"Ff",()=>Charge()))) :
                    (int)target.file.Num(node.Body.Get("Ff")));
                int flags=attr.FieldFlags.Apply(old);
                const int privateText=1<<13 | 1<<20;
                if (((old ^ flags) & privateText)!=0 && (!node.Terminal ||
                    (node.Original ? target.Binding(name).Field.Type : node.Body.Get("FT")) is "Tx"))
                    throw new NotSupportedException("FDF cannot change password or file selection flags.");
                if (((old ^ flags) & (1<<15 | 1<<16))!=0 &&
                    (!node.Terminal || (node.Original ? target.Binding(name).Field.Type : node.Body.Get("FT")) is "Btn"))
                    throw new NotSupportedException("FDF cannot change the button type.");
                node.Flags=flags;
                // A flag update may make the final value read-only. Set the
                // lock only after applying the supplied value to every widget.
                Set(node,"Ff",(double)unchecked((uint)(flags & ~1)));
            }
            if (attr.WidgetFlags.Present)
            {
                if (!widgetFlags.TryGetValue(name,out var changes)) widgetFlags.Add(name,changes=[]);
                changes.Add(attr.WidgetFlags);
            }
            if (attr.Options!=null) OptionFormatting(name,node,attr);
            if (icon) ButtonGraphics(name,node,attr);
            if (attr.HasActions) FieldActions(node,attr);
        }

        internal bool HasFlagChanges => names.Values.Any(n=>n.Flags!=null);

        internal void ApplyValues(PdfDocument assembled)
        {
            foreach (var name in refresh)
            {
                Charge();
                if (values.ContainsKey(name)) continue;
                var field=assembled.Binding(name).Field;
                if (field.Type=="Btn" && (field.Flags & (1<<16))!=0) continue;
                if (!CanFill(field))
                    throw new NotSupportedException("Cannot synchronize a read-only template appearance.");
                if (optionStyles.ContainsKey(name) && field.SelectedIndices.Count==0 && (field.Flags & (1<<18))==0)
                    assembled.SetFieldSelection(name);
                else if (field.Type=="Ch" && field.SelectedIndices.Count!=0)
                    assembled.SetFieldSelection(name,field.SelectedIndices.ToArray());
                else assembled.SetFieldValues(name,field.Values.ToArray());
            }
            if (values.Count>0) assembled.ImportFdfValues(values.Values,token);
            ApplyOptionStyles(assembled);
            if (assembled.fieldChanges.Count>0 || changedIcons.Count>0)
            {
                // Both plans have a continuous number range. A patch may
                // address a pre-existing object or a newly composed widget.
                var edits=new ObjectPlan(plan.Size);
                if (assembled.fieldChanges.Count>0) assembled.BuildFormChanges(edits);
                SaveButtonGraphics(assembled,edits);
                foreach (var item in edits.Added) plan.Add(item);
                foreach (var (id,patch) in edits.Changed)
                {
                    Charge();
                    var body=id>=plan.First ? plan.Added[id-plan.First] as Dict :
                        plan.Changed.GetValueOrDefault(id);
                    if (body==null)
                    {
                        if (id>=plan.First) throw new InvalidDataException("Invalid FDF appearance target.");
                        plan.Changed.Add(id,patch);
                        continue;
                    }
                    foreach (var (key,value) in patch)
                        if (id>=plan.First && value==null) body.Remove(key);
                        else body[key]=value;
                }
            }
            foreach (var node in names.Values)
                if (node.Flags is int flags) Set(node,"Ff",(double)unchecked((uint)flags));
            foreach (var (name,changes) in widgetFlags)
            {
                var node=names[name];
                foreach (var widget in node.Widgets)
                {
                    Charge(changes.Count);
                    var current=widget.Get("F");
                    int previous=(int)(long)target.file.Num(current);
                    int flags=changes.Aggregate(previous,(bits,change)=>change.Apply(bits));
                    var body=widget.Number==null ? widget : plan.Patch(widget);
                    body["F"]=(double)unchecked((uint)flags);
                }
            }
        }
    }
}
