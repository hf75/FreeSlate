using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class FdfComposer
    {
        static readonly (string State,string Icon,string Caption)[] iconEntries=
            [("N","I","CA"),("R","RI","RC"),("D","IX","AC")];

        // A named page is a graphics source only. Reuse its resources and
        // content without transplanting its annotations or its page actions.
        Reference PageIcon(PdfFdfPageReference page)
        {
            var source=Find(PageSource(page),page.Name);
            var (_,_,clip,u,angle)=Geometry(source);
            var form=TemplateForm(source,clip);
            if (angle==0 && u==1) return form;
            double[] matrix=angle switch
            {
                90=>[0,-u,u,0,0,0], 180=>[-u,0,0,-u,0,0], 270=>[0,u,-u,0,0,0],
                _=>[u,0,0,u,0,0]
            };
            return plan.Add(new Dict { ["Type"]="XObject",["Subtype"]="Form",
                ["BBox"]=clip.Cast<object>().ToArray(),["Matrix"]=matrix.Cast<object>().ToArray(),
                ["Resources"]=new Dict { ["XObject"]=new Dict { ["PageImage"]=form } },
                Stream="q /PageImage Do Q\n"u8.ToArray() });
        }

        Dict WidgetChange(Dict widget) => widget.Number==null ? widget : plan.Patch(widget);

        Dict WidgetDictionary(Dict widget,Dict patch,string key)
        {
            object? raw=patch.TryGetValue(key,out var edited) ? edited : widget.Get(key);
            var original=raw is Reference id && id.Id>=plan.First
                ? plan.Added[id.Id-plan.First] as Dict : target.file.Dictionary(raw);
            if (original!=null) Charge(original.Count);
            return ObjectPlan.Copy(original);
        }

        void ButtonGraphics(string name,FieldNode node,PdfFdfField attr)
        {
            var field=node.Original ? target.Binding(name).Field : null;
            if ((field?.Type ?? node.Body.Get("FT")) is not "Btn" || node.Widgets.Count==0)
                throw new InvalidDataException("FDF button appearance requires button widgets.");
            bool supplied=attr.HasAppearance || attr.AppearanceReferences.Count!=0;
            int flags=node.Flags ?? field?.Flags ?? (int)target.file.Num(node.Body.Get("Ff"));
            bool push=(flags & (1<<16))!=0;
            if (supplied && !push) throw new InvalidDataException("FDF appearance requires a push-button.");
            var icons=new Dictionary<string,Reference>();
            if (attr.HasAppearance)
            {
                var ap=input.Dictionary(attr.Data.Get("AP"))!;
                foreach (string state in attr.AppearanceStates)
                {
                    Charge();
                    var raw=ap.Get(state);
                    if (raw is not Reference || input.Dictionary(raw) is not { Stream:not null } program ||
                        !input.ValidAppearanceForm(program) ||
                        program.Get("Ref")!=null || program.Get("OPI")!=null ||
                        CopyResource(input,raw) is not Reference address)
                        throw new InvalidDataException("Expected a self-contained FDF Form XObject.");
                    icons.Add(state,address);
                }
            }
            else foreach (var page in attr.AppearanceReferences)
            {
                Charge();
                icons.Add(page.Appearance!,PageIcon(page));
            }
            foreach (var widget in node.Widgets)
            {
                Charge();
                var change=WidgetChange(widget);
                var mk=WidgetDictionary(widget,change,"MK");
                if (supplied)
                {
                    foreach (var (state,key,_) in iconEntries)
                        if (icons.TryGetValue(state,out var icon)) mk[key]=icon;
                        else mk.Remove(key);
                    mk["TP"]=1;
                }
                if (attr.IconFit is { } fit)
                {
                    var options=new Dict { ["SW"]=fit.ScaleWhen,["S"]=fit.Scaling,
                        ["A"]=new object[] { fit.Left,fit.Bottom } };
                    if (fit.FitBounds)
                    {
                        if (String.CompareOrdinal(target.Version,"1.5")<0)
                            throw new NotSupportedException("Full button bounds require PDF 1.5.");
                        options["FB"]=true;
                    }
                    mk["IF"]=options;
                }
                change["MK"]=mk;
                if (push && mk.Get("I")!=null) changedIcons.Add(name);
            }
        }

        // The intermediate revision resolves all new object numbers. Build
        // appearance wrappers with the same placement used during viewing,
        // keeping the actual Form XObjects and their resource names intact.
        void SaveButtonGraphics(PdfDocument doc,ObjectPlan edits)
        {
            if (changedIcons.Count==0) return;
            var file=doc.file;
            var acro=file.Dictionary(file.Catalog.Get("AcroForm"))!;
            foreach (var name in changedIcons)
            {
                var binding=doc.Binding(name);
                var field=binding.Field;
                int page=field.Pages.FirstOrDefault(1);
                var graphics=new Interpreter(file,doc.fonts,doc.hidden,doc.Page(page),_=>null);
                foreach (var widget in binding.Widgets)
                {
                    Charge();
                    if (file.Dictionary(widget.Get("MK")) is not { } style || style.Get("I")==null) continue;
                    var ap=new Dict();
                    foreach (var (state,key,caption) in iconEntries)
                    {
                        if (style.Get(key) is not { } icon) continue;
                        var mk=ObjectPlan.Copy(style);
                        mk["I"]=icon;
                        if (style.Get(caption) is { } title) mk["CA"]=title;
                        var copy=ObjectPlan.Copy(widget);
                        copy["MK"]=mk;
                        ap[state]=graphics.SaveAppearance(edits,copy,acro,field);
                    }
                    var patch=edits.Patch(widget);
                    patch["AP"]=ap;
                    patch["AS"]=null;
                }
            }
        }
    }
}
