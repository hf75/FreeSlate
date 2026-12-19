namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal static bool SubmitFlags(int flags) => NavigationChecks.FormFlags(flags,true);

    internal bool ContainsMediaInstance(Dict annotation,Dict instance,Action charge)
    {
        if (Resolve(instance.Get("Type")) is not (null or "RichMediaInstance")) return false;
        var content = Dictionary(annotation.Get("RichMediaContent"));
        foreach (var raw in Array(content?.Get("Configurations")))
        {
            charge();
            if (Dictionary(raw) is not { } config) continue;
            foreach (var item in Array(config.Get("Instances")))
            {
                charge();
                if (Dictionary(item) == instance) return true;
            }
        }
        return false;
    }

    sealed partial class NavigationChecks
    {
        enum Owner { Catalog,Page,Annotation,Widget,Field,Merged }
        readonly HashSet<(Dict,Owner,string?)> checkedTriggers = [];
        readonly Dictionary<Dict,(Owner Role,string Kind)> fieldOwners = [];
        readonly HashSet<Dict> annotations = [];
        readonly HashSet<(Dict Annotation, Dict Page)> screenOwners = [];
        readonly HashSet<string> movies = new(StringComparer.Ordinal), fieldNames = new(StringComparer.Ordinal);

        // Owners can appear after their actions and a single AA dictionary
        // can be shared by objects for which different triggers are legal.
        void IndexOwners(List<Dict> ordered)
        {
            foreach (var page in ordered)
                foreach (var item in file.Array(page.Get("Annots")))
                {
                    Charge();
                    if (file.Dictionary(item) is not { Stream:null } d) continue;
                    if (Value(d,"Subtype") is "Screen") screenOwners.Add((d,page));
                    if (!annotations.Add(d)) continue;
                    if (Value(d,"Subtype") is "Movie" && Value(d,"T") is byte[] title)
                        movies.Add(file.CheckedText(title,owner:d.Number));
                }
            file.WalkFields(file.Array(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("Fields")),
                (Prefix:(string?)null,Kind:"",Root:true), (_,d,branch,several) =>
                {
                    Charge();
                    if (d is not { Stream:null } || fieldOwners.ContainsKey(d)) return null;
                    bool widget = Value(d,"Subtype") is "Widget";
                    bool separate = widget && !branch.Root && Value(d,"FT") == null && Value(d,"T") == null;
                    string kind = Value(d,"FT") as string ?? branch.Kind;
                    var role = separate ? Owner.Widget : widget ? Owner.Merged : Owner.Field;
                    fieldOwners.Add(d,(role,kind));
                    if (separate) return null;
                    string? name = branch.Prefix;
                    if (Value(d,"T") is byte[] title)
                    {
                        if ((keyBudget -= (long)(name?.Length ?? 0)+title.Length) < 0)
                            throw new InvalidDataException("PDF field target name budget.");
                        string part = file.Text(title);
                        name = name == null ? part : name+"."+part;
                        fieldNames.Add(name);
                    }
                    return (name,kind,false);
                });
        }

        bool Target(object? raw,bool hide)
        {
            if (file.Resolve(raw) is byte[] s) return fieldNames.Contains(file.CheckedText(s));
            if (raw is not Reference || file.Dictionary(raw) is not { Stream:null } d) return false;
            return hide ? annotations.Contains(d) : fieldOwners.TryGetValue(d,out var info) && info.Role != Owner.Widget;
        }

        internal static bool FormFlags(int flags,bool submit)
        {
            if (!submit) return flags is 0 or 1;
            // Tables 237 / 240. Bit 13 and bits above 14 are reserved.
            if ((flags & ~0x2fff) != 0) return false;
            bool html = (flags&4)!=0, xfdf = (flags&32)!=0, pdf = (flags&256)!=0;
            // The ExportFormat bit is significant for the choice of
            // representation only when neither PDF nor XFDF is requested.
            if (xfdf && pdf || (flags&(2048|8192))==(2048|8192)) return false;
            if ((flags&24)!=0 && !html || (flags&1024)!=0 && (flags&128)==0) return false;
            return (flags & (64|128|1024|2048|8192)) == 0 || !html && !xfdf && !pdf;
        }

        string ActionClause(string kind)
        {
            bool modern = file.Version == "2.0";
            int section = kind switch
            {
                "SubmitForm" => 2,"ResetForm" => 3,"ImportData" => 4,_ => 0
            };
            if (section > 0) return $"12.7.{(modern?6:5)}.{section}";
            section = kind switch
            {
                "GoTo" => 2, "GoToR" => 3, "GoToE" => 4, "GoToDp" => 5, "Launch" => 6,
                "Thread" => 7, "URI" => 8, "Sound" => 9, "Movie" => 10, "Hide" => 11,
                "Named" => 12, "SetOCGState" => 13, "Rendition" => 14, "Trans" => 15,
                "GoTo3DView" => 16, "JavaScript" => 17, "RichMediaExecute" => 18, _ => 0
            };
            if (section == 0 || !modern && section is 5 or 18) return "12.6.4";
            return $"12.6.4.{(modern || section<6 ? section : section-1)}";
        }

        bool View3D(Dict annotation,object? view)
        {
            if (view is Dict { Stream:null } definition)
                return Value(definition,"Type") is null or "3DView" && Value(definition,"XN") is byte[];
            if (view is "D") return true;
            var data = file.Dictionary(annotation.Get("3DD"));
            if (data != null && Value(data,"Type") is "3DRef") data = file.Dictionary(data.Get("3DD"));
            // PDF 2.0 EC3 #282 also permits the RichMediaContent Views array.
            var views = Value(annotation,"Subtype") is "RichMedia" ?
                file.Array(file.Dictionary(annotation.Get("RichMediaContent"))?.Get("Views")) : file.Array(data?.Get("VA"));
            if (view is "F" or "L" or "N" or "P") return views.Length != 0;
            if (file.IntegerValue(view)) return (double)view! < views.Length;
            if (view is not byte[] name) return false;
            string expected = file.CheckedText(name);
            foreach (var entry in views)
            {
                Charge();
                if (file.Dictionary(entry) is not { } d) continue;
                if ((Value(d,"IN") ?? (file.Version=="2.0" ? Value(d,"XN") : null)) is byte[] id &&
                    file.CheckedText(id) == expected) return true;
            }
            return false;
        }

        bool HasInstance(Dict annotation,Dict instance) =>
            file.ContainsMediaInstance(annotation,instance,()=>Charge());

        bool RichCommand(Dict command)
        {
            if (Value(command,"Type") is not (null or "RichMediaCommand") || Value(command,"C") is not byte[] c ||
                string.IsNullOrWhiteSpace(file.CheckedText(c))) return false;
            if (Value(command,"A") is not { } args) return true;
            foreach (var item in args as object?[] ?? [args])
            {
                Charge();
                if (file.Resolve(item) is byte[] s) file.CheckedText(s);
                else if (file.Resolve(item) is not (bool or double)) return false;
            }
            return true;
        }
    }
}
