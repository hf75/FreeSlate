using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed class OutputNode
    {
        internal readonly Dict Field = [];
        internal readonly Dictionary<string,OutputNode> Children = new(StringComparer.Ordinal);

        int nodes;
        internal Dict Select(string name)
        {
            var current = this;
            var parts = name.Split('.');
            if (name.Length > 65_536) throw new InvalidDataException("FDF field name limit.");
            foreach (var part in parts)
            {
                if (part.Length == 0) throw new InvalidDataException("Empty FDF field name.");
                if (!current.Children.TryGetValue(part,out var child))
                {
                    if (++nodes > 131_072) throw new InvalidDataException("FDF field count limit.");
                    current.Children[part] = child = new();
                    child.Field["T"] = PdfFile.TextBytes(part);
                }
                current = child;
            }
            return current.Field;
        }

        internal object[] Collect(ObjectPlan plan)
        {
            var result = new object[Children.Count];
            var pending = new Stack<(OutputNode Node,object[] Children)>();
            pending.Push((this,result));
            while (pending.TryPop(out var branch))
            {
                int i=0;
                foreach (var child in branch.Node.Children.Values)
                {
                    if (child.Children.Count > 0)
                    {
                        var kids = new object[child.Children.Count];
                        child.Field["Kids"] = kids;
                        pending.Push((child,kids));
                    }
                    branch.Children[i++] = plan.Add(child.Field);
                }
            }
            return result;
        }
    }

    byte[] FdfBytes(PdfSubmissionOptions options,List<SentField> fields,
        ReadOnlyMemory<byte>? snapshot=null,ReadOnlyMemory<byte>? differences=null,object?[]? identifiers=null)
    {
        if (!VersionCompatibility.Supported)
            throw new NotSupportedException("Cannot declare a supported FDF version for an unsupported PDF version.");
        var flags = options.Flags;
        var store = new ObjectPlan(1);
        var root = new Dict();
        var transfer = new ObjectTransfer(file,store);
        var catalog = store.Add(new Dict { ["Version"] = Version, ["FDF"] = root });
        var tree = new OutputNode();
        var exported = new HashSet<string>(StringComparer.Ordinal);
        foreach (var item in fields)
        {
            var f = item.Field;
            if (!exported.Add(f.Name)) throw new InvalidDataException("Ambiguous FDF field.");
            var field = tree.Select(f.Name);
            var binding = Binding(f.Name);
            if (item.Push)
            {
                var ap = file.Dictionary(binding.Widgets.FirstOrDefault()?.Get("AP"));
                if (ap == null) continue;
                var states = new Dict();
                foreach (var state in new[] { "N","R","D" })
                    if (file.Dictionary(ap.Get(state)) is { Stream:not null }) states[state] = transfer.Copy(ap.Get(state));
                if (states.Count > 0) field["AP"] = states;
                continue;
            }

            if (item.Upload is { } upload)
            {
                var stream = store.Add(new Dict { ["Type"]="EmbeddedFile", Stream=upload.Bytes.ToArray() });
                var portable=upload.Name.All(c=>c<128) ? upload.Name : "upload.bin";
                field["V"] = store.Add(new Dict
                {
                    ["Type"]="Filespec", ["F"]=PdfFile.TextBytes(portable), ["UF"]=PdfFile.TextBytes(upload.Name),
                    ["EF"]=new Dict { ["F"]=stream, ["UF"]=stream }
                });
                continue;
            }
            var values = item.Values;
            if (f.Type == "Ch")
            {
                // In FDF a two-item option uses the second slot for default
                // appearance instructions. Emit simple options, using names
                // for ambiguous exports so that a reimport can identify them.
                bool duplicate = f.ExportValues.Distinct(StringComparer.Ordinal).Count() < f.ExportValues.Count;
                var choices = duplicate ? f.Choices : f.ExportValues;
                if (duplicate && f.SelectedIndices.Count > 0)
                    values = f.SelectedIndices.Select(i => f.Choices[i]).ToArray();
                field["Opt"] = choices.Select(s => (object)PdfFile.TextBytes(s)).ToArray();
            }
            if (values.Length > 0)
            {
                if (f.Type == "Btn" && values.Length == 1 && values[0].Length is >0 and <=127 &&
                    values[0].All(c => c is >= ' ' and <= '~')) field["V"] = values[0];
                else if (values.Length == 1) field["V"] = PdfFile.TextBytes(values[0]);
                else field["V"] = values.Select(s => (object)PdfFile.TextBytes(s)).ToArray();
            }
            if (f.Type == "Tx" && (f.Flags & (1 << 25)) != 0)
            {
                string? rich = fieldChanges.TryGetValue(f.Name,out var edit) ? edit.Rich :
                    file.Resolve(binding.Owner.Get("RV")) switch
                    {
                        byte[] text => file.Text(text), Dict { Stream:not null } stream when stream.Get("F") == null =>
                            file.DecodeTextString(file.Decode(stream),stream:true), _ => null
                    };
                if (!string.IsNullOrEmpty(rich)) field["RV"] = PdfFile.TextBytes(rich);
            }
        }
        root["Fields"] = tree.Collect(store);
        // Use the very same save for the embedded source and its suffix.
        // Separate writes can differ in timestamps, identifiers or encryption.
        if (flags.HasFlag(PdfSubmissionFlags.IncludeAppendSaves) && differences==null)
        {
            if (flags.HasFlag(PdfSubmissionFlags.EmbedForm))
            {
                snapshot=SubmissionCopy();
                differences=snapshot.Value[file.Original.Length..];
            }
            else differences=fieldChanges.Count==0 ? ReadOnlyMemory<byte>.Empty : FormSuffix();
        }
        if (!flags.HasFlag(PdfSubmissionFlags.ExcludeFile))
        {
            var name = options.FileName;
            if (flags.HasFlag(PdfSubmissionFlags.EmbedForm))
            {
                name ??= "form.pdf";
                var data = new Dict { Stream = snapshot?.ToArray() ?? SubmissionCopy(), ["Type"] = "EmbeddedFile",["Subtype"] = "application/pdf" };
                var reference = store.Add(data);
                root["F"] = new Dict { ["Type"] = "Filespec",["F"] = PdfFile.TextBytes(name),["UF"] = PdfFile.TextBytes(name),
                    ["EF"] = new Dict { ["F"] = reference,["UF"] = reference } };
            }
            else if (!string.IsNullOrEmpty(name)) root["F"] = PdfFile.TextBytes(name);
            if (name != null && (identifiers ?? file.FileId()) is [byte[] first,byte[] last]) root["ID"] = new object[] { first,last };
        }
        else if (flags.HasFlag(PdfSubmissionFlags.EmbedForm))
            throw new ArgumentException("Cannot embed a form while excluding its file specification.");

        if (differences is { } delta)
            root["Differences"] = store.Add(new Dict { Stream = delta.ToArray() });
        if (flags.HasFlag(PdfSubmissionFlags.IncludeAnnotations))
            root["Annots"] = FdfAnnotations(store,transfer,flags.HasFlag(PdfSubmissionFlags.ExcludeNonUserAnnotations)
                ? options.UserName ?? throw new ArgumentException("A caller-supplied user name is required.") : null);

        using var buffer = new MemoryStream();
        buffer.Write("%FDF-1.2\n%"u8);
        buffer.Write([0xd0,0xd1,0xd2,0xd3,10]);
        int number = 1;
        foreach (var obj in store.Added)
        {
            buffer.Write(Encoding.ASCII.GetBytes((number++).ToString(CultureInfo.InvariantCulture)+" 0 obj\n"));
            ObjectPlan.WriteObject(buffer,obj);
        }
        buffer.Write("trailer\n"u8);
        new PdfFile.ValueWriter(buffer).Write(new Dict { ["Root"] = catalog });
        buffer.Write("\n%%EOF\n"u8);
        return buffer.ToArray();
    }

    object[] FdfAnnotations(ObjectPlan store,ObjectTransfer transfer,string? author)
    {
        var annotations = new List<(Dict Annotation,Dict Destination,Reference Reference)>();
        int budget=32_000_000,remaining=1_000_000;
        for (int p = 0; p < pages.Count; p++)
        {
            var owner = pages[p].Page;
            var items = file.Array(owner.Get("Annots"));
            if ((remaining-=items.Length)<0) throw new InvalidDataException("FDF annotation scan limit.");
            var local = new HashSet<Dict>();
            var targets = new Dictionary<Dict,Dict>();
            var named = new Dictionary<Dict,byte[]>();
            var names = new HashSet<string>(StringComparer.Ordinal);
            int first = annotations.Count;
            for (int i=0;i<items.Length;i++)
            {
                var raw=items[i];
                if (file.Dictionary(raw) is not { Stream:null } a) continue;
                if (!local.Add(a)) throw new InvalidDataException("Duplicate FDF annotation target.");
                if (file.Resolve(a.Get("NM")) is byte[] key)
                {
                    if ((budget-=key.Length+1)<0) throw new InvalidDataException("FDF annotation name limit.");
                    if (!names.Add(file.Text(key))) throw new InvalidDataException("Duplicate annotation name on one page.");
                    named.Add(a,key);
                }
                if (!PdfFile.IsMarkup(file.Resolve(a.Get("Subtype")))) continue;
                // Filter groups by the primary author's name. Do not copy
                // ignored attributes supplied by a subordinate author.
                bool grouped=file.Resolve(a.Get("RT")) is "Group";
                if (grouped && !file.Threads(owner).Group(i))
                    throw new InvalidDataException("Invalid FDF annotation group.");
                if (author != null)
                {
                    var effective=grouped ? file.Threads(owner).GroupAttributes(i,a) : a;
                    if (file.Resolve(effective.Get("T")) is not byte[] label) continue;
                    if ((budget-=label.Length+1)<0) throw new InvalidDataException("FDF annotation author limit.");
                    if (file.Text(label)!=author) continue;
                }
                if (annotations.Count >= 65536) throw new InvalidDataException("FDF annotation count limit.");
                var copy = new Dict { ["Page"] = p };
                var reference = store.Add(copy);
                targets.Add(a,copy);
                if (raw is Reference old) transfer.Map(old,reference);
                annotations.Add((a,copy,reference));
            }
            // In FDF the IRT entry carries the text of the parent's NM.
            // A filtered-out parent can still be identified by that name.
            int serial=0;
            for (int i=first;i<annotations.Count;i++)
            {
                var (a,copy,_)=annotations[i];
                if (file.Resolve(a.Get("IRT")) is not { } target)
                {
                    if (file.Resolve(a.Get("RT"))!=null) throw new InvalidDataException("Missing FDF reply target.");
                    continue;
                }
                if (target is not Dict parent || !local.Contains(parent) || parent==a ||
                    file.Resolve(a.Get("RT")) is not (null or "R" or "Group"))
                    throw new InvalidDataException("Invalid FDF reply target.");
                if (!named.TryGetValue(parent,out var name))
                {
                    if (!targets.TryGetValue(parent,out var destination))
                        throw new InvalidDataException("A reply to an omitted annotation needs an existing NM name.");
                    string generated;
                    do generated=FormattableString.Invariant($"FreeSlate-{p+1}-{++serial}");
                    while (!names.Add(generated));
                    destination["NM"]=named[parent]=name=PdfFile.TextBytes(generated);
                }
                if ((budget-=name.Length+1)<0) throw new InvalidDataException("FDF reply name limit.");
                copy["IRT"]=name;
            }
        }
        foreach (var (a,copy,_) in annotations)
        {
            bool member=file.Resolve(a.Get("RT")) is "Group";
            foreach (var (key,value) in a)
            {
                if (key is "Page" or "P" or "Popup" or "StructParent" or "OC" or "A" or "AA" or "JS" or "IRT" ||
                    key=="NM" && copy.ContainsKey(key) ||
                    member && key is "Contents" or "RC" or "DS" or "M" or "C" or "T" or "CreationDate" or "Subj" or "Open")
                    continue;
                copy[key] = transfer.Copy(value);
            }
        }
        return annotations.Select(a => (object)a.Reference).ToArray();
    }
}
