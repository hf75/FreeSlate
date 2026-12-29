using System.Globalization;
using FreeSlate.Pdf;

namespace FreeSlate;

// Steps of an editing session that change the form. A form is changed in two steps that are one for its user: the first
// one changes what the fields are, the second one draws them and enters values, as a program does that fills in the form.
public sealed partial class PdfDocument
{
    /// <summary>What the second of the two steps has to do.</summary>
    internal sealed class FormWork
    {
        // Boxes that look different, by their page and their place in its list of annotations.
        internal readonly List<(int Page,int Index)> Boxes = [];
        // Values to be entered. A button is the one that is to be on.
        internal readonly List<(string Name,string[] Values,(int Page,int Index)? On)> Values = [];
        internal readonly List<int> Places = [];
    }

    // 7.6.4.2, Table 22. A form is changed by whoever may change the document and its annotations.
    void RequireFormChange()
    {
        if (!AccessRights.CanEditForms) throw new UnauthorizedAccessException("PDF permissions prohibit changing the form.");
        if (HasXfa) throw new NotSupportedException("The fields of an XFA form come from its template and cannot be changed.");
        RequireDocumentChange();
    }

    /// <summary>The box as it stands now, for one that was read before.</summary>
    PdfFormControl Current(PdfFormControl control)
    {
        ArgumentNullException.ThrowIfNull(control);
        if (control.Page < 1 || control.Index < 0) throw new ArgumentException("Expected a box of the form that was read from the document.",nameof(control));
        var found = control.Page <= PageCount ? ReadControls(control.Page,current:false).FirstOrDefault(c => c.Index == control.Index && c.Bounds == control.Bounds) : null;
        if (found != null && found.GetType() != control.GetType()) throw new ArgumentException("A field stays one of its kind.",nameof(control));
        return found ?? throw new InvalidOperationException("The document does not have this box of the form any more.");
    }

    sealed partial class AnnotationStep
    {
        PdfFile.FormTree? tree;
        readonly HashSet<Reference> drawn = [];
        readonly List<(string Name,string[] Values,Reference? On)> entered = [];
        Reference? blank;

        Reference Catalog => document.file.ReferenceTo(document.file.Catalog);

        PdfFile.FormTree Tree() => tree ??= new(objects,Catalog);

        // ---- Buttons and the names of their states ----

        const int Named = 127;

        // 7.3.5. A value can name the look of its button itself if everybody reads the name alike.
        static bool Simple(string export) => export.Length <= Named && export.All(c => c is >= ' ' and <= '~');

        // 12.7.5.2.3. What a button is called when it is on.
        string? State(Reference box) => objects.Dictionary(objects.Dictionary(objects.Dictionary(box)?.Get("AP"))?.Get("N")) is { Stream:null } looks ? looks.Keys.FirstOrDefault(k => k != "Off") : null;

        List<(Reference Box,string State,string Export)> Buttons(PdfFile.FormTree.Item field)
        {
            bool radio = ((int)(objects.Number(Tree().Inherited(field,"Ff")) ?? 0) & AnnotationWriter.Radio) != 0;
            var boxes = PdfFile.FormTree.Boxes(field);
            var exports = objects.Array(Tree().Inherited(field,"Opt"));
            // A box that has just been added is the last one, and the list does not have it yet.
            bool listed = exports.Length == boxes.Count || exports.Length != 0 && exports.Length == boxes.Count-1 && State(boxes[^1].Id) == null;
            return boxes.Select((b,i) =>
            {
                string state = State(b.Id) ?? (radio ? i.ToString(CultureInfo.InvariantCulture) : "Yes");
                return (b.Id,state,listed && i < exports.Length ? document.file.Text(objects.Resolve(exports[i])) : state);
            }).ToList();
        }

        /// <summary>Give a button the value it stands for. Where the value cannot name the look, a number does, and the
        /// field lists the values.</summary>
        void Name(PdfFile.FormTree.Item field,Reference box,string export)
        {
            var all = Buttons(field);
            int at = all.FindIndex(b => b.Box == box), flags = (int)(objects.Number(Tree().Inherited(field,"Ff")) ?? 0);
            string old = all[at].State;
            var others = all.Where((_,i) => i != at).ToArray();
            bool together = (flags & AnnotationWriter.Radio) == 0 || (flags & AnnotationWriter.Unison) != 0;
            int known = all.Count-(State(box) == null ? 1 : 0);
            bool listed = known != 0 && objects.Array(Tree().Inherited(field,"Opt")).Length == known;
            string state;
            if (together && others.Any(o => o.Export == export)) state = others.First(o => o.Export == export).State;
            else if (!listed && Simple(export) && !others.Any(o => o.State == export)) state = export;
            else
            {
                listed = true;
                int number = at;
                for (int i = 0; others.Any(o => o.State == number.ToString(CultureInfo.InvariantCulture)); i++) number = i;
                state = number.ToString(CultureInfo.InvariantCulture);
            }
            if (state != export || listed) Tree().Say(field,"Opt",all.Select((b,i) => (object)PdfFile.TextBytes(i == at ? export : b.Export)).ToArray());
            if (State(box) == null)
            {
                // 12.5.5. The look is drawn in the next step. This one says for now what it is called.
                blank ??= plan.Add(new Dict { ["Type"] = "XObject",["Subtype"] = "Form",["BBox"] = new object[] { 0,0,1,1 },Stream = [] });
                objects.Set(box,"AP",new Dict { ["N"] = new Dict { [state] = blank.Value,["Off"] = blank.Value } });
                objects.Set(box,"AS","Off");
                return;
            }
            if (state == old) return;
            var looks = ObjectPlan.Copy(objects.Dictionary(objects.Dictionary(box)!.Get("AP")));
            foreach (string key in new[] { "N","D","R" })
                if (objects.Dictionary(looks.Get(key)) is { Stream:null } states)
                {
                    var renamed = new Dict();
                    foreach (var (name,look) in states) renamed[name == old ? state : name] = look;
                    looks[key] = renamed;
                }
            objects.Set(box,"AP",looks);
            bool on = objects.Name(objects.Dictionary(box)!.Get("AS")) == old;
            if (on) objects.Set(box,"AS",state);
            foreach (var owner in Tree().Fields(field.Name!))
                foreach (string key in new[] { "V","DV" })
                    if (objects.Resolve(objects.Dictionary(owner.Id)!.Get(key)) is string now && now == old && (key == "DV" || on) && !others.Any(o => o.State == old))
                        objects.Set(owner.Id,key,state);
        }

        void Preset(PdfFile.FormTree.Item field,Reference box,bool on)
        {
            string state = State(box)!;
            if (on) Tree().Say(field,"DV",state);
            else if (objects.Resolve(Tree().Inherited(field,"DV")) is string now && now == state) Tree().Say(field,"DV",null);
        }

        static (string? Export,bool On,bool Preset) Button(PdfFormControl control) => control switch
        {
            PdfCheckBox check => (check.Export,check.Checked,check.CheckedByDefault), PdfRadioButton radio => (radio.Export,radio.Selected,radio.SelectedByDefault), _ => default
        };

        static PdfFieldScripts? Scripts(PdfFormControl control) => control switch { PdfTextField text => text.Scripts, PdfComboBox combo => combo.Scripts, _ => null };

        static string[]? Values(PdfFormControl control) => control switch
        {
            PdfTextField { Password:false } text => text.Value.Length == 0 ? [] : [text.Value], PdfComboBox combo => combo.Value.Length == 0 ? [] : [combo.Value],
            PdfListBox list => list.Values.ToArray(), _ => null
        };

        // ---- Fields ----

        // Whether a field is of the kind a box is made for.
        void RequireKind(PdfFile.FormTree.Item field,PdfFormControl control)
        {
            var (type,flags) = AnnotationWriter.FieldKind(control);
            int there = (int)(objects.Number(Tree().Inherited(field,"Ff")) ?? 0);
            int kind = type switch { "Btn" => AnnotationWriter.Radio|AnnotationWriter.Push, "Ch" => AnnotationWriter.Combo, _ => 0 };
            if (objects.Name(Tree().Inherited(field,"FT")) != type || ((there ^ flags) & kind) != 0) throw new ArgumentException("The field "+control.Name+" is of another kind.",nameof(control));
            if (type == "Sig") throw new ArgumentException("A field for a signature has only one place.",nameof(control));
        }

        // Put a box in the field it names, which is made if there is none. The box is there already, without a word about its field.
        void Join(AnnotationWriter writer,PdfFormControl control,Reference box)
        {
            var tree = Tree();
            var (export,on,preset) = Button(control);
            var field = tree.Fields(control.Name).FirstOrDefault();
            if (field != null)
            {
                RequireKind(field,control);
                field = tree.Split(field);
                tree.AddBox(field,box);
                if (export != null) Name(field,box,export);
            }
            else
            {
                var entries = writer.FieldEntries(control);
                var (type,flags) = AnnotationWriter.FieldKind(control);
                entries["FT"] = type;
                if (flags != 0) entries["Ff"] = flags;
                if (entries.Get("Lock") is { } locks) entries["Lock"] = plan.Add(locks);
                if (type == "Sig") tree.Set("SigFlags",(int)(objects.Number(tree.Form.Get("SigFlags")) ?? 0) | 1);
                if (control is PdfRadioButton)
                {
                    field = tree.Add(control.Name,plan.Add(entries));
                    tree.AddBox(field,box);
                }
                else
                {
                    foreach (var (key,value) in entries) objects.Set(box,key,value);
                    field = tree.Add(control.Name,box);
                }
                if (export != null) Name(field,box,export);
                if (Scripts(control) is { } scripts) Script(field,new(),scripts);
                if (Values(control) is { Length:>0 } values) entered.Add((control.Name,values,null));
                else if (Scripts(control)?.Calculate.Length > 0) entered.Add((control.Name,[],null));
            }
            if (preset) Preset(field,box,true);
            if (on) entered.Add((control.Name,[],box));
        }

        void Script(PdfFile.FormTree.Item field,PdfFieldScripts before,PdfFieldScripts after)
        {
            if (before == after) return;
            var actions = ObjectPlan.Copy(objects.Dictionary(objects.Dictionary(field.Id)!.Get("AA")));
            foreach (var ((name,was),(_,now)) in AnnotationWriter.Events(before).Zip(AnnotationWriter.Events(after)))
            {
                if (objects.Alike(was,objects,now)) continue;
                if (now != null) actions[name] = now;
                else actions.Remove(name);
            }
            objects.Set(field.Id,"AA",actions.Count == 0 ? null : actions);
            Tree().Calculate(field.Id,after.Calculate.Length != 0);
        }

        internal IReadOnlyList<int> AddControls(int number,IReadOnlyList<PdfFormControl> controls)
        {
            var writer = Writer(number);
            var items = new List<object?>(Items(number));
            if (document.Version != "2.0" && items.Count+controls.Count > 8191) throw new InvalidDataException("PDF page annotation limit.");
            // 12.7.5.3 and 12.7.5.5. What fields can be came with the versions up to this one.
            document.RequireVersion(objects,"1.5");
            _ = Tree();
            var places = new int[controls.Count];
            for (int i = 0; i < places.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                var control = AnnotationWriter.Settled(controls[i]);
                if (control is PdfTextField { Password:true,Value.Length:>0 }) throw new ArgumentException("What is typed into a field for a password is never saved.",nameof(controls));
                var box = plan.Add(writer.Widget(control));
                if (control is PdfPushButton { Target:{ } target }) Lead(box,target);
                Join(writer,control,box);
                drawn.Add(box);
                // 12.7.5.5. A signature that nobody sees is no part of the content.
                if (control.Area is not { Width:0,Height:0 }) created.Add((number,box,null));
                places[i] = items.Count;
                items.Add(box);
            }
            lists[document.Page(number).Page] = items.ToArray();
            return places;
        }

        internal void ChangeControl(PdfFormControl control)
        {
            var before = document.Current(control);
            var own = objects.Final((Reference)Items(control.Page)[before.Index]!);
            var writer = Writer(control.Page);
            var after = AnnotationWriter.Settled(control,before);
            var tree = Tree();
            var box = tree.Find(own);
            if (box == null && (after.Name != before.Name || AnnotationWriter.FieldKind(after) != AnnotationWriter.FieldKind(before))) throw new InvalidOperationException("The form of the document does not list this box.");
            byte[]? letters = objects.Resolve(objects.Dictionary(own)!.Get("DA") ?? (box == null ? null : tree.Inherited(box,"DA")) ?? tree.Form.Get("DA")) as byte[];
            if (writer.Change(own,before,after,letters)) drawn.Add(own);
            if (after is PdfPushButton push && !SameTarget(((PdfPushButton)before).Target,push.Target)) Lead(own,push.Target);
            if (box == null || after is PdfOtherControl && after.Name == before.Name) return;
            if (after.Name != before.Name)
            {
                bool alone = tree.Fields(before.Name).Count == 1 && PdfFile.FormTree.Boxes(tree.Fields(before.Name)[0]).Count == 1;
                if (alone && !tree.Has(after.Name)) Rename(before.Name,after.Name);
                else
                {
                    // The box leaves its field, and the other field decides from now on.
                    if (after is PdfOtherControl) throw new NotSupportedException("A field of an unknown kind cannot be divided.");
                    tree.Detach(box);
                    foreach (string key in new[] { "V","I","TI","AS","AP" })
                        if (key != "AP" || Button(after).Export != null) objects.Set(own,key,null);
                    Join(writer,after,own);
                    drawn.Add(own);
                    return;
                }
            }
            ChangeField(writer,tree.Find(own)!,own,before,after);
        }

        void Lead(Reference own,PdfTarget? target)
        {
            objects.Set(own,"A",document.WrittenTarget(target,direct:false).Action);
            // Table 197. The event of letting the button go is the older way to say the same.
            if (objects.Dictionary(objects.Dictionary(own)!.Get("AA")) is not { Stream:null } events || !events.ContainsKey("U")) return;
            var rest = ObjectPlan.Copy(events,"U");
            objects.Set(own,"AA",rest.Count == 0 ? null : rest);
        }

        // What the fields of a name say, for all of its boxes.
        void ChangeField(AnnotationWriter writer,PdfFile.FormTree.Item box,Reference own,PdfFormControl before,PdfFormControl after)
        {
            var tree = Tree();
            var owners = tree.Fields(after.Name);
            int changed = AnnotationWriter.FieldKind(before).Flags ^ AnnotationWriter.FieldKind(after).Flags;
            Dict was = writer.FieldEntries(before), now = writer.FieldEntries(after);
            foreach (var field in owners)
            {
                if (changed != 0) tree.Say(field,"Ff",(int)(objects.Number(tree.Inherited(field,"Ff")) ?? 0) & ~changed | AnnotationWriter.FieldKind(after).Flags & changed);
                foreach (string key in was.Keys.Union(now.Keys).ToArray())
                    if (!objects.Alike(was.Get(key),objects,now.Get(key)))
                        tree.Say(field,key,key == "Lock" && now.Get(key) is { } locks ? plan.Add(locks) : now.Get(key));
                if (Scripts(before) is { } old && Scripts(after) is { } scripts) Script(field,old,scripts);
            }
            var (export,on,preset) = Button(after);
            if (export != null)
            {
                var first = Button(before);
                var field = box.Name == null ? box.Parent! : box;
                if (export != first.Export) Name(field,own,export);
                if (preset != first.Preset) Preset(field,own,preset);
                if (on != first.On) entered.Add((after.Name,on ? [] : ["Off"],on ? own : null));
                return;
            }
            // 12.7.5.3. What stood in the field so far is not to be found in the file any more.
            if (after is PdfTextField { Password:true } && before is PdfTextField { Password:false })
                foreach (var field in owners)
                    foreach (string key in new[] { "V","RV" }) tree.Say(field,key,null);
            if (Values(before) is { } values && Values(after) is { } wanted)
            {
                const int shown = 1 << 12 | 1 << 13 | 1 << 18 | 1 << 21 | 1 << 23 | 1 << 24;
                bool same = values.SequenceEqual(wanted), other = !same || (changed & shown) != 0 || Scripts(before) != Scripts(after) ||
                    new[] { "MaxLen","Opt" }.Any(key => !objects.Alike(was.Get(key),objects,now.Get(key)));
                // A choice that there is no more is not chosen any more.
                var choices = after switch { PdfComboBox { Editable:false } combo => combo.Choices, PdfListBox list => list.Choices, _ => null };
                if (same && choices != null) wanted = wanted.Where(v => choices.Any(c => c.Value == v)).ToArray();
                if (other)
                {
                    entered.Add((after.Name,wanted,null));
                    foreach (var field in owners)
                        foreach (var one in PdfFile.FormTree.Boxes(field)) drawn.Add(one.Id);
                }
            }
        }

        internal void DeleteControls(IReadOnlySet<Reference> gone)
        {
            for (int number = 1; number <= document.PageCount; number++)
            {
                var items = document.file.Array(document.Page(number).Page.Get("Annots"));
                var places = Enumerable.Range(0,items.Length).Where(i => items[i] is Reference r && gone.Contains(objects.Final(r))).ToHashSet();
                if (places.Count != 0) Take(number,places);
            }
            FinishControls(gone);
        }

        /// <summary>Take the boxes out of the form as well that have been taken out of the pages.</summary>
        internal void FinishControls(IReadOnlySet<Reference> gone)
        {
            var removal = new PageRemoval(document,objects,[],token);
            Finish(() => removal.TakeFields(gone));
            removal.ForgetFields();
            var form = objects.Dictionary(objects.Dictionary(Catalog)!.Get("AcroForm"));
            // Table 225. The form says whether it has fields for signatures.
            if (((int)(objects.Number(form?.Get("SigFlags")) ?? 0) & 1) != 0 &&
                !new PdfFile.FormEditor(objects,Catalog).Load(out _).Exists(n => objects.Name(n.Values?.Get("FT")) == "Sig"))
                objects.Set(objects.Own(Catalog,"AcroForm")!.Value,"SigFlags",null);
        }

        /// <summary>The boxes of fields and groups with these names, and the fields that have none.</summary>
        internal HashSet<Reference> Boxes(IReadOnlyList<string> names)
        {
            var found = new HashSet<Reference>();
            foreach (string name in names)
            {
                if (name == null || !Tree().Has(name)) throw new ArgumentException("The form has no field or group with the name "+name+".",nameof(names));
                found.UnionWith(Tree().Leaves(name));
            }
            return found;
        }

        internal void Rename(string name,string other)
        {
            AnnotationWriter.CheckFieldName(other);
            if (name == other) return;
            Tree().Rename(name,other);
            Tree().Write();
            new PageRemoval(document,objects,[],token).RenameFields(name,other);
        }

        internal void Calculate(IReadOnlyList<string> names)
        {
            var tree = Tree();
            var order = objects.Array(tree.Form.Get("CO")).OfType<Reference>().Select(objects.Final).ToList();
            var first = new List<Reference>();
            foreach (string name in names)
            {
                var ids = tree.Fields(name).Select(f => f.Id).Where(order.Contains).ToArray();
                if (ids.Length == 0 || ids.Any(first.Contains)) throw new ArgumentException("Expected the names of fields with a calculation, each of them once.",nameof(names));
                first.AddRange(ids);
            }
            object?[] after = first.Concat(order.Except(first)).Select(r => (object?)r).ToArray();
            if (!after.SequenceEqual(objects.Array(tree.Form.Get("CO")))) tree.Set("CO",after);
        }

        /// <summary>Finish the first step, and say what is left for the second one.</summary>
        internal FormWork FinishForm()
        {
            var work = new FormWork();
            tree?.Write();
            if (plan.Empty && entered.Count == 0) return work;
            if (!plan.Empty) Finish();
            var places = new Dictionary<Reference,(int,int)>();
            for (int number = 1; number <= document.PageCount; number++)
            {
                var page = document.Page(number).Page;
                var items = lists.GetValueOrDefault(page) ?? document.file.Array(page.Get("Annots"));
                for (int i = 0; i < items.Length; i++)
                    if (items[i] is Reference r) places.TryAdd(objects.Final(r),(number,i));
            }
            foreach (var box in drawn)
                if (places.TryGetValue(box,out var place)) work.Boxes.Add(place);
            foreach (var (name,values,on) in entered) work.Values.Add((name,values,on is { } box ? places[box] : null));
            return work;
        }
    }

    internal FormWork BuildControls(ObjectPlan plan,int page,IReadOnlyList<PdfFormControl> controls,CancellationToken token)
    {
        RequireFormChange();
        var step = new AnnotationStep(this,plan,token);
        var places = step.AddControls(page,controls);
        var work = step.FinishForm();
        work.Places.AddRange(places);
        return work;
    }

    internal FormWork BuildControlChange(ObjectPlan plan,PdfFormControl control,CancellationToken token)
    {
        RequireFormChange();
        var step = new AnnotationStep(this,plan,token);
        step.ChangeControl(control);
        return step.FinishForm();
    }

    internal void BuildControlDeletion(ObjectPlan plan,IReadOnlyList<PdfFormControl> controls,CancellationToken token)
    {
        RequireFormChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var gone = controls.Select(Current).Select(c => objects.Final((Reference)file.Array(Page(c.Page).Page.Get("Annots"))[c.Index]!)).ToHashSet();
        new AnnotationStep(this,plan,token).DeleteControls(gone);
    }

    internal void BuildFieldDeletion(ObjectPlan plan,IReadOnlyList<string> names,CancellationToken token)
    {
        RequireFormChange();
        // Looking for the boxes of a name is no change.
        var gone = new AnnotationStep(this,file.CreatePlan(),token).Boxes(names);
        new AnnotationStep(this,plan,token).DeleteControls(gone);
    }

    internal void BuildFieldRenaming(ObjectPlan plan,string name,string other,CancellationToken token)
    {
        RequireFormChange();
        var step = new AnnotationStep(this,plan,token);
        step.Rename(name,other);
        _ = step.FinishForm();
    }

    // 12.5.2. How the tab key goes through the annotations of a page.
    internal void BuildTabOrder(ObjectPlan plan,IReadOnlyList<int> pages,PdfTabOrder order)
    {
        RequireFormChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        string? wanted = order switch { PdfTabOrder.Rows => "R", PdfTabOrder.Columns => "C", PdfTabOrder.Tags => "S", _ => null };
        foreach (int number in pages)
        {
            var page = Page(number).Page;
            if ((objects.Resolve(page.Get("Tabs")) as string) == wanted) continue;
            objects.Set(file.ReferenceTo(page),"Tabs",wanted);
            if (wanted != null) RequireVersion(objects,"1.5");
        }
    }

    internal void BuildTabOrder(ObjectPlan plan,IReadOnlyList<PdfFormControl> controls)
    {
        RequireFormChange();
        var first = controls.Select(Current).ToArray();
        if (first.Any(c => c.Page != first[0].Page) || first.DistinctBy(c => c.Index).Count() != first.Length) throw new ArgumentException("Expected boxes of one page, each of them once.",nameof(controls));
        var objects = new PdfFile.PlannedObjects(file,plan);
        var page = Page(first[0].Page).Page;
        var items = file.Array(page.Get("Annots"));
        // Whatever else is on the page keeps its place among the others.
        var places = Enumerable.Range(0,items.Length).Where(i => file.Name(file.Dictionary(items[i])?.Get("Subtype")) == "Widget").ToArray();
        var order = first.Select(c => c.Index).Concat(places.Except(first.Select(c => c.Index))).ToArray();
        var next = items.ToArray();
        for (int i = 0; i < places.Length; i++) next[places[i]] = items[order[i]];
        var own = file.ReferenceTo(page);
        if (!next.SequenceEqual(items)) objects.Set(own,"Annots",next);
        // Table 31. Before PDF 2.0 the order of the list has no name of its own.
        string? wanted = Version == "2.0" ? "W" : null;
        if ((objects.Resolve(page.Get("Tabs")) as string) != wanted) objects.Set(own,"Tabs",wanted);
    }

    internal void BuildCalculationOrder(ObjectPlan plan,IReadOnlyList<string> names,CancellationToken token)
    {
        RequireFormChange();
        var step = new AnnotationStep(this,plan,token);
        step.Calculate(names);
        _ = step.FinishForm();
    }
}
