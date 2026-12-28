using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using FreeSlate;

// Boxes of a form as a request describes them, and as a document has them.
internal static class ControlCheck
{
    internal sealed record Rules(string? Keystroke = null,string? Validate = null,string? Calculate = null,string? Format = null);

    // Everything is optional: what is not given stays as it is. "none" takes a color away. A choice is a text, or a text
    // and a value with a line between them.
    internal sealed record Box(string? Kind = null,string? Name = null,double[]? Area = null,string? Description = null,bool? ReadOnly = null,bool? Required = null,
        bool? Exported = null,PdfTextFormat? Format = null,string? Fill = null,string? Color = null,double? Width = null,PdfFieldBorder? Border = null,double[]? Dashes = null,
        int? Rotation = null,PdfFieldVisibility? Visibility = null,bool? Locked = null,string? Value = null,string? Default = null,bool? Multiline = null,bool? Password = null,
        int? MaxLength = null,bool Unlimited = false,bool? Comb = null,bool? Scrolls = null,bool? SpellChecked = null,Rules? Scripts = null,bool? Checked = null,bool? Preset = null,
        string? Export = null,PdfCheckMark? Mark = null,bool? AlwaysOne = null,bool? InUnison = null,string[]? Choices = null,bool? Editable = null,bool? Sorted = null,
        bool? AtOnce = null,string[]? Values = null,string[]? Defaults = null,bool? Several = null,string? Caption = null,LinkCheck.Goal? Target = null,string? Picture = null,
        PdfButtonLayout? Layout = null,string[]? Locks = null,bool Unlocks = false,bool? LocksOthers = null)
    {
        static PdfChoice Choice(string text) => text.Split('|') is [var label,var value] ? new PdfChoice(label,value) : text;

        internal PdfFormControl New()
        {
            var area = Area is { } a ? new PdfViewBox(a[0],a[1],a[2],a[3]) : new PdfViewBox(20,20,100,20);
            string name = Name ?? "field";
            return On(Kind switch
            {
                "Text" => new PdfTextField(name,area), "Check" => new PdfCheckBox(name,area), "Radio" => new PdfRadioButton(name,area,Export ?? "1"), "Combo" => new PdfComboBox(name,area,[]),
                "List" => new PdfListBox(name,area,[]), "Push" => new PdfPushButton(name,area), "Signature" => new PdfSignatureField(name,area),
                _ => throw new InvalidDataException("Unknown kind of a field.")
            });
        }

        internal PdfFormControl On(PdfFormControl c)
        {
            c = c with
            {
                Name = Name ?? c.Name, Area = Area is { } a ? new(a[0],a[1],a[2],a[3]) : c.Area, Description = Description ?? c.Description, ReadOnly = ReadOnly ?? c.ReadOnly,
                Required = Required ?? c.Required, Exported = Exported ?? c.Exported, Format = Format ?? c.Format, Fill = CommentCheck.Note.Rgb(Fill,c.Fill), Color = CommentCheck.Note.Rgb(Color,c.Color),
                Width = Width ?? c.Width, Border = Border ?? c.Border, Dashes = Dashes ?? c.Dashes, Rotation = Rotation ?? c.Rotation, Visibility = Visibility ?? c.Visibility, Locked = Locked ?? c.Locked
            };
            PdfFieldScripts Ruled(PdfFieldScripts s) => Scripts == null ? s : new()
            {
                Keystroke = Scripts.Keystroke ?? s.Keystroke, Validate = Scripts.Validate ?? s.Validate, Calculate = Scripts.Calculate ?? s.Calculate, Format = Scripts.Format ?? s.Format
            };
            var choices = Choices?.Select(Choice).ToArray();
            return c switch
            {
                PdfTextField t => t with
                {
                    Value = Value ?? t.Value, Default = Default ?? t.Default, Multiline = Multiline ?? t.Multiline, Password = Password ?? t.Password, MaxLength = Unlimited ? null : MaxLength ?? t.MaxLength,
                    Comb = Comb ?? t.Comb, Scrolls = Scrolls ?? t.Scrolls, SpellChecked = SpellChecked ?? t.SpellChecked, Scripts = Ruled(t.Scripts)
                },
                PdfCheckBox b => b with { Checked = Checked ?? b.Checked,CheckedByDefault = Preset ?? b.CheckedByDefault,Export = Export ?? b.Export,Mark = Mark ?? b.Mark },
                PdfRadioButton r => r with
                {
                    Selected = Checked ?? r.Selected, SelectedByDefault = Preset ?? r.SelectedByDefault, Export = Export ?? r.Export, Mark = Mark ?? r.Mark,
                    AlwaysOne = AlwaysOne ?? r.AlwaysOne, InUnison = InUnison ?? r.InUnison
                },
                PdfComboBox l => l with
                {
                    Choices = choices ?? l.Choices, Value = Value ?? l.Value, Default = Default ?? l.Default, Editable = Editable ?? l.Editable, Sorted = Sorted ?? l.Sorted,
                    CommitsAtOnce = AtOnce ?? l.CommitsAtOnce, SpellChecked = SpellChecked ?? l.SpellChecked, Scripts = Ruled(l.Scripts)
                },
                PdfListBox l => l with
                {
                    Choices = choices ?? l.Choices, Values = Values ?? l.Values, Defaults = Defaults ?? l.Defaults, Several = Several ?? l.Several, Sorted = Sorted ?? l.Sorted, CommitsAtOnce = AtOnce ?? l.CommitsAtOnce
                },
                PdfPushButton p => p with
                {
                    Caption = Caption ?? p.Caption, Target = Target != null ? Target.New() : p.Target, Picture = Picture != null ? File.ReadAllBytes(Picture) : null, Layout = Layout ?? p.Layout
                },
                PdfSignatureField s => s with { Locks = Unlocks ? null : Locks ?? s.Locks, LocksOthers = LocksOthers ?? s.LocksOthers },
                _ => c
            };
        }
    }

    static readonly JsonSerializerOptions Json = new() { Converters = { new JsonStringEnumConverter() } };

    static JsonObject Told(PdfFormControl control)
    {
        var item = JsonSerializer.SerializeToNode(control,control.GetType(),Json)!.AsObject();
        item["Is"] = control.GetType().Name;
        if (control is PdfPushButton push) item["Target"] = LinkCheck.Told(push.Target);
        return item;
    }

    // All boxes of the form of a document, one list for each page.
    internal static int List(PdfDocument pdf)
    {
        using (pdf) Console.WriteLine(JsonSerializer.Serialize(Enumerable.Range(1,pdf.PageCount).Select(n => pdf.FormControls(n).Select(Told))));
        return 0;
    }

    // One step of a session that has to do with the form. False for others.
    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        // By the name and the place among the boxes of the field, or by the place among all boxes of the page.
        PdfFormControl Chosen()
        {
            var all = session.Document.FormControls(step.At).Where(c => step.Name == null || c.Name == step.Name).ToArray();
            return step.Index < 0 ? all[^-step.Index] : all[step.Index];
        }
        void Known(IEnumerable<PdfFormControl> controls)
        {
            // What is returned is what is read.
            foreach (var one in controls)
                if (!session.Document.FormControls(one.Page).Any(c => Told(c).ToJsonString() == Told(one).ToJsonString())) throw new InvalidDataException("Expected the box as it was stored.");
        }
        switch (step.Do)
        {
            case "field": Known(session.AddFields(step.At,(step.Fields ?? [step.Field!]).Select(b => b.New()).ToArray())); break;
            case "refield": Known([session.ChangeField(step.Field!.On(Chosen()))]); break;
            case "unfield":
                if (step.Names != null) session.DeleteFields(step.Names);
                else session.DeleteFields(step.Indices!.Select(i => session.Document.FormControls(step.At) is var all && i < 0 ? all[all.Count+i] : all[i]).ToArray());
                break;
            case "rename": session.RenameField(step.Name!,step.Text!); break;
            case "fill":
                if (step.Values != null) session.FillField(step.Name!,step.Values);
                else session.FillFields(step.Data!.Select(p => KeyValuePair.Create(p.Key,p.Value)));
                break;
            case "reset": session.ResetFields(step.Names ?? []); break;
            case "commit":
                session.Document.SetFieldValues(step.Name!,step.Values!);
                session.CommitFieldValues();
                break;
            case "calculations": session.OrderCalculations(step.Names!); break;
            case "tabs":
                if (step.Text != null) session.SetTabOrder(Enum.Parse<PdfTabOrder>(step.Text),step.Pages ?? []);
                else session.SetTabOrder(step.Indices!.Select(i => session.Document.FormControls(step.At)[i]).ToArray());
                break;
            default: return false;
        }
        return true;
    }
}
