using FreeSlate.Pdf;

namespace FreeSlate
{
    // 12.7. The form as the boxes on a page show it, each with what the field behind it says.
    public sealed partial class PdfDocument
    {
        /// <summary>The boxes of the form on a page, in the order in which they lie over it, with the values the fields have
        /// now. <see cref="Fields"/> lists the fields of the whole document without what their boxes look like.</summary>
        public IReadOnlyList<PdfFormControl> FormControls(int page)
        {
            CheckExtraction();
            return ReadControls(page,current:true);
        }

        /// <param name="current">Whether values that have been entered but not saved count.</param>
        internal IReadOnlyList<PdfFormControl> ReadControls(int page,bool current)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            var sheet = Page(page);
            var items = file.Array(sheet.Page.Get("Annots"));
            if (items.Length == 0) return [];
            _ = DisplayFields;
            var form = file.Dictionary(file.Catalog.Get("AcroForm")) ?? new();
            var reader = new Interpreter(file,fonts,hidden,sheet,_ => null);
            var result = new List<PdfFormControl>();
            for (int i = 0; i < items.Length; i++)
                if (file.Dictionary(items[i]) is { Stream:null } own && file.Name(own.Get("Subtype")) == "Widget")
                    result.Add(reader.Dressed(ReadControl(own,reader.Bounds(own),current),own,form) with { Page = page,Index = i });
            return result.AsReadOnly();
        }

        // The dictionary of the field a box belongs to. A field with a single box can be one with it.
        Dict Owner(Dict widget) => file.Resolve(widget.Get("T")) == null && file.Resolve(widget.Get("FT")) == null && file.FieldParent(widget) is { } parent ? parent : widget;

        PdfFormControl ReadControl(Dict own,PdfViewBox area,bool current)
        {
            string name = file.QualifiedFieldName(own), type = file.Name(file.FieldAttribute(own,"FT"));
            int flags = (int)file.Num(file.FieldAttribute(own,"Ff"));
            var owner = Owner(own);
            var binding = bindings.GetValueOrDefault(name) is { } known && Array.IndexOf(known.Widgets,own) >= 0 ? known : null;
            var edit = current && !IsPassword(new(name,type,flags,[],[],[],"")) ? fieldChanges.GetValueOrDefault(name) : null;
            var values = edit?.Values ?? binding?.Field.Values ?? [];
            bool Flag(int bit) => (flags & 1 << bit-1) != 0;
            var mk = file.Dictionary(own.Get("MK"));
            PdfFormControl control = type switch
            {
                "Tx" => new PdfTextField(name,area)
                {
                    Value = Flag(14) ? "" : Lines(values.FirstOrDefault() ?? Text(file.FieldAttribute(own,"V"))), Default = Lines(Text(file.FieldAttribute(own,"DV"))),
                    Multiline = Flag(13), Password = Flag(14), Scrolls = !Flag(24), SpellChecked = !Flag(23), Scripts = Scripts(owner),
                    MaxLength = file.FieldAttribute(own,"MaxLen") is { } limit && file.IntegerValue(limit) ? (int)(double)limit : null, Comb = Flag(25)
                },
                "Btn" when Flag(17) => new PdfPushButton(name,area)
                {
                    Caption = Lines(file.Text(mk?.Get("CA"))), Target = ReadTarget(own),
                    Layout = (int)file.Num(mk?.Get("TP")) is >= 0 and <= 6 and var place ? (PdfButtonLayout)place : PdfButtonLayout.CaptionOnly
                },
                "Btn" => Button(),
                "Ch" when Flag(18) => new PdfComboBox(name,area,Choices())
                {
                    Value = values.FirstOrDefault() ?? "", Default = Defaults().FirstOrDefault() ?? "", Editable = Flag(19), Sorted = Flag(20), SpellChecked = !Flag(23),
                    CommitsAtOnce = Flag(27), Scripts = Scripts(owner)
                },
                "Ch" => new PdfListBox(name,area,Choices()) { Values = values,Defaults = Defaults(),Several = Flag(22),Sorted = Flag(20),CommitsAtOnce = Flag(27) },
                "Sig" => Signature(),
                _ => new PdfOtherControl(name,area,type)
            };
            return control with { Description = file.Text(owner.Get("TU")),ReadOnly = Flag(1),Required = Flag(2),Exported = !Flag(3) };

            static string Lines(string text) => text.ReplaceLineEndings("\n");

            string Text(object? raw) => raw is Dict { Stream:not null } stream ? file.Text(file.Decode(stream)) : raw is byte[] bytes ? file.Text(bytes) : "";

            PdfFormControl Button()
            {
                int at = binding == null ? -1 : Array.IndexOf(binding.Widgets,own);
                string state = at >= 0 ? binding!.OnStates[at] : file.Dictionary(file.Dictionary(own.Get("AP"))?.Get("N")) is { Stream:null } looks ? looks.Keys.FirstOrDefault(k => k != "Off") ?? "Yes" : "Yes";
                string export = at >= 0 ? binding!.Field.ExportValues[at] : state;
                bool on = at >= 0 ? (edit?.Indices ?? binding!.Field.SelectedIndices).Contains(at) : file.Name(own.Get("AS"),"Off") == state;
                bool first = file.FieldAttribute(own,"DV") is string start && start == state;
                PdfCheckMark? mark = file.Text(mk?.Get("CA")) switch
                {
                    "4" => PdfCheckMark.Check, "l" => PdfCheckMark.Circle, "8" => PdfCheckMark.Cross, "u" => PdfCheckMark.Diamond, "n" => PdfCheckMark.Square, "H" => PdfCheckMark.Star, _ => null
                };
                if (Flag(16)) return new PdfRadioButton(name,area,export) { Selected = on,SelectedByDefault = first,Mark = mark ?? PdfCheckMark.Circle,AlwaysOne = Flag(15),InUnison = Flag(26) };
                return new PdfCheckBox(name,area) { Checked = on,CheckedByDefault = first,Export = export,Mark = mark ?? PdfCheckMark.Check };
            }

            IReadOnlyList<PdfChoice> Choices()
            {
                var items = ChoiceItems.Read(file,file.Array(file.FieldAttribute(own,"Opt")));
                return items.Labels.Select((l,i) => new PdfChoice(l,items.Exports[i] == l ? null : items.Exports[i])).ToArray();
            }

            string[] Defaults()
            {
                var raw = file.FieldAttribute(own,"DV");
                string[] stored = raw == null ? [] : (raw as object?[] ?? [raw]).Select(v => file.Text(file.Resolve(v))).ToArray();
                var items = ChoiceItems.Read(file,file.Array(file.FieldAttribute(own,"Opt")));
                return items.Match(stored,[]) is var places && places.Length == stored.Length ? places.Select(p => items.Exports[p]).ToArray() : stored;
            }

            PdfSignatureField Signature()
            {
                var locks = file.Dictionary(owner.Get("Lock"));
                string kind = file.Name(locks?.Get("Action"));
                return new(name,area)
                {
                    Signed = file.FieldAttribute(own,"V") is Dict, LocksOthers = kind is "All" or "Exclude",
                    Locks = kind switch { "All" => [], "Include" or "Exclude" => file.Array(locks!.Get("Fields")).Select(file.Text).ToArray(), _ => null }
                };
            }
        }

        // 12.6.3. What the actions for the events of a field say, where they are scripts.
        PdfFieldScripts Scripts(Dict owner)
        {
            var actions = file.Dictionary(owner.Get("AA"));
            string Script(string key) => file.Dictionary(actions?.Get(key)) is { Stream:null } action && file.Name(action.Get("S")) == "JavaScript" ? ScriptText(action.Get("JS")) ?? "" : "";
            return actions == null ? new() : new() { Keystroke = Script("K"),Validate = Script("V"),Calculate = Script("C"),Format = Script("F") };
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        /// <summary>Where an annotation is on the page as it is displayed.</summary>
        internal PdfViewBox Bounds(Dict d) => file.Rectangle(d.Get("Rect")) is [var x,var y,var r,var t] ? Box(page.Transform,x,y,r,t) : new(0,0,0,0);

        /// <summary>A box of the form with what it looks like.</summary>
        internal PdfFormControl Dressed(PdfFormControl control,Dict d,Dict form)
        {
            double unit = UnitOf(page.Transform);
            var mk = file.Dictionary(d.Get("MK"));
            var pen = Border(d,0xff000000);
            int flags = (int)file.Num(d.Get("F"));
            return control with
            {
                Bounds = control.Area, Format = TextFormat(d,unit,form), Fill = AnnotationColor(mk?.Get("BG")) & 0xffffff, Color = AnnotationColor(mk?.Get("BC")) & 0xffffff,
                Width = Tidy((pen?.Width ?? 0)*unit), Dashes = pen is { Dash:{ Length:>0 } dash } ? dash.Select(n => Tidy(n*unit)).ToArray() : null,
                Border = file.Name(file.Dictionary(d.Get("BS"))?.Get("S")) switch
                {
                    "D" => PdfFieldBorder.Dashed, "B" => PdfFieldBorder.Beveled, "I" => PdfFieldBorder.Inset, "U" => PdfFieldBorder.Underline,
                    _ => pen is { Dash.Length:>0 } ? PdfFieldBorder.Dashed : PdfFieldBorder.Solid
                },
                Rotation = Turned(page.Rotation-(int)file.Num(mk?.Get("R"))), Locked = (flags & 128) != 0,
                Visibility = (flags & 2) != 0 ? PdfFieldVisibility.Hidden : (flags & (4|32)) switch
                {
                    4 => PdfFieldVisibility.Everywhere, 4|32 => PdfFieldVisibility.PrintOnly, 32 => PdfFieldVisibility.Hidden, _ => PdfFieldVisibility.ScreenOnly
                }
            };
        }

        internal static int Turned(int degrees) => (degrees%360+360)%360;
    }
}
