using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Pdf;

// 12.5.6.19, 12.7.4. The boxes of a form, and the fields they belong to, in the terms of the file.
sealed partial class AnnotationWriter
{
    // Table 167. The flags that say where a box can be seen, and the one that keeps people from moving it.
    const int Seen = 2|4|32, Fixed = 128;
    // Tables 229 to 233.
    internal const int Radio = 1 << 15, Push = 1 << 16, Combo = 1 << 17, Unison = 1 << 25, Mandatory = 1 << 14;

    static int Flags(PdfFormControl control) => (control.Locked ? Fixed : 0) | control.Visibility switch
    {
        PdfFieldVisibility.Hidden => 2, PdfFieldVisibility.ScreenOnly => 0, PdfFieldVisibility.PrintOnly => 4|32, _ => 4
    };

    /// <summary>What the file calls the type of a field, and the flags that say more about it.</summary>
    internal static (string Type,int Flags) FieldKind(PdfFormControl control)
    {
        static int Bit(bool set,int number) => set ? 1 << number-1 : 0;
        int flags = Bit(control.ReadOnly,1) | Bit(control.Required,2) | Bit(!control.Exported,3);
        return control switch
        {
            PdfTextField t => ("Tx",flags | Bit(t.Multiline,13) | Bit(t.Password,14) | Bit(!t.SpellChecked,23) | Bit(!t.Scrolls,24) | Bit(t.Comb,25)),
            PdfCheckBox => ("Btn",flags),
            PdfRadioButton r => ("Btn",flags | Radio | Bit(r.AlwaysOne,15) | Bit(r.InUnison,26)),
            PdfPushButton => ("Btn",flags | Push),
            PdfComboBox c => ("Ch",flags | Combo | Bit(c.Editable,19) | Bit(c.Sorted,20) | Bit(c.Editable && !c.SpellChecked,23) | Bit(c.CommitsAtOnce,27)),
            PdfListBox l => ("Ch",flags | Bit(l.Sorted,20) | Bit(l.Several,22) | Bit(l.CommitsAtOnce,27)),
            PdfSignatureField => ("Sig",flags),
            PdfOtherControl other => (other.Type,flags),
            _ => throw new ArgumentException("Unknown kind of field.",nameof(control))
        };
    }

    /// <summary>What a field says besides its name, its type, its flags and its value.</summary>
    internal Dict FieldEntries(PdfFormControl control)
    {
        var d = new Dict();
        if (control.Description.Length != 0) d["TU"] = PdfFile.TextBytes(control.Description);
        switch (control)
        {
            case PdfTextField text:
                if (text.MaxLength is int most) d["MaxLen"] = most;
                if (text.Default.Length != 0) d["DV"] = PdfFile.TextBytes(text.Default);
                break;
            case PdfComboBox combo:
                d["Opt"] = Choices(combo.Choices);
                if (combo.Default.Length != 0) d["DV"] = Shown(combo.Choices,combo.Default);
                break;
            case PdfListBox list:
                d["Opt"] = Choices(list.Choices);
                if (list.Defaults.Count != 0) d["DV"] = list.Defaults.Count == 1 ? Shown(list.Choices,list.Defaults[0]) : list.Defaults.Select(v => (object)Shown(list.Choices,v)).ToArray();
                break;
            case PdfSignatureField { Locks:{ } names } sign when names.Count != 0 || sign.LocksOthers:
                var locks = new Dict { ["Type"] = "SigFieldLock",["Action"] = names.Count == 0 ? "All" : sign.LocksOthers ? "Exclude" : "Include" };
                if (names.Count != 0) locks["Fields"] = names.Select(n => (object)PdfFile.TextBytes(n)).ToArray();
                d["Lock"] = locks;
                break;
        }
        return d;

        static object[] Choices(IReadOnlyList<PdfChoice> choices) => choices.Select(c => c.Export == null || c.Export == c.Label ? (object)PdfFile.TextBytes(c.Label) :
            new object[] { PdfFile.TextBytes(c.Export),PdfFile.TextBytes(c.Label) }).ToArray();
        // 12.7.5.4. The value of a choice in the file is what is shown of it.
        static byte[] Shown(IReadOnlyList<PdfChoice> choices,string export) => PdfFile.TextBytes(choices.FirstOrDefault(c => c.Value == export)?.Label ?? export);
    }

    /// <summary>12.6.3. The scripts of a field for its events. Null for one that has none.</summary>
    internal static IEnumerable<(string Event,Dict? Action)> Events(PdfFieldScripts scripts)
    {
        yield return ("K",Action(scripts.Keystroke));
        yield return ("F",Action(scripts.Format));
        yield return ("V",Action(scripts.Validate));
        yield return ("C",Action(scripts.Calculate));

        static Dict? Action(string script) => script.Length == 0 ? null : new() { ["Type"] = "Action",["S"] = "JavaScript",["JS"] = PdfFile.TextBytes(script) };
    }

    // Table 189.
    Dict Character(PdfFormControl control)
    {
        var d = new Dict();
        if (Interpreter.Turned(page.Rotation-control.Rotation) is not 0 and var turn) d["R"] = turn;
        if (control.Color is uint edge) d["BC"] = Rgb(edge);
        if (control.Fill is uint fill) d["BG"] = Rgb(fill);
        PdfCheckMark? mark = control switch { PdfCheckBox check => check.Mark, PdfRadioButton radio => radio.Mark, _ => null };
        if (mark != null)
            d["CA"] = Encoding.ASCII.GetBytes(mark switch { PdfCheckMark.Circle => "l", PdfCheckMark.Cross => "8", PdfCheckMark.Diamond => "u", PdfCheckMark.Square => "n", PdfCheckMark.Star => "H", _ => "4" });
        if (control is PdfPushButton push)
        {
            if (push.Caption.Length != 0) d["CA"] = PdfFile.TextBytes(push.Caption.Replace('\n','\r'));
            if (push.Layout != PdfButtonLayout.CaptionOnly) d["TP"] = (int)push.Layout;
        }
        return d;
    }

    // Table 168.
    Dict Frame(PdfFormControl control)
    {
        var d = new Dict
        {
            ["W"] = Length(control.Width),
            ["S"] = control.Border switch { PdfFieldBorder.Dashed => "D", PdfFieldBorder.Beveled => "B", PdfFieldBorder.Inset => "I", PdfFieldBorder.Underline => "U", _ => "S" }
        };
        if (control.Border == PdfFieldBorder.Dashed) d["D"] = control.Dashes is { Count:>0 } dashes ? Boxed(dashes.Select(Length)) : new object[] { Length(3) };
        return d;
    }

    static bool Marked(PdfFormControl control) => control is PdfCheckBox or PdfRadioButton;
    static bool Written(PdfFormControl control) => Marked(control) || control is PdfTextField or PdfComboBox or PdfListBox or PdfPushButton;

    // 12.7.4.3. The mark of a button is a character of a font as well.
    byte[] Letters(PdfFormControl control)
    {
        if (!Marked(control)) return Appearance(control.Format,control.Format.Color);
        string font = DefaultFonts.Ensure(objects,file.ReferenceTo(file.Catalog),"ZaDb","ZapfDingbats");
        return DefaultFonts.Appearance(font,control.Format.Size/unit,control.Format.Color);
    }

    // A picture on a button is a form of its own.
    Reference Icon(byte[] data)
    {
        var picture = WrittenPicture.Add(objects,data,1,opaque:true,token);
        var at = Matrix.Scale(picture.Width,picture.Height).Then(picture.Upright);
        return plan.Add(new Dict
        {
            ["Type"] = "XObject",["Subtype"] = "Form",["BBox"] = new object[] { 0,0,Math.Round(picture.Width,4),Math.Round(picture.Height,4) },
            ["Resources"] = new Dict { ["XObject"] = new Dict { ["Im0"] = picture.Image } },
            Stream = Encoding.ASCII.GetBytes("q "+PageOverlay.Numbers(at)+" cm /Im0 Do Q")
        });
    }

    /// <summary>The widget annotation of a box that is new.</summary>
    internal Dict Widget(PdfFormControl control)
    {
        var d = new Dict { ["Type"] = "Annot",["Subtype"] = "Widget",["Rect"] = Boxed(Rect(control)),["F"] = Flags(control),["P"] = file.ReferenceTo(page.Page),["BS"] = Frame(control) };
        var character = Character(control);
        if (control is PdfPushButton { Picture:{ } picture }) character["I"] = Icon(picture);
        if (character.Count != 0) d["MK"] = character;
        if (Written(control)) d["DA"] = Letters(control);
        if (!Marked(control) && Alignment(control.Format) is not 0 and var side) d["Q"] = side;
        if (control is PdfPushButton) d["H"] = "P";
        return d;
    }

    double[] Rect(PdfFormControl control)
    {
        if (control.Area is not { Width:0,Height:0 } point) return Box(control.Area);
        var place = User(new(point.Left,point.Top));
        return [place.X,place.Y,place.X,place.Y];
    }

    /// <summary>Write those entries of a box in which it differs from what it was.</summary>
    /// <param name="letters">What the box says about its letters now, by itself or through the form.</param>
    /// <returns>Whether it looks different then, apart from where it is.</returns>
    internal bool Change(Reference own,PdfFormControl before,PdfFormControl after,byte[]? letters)
    {
        bool drawn = false;
        var d = objects.Dictionary(own)!;
        if (before.Area != after.Area)
        {
            drawn = Math.Abs(before.Area.Width-after.Area.Width) > .001 || Math.Abs(before.Area.Height-after.Area.Height) > .001;
            objects.Set(own,"Rect",Boxed(Rect(after)));
        }
        if (Flags(before) != Flags(after)) objects.Set(own,"F",(int)(objects.Number(d.Get("F")) ?? 0) & ~(Seen|Fixed) | Flags(after));
        if (after is PdfOtherControl) return drawn;
        var character = ObjectPlan.Copy(objects.Dictionary(d.Get("MK")));
        Dict was = Character(before), now = Character(after);
        bool changed = false;
        foreach (string key in was.Keys.Union(now.Keys).ToArray())
        {
            if (objects.Alike(was.Get(key),objects,now.Get(key))) continue;
            changed = true;
            if (now.Get(key) is { } value) character[key] = value;
            else character.Remove(key);
        }
        if (after is PdfPushButton { Picture:{ } picture })
        {
            changed = true;
            character["I"] = Icon(picture);
        }
        if (changed) objects.Set(own,"MK",character.Count == 0 ? null : character);
        drawn |= changed;
        if (!objects.Alike(Frame(before),objects,Frame(after)))
        {
            objects.Set(own,"BS",Frame(after));
            // Table 166. It gives way to the newer entry anyway.
            if (d.ContainsKey("Border")) objects.Set(own,"Border",null);
            drawn = true;
        }
        if (!Written(after)) return drawn;
        PdfTextFormat old = before.Format, format = after.Format;
        bool face = !Marked(after) && (old.Font,old.Bold,old.Italic) != (format.Font,format.Bold,format.Italic);
        if (face || old.Size != format.Size || old.Color != format.Color)
        {
            objects.Set(own,"DA",face || letters == null ? Letters(after) : DefaultFonts.Restyled(letters,format.Size/unit,format.Color));
            drawn = true;
        }
        if (!Marked(after) && Alignment(old) != Alignment(format))
        {
            objects.Set(own,"Q",Alignment(format));
            drawn = true;
        }
        return drawn;
    }

    /// <summary>Check what a program says about a box, and put it in the form in which it is stored.</summary>
    /// <param name="before">The box as it is stored. What stays does not have to be right.</param>
    internal static PdfFormControl Settled(PdfFormControl control,PdfFormControl? before = null)
    {
        ArgumentNullException.ThrowIfNull(control);
        if (control.Name != before?.Name) CheckFieldName(control.Name);
        Need(control is not PdfOtherControl || control.Index >= 0,"A field of an unknown kind cannot be made.");
        Need(Kept<PdfFormControl>(c => c.Area) || control is PdfSignatureField && control.Area is { Width:0,Height:0 } && Reachable(new PdfPoint(control.Area.Left,control.Area.Top)) || Reachable(control.Area),"Expected an area on the page for a box of the form.");
        Need(control.Color is null or <= 0xffffff && control.Fill is null or <= 0xffffff,"Expected colors as 0xRRGGBB.");
        Need(control.Width is >= 0 and <= 1000 && Enum.IsDefined(control.Border) && (control.Dashes == null || control.Dashes.Count <= 64 &&
            control.Dashes.All(d => d is >= 0 and <= 10_000) && (control.Dashes.Count == 0 || control.Dashes.Any(d => d > 0))) ||
            Kept<PdfFormControl>(c => (c.Width,c.Border,string.Join(' ',c.Dashes ?? []))),"Invalid edge of a box.");
        Need(control.Rotation%90 == 0 || Kept<PdfFormControl>(c => c.Rotation),"A box is turned by 0, 90, 180 or 270 degrees.");
        Need(Enum.IsDefined(control.Visibility),"Unknown visibility of a box.");
        Need(control.Format != null,"Expected a text format.");
        if (!Kept<PdfFormControl>(c => c.Format)) control.Format!.Check(nameof(control));
        Text(c => c.Description,true);
        control = control with { Rotation = Interpreter.Turned(control.Rotation) };
        switch (control)
        {
            case PdfTextField text:
                bool narrower = !text.Multiline && before is PdfTextField { Multiline:true };
                Text(c => ((PdfTextField)c).Value,text.Multiline,narrower);
                Text(c => ((PdfTextField)c).Default,text.Multiline,narrower);
                Need(text.MaxLength is null or >= 0 || Kept<PdfTextField>(t => t.MaxLength),"Expected a number of characters.");
                Need(!text.Comb || text is { MaxLength:>0 and <= 1000,Multiline:false,Password:false } || Kept<PdfTextField>(t => (t.Comb,t.MaxLength,t.Multiline,t.Password)),
                    "Cells for single characters need their number, and a text of one line that is shown.");
                Need(text.MaxLength is not int most || text.Default.EnumerateRunes().Count() <= most || Kept<PdfTextField>(t => (t.MaxLength,t.Default)),"The value after a reset is too long.");
                if (!Kept<PdfTextField>(t => t.Scripts)) Scripts(text.Scripts);
                break;
            case PdfCheckBox check:
                Need(Enum.IsDefined(check.Mark),"Unknown mark.");
                if (!Kept<PdfCheckBox>(c => c.Export)) Export(check.Export);
                break;
            case PdfRadioButton radio:
                Need(Enum.IsDefined(radio.Mark),"Unknown mark.");
                if (!Kept<PdfRadioButton>(r => r.Export)) Export(radio.Export);
                break;
            case PdfComboBox combo:
                Text(c => ((PdfComboBox)c).Value,false);
                Text(c => ((PdfComboBox)c).Default,false);
                if (!Kept<PdfComboBox>(c => c.Scripts)) Scripts(combo.Scripts);
                if (before is PdfComboBox old && Alike(old.Choices,combo.Choices) && old.Sorted == combo.Sorted) combo = combo with { Choices = old.Choices };
                else combo = combo with { Choices = Ordered(combo.Choices,combo.Sorted) };
                Need(combo.Default.Length == 0 || combo.Editable || combo.Choices.Any(c => c.Value == combo.Default) || before is PdfComboBox known && ReferenceEquals(known.Choices,combo.Choices) && known.Default == combo.Default,
                    "The value after a reset is none of the choices.");
                control = combo;
                break;
            case PdfListBox list:
                Need(list.Values != null && list.Defaults != null,"Expected lists of values.");
                var stored = before as PdfListBox;
                Need(list.Several || list.Values!.Count <= 1 && list.Defaults!.Count <= 1 || stored is { Several:false } && Alike(stored.Values,list.Values!) && Alike(stored.Defaults,list.Defaults!),
                    "Only one of the choices can be chosen.");
                if (stored != null && Alike(stored.Choices,list.Choices) && stored.Sorted == list.Sorted) list = list with { Choices = stored.Choices };
                else list = list with { Choices = Ordered(list.Choices,list.Sorted) };
                Need(list.Defaults!.All(v => list.Choices.Any(c => c.Value == v)) || stored != null && ReferenceEquals(stored.Choices,list.Choices) && Alike(stored.Defaults,list.Defaults!),
                    "The value after a reset is none of the choices.");
                control = list;
                break;
            case PdfPushButton push:
                Text(c => ((PdfPushButton)c).Caption,true);
                Need(Enum.IsDefined(push.Layout),"Unknown layout of a button.");
                // A picture alone is given to be seen.
                if (push is { Picture:not null,Caption.Length:0,Layout:PdfButtonLayout.CaptionOnly }) control = push with { Layout = PdfButtonLayout.PictureOnly };
                break;
            case PdfSignatureField sign:
                Need(sign.Locks == null || sign.Locks.Count <= 100_000 && sign.Locks.All(n => n is { Length:>0 and <= 32767 }) || before is PdfSignatureField { Locks:{ } locks } && locks.SequenceEqual(sign.Locks),
                    "Expected the names of the fields that a signature locks.");
                break;
        }
        return control;

        static void Need(bool good,string message) { if (!good) throw new ArgumentException(message,nameof(control)); }
        bool Kept<T>(Func<T,object?> part) where T:PdfFormControl => before is T was && control is T now && Equals(part(was),part(now));
        static bool Alike<T>(IReadOnlyList<T> was,IReadOnlyList<T>? now) => now != null && was.SequenceEqual(now);
        void Text(Func<PdfFormControl,string?> part,bool lines,bool always = false)
        {
            if (always || before == null || part(before) != part(control))
                Need(part(control) is { Length:<= 1_000_000 } text && !text.Any(c => char.IsControl(c) && !(c == '\t' || lines && c is '\n' or '\r')),"Invalid text of a field.");
        }
        static void Export(string? value) => Need(value is { Length:>0 and <= 32767 } && value != "Off" && !value.Contains('\0'),"Expected a value for a button that is on. \"Off\" is the one for all others.");
        static void Scripts(PdfFieldScripts? scripts) => Need(scripts != null && new[] { scripts.Keystroke,scripts.Format,scripts.Validate,scripts.Calculate }.All(s => s != null && s.Length <= 1_000_000 && !s.Contains('\0')),"Invalid script of a field.");
        static IReadOnlyList<PdfChoice> Ordered(IReadOnlyList<PdfChoice>? choices,bool sorted)
        {
            Need(choices != null && choices.Count <= 65536 && choices.All(c => c?.Label != null && !c.Label.AsSpan().ContainsAny('\0','\r','\n') && c.Export?.Contains('\0') != true),"Expected the choices of a list.");
            return sorted ? choices!.OrderBy(c => c.Label,StringComparer.InvariantCultureIgnoreCase).ToArray() : choices!;
        }
    }

    /// <summary>12.7.4.2. The parts of a name are divided by periods, and none of them is empty.</summary>
    internal static void CheckFieldName(string? name)
    {
        if (name is not { Length:>0 and <= 32767 } || name.Split('.').Any(string.IsNullOrWhiteSpace) || name.Any(char.IsControl))
            throw new ArgumentException("Expected the name of a field, such as address.street.",nameof(name));
    }
}
