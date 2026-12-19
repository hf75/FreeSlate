namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class FormChecks
    {
        readonly Dictionary<string,Inherited> identities = new(StringComparer.Ordinal);
        Dict? defaultResources;
        bool needAppearances;

        string? FullName(string? prefix, object? title)
        {
            if (title is not byte[] part) return prefix;
            string suffix = Text(part);
            if (suffix.Contains('.'))
                Error(Field + ".2", "partialName", "A partial field name cannot contain a period.");
            if (prefix == null) return suffix;
            if ((textBudget -= prefix.Length + 1L) < 0)
                throw new InvalidDataException("PDF field name limit.");
            return prefix + "." + suffix;
        }

        string? FieldText(object? value)
        {
            if (value is byte[] bytes) return Text(bytes);
            if (value is not Dict { Stream: not null } stream) return null;
            var data = file.Decode(stream);
            if ((textBudget -= data.Length) < 0) throw new InvalidDataException("PDF form text limit.");
            return file.CheckedText(data, stream: true, owner: stream.Number);
        }

        // Two fields with the same qualified name can have different encodings,
        // widgets and appearances. Compare decoded values, never their spelling
        // or the location of their field dictionaries. Signatures are objects.
        bool SameValue(object? a, object? b)
        {
            if (ReferenceEquals(a, b)) return true;
            if (a is object?[] items && b is object?[] other)
            {
                if (items.Length != other.Length) return false;
                for (int i = 0; i < items.Length; i++)
                {
                    Step();
                    if (FieldText(file.Resolve(items[i])) is not { } item ||
                        item != FieldText(file.Resolve(other[i]))) return false;
                }
                return true;
            }
            if (a is string name) return name == b as string;
            return FieldText(a) is { } text && text == FieldText(b);
        }

        void CheckIdentity(string? name, Inherited f)
        {
            if (name == null || identities.TryAdd(name, f)) return;
            var first = identities[name];
            if (first.Kind != f.Kind || !SameValue(first.Value, f.Value) || !SameValue(first.Default, f.Default))
                Error(Field + ".2", "identity", "Fields sharing a qualified name must agree on FT, V and DV.");
        }

        void CheckFlags(Inherited f)
        {
            int mask = f.Kind switch
            {
                "Btn" => (1 << 14) | (1 << 15) | (1 << 16) | (1 << 25),
                "Tx" => (1 << 12) | (1 << 13) | (1 << 20) | (15 << 22),
                "Ch" => (7 << 17) | (3 << 21) | (1 << 26),
                "Sig" => 0,
                _ => -1
            };
            if ((f.Flags & ~(mask | 7)) == 0) return;
            if (Get(file.Catalog, "Extensions") is Dict { Stream: null, Count: > 0 })
                report.Add(Field, "form.extension", "Unknown field flags in an extended document.", "Limitation");
            else Error(Field, "reservedFlags", "Ff contains bits reserved for this field type.");
        }

        void CheckWidgetOwner(Dict widget, string? kind, int flags)
        {
            const string clause = "12.5.6.19";
            if (kind == "Sig" && file.Rectangle(widget.Get("Rect")) is [var x,var y,var x2,var y2] &&
                (x == x2) != (y == y2))
                Error(Type + ".5","signatureRectangle","An invisible signature rectangle must have both dimensions zero.");
            if (!widgets.ContainsKey(widget))
                Error(clause, "missingWidget", "A field widget is absent from the page annotation arrays.");
            if (Get(widget, "H") is not (null or "N" or "I" or "O" or "P" or "T"))
                Error(clause, "highlight", "Expected a widget highlighting mode.");
            if (modern && !needAppearances && (Get(widget, "AP") is not Dict ap || Get(ap, "N") == null)
                && ((int)file.Num(widget.Get("F")) & (2 | 32)) == 0 &&
                Get(widget, "Rect") is object?[] { Length: 4 } rect &&
                file.Num(rect[0]) != file.Num(rect[2]) && file.Num(rect[1]) != file.Num(rect[3]))
                Error(Form, "visibleWidget", "A visible widget without a normal appearance requires NeedAppearances.");

            if (Get(widget, "MK") is not Dict { Stream: null } mk) return;
            bool button = kind == "Btn", push = button && (flags & (1 << 16)) != 0;
            foreach (string key in new[] { "CA", "RC", "AC" })
            {
                if (Get(mk, key) is not { } caption) continue;
                if (!button || (key != "CA" && !push) || caption is not byte[] bytes)
                    Error(clause, "caption", "Captions must be button text strings. RC and AC require a push-button.");
                else _ = Text(bytes);
            }
            foreach (string key in new[] { "I", "RI", "IX" })
            {
                if (Get(mk, key) is not { } entry) continue;
                if (!push || mk.Get(key) is not Reference || entry is not Dict { Stream: not null } icon ||
                    Get(icon, "Subtype") is not "Form" || Get(icon, "Type") is not (null or "XObject"))
                    Error(clause, "icon", "Button icons must indirectly reference form XObjects on push-buttons.");
            }
            if (Get(mk, "TP") is { } position &&
                (!push || !file.IntegerValue(position) || (double)position > 6))
                Error(clause, "iconPosition", "TP requires a push-button and an integer from 0 to 6.");
            if (Get(mk, "IF") is { } fit && (!push || fit is not Dict { Stream: null } specs ||
                Get(specs, "SW") is not (null or "A" or "B" or "S" or "N") ||
                Get(specs, "S") is not (null or "A" or "P") || Get(specs, "FB") is not (null or bool) ||
                Get(specs, "A") is { } alignment && (alignment is not object?[] { Length: 2 } fractions ||
                    fractions.Any(x => file.Resolve(x) is not (double and >= 0 and <= 1)))))
                Error(clause, "iconFit", "Expected push-button icon fit settings and two alignment fractions.");
        }
        void CheckButtonState(Dict owner, Inherited f)
        {
            bool radio = (f.Flags & (1 << 15)) != 0;
            bool unison = !radio || (f.Flags & (1 << 25)) != 0;
            bool mandatory = radio && (f.Flags & (1 << 14)) != 0;
            string clause = Type + (radio ? ".2.4" : ".2.3");
            var value = f.Value as string ?? "Off";
            int total = 0, selected = 0, known = 0, explicitStates = 0;
            bool found = false;
            void Inspect(Dict widget)
            {
                Step();
                total++;
                var state = Get(widget, "AS") as string;
                if (state != null) explicitStates++;
                bool on = state is not (null or "Off");
                if (on) selected++;
                bool consistent = !on || state == value;
                if (Get(widget, "AP") is Dict ap && Get(ap, "N") is Dict { Stream: null } normal)
                {
                    known++;
                    bool onAppearance = false;
                    foreach (var name in normal.Keys)
                    {
                        Step();
                        if (name != "Off" && Get(normal,name) is Dict { Stream: not null })
                        {
                            onAppearance = true;
                            break;
                        }
                    }
                    if (!onAppearance)
                        Error(clause,"buttonOnAppearance","A button state dictionary needs an on appearance.");
                    // EC3 #170 permits omission of the Off stream. An on name
                    // used by AS must be bound in this particular dictionary.
                    bool hit = value != "Off" && Get(normal, value) is Dict { Stream: not null };
                    found |= hit;
                    if (on && Get(normal, state!) is not Dict { Stream: not null })
                        Error(clause, "buttonState", "An on state does not occur in its widget's normal appearance dictionary.");
                    if (hit && state == "Off" && unison) consistent = false;
                }
                if (!consistent)
                    Error(clause, "buttonMismatch", "The stored button value disagrees with a widget appearance state.");
            }
            if (Get(owner, "Subtype") is "Widget") Inspect(owner);
            else foreach (var item in file.Array(owner.Get("Kids")))
            {
                if (file.Dictionary(item) is { } widget) Inspect(widget);
                else Step();
            }
            if (total > 0 && value != "Off" &&
                (known == total && !found || explicitStates == total && selected == 0))
                Error(clause, "unselectedButton", "No widget represents the stored on state.");
            if (!unison && selected > 1)
                Error(clause, "radioExclusive", "Only one radio widget can be on without RadiosInUnison.");
            if (mandatory && (value == "Off" || explicitStates == total && total > 0 && selected == 0))
                Error(clause, "radioRequired", "NoToggleToOff requires a selection.");
        }
    }
}
