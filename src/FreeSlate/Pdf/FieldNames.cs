using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // Fields that are taken out of a form or get another name, and the actions that speak of them.
    sealed partial class PageRemoval
    {
        // The new name of a field, null for one that keeps its name.
        Func<string,string?>? renamed;

        /// <summary>Take boxes out of the form, with the fields that have no others.</summary>
        internal void TakeFields(IReadOnlySet<Reference> boxes) => lost = form.RemoveWidgets(boxes);

        /// <summary>12.6.4.11. Take annotations and fields that are gone out of the actions that speak of them.</summary>
        internal void Forget(IReadOnlySet<Reference> annotations)
        {
            lost = lost.Union(annotations).ToHashSet();
            SettleActions();
        }

        void SettleActions()
        {
            SettlePages();
            SettleBookmarks();
            SettleStart();
        }

        /// <summary>12.7.6. Call a field, or all fields of a group, by its new name in actions, locks and calculations.</summary>
        internal void RenameFields(string name,string other)
        {
            renamed = known => known == name ? other : known.StartsWith(name+".",StringComparison.Ordinal) ? other+known[name.Length..] : null;
            SettleActions();
            foreach (var node in form.Load(out _))
            {
                Charge();
                if (node.Id is not { } id || node.Values is not { } d) continue;
                if (objects.Name(d.Get("Subtype")) != "Widget") SettleEvents(id);
                if (objects.Dictionary(d.Get("Lock")) is not { Stream:null } locks || Renamed(locks.Get("Fields")) is not { } names) continue;
                objects.Set(objects.Own(id,"Lock")!.Value,"Fields",names);
            }
        }

        void Rename(Dict action,Dict change)
        {
            string kind = objects.Name(action.Get("S")), key = kind == "Hide" ? "T" : "Fields";
            if (kind == "JavaScript")
            {
                if (doc.ScriptText(objects.Resolve(action.Get("JS"))) is { } script && Renamed(script) is var next && next != script) change["JS"] = PdfFile.TextBytes(next);
            }
            else if (kind is "Hide" or "ResetForm" or "SubmitForm" && Renamed(action.Get(key)) is { } names) change[key] = names;
        }

        // One name or several. Null if none of them is another one now.
        object? Renamed(object? raw)
        {
            switch (objects.Resolve(raw))
            {
                case byte[] name: return renamed!(file.Text(name)) is { } other ? PdfFile.TextBytes(other) : null;
                case object?[] items:
                    var next = items.Select(i => objects.Resolve(i) is byte[] ? Renamed(i) ?? i : i).ToArray();
                    return next.SequenceEqual(items) ? null : next;
                default: return null;
            }
        }

        [GeneratedRegex("""(["'])((?:\\.|(?!\1)[^\\\r\n])*)\1""")]
        private static partial Regex Literal();

        [GeneratedRegex("""getField\s*\(\s*$""")]
        private static partial Regex Asked();

        // Where a script names a field without doubt: in the calculations of simple forms and where it asks for the field.
        string Renamed(string script)
        {
            bool simple = script.AsSpan().TrimStart().StartsWith("AFSimple_Calculate",StringComparison.Ordinal);
            return Literal().Replace(script,m =>
            {
                if (!simple && !Asked().IsMatch(script[Math.Max(0,m.Index-64)..m.Index])) return m.Value;
                string text;
                try { text = Regex.Unescape(m.Groups[2].Value); }
                catch (ArgumentException) { return m.Value; }
                // The names can be a list in one text.
                var parts = simple ? text.Split(',') : [text];
                var next = parts.Select(p => renamed!(p.Trim()) ?? p).ToArray();
                if (next.SequenceEqual(parts)) return m.Value;
                var quoted = new StringBuilder();
                PdfFieldScripts.Quote(quoted,string.Join(',',next));
                return quoted.ToString();
            });
        }
    }
}
