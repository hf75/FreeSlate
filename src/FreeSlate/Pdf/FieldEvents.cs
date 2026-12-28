using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Field event identity. K can preview an edit (WillCommit false)
/// or process the proposed value before validation (WillCommit true).</summary>
public sealed record PdfFieldTrigger(string Field, string Trigger, string Source, bool WillCommit, int? ObjectNumber);

public sealed record PdfFieldEvent(PdfFieldTrigger Action, string Script, IReadOnlyList<string> Values,
    Func<string,IReadOnlyList<string>> ReadField);

/// <summary>Null Values leaves the incoming data alone. F supplies display
/// text only. Returning Accepted=false cancels the entire field edit.</summary>
public sealed record PdfFieldResponse(bool Accepted, IReadOnlyList<string>? Values = null, bool Handled = true)
{
    public uint? TextColor { get; init; }
    public static PdfFieldResponse Ignored { get; } = new(true,null,false);
    public static PdfFieldResponse Reject { get; } = new(false);
    public static PdfFieldResponse Replace(string text) => new(true,[text]);
}

public interface IPdfFieldHandler
{
    bool Allow(PdfFieldTrigger action);
    PdfFieldResponse Handle(PdfFieldEvent request);
}

public sealed record PdfFormResult(bool Accepted, IReadOnlyList<PdfFieldTrigger> Applied,
    IReadOnlyList<PdfFieldTrigger> Blocked, IReadOnlyList<string> Changed, IReadOnlyList<string> Proposed);

public sealed partial class PdfDocument
{
    public bool HasFieldEvents
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            fieldList ??= ReadFields();
            return bindings.Values.Any(b => b != null && b.ActionOwners.Any(o => file.Dictionary(o.Get("AA")) is { } aa &&
                (aa.ContainsKey("K") || aa.ContainsKey("V") || aa.ContainsKey("F") || aa.ContainsKey("C"))));
        }
    }

    /// <summary>Send a candidate value through K without committing or running
    /// calculations. For passwords the candidate is never sent or returned.</summary>
    public PdfFormResult PreviewFieldEdit(string name, string[] values, IPdfFieldHandler events) =>
        ChangeForm(name,values,null,events,true);

    /// <summary>Commit K, V, the CO chain and F as an atomic operation.
    /// The caller decides which event handlers are trusted.</summary>
    public PdfFormResult EditField(string name, string[] values, IPdfFieldHandler events) =>
        ChangeForm(name,values,null,events,false);

    public PdfFormResult EditSelection(string name, int[] indices, IPdfFieldHandler events)
    {
        var selected = ValidateSelection(name,indices);
        var field = Binding(name).Field;
        return ChangeForm(name,selected.Select(i => field.ExportValues[i]).ToArray(),selected,events,false);
    }

    static void CheckFieldValues(string[] values)
    {
        ArgumentNullException.ThrowIfNull(values);
        if (values.Length > 65536 || values.Any(x => x == null || x.Contains('\0')) ||
            values.Sum(x => (long)x.Length) > 1_048_576)
            throw new ArgumentException("Invalid PDF field value.", nameof(values));
    }

    /// <param name="done">Fields that have got their values already. Only what follows from that is done.</param>
    PdfFormResult ChangeForm(string name, string[] values, int[]? specific, IPdfFieldHandler handler, bool preview, IReadOnlyList<string>? done = null)
    {
        ArgumentNullException.ThrowIfNull(handler);
        if (inActionCallback) throw new InvalidOperationException("Reentrant PDF field edit.");
        if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
        RequirePresentation();
        var entered = Binding(name);
        if (done == null && !MayFill(entered.Field)) throw new InvalidOperationException("PDF field is read-only or cannot be filled.");
        if (!SignatureRestrictions.CanChangeField(name)) throw new UnauthorizedAccessException("A PDF signature locks this form field.");
        CheckFieldValues(values);
        var before = CaptureFields();
        var applied = new List<PdfFieldTrigger>();
        var blocked = new List<PdfFieldTrigger>();
        var changes = new List<string>();
        int budget = 16_777_216, visits = 8192;
        bool keep = false, reject = false;
        uint? appearanceColor = null;
        void Charge(int units)
        {
            if ((budget -= units) < 0 || --visits < 0)
                throw new InvalidDataException("PDF form event limit.");
        }
        IReadOnlyList<string> Current(string target)
        {
            var field = bindings.GetValueOrDefault(target)?.Field;
            if (field == null || IsPassword(field)) return [];
            var data = fieldChanges.GetValueOrDefault(target)?.Values ?? field.Values;
            Charge(data.Count + 1);
            foreach (string v in data)
                if ((budget -= v.Length) < 0) throw new InvalidDataException("PDF form data limit.");
            return Array.AsReadOnly(data.ToArray());
        }
        string[]? Fire(FieldBinding target,string trigger,string[] proposed)
        {
            var f = target.Field;
            if (f.Type is not ("Tx" or "Ch") || IsPassword(f)) return null;
            Charge(target.ActionOwners.Length);
            var actions = target.ActionOwners.Select(o => file.Dictionary(file.Dictionary(o.Get("AA"))?.Get(trigger)))
                .OfType<Dict>().Distinct().Take(2).ToArray();
            if (actions.Length > 1) throw new InvalidDataException("Conflicting actions on a shared PDF field.");
            if (actions.FirstOrDefault() is not { Stream:null } first) return null;
            string[]? replacement = null;
            bool Visit(Dict d,int depth)
            {
                var item = new PdfFieldTrigger(f.Name,trigger,name,!preview,d.Number);
                bool active = false;
                IReadOnlyList<string> Get(string key) => active ? Current(key) :
                    throw new InvalidOperationException("Expired PDF form event.");
                inActionCallback = true;
                try
                {
                    if (!AccessRights.CanCopy || file.Name(d.Get("S")) != "JavaScript" ||
                        SuppressRequirementHandler(d) || !handler.Allow(item) ||
                        ScriptText(d.Get("JS")) is not string script)
                    {
                        blocked.Add(item);
                        return false;
                    }
                    Charge(script.Length+1);
                    active = true;
                    var reply = handler.Handle(new(item,script,Array.AsReadOnly(replacement ?? proposed),Get));
                    if (!reply.Handled)
                    {
                        blocked.Add(item);
                        return false;
                    }
                    if (trigger == "F" && reply.TextColor != null) appearanceColor = reply.TextColor;
                    applied.Add(item);
                    if (!reply.Accepted) { reject = true; return false; }
                    if (reply.Values != null)
                    {
                        replacement = reply.Values.Take(65537).ToArray();
                        CheckFieldValues(replacement);
                        Charge(replacement.Sum(v => v.Length+1));
                    }
                }
                finally { active = false; inActionCallback = false; }
                return true;
            }
            ActionWalk.Run(file,first,Visit,()=>Charge(1),
                cycle:_=>throw new InvalidDataException("PDF field action cycle."),
                invalid:()=>throw new InvalidDataException("Invalid PDF field action."),
                stop:()=>reject);
            return replacement;
        }
        PdfFormResult Result(bool success) => new(success,applied.AsReadOnly(),blocked.AsReadOnly(),
            success ? changes.AsReadOnly() : [], !success || IsPassword(entered.Field) || !AccessRights.CanCopy ? [] :
                Array.AsReadOnly(values.ToArray()));

        try
        {
            values = values.ToArray();
            if (done != null) changes.AddRange(done);
            else
            {
                if (Fire(entered,"K",values) is { } typed && !typed.SequenceEqual(values))
                    (values,specific) = (typed,null);
                if (reject || preview) return Result(!reject);
                if (Fire(entered,"V",values) is { } validated && !validated.SequenceEqual(values))
                    (values,specific) = (validated,null);
                if (reject) return Result(false);
                SetValues(name,values,false,specific);
                changes.Add(name);
            }

            // Compute each field at most once in CO order. A calculated value
            // can depend on previous results, including read-only field values.
            var order = file.Array(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("CO"));
            var seen = new HashSet<Dict>();
            foreach (var raw in order)
            {
                Charge(1);
                if (file.Dictionary(raw) is not { } owner || !fieldNames.TryGetValue(owner,out string? targetName) ||
                    bindings.GetValueOrDefault(targetName) is not { } target || !seen.Add(target.Owner) ||
                    !target.Owners.Contains(owner) || target.Field.Type is not ("Tx" or "Ch") || IsPassword(target.Field) ||
                    !SignatureRestrictions.CanChangeField(targetName)) continue;
                var old = Current(targetName);
                var calculated = Fire(target,"C",old.ToArray());
                if (reject) return Result(false);
                if (calculated == null || calculated.SequenceEqual(old)) continue;
                SetValues(targetName,calculated,false,calculated:true);
                if (!changes.Contains(targetName)) changes.Add(targetName);
            }

            foreach (string changed in changes)
            {
                var e = fieldChanges[changed];
                appearanceColor = null;
                var text = Fire(Binding(changed),"F",e.Values);
                if (reject) return Result(false);
                if (text == null) continue;
                if (text.Length > 1) throw new InvalidDataException("A formatted PDF value must be a single string.");
                // A value that a reset has given can belong to a field that nobody can fill.
                SetValues(changed,e.Values,false,e.Indices.Length == 0 ? null : e.Indices,
                    text.FirstOrDefault() ?? "",e.Rich,e.Calculated || done != null && !MayFill(Binding(changed).Field),appearanceColor);
            }
            keep = true;
            return Result(true);
        }
        finally { if (!keep && !preview) RestoreFields(before); }
    }
}
