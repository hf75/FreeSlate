using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    internal static void CheckNewOutput(Stream output)
    {
        ArgumentNullException.ThrowIfNull(output);
        if (!output.CanWrite || output.CanSeek && (output.Length != 0 || output.Position != 0))
            throw new ArgumentException("Expected an empty writable stream.",nameof(output));
    }

    /// <summary>Append committed AcroForm values and normal appearances
    /// to a byte-identical copy of this revision. The source might contain
    /// earlier or deleted data. Password input is never persisted.</summary>
    public void WriteFormRevision(Stream output) =>
        WriteIncrementalCopy(output,new PdfRevisionEdit { SaveFormValues = true });

    // A standalone authentication code also has a ByteRange. The token can
    // also occur in arbitrary stream data. Use it to trigger a revision walk,
    // and only clear the restriction when every prefix is verifiably unsigned.
    bool ProtectedHistory => signatures.Count > 0 || file.Catalog.Get("Perms") != null ||
        HasPossibleSignedHistory &&
        (checkedChanges ??= CheckSignatureChanges(cancellationToken:file.ValidationToken)).Status != "Unsigned";

    void CheckFormChange(FieldBinding binding,PdfFieldEdit edit)
    {
        string name = binding.Field.Name;
        var policy = SignatureRestrictions;
        if (!policy.CanChangeField(name) || policy.Transforms.Any(t => !TransformAllows(t,"Form.FillIn",name,Version == "2.0")) ||
            checkedChanges?.Status is "Forbidden" or "NotVerified")
            throw new UnauthorizedAccessException("Signature policy prohibits saving this form change.");
        if (ProtectedHistory && (edit.Calculated && !CanFill(binding.Field) || Signatures.Any(s => s.Integrity != "Match")))
            throw new UnauthorizedAccessException("Could not verify a permitted change to the signed form.");
    }

    // The widgets whose looks are made anew, without regard to the ones they have.
    IReadOnlySet<Dict>? afresh;

    /// <param name="state">What the widget is called when it is on, if it is one of a button.</param>
    void SaveLook(ObjectPlan plan,Dict acro,PdfFormField field,Dict source,Dict widget,int page,string? state,bool anew)
    {
        var graphics = new Interpreter(file,fonts,hidden,Page(page),_ => null);
        var patch = plan.Patch(source);
        var ap = anew ? new Dict() : ObjectPlan.Copy(file.Dictionary(source.Get("AP")));
        var normal = file.Dictionary(ap.Get("N"));
        if (state != null)
        {
            var current = file.Name(widget.Get("AS"),"Off");
            patch["AS"] = current;
            // Reuse named appearance streams. Supply missing states
            // locally without changing another widget's AP dictionary.
            if (normal?.Stream == null && file.Dictionary(normal?.Get(current))?.Stream != null) return;
            var choices = normal?.Stream == null ? ObjectPlan.Copy(normal) : new Dict();
            foreach (string name in new[] { "Off",state })
                if (file.Dictionary(choices.Get(name))?.Stream == null)
                    choices[name] = graphics.SaveAppearance(plan,widget,acro,field,buttonState:name);
            ap["N"] = choices;
        }
        else ap["N"] = graphics.SaveAppearance(plan,widget,acro,field,normal);
        patch["AP"] = ap;
    }

    byte[] FormSuffix() => IncrementalSuffix(new PdfRevisionEdit { SaveFormValues = true },default);

    void BuildFormChanges(ObjectPlan plan)
    {
        var acro = file.Dictionary(file.Catalog.Get("AcroForm")) ?? throw new InvalidDataException("Missing interactive form.");
        bool signed = ProtectedHistory;
        int visits = 100000;
        long remaining = 32_000_000;
        var seen = new HashSet<Dict>();
        var pagesOf = new Dictionary<Dict,int>();
        for (int p = 0; p < pages.Count; p++)
            foreach (var raw in file.Array(pages[p].Page.Get("Annots")))
                if (file.Dictionary(raw) is { } widget) pagesOf.TryAdd(widget,p+1);
        foreach (var (name,edit) in fieldChanges)
        {
            var binding = Binding(name);
            var (field,owner,widgets,states) = binding;
            if (IsPassword(field)) continue;
            CheckFormChange(binding,edit);
            if (xfaSynthetic.Contains(owner)) continue;
            if ((remaining -= edit.Values.Sum(s => s.Length+1)+(edit.Rich?.Length ?? 0)) < 0)
                throw new InvalidDataException("PDF form value update limit.");
            if (signed && edit.Values.SequenceEqual(field.Values) && edit.Indices.SequenceEqual(field.SelectedIndices) &&
                edit.Rich == null && !defaulted.Contains(name)) continue;
            var change = plan.Patch(owner);
            bool button = field.Type == "Btn";
            if (edit.Values.Length == 0)
            {
                change["V"] = null;
                if (field.Type == "Tx") change["RV"] = null;
            }
            else if (button) change["V"] = edit.Indices.Length == 0 ? "Off" : states[edit.Indices[0]];
            else if (field.Type == "Tx")
            {
                var bytes = PdfFile.TextBytes(edit.Values[0]);
                change["V"] = bytes.Length > 32767 && Version != "2.0" ?
                    plan.Add(new Dict { Stream = PdfFile.Deflated(bytes), ["Filter"] = "FlateDecode" }) : bytes;
                if ((field.Flags & (1 << 25)) != 0 || owner.Get("RV") != null)
                {
                    if ((field.Flags & (1 << 25)) == 0) change["RV"] = null;
                    else
                    {
                        var markup = PdfRichText.Store(Version, edit.Rich, edit.Values[0]);
                        if ((remaining -= markup.Length) < 0 || markup.Length > 2_000_000)
                            throw new InvalidDataException("PDF rich text update limit.");
                        var rich = PdfFile.TextBytes(markup);
                        change["RV"] = rich.Length > 32767 ?
                            plan.Add(new Dict { Stream = PdfFile.Deflated(rich), ["Filter"] = "FlateDecode" }) : rich;
                        if (Version != "2.0")
                        {
                            foreach (var target in binding.Owners)
                            {
                                if (file.Resolve(target.Get("DS")) is byte[]) continue;
                                if (signed)
                                    throw new UnauthorizedAccessException("Cannot add a default style to a signed form.");
                                object? alignment = file.FieldAttribute(target,"Q");
                                string align = (alignment ?? file.Resolve(acro.Get("Q"))) switch
                                    { 1.0 => "center", 2.0 => "right", _ => "left" };
                                plan.Patch(target)["DS"] = PdfFile.TextBytes("text-align:" + align);
                            }
                        }
                    }
                }
            }
            else
            {
                // In the PDF itself V identifies the displayed item. FDF and
                // HTML use the corresponding export value instead.
                object[] values = edit.Indices.Length > 0 ?
                    edit.Indices.Select(i => (object)PdfFile.TextBytes(field.Choices[i])).ToArray() :
                    edit.Values.Select(v => (object)PdfFile.TextBytes(v)).ToArray();
                change["V"] = values.Length == 1 ? values[0] : values;
            }
            if (field.Type == "Ch")
            {
                bool duplicate = field.ExportValues.Distinct(StringComparer.Ordinal).Count() < field.ExportValues.Count;
                change["I"] = edit.Indices.Length > 0 && (duplicate || edit.Indices.Length > 1 || owner.Get("I") != null)
                    ? edit.Indices.Cast<object>().ToArray() : duplicate && Version == "2.0" ? System.Array.Empty<object>() : null;
                if (!signed && edit.Indices.Length > 0 && (field.Flags & (1 << 17)) == 0)
                    change["TI"] = edit.Indices[0];
            }
            foreach (var other in binding.Owners.Skip(1))
            {
                var second = plan.Patch(other);
                foreach (var (key,value) in change)
                    if (key is "V" or "RV" or "I" or "TI") second[key] = value;
                if (field.Type == "Tx" && !change.ContainsKey("RV") && other.Get("RV") != null) second["RV"] = null;
            }
            for (int i = 0; i < widgets.Length; i++)
            {
                var source = widgets[i];
                if (file.Name(source.Get("Subtype")) != "Widget") continue;
                if (--visits < 0 || !seen.Add(source)) throw new InvalidDataException("Shared or excessive PDF form widgets.");
                // ISO 32000-2 Table 166. A point widget has no visible
                // appearance. Both dimensions must be zero, not just one.
                if (file.Rectangle(source.Get("Rect")) is [var x,var y,var x2,var y2] && x == x2 && y == y2)
                {
                    if (button) plan.Patch(source)["AS"] = file.Name(widgetOverrides[source].Get("AS"),"Off");
                    continue;
                }
                SaveLook(plan,acro,field,source,widgetOverrides[source],pagesOf.GetValueOrDefault(source,field.Pages.FirstOrDefault(1)),
                    button ? states[i % states.Length] : null,afresh?.Contains(source) == true);
            }
        }
        // Do not disable generation for a different field that still needs it.
        if (!signed && file.Resolve(acro.Get("NeedAppearances")) is true &&
            bindings.Values.All(b => b != null && (b.Field.Type is not ("Tx" or "Ch") ||
                fieldChanges.ContainsKey(b.Field.Name) || b.Widgets.All(w => file.Name(w.Get("Subtype")) != "Widget" ||
                    file.Dictionary(file.Dictionary(w.Get("AP"))?.Get("N"))?.Stream != null))))
        {
            var patch = FormPatch(plan,acro);
            if (acro.Number != null) patch["NeedAppearances"] = null;
            else patch.Remove("NeedAppearances");
        }
    }
}
