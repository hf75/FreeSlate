using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal PdfAnnotationRef? Hover, Pressed, Focus, Entered;
        internal bool KeyboardFocus;
    }
}

namespace FreeSlate
{
    public readonly record struct PdfAnnotationRef(int Page, int Index);

    public enum PdfAnnotationInput { Move, Press, Release, Cancel, Focus, Blur, Activate }

    public sealed record PdfAnnotationEvent(PdfAnnotationRef Target, string Trigger, PdfActionResult Action);

    /// <summary>Embedded stream indices in the current document. Description
    /// comes from the activated annotation, independent of any file metadata.</summary>
    public sealed record PdfAttachmentSelection(string Description, IReadOnlyList<int> AttachmentIndices);

    /// <summary>Results of trusted user input. A URI is a request to the host.
    /// No application launch, navigation or network request is performed here.</summary>
    public sealed record PdfAnnotationUpdate(PdfAnnotationRef? Focus, PdfAnnotationRef? Activated,
        IReadOnlyList<PdfAnnotationEvent> Events, IReadOnlyList<int> RedrawPages,
        PdfDestination? Destination, string? Uri)
    {
        public PdfAttachmentSelection? Attachment { get; init; }
        /// <summary>Zero-based source for direct Sound or Movie activation. Use
        /// MediaCandidates to check availability. No payload has been decoded.</summary>
        public int? MediaIndex { get; init; }
        internal string? EditField { get; init; }
        internal string? ChangedField { get; init; }
        internal bool ChangedDocument { get; init; }
    }

    public sealed partial class PdfDocument
    {
        /// <summary>12.5 and 12.6.3. Pass the annotation from AnnotationAt,
        /// or null outside all active areas. Activation requires a matched press
        /// and release or explicit keyboard input. ResetForm, Hide and layers
        /// affect only this session. Event actions use the local action policy.</summary>
        public PdfAnnotationUpdate DispatchAnnotationInput(PdfAnnotationInput input, PdfAnnotationRef? target = null,
            PdfPointerPosition? position = null, IPdfActionHost? host = null)
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            if (inActionCallback) throw new InvalidOperationException("Reentrant PDF input.");
            if (!Enum.IsDefined(input)) throw new ArgumentOutOfRangeException(nameof(input));
            if (activeLayerUsage != "View") throw new InvalidOperationException("PDF input requires view usage.");
            if (input is PdfAnnotationInput.Blur or PdfAnnotationInput.Cancel) target = null;
            if (input == PdfAnnotationInput.Activate) target ??= file.Focus;
            if (target is { } hit && !AnnotationAreas(hit.Page).Any(a => a.Index == hit.Index &&
                (position is not { } pos || a.Contains(pos.X,pos.Y)))) target = null;

            var redraw = new HashSet<int>();
            var events = new List<PdfAnnotationEvent>();
            PdfDestination? destination = null;
            PdfAnnotationRef? activated = null;
            PdfAttachmentSelection? attachment = null;
            int? mediaIndex = null;
            string? uri = null, editField = null, changedField = null;
            bool documentChanged = false;
            Dict Item(PdfAnnotationRef key) => UsesXfaLayout ? new Dict { ["Subtype"] = "Widget" } :
                file.Dictionary(file.Array(Page(key.Page).Page.Get("Annots"))[key.Index])!;

            void Dirty(PdfAnnotationRef? key)
            {
                if (key is { } k) redraw.Add(k.Page);
            }
            void Trigger(PdfAnnotationRef owner, string trigger)
            {
                if (UsesXfaLayout) return;
                var d = Item(owner);
                if (trigger is "Fo" or "Bl" && file.Name(d.Get("Subtype")) != "Widget") return;
                if (trigger is not ("A" or "Dest") && file.Resolve(file.Dictionary(d.Get("AA"))?.Get(trigger)) == null) return;
                var result = DispatchOwner(owner.Page,owner.Index,trigger,
                    host == null ? null : new(host,trigger,owner.Index,trigger == "A" ? uri : null,
                        trigger is "D" or "A" or "U" && input is PdfAnnotationInput.Press or PdfAnnotationInput.Release
                            ? position : null));
                events.Add(new(owner,trigger,result));
                if (result.Destination != null) destination = result.Destination;
                if (result.Applied.Any(a => a is "Hide" or "ResetForm" or "SetOCGState")) documentChanged = true;
            }
            bool Active(PdfAnnotationRef key) => !documentChanged || AnnotationAreas(key.Page).Any(a => a.Index == key.Index);
            void Hover(PdfAnnotationRef? next)
            {
                // 12.6.3. Never issue an enter while the button is held.
                // Keep the visual pressed state independent from the event pair.
                if (file.Pressed is { } drag && drag != next) next = null;
                if (file.Hover == next && (file.Entered == next || file.Pressed != null)) return;
                bool Visual(PdfAnnotationRef k)
                {
                    if (k == file.Pressed) return true;
                    var item = Item(k);
                    if (((int)file.Num(item.Get("F")) & 256) != 0 || file.Dictionary(item.Get("AP"))?.Get("R") != null)
                        return true;
                    var mk = file.Dictionary(item.Get("MK"));
                    return mk?.Get("RC") != null || mk?.Get("RI") != null;
                }
                if (file.Hover is { } last)
                {
                    file.Hover = null;
                    if (Visual(last)) Dirty(last);
                    if (file.Entered == last)
                    {
                        file.Entered = null;
                        Trigger(last,"X");
                    }
                }
                if (next is { } enter && Active(enter))
                {
                    file.Hover = next;
                    if (Visual(enter)) Dirty(next);
                    if (file.Pressed == null)
                    {
                        file.Entered = enter;
                        Trigger(enter,"E");
                    }
                }
            }
            void Focus(PdfAnnotationRef? next, bool keyboard)
            {
                if (file.KeyboardFocus != keyboard) Dirty(file.Focus);
                file.KeyboardFocus = keyboard;
                if (file.Focus == next) return;
                if (file.Focus is { } last)
                {
                    file.Focus = null;
                    Dirty(last);
                    Trigger(last,"Bl");
                }
                if (next is { } enter && Active(enter))
                {
                    file.Focus = next;
                    Dirty(next);
                    Trigger(enter,"Fo");
                }
            }
            void Activate(PdfAnnotationRef key)
            {
                if (!Active(key)) return;
                activated = key;
                Dirty(key);
                if (UsesXfaLayout)
                {
                    (editField,changedField) = ActivateXfa(key);
                    if (changedField != null) documentChanged = true;
                    return;
                }
                var d = Item(key);
                string type = file.Name(d.Get("Subtype"));
                if (type == "Widget" && AccessRights.CanFillForms)
                {
                    fieldList ??= ReadFields();
                    var owner = fieldNames.ContainsKey(d) ? d : file.FieldParent(d);
                    if (owner != null && fieldNames.TryGetValue(owner, out var name) &&
                        bindings.GetValueOrDefault(name) is { } binding && CanFill(binding.Field) &&
                        XfaEditable(name) && SignatureRestrictions.CanChangeField(name))
                    {
                        if (binding.Field.Type == "Btn")
                        {
                            int i = Array.IndexOf(binding.Widgets,d);
                            if (i >= 0 && binding.OnStates.Length > 0)
                            {
                                i %= binding.OnStates.Length;
                                var widget = widgetOverrides.GetValueOrDefault(d,d);
                                bool on = file.Resolve(widget.Get("AS")) is string state ? state != "Off" :
                                    (fieldChanges.GetValueOrDefault(name)?.Indices ?? binding.Field.SelectedIndices).Contains(i);
                                if (!on || (binding.Field.Flags & (3 << 14)) != (3 << 14))
                                {
                                    SetFieldSelection(name, on ? [] : [i]);
                                    changedField = name;
                                    foreach (int p in binding.Field.Pages) redraw.Add(p);
                                }
                            }
                        }
                        else if (binding.Field.Type is "Tx" or "Ch") editField = name;
                    }
                }
                var discussion = d.Get("IRT")!=null && PdfFile.IsMarkup(type) ? file.Threads(Page(key.Page).Page) : null;
                int root = discussion?.Root(key.Index) ?? key.Index;
                var primary = discussion?.Item(root) ?? d;
                var primaryKind = file.Name(primary.Get("Subtype"));
                // Tables 188–189. A movie's A is an activation flag or
                // parameter dictionary, never an action dictionary. A missing
                // activation uses the movie defaults. Do not select by title.
                if (AccessRights.CanCopy && (type=="Sound" ||
                    type=="Movie" && file.Resolve(d.Get("A")) is null or true or Dict { Stream:null }))
                {
                    var items=Media;
                    for (int i=0;i<items.Count;i++)
                        if (items[i].Page==key.Page && items[i].AnnotationIndex==key.Index && items[i].Type==type)
                        {
                            mediaIndex=i;
                            break;
                        }
                }
                if (type=="FileAttachment" && AccessRights.CanCopy)
                {
                    // 12.5.6.15. An FS may be shared by multiple annotations
                    // with different descriptions. Do not fetch any bytes here.
                    var entries=Inventory.FromAnnotation.TryGetValue(d,out var match)
                        ? match.Indices.ToArray() : [];
                    attachment=new(file.Text(primary.Get("Contents")),Array.AsReadOnly(entries));
                }
                if (primaryKind=="Text" || primaryKind!="Sound" && (file.Resolve(primary.Get("Popup")) != null ||
                    PdfFile.IsMarkup(primaryKind) && primaryKind!="FreeText" &&
                    (file.Resolve(primary.Get("Contents"))!=null || file.Resolve(primary.Get("RC"))!=null ||
                     file.Threads(Page(key.Page).Page).HasReplies(root))))
                {
                    bool open = file.Resolve(file.Dictionary(primary.Get("Popup"))?.Get("Open")) is true ||
                        file.Name(primary.Get("Subtype")) == "Text" && file.Resolve(primary.Get("Open")) is true;
                    var id = (key.Page,root);
                    file.NoteStates[id] = !file.NoteStates.GetValueOrDefault(id,open);
                }
                if (type == "Link" && file.Resolve(d.Get("Dest")) != null) Trigger(key,"Dest");
                else if (type is "Link" or "Screen" or "Widget" && file.Resolve(d.Get("A")) != null)
                {
                    // A overrides AA/U. Only an explicit primary activation
                    // can pass a URI to the host. Event payloads remain inert.
                    uri = ActivatedUri(key,d,input == PdfAnnotationInput.Release ? position : null);
                    Trigger(key,"A");
                    if (host != null) uri = null;
                }
                else Trigger(key,"U");
            }

            switch (input)
            {
                case PdfAnnotationInput.Move: Hover(target); break;
                case PdfAnnotationInput.Press:
                    Hover(target);
                    Focus(target,false);
                    Dirty(file.Pressed);
                    file.Pressed = null;
                    if (target is { } down && Active(down))
                    {
                        file.Pressed = down;
                        Dirty(down);
                        Trigger(down,"D");
                    }
                    break;
                case PdfAnnotationInput.Release:
                    Hover(target);
                    Dirty(file.Pressed);
                    var held = file.Pressed;
                    file.Pressed = null;
                    if (held is { } up && up == target) Activate(up);
                    Hover(target);
                    break;
                case PdfAnnotationInput.Focus: Focus(target,true); break;
                case PdfAnnotationInput.Activate:
                    Focus(target,true);
                    if (target is { } item && file.Pressed == null)
                    {
                        var owner = Item(item);
                        bool simulateClick = file.Resolve(owner.Get("A")) == null && file.Resolve(owner.Get("Dest")) == null &&
                            file.Dictionary(owner.Get("AA")) is { } aa &&
                            (file.Resolve(aa.Get("U")) != null || file.Resolve(aa.Get("D")) != null);
                        if (!simulateClick) Activate(item);
                        else
                        {
                            var previous = file.Hover;
                            Hover(item);
                            if (Active(item))
                            {
                                Trigger(item,"D");
                                Activate(item);
                            }
                            Hover(previous);
                        }
                    }
                    break;
                case PdfAnnotationInput.Blur: Focus(null,false); break;
                case PdfAnnotationInput.Cancel:
                    Dirty(file.Pressed);
                    file.Pressed = null;
                    Hover(null);
                    break;
            }
            if (documentChanged)
            {
                if (file.Hover is { } over && !Active(over)) file.Hover = file.Entered = null;
                if (file.Focus is { } focus && !Active(focus)) file.Focus = null;
                if (file.Pressed is { } pressed && !Active(pressed)) file.Pressed = null;
                redraw.UnionWith(Enumerable.Range(1,PageCount));
            }
            return new(file.Focus,activated,events,redraw.Order().ToArray(),destination,uri)
                { Attachment=attachment, MediaIndex=mediaIndex, EditField = editField, ChangedField = changedField, ChangedDocument = documentChanged };
        }
    }
}
