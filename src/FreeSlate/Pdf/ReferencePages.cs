using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One reference XObject in the current revision. Supply an already
/// open target that the caller selected, or omit it to use the embedded file
/// in this reference. No file name, URI or action in a PDF is executed.</summary>
public sealed record PdfReferenceUpdate(int ObjectNumber, PdfDocument? Target = null);

public sealed partial class PdfDocument
{
    /// <summary>Read a page with the selected reference XObjects substituted
    /// just for this call. Unavailable targets retain their local proxies.
    /// The caller retains ownership of every explicitly supplied document.
    /// Editable field values in a target must have been saved to be imported.</summary>
    public PdfPageResult ReadPageWithReferences(int number, IReadOnlyList<PdfReferenceUpdate> references,
        string usage = "View", CancellationToken cancellationToken = default)
    {
        CheckExtraction();
        Page(number);
        ArgumentNullException.ThrowIfNull(references);
        cancellationToken.ThrowIfCancellationRequested();
        var view = new ReferenceView();
        new ReferenceCapture(this,new ObjectPlan(1),Version,cancellationToken).Apply(references,view);
        return DisplayPageForUsage(number,usage,references:view);
    }

    // 8.10.4. Keep target page coordinates, even outside the target's
    // CropBox. The proxy supplies the outer clipping, matrix and optional group.
    sealed partial class ReferenceCapture(PdfDocument host, ObjectPlan plan, string version, CancellationToken token)
    {
        readonly PdfFile file = host.file;
        readonly Dictionary<bool,Reference> layerStates = [];
        long remaining = PdfFile.Limit;
        int work = 1_000_000;

        void Charge(int bytes = 0)
        {
            token.ThrowIfCancellationRequested();
            if (--work < 0 || (remaining -= bytes) < 0)
                throw new InvalidDataException("PDF reference import limit.");
        }

        internal void Apply(IReadOnlyList<PdfReferenceUpdate> updates,ReferenceView? view)
        {
            if (updates.Count > 256) throw new ArgumentOutOfRangeException(nameof(updates));
            if (view == null && string.CompareOrdinal(version,"1.4") < 0)
                throw new NotSupportedException("Reference XObjects require PDF 1.4 or later.");
            HashSet<int> seen = [];
            foreach (var update in updates)
            {
                Charge();
                if (update == null || !seen.Add(update.ObjectNumber) || seen.Count > 256)
                    throw new ArgumentException("Expected distinct PDF reference XObjects.",nameof(updates));
                if (file.ActiveObject(update.ObjectNumber) is not Dict { Stream:not null } proxy ||
                    file.Name(proxy.Get("Subtype")) != "Form" || file.PostScriptObject(proxy) ||
                    file.Dictionary(proxy.Get("Ref")) is not { Stream:null } link)
                    throw new InvalidDataException("Expected a PDF reference XObject.");
                if (ReferenceEquals(host,update.Target))
                    throw new ArgumentException("A reference requires a different target document.",nameof(updates));
                try
                {
                    if (file.Resolve(link.Get("F")) is not (byte[] or Dict { Stream:null }))
                        throw new InvalidDataException("Invalid reference file specification.");
                    using var embedded = update.Target == null ? OpenTarget(link) : null;
                    var source = update.Target ?? embedded!;
                    source.CheckExtraction();
                    if (view == null && !source.VersionCompatibility.Supported)
                        throw new NotSupportedException("Cannot import a page with an unsupported PDF version.");
                    if (view == null && string.CompareOrdinal(version,source.Version) < 0)
                        throw new NotSupportedException("Upgrade the output declaration to the target version first.");
                    var id = CheckId(source.file,link);
                    var page = SelectPage(source,link);
                    if (page.Xfa != null)
                        throw new NotSupportedException("A reference needs a stored PDF page.");
                    if (file.Rectangle(proxy.Get("BBox")) is not [var x, var y, var r, var t])
                        throw new InvalidDataException("A reference proxy requires a bounding box.");
                    var snapshot = Build(source,page,[x,y,r,t],view,file.Resolve(proxy.Get("Group")) != null);
                    if (view != null)
                    {
                        var replacement = ObjectPlan.Copy(proxy,"Filter","DecodeParms","F","FFilter","FDecodeParms","DL","Length");
                        replacement.Stream = snapshot.Stream;
                        replacement["Resources"] = snapshot.Get("Resources");
                        view.Forms.Add(proxy,replacement);
                    }
                    else Replace(proxy,link,id,snapshot);
                }
                catch (Exception ex) when (view != null && (PdfDiagnostics.CanReport(ex) || ex is PdfPasswordException))
                {
                    file.Warnings.Add($"Reference XObject {update.ObjectNumber} unavailable. Using its local proxy.");
                }
            }
            if (view != null) view.Bind(plan,token);
            else if (layerStates.Count > 0) RegisterLayers();
        }

        PdfDocument OpenTarget(Dict link)
        {
            host.CheckExtraction();
            var stream = file.EmbeddedExternal(link);
            if (stream == null || file.Resolve(stream.Get("F")) != null || stream.OpenEmbedded != null)
                throw new InvalidDataException("Select a target document or supply a readable embedded reference.");
            file.CheckAssetGrant(stream);
            var data = file.Decode(stream);
            Charge(data.Length);
            using var input = new MemoryStream(data,false);
            return Open(input, null, file.ReadingPolicy);
        }

        object?[]? CheckId(PdfFile source,Dict link)
        {
            if (file.Resolve(link.Get("ID")) is not { } expected) return null;
            if (expected is not object?[] pair || pair is not [var first, var second] || file.Resolve(first) is not byte[] original ||
                file.Resolve(second) is not byte[] revision || source.ReferenceIdentifiers is not [var a, var b] ||
                source.Resolve(a) is not byte[] permanent || source.Resolve(b) is not byte[] current ||
                !original.AsSpan().SequenceEqual(permanent))
                throw new InvalidDataException("The selected document does not match the reference identifier.");
            if (!revision.AsSpan().SequenceEqual(current))
                file.Warnings.Add("The selected reference target has changed since the link was created.");
            return [permanent,current];
        }

        PdfPage SelectPage(PdfDocument source,Dict link)
        {
            var index = file.Resolve(link.Get("Page"));
            if (file.IntegerValue(index) && (double)index! < source.PageCount)
                return source.Page((int)(double)index!+1);
            if (index is byte[] text)
            {
                string label = file.Text(text);
                int number = 0;
                for (int i=1;i<=source.PageCount;i++)
                {
                    Charge();
                    if (!source.ReadPageLabel(i).Matches(label)) continue;
                    if (number != 0) throw new InvalidDataException("Ambiguous PDF reference page label.");
                    number = i;
                }
                if (number != 0) return source.Page(number);
            }
            throw new InvalidDataException("Reference page index or label is unavailable.");
        }

        void Replace(Dict proxy,Dict link,object?[]? id,Dict snapshot)
        {
            var patch = plan.Patch(proxy);
            if (patch.Stream != null) throw new InvalidDataException("Conflicting reference updates.");
            patch.Stream = snapshot.Stream;
            patch["Resources"] = snapshot.Get("Resources");
            patch["LastModified"] = InfoStamp(DateTime.UtcNow);
            foreach (var key in new[]{"Filter","DecodeParms","F","FFilter","FDecodeParms","DL"})
                patch[key] = null;
            if (proxy.ExplicitCryptFilter is { } crypt)
            {
                patch["Filter"] = "Crypt";
                patch["DecodeParms"] = new Dict { ["Name"]=crypt };
            }
            if (id != null)
            {
                var revised = ObjectPlan.Copy(link);
                revised["ID"] = id;
                patch["Ref"] = revised;
            }
        }

        Dict Build(PdfDocument source,PdfPage page,object?[] box,ReferenceView? view,bool proxyGroup)
        {
            var input = source.file;
            var hidden = source.InitialLayers();
            if (source.Version == "2.0" && source.layerConfigs.Count != 0)
                source.ApplyUsage(source.layerConfigs[0],"Print",hidden);
            var reader = new Interpreter(input,[],hidden,page,_=>null);
            Reference CaptureLayer(Dict layer)
            {
                bool on = reader.Visible(layer);
                if (layerStates.TryGetValue(on,out var found)) return found;
                var group = new Dict { ["Type"]="OCG", ["Name"]=PdfFile.TextBytes(
                    on ? "Referenced page (visible)" : "Referenced page (hidden)") };
                view?.Layers.Add(group,on);
                return layerStates[on] = plan.Add(group);
            }
            if (input.Resolve(page.Page.Get("Contents")) is { } contents)
                foreach (var raw in contents as object?[] ?? [contents])
                {
                    Charge();
                    if (input.Dictionary(raw) is not { Stream:not null } program ||
                        input.Resolve(program.Get("F")) != null || program.OpenEmbedded != null)
                        throw new InvalidDataException("A reference requires self-contained page contents.");
                    input.CheckAssetGrant(program);
                }
            var data = reader.PageProgram().Program ?? [];
            Charge(data.Length);
            int start = plan.Added.Count;
            var resources = plan.Add(null);
            var transfer = new ObjectTransfer(input,plan,CaptureLayer,token) { PageFallback=resources };
            var pageResources = transfer.Resources(page.Resources) as Dict
                ?? throw new InvalidDataException("Invalid reference page resources.");
            plan.Added[resources.Id-plan.First] = pageResources;
            var body = new Dict { ["Type"]="XObject", ["Subtype"]="Form", ["BBox"]=box,
                ["Resources"]=resources, Stream=data };
            var names = new Dict { ["Body"]=plan.Add(body) };
            var states = new Dict();
            var scope = new Dict { ["XObject"]=names };
            var content = new StringBuilder("q /Body Do Q\n");
            int count = 0;
            Dictionary<Dict,Reference> appearances = [];
            foreach (var raw in input.Array(page.Page.Get("Annots")))
            {
                Charge();
                if (input.Dictionary(raw) is not { } annotation ||
                    view != null && input.IgnoredLegacyAnnotation(annotation) != null ||
                    reader.PrintedAppearance(annotation) is not { } placement) continue;
                if (++count > 65_536) throw new InvalidDataException("PDF reference appearance limit.");
                var (appearance,map) = placement;
                if (!appearances.TryGetValue(appearance,out var id))
                {
                    var copy = (Dict)transfer.Copy(appearance)!;
                    copy["Type"] = "XObject";
                    copy["Subtype"] = "Form";
                    if (input.Resolve(appearance.Get("Group")) == null)
                        copy["Group"] = new Dict { ["S"]="Transparency" };
                    id = plan.Add(copy);
                    appearances.Add(appearance,id);
                }
                string name = "AP"+count.ToString(System.Globalization.CultureInfo.InvariantCulture);
                names[name] = id;
                content.Append("q ");
                if (input.Resolve(annotation.Get("BM")) is { } blend)
                {
                    states[name] = new Dict { ["BM"]=transfer.Copy(blend) };
                    content.Append('/').Append(name).Append(" gs ");
                }
                foreach (var n in new[]{map.A,map.B,map.C,map.D,map.E,map.F})
                    content.Append(PdfFile.NumberText(n)).Append(' ');
                content.Append("cm /").Append(name).Append(" Do Q\n");
                if (content.Length > 16*1024*1024) throw new InvalidDataException("PDF reference program limit.");
            }
            if (states.Count != 0) scope["ExtGState"] = states;
            var bytesOfPage = Encoding.ASCII.GetBytes(content.ToString());

            // 11.4.7 and 11.6.6. A placed page has no paper backdrop. Its
            // group includes the printable appearances. The proxy's group,
            // when provided, still encloses the imported page under 8.10.4.
            object? rawGroup = input.Resolve(page.Page.Get("Group"));
            if (rawGroup != null || !proxyGroup)
            {
                var attrs = new Dict { ["S"]="Transparency" };
                if (rawGroup != null)
                {
                    if (rawGroup is not Dict { Stream:null } group || input.Name(group.Get("S")) != "Transparency" ||
                        input.Resolve(group.Get("I")) is not (null or bool) ||
                        input.Resolve(group.Get("K")) is not (null or bool))
                        throw new InvalidDataException("Invalid reference page transparency group.");
                    bool isolated = input.Resolve(group.Get("I")) is true;
                    attrs["I"] = isolated;
                    attrs["K"] = input.Resolve(group.Get("K")) is true;
                    // CS may be present on a non-isolated page for direct
                    // display. On placement such a group inherits its space.
                    if (isolated && input.Resolve(group.Get("CS")) != null)
                    {
                        attrs["CS"] = transfer.Copy(group.Get("CS"));
                        if (pageResources.Get("ColorSpace") is { } colors) scope["ColorSpace"] = colors;
                    }
                }
                var embedded = new Dict { ["Type"]="XObject", ["Subtype"]="Form", ["BBox"]=box,
                    ["Resources"]=scope, ["Group"]=attrs, Stream=bytesOfPage };
                scope = new Dict { ["XObject"]=new Dict { ["PageContent"]=plan.Add(embedded) } };
                bytesOfPage = "q /PageContent Do Q\n"u8.ToArray();
            }
            for (int i=start;i<plan.Added.Count;i++)
                if (plan.Added[i] is Dict { Stream:{ } bytes } entry && entry != body) Charge(bytes.Length);
            Charge(bytesOfPage.Length);
            return new Dict { ["Resources"]=scope, Stream=bytesOfPage };
        }

        // A saved proxy has stable print visibility. Register its capture
        // groups in every host configuration, including a configuration
        // that was changed by another edit in this very revision.
        void RegisterLayers()
        {
            if (string.CompareOrdinal(version,"1.5") < 0)
                throw new NotSupportedException("A layered reference requires PDF 1.5.");
            object? Resolve(object? entry) =>
                entry is Reference r && r.Id >= plan.First ? plan.Added[r.Id-plan.First] : file.Resolve(entry);
            var catalog = plan.Patch(file.Catalog);
            var existing = Resolve(catalog.Get("OCProperties") ?? file.Catalog.Get("OCProperties"));
            if (existing is not (null or Dict { Stream:null })) throw new InvalidDataException("Invalid layer catalog.");
            var settings = existing as Dict ?? new();
            Dict patch;
            if (settings.Number != null) patch = plan.Patch(settings);
            else catalog["OCProperties"] = patch = ObjectPlan.Copy(settings);
            object? Current(string key) => Resolve(patch.Get(key) ?? settings.Get(key));
            object?[] groups = Current("OCGs") as object?[] ?? [];
            patch["OCGs"] = groups.Concat(layerStates.Values.Cast<object?>()).ToArray();
            Reference Configure(object? entry)
            {
                Charge();
                if (entry is not (null or Dict { Stream:null }))
                    throw new InvalidDataException("Invalid reference layer configuration.");
                var copy = ObjectPlan.Copy(entry as Dict);
                string basis = file.Name(copy.Get("BaseState"),"ON");
                foreach (var (on,id) in layerStates)
                {
                    if (basis != (on ? "ON" : "OFF"))
                    {
                        string key = on ? "ON" : "OFF";
                        copy[key] = file.Array(copy.Get(key)).Append((object)id).ToArray();
                    }
                }
                if (string.CompareOrdinal(version,"1.6") >= 0)
                    copy["Locked"] = file.Array(copy.Get("Locked")).Concat(layerStates.Values.Cast<object?>()).ToArray();
                return plan.Add(copy);
            }
            patch["D"] = Configure(Current("D"));
            if (Current("Configs") is object?[] entries)
                patch["Configs"] = entries.Select(x=>(object)Configure(Resolve(x))).ToArray();
        }
    }
}
