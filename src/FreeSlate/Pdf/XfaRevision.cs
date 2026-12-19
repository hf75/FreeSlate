using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    Dict FormPatch(ObjectPlan plan,Dict acro)
    {
        if (acro.Number != null) return plan.Patch(acro);
        var catalog = plan.Patch(file.Catalog);
        if (catalog.Get("AcroForm") is Dict copy) return copy;
        copy = ObjectPlan.Copy(acro);
        catalog["AcroForm"] = copy;
        return copy;
    }

    static byte[] PacketBytes(XNode node,int codePage)
    {
        using var buffer = new MemoryStream();
        var settings = new XmlWriterSettings
        {
            Encoding = codePage switch
            {
                1200 => new UnicodeEncoding(false,false,true),
                1201 => new UnicodeEncoding(true,false,true),
                12000 => new UTF32Encoding(false,false,true),
                12001 => new UTF32Encoding(true,false,true),
                _ => new UTF8Encoding(false,true)
            },
            OmitXmlDeclaration = node is not XDocument { Declaration:not null },
            NewLineHandling = NewLineHandling.Entitize,
            Indent = false
        };
        using (var writer = XmlWriter.Create(buffer,settings)) node.WriteTo(writer);
        if (buffer.Length > 16_777_216) throw new InvalidDataException("XFA output size limit.");
        return buffer.ToArray();
    }

    Dictionary<XObject,XObject> ApplyXfaChanges(XElement data,XElement copy)
    {
        var map = new Dictionary<XObject,XObject>();
        foreach (var (a,b) in data.DescendantsAndSelf().Zip(copy.DescendantsAndSelf()))
        {
            map.Add(a,b);
            foreach (var attr in a.Attributes())
                if (b.Attribute(attr.Name) is { } cloned) map.Add(attr,cloned);
        }

        var writes = new Dictionary<XObject,string>();
        long budget = 16_777_216;
        foreach (var (field,value) in xfaCurrent)
        {
            if (!field.Writable || (budget -= value.Length+1) < 0)
                throw new InvalidDataException("Invalid XFA field data.");
            if (field.Target is { } same && writes.TryGetValue(same,out string? existing))
            {
                if (value != existing) throw new InvalidDataException("Conflicting XFA updates.");
                continue;
            }
            if (field.Target is not { } target) throw new InvalidDataException("Incomplete XFA binding.");
            var destination = xfaMerge!.Pending.Write(map,target);
            writes.Add(target,value);
            if (destination is XAttribute attribute) attribute.Value = value;
            else if (destination is XElement element)
            {
                if (field.Multi)
                {
                    var key = element.Elements().FirstOrDefault()?.Name ?? XName.Get("value");
                    if (element.Elements().Any(n => n.Name != key || n.HasElements || n.HasAttributes))
                        throw new InvalidDataException("Ambiguous XFA multiselect data.");
                    element.ReplaceNodes(value.Length == 0 ? [] : value.Split('\n').Select(s => new XElement(key,s)).ToArray());
                    if (!element.HasElements) element.SetAttributeValue(XName.Get("dataNode","http://www.xfa.org/schema/xfa-data/1.0/"),"dataGroup");
                }
                else
                {
                    if (element.HasElements) throw new NotSupportedException("Structured XFA data requires a structured value.");
                    element.Value = value;
                    element.Attribute(XName.Get("nil","http://www.w3.org/2001/XMLSchema-instance"))?.Remove();
                }
            }
        }
        return map;
    }

    void BuildXfaChanges(ObjectPlan plan)
    {
        if (xfaMerge == null || xfaMerge.Data is not { } data || xfaCurrent.Count == 0 ||
            fieldChanges.Keys.Any(k => !IsPassword(Binding(k).Field) && !xfaByName.ContainsKey(k)))
            throw new NotSupportedException("A linked XFA form needs a complete, editable dataset.");
        if (ProtectedHistory || data.Document?.Descendants().Any(IsSignature) == true ||
            XfaPackets.Any(p => p.Name is "signature" or "signatures" or "ds:Signature"))
            throw new UnauthorizedAccessException("Cannot verify signed XML data changes.");
        RequireXdp(default);
        if (xfaDataCount > 1 || data.Parent is not { } datasets)
            throw new NotSupportedException("Ambiguous XFA dataset.");
        var acro = file.Dictionary(file.Catalog.Get("AcroForm"))!;
        var patch = FormPatch(plan,acro);
        var packets = file.Resolve(acro.Get("XFA")) as object?[];
        var selected = XfaPackets.Where(p => p.Name == "datasets" ||
            p.Name.EndsWith(":datasets",StringComparison.Ordinal)).ToArray();
        if (packets != null && selected.Length > 1) throw new InvalidDataException("Duplicate XFA datasets packets.");

        // Preserve the outer document, processing instructions and unmodified
        // packets. A split stream has its own namespaces after reserialisation.
        XNode result;
        XElement newPacket;
        if (packets == null)
        {
            var original = xfaDocument ?? throw new InvalidDataException("Missing XFA document.");
            var doc = new XDocument(original);
            result = doc;
            var root = doc.Root!;
            if (root.Name.LocalName == "datasets") newPacket = root;
            else if (root.Name.LocalName == "xdp")
            {
                var old = root.Elements().SingleOrDefault(e => e.Name.LocalName == "datasets");
                if (old == null)
                {
                    newPacket = new(datasets);
                    root.Add(newPacket);
                }
                else newPacket = old;
            }
            else throw new InvalidDataException("Expected an XDP wrapper.");
        }
        else
        {
            newPacket = new(datasets);
            foreach (var a in datasets.Ancestors().SelectMany(n => n.Attributes().Where(a => a.IsNamespaceDeclaration)))
                if (newPacket.Attribute(a.Name) == null && (a.Name.LocalName != "xmlns" || newPacket.Name.NamespaceName == a.Value))
                    newPacket.SetAttributeValue(a.Name,a.Value);
            result = newPacket;
        }
        var copy = newPacket.Elements().SingleOrDefault(e => e.Name.LocalName == "data");
        if (copy == null) { copy = new(data); newPacket.Add(copy); }
        ApplyXfaChanges(data,copy);
        byte[] firstBytes = packetData[0];
        var encoding = XfaCheck.PacketEncoding(firstBytes);
        if (packets != null && xfaDocument?.Declaration?.Encoding is { Length: >0 } declared &&
            declared.ToLowerInvariant() is not ("utf-8" or "utf-16" or "utf-16be" or "utf-16le" or
                "utf-32" or "utf-32le" or "utf-32be"))
            throw new NotSupportedException("Unsupported split XDP packet encoding.");
        var bytes = PacketBytes(result,encoding.CodePage);
        var preamble = encoding.GetPreamble();
        if (packets == null && preamble.Length > 0 && firstBytes.AsSpan().StartsWith(preamble))
            bytes = [..preamble,..bytes];
        var packet = plan.Add(new Dict { ["Filter"] = "FlateDecode", Stream = PdfFile.Deflated(bytes) });
        if (packets == null) patch["XFA"] = packet;
        else
        {
            var items = packets.ToList();
            if (selected.Length == 1) items[selected[0].Index*2+1] = packet;
            else
            {
                int index = XfaPackets[^1].Name is "/xdp:xdp" or "postamble" ? items.Count-2 : items.Count;
                items.InsertRange(index,[PdfFile.TextBytes("datasets"),packet]);
            }
            patch["XFA"] = items.ToArray();
        }
        WriteXfaFields(plan,acro,patch);
        static bool IsSignature(XElement e) => e.Name.LocalName == "Signature" &&
            e.Name.NamespaceName.Contains("xmldsig",StringComparison.OrdinalIgnoreCase);
    }

    // Missing PDF counterparts are common on dynamic templates. Construct
    // actual indirect field dictionaries with the SOM parent chain, without
    // adding static widgets over the viewer placeholder page.
    static object[] XfaChoicePairs(string[] labels,string[] exports) =>
        exports.Select((s,i) => s == labels[i] ? (object)PdfFile.TextBytes(s) :
            new object[] { PdfFile.TextBytes(s),PdfFile.TextBytes(labels[i]) }).ToArray();

    void WriteXfaFields(ObjectPlan plan,Dict acro,Dict form)
    {
        if (xfaMerge == null) return;
        var roots = file.Array(acro.Get("Fields")).ToList();
        var nodes = new Dictionary<string,(Reference Id,Dict Patch,List<object?> Kids)>(StringComparer.Ordinal);
        var existing = new Dictionary<string,Dict?>(StringComparer.Ordinal);
        foreach (var (node,path) in fieldNames)
        {
            string key = XfaSom.Normalize(path);
            if (!existing.TryAdd(key,node)) existing[key] = null;
        }
        bool added = false;
        int visits = 500000;
        long remaining = 32_000_000;
        foreach (var instance in xfaMerge.Fields)
        {
            xfaFields.TryGetValue(instance,out var binding);
            if (binding != null && !xfaSynthetic.Contains(binding.Owner))
            {
                if (instance.Choices is { } opts &&
                    (!binding.Field.Choices.SequenceEqual(opts.Labels) || !binding.Field.ExportValues.SequenceEqual(opts.Exports)))
                {
                    if (!AccessRights.CanEditForms || !SignatureRestrictions.CanChangeField(binding.Field.Name))
                        throw new UnauthorizedAccessException("Changing XFA options requires form editing permission.");
                    var change = plan.Patch(binding.Owner);
                    change["Opt"] = XfaChoicePairs(opts.Labels,opts.Exports);
                    var current = fieldChanges.GetValueOrDefault(binding.Field.Name)?.Values ?? binding.Field.Values.ToArray();
                    var positions = new ChoiceItems(opts.Labels,opts.Exports).Match(current,[],true);
                    var display = positions.Length == current.Length ? positions.Select(i => opts.Labels[i]).ToArray() : current;
                    change["V"] = display.Length switch
                    {
                        0 => null,1 => PdfFile.TextBytes(display[0]),_ => display.Select(t => (object)PdfFile.TextBytes(t)).ToArray()
                    };
                    if (positions.Length > 0) change["I"] = positions.Cast<object>().ToArray();
                    else change.Remove("I");
                }
                continue;
            }
            if (xfaFields.ContainsKey(instance) && binding == null || instance.Unresolved)
                throw new InvalidDataException("Ambiguous XFA field mapping.");
            if (!AccessRights.CanEditForms) throw new UnauthorizedAccessException("Adding XFA field definitions requires form editing permission.");
            var field = binding?.Field;
            if (--visits < 0 || !XfaSom.Steps(instance.Path,out var steps) || steps.Count == 0)
                throw new InvalidDataException("Invalid XFA field path.");
            var folder = roots;
            Reference? parent = null;
            Dict? target = null;
            string path = "";
            for (int i = 0; i < steps.Count; i++)
            {
                var item = steps[i];
                // A period in a partial field name would be interpreted as
                // another level of the PDF tree, even when escaped in SOM.
                if (item.Name.Contains('.') || --visits < 0) throw new InvalidDataException("Unrepresentable XFA field path.");
                string part = item.Name+"["+item.Index.GetValueOrDefault().ToString(CultureInfo.InvariantCulture)+"]";
                path = (i == 0 ? "" : path+".")+part;
                if (!nodes.TryGetValue(path,out var node))
                {
                    if (existing.TryGetValue(XfaSom.Normalize(path),out var current))
                    {
                        if (current == null || i+1 == steps.Count || current.Get("Kids") == null ||
                            bindings.ContainsKey(fieldNames[current]))
                            throw new InvalidDataException("Conflicting XFA field hierarchy.");
                        node = (file.ReferenceTo(current),plan.Patch(current),file.Array(current.Get("Kids")).ToList());
                    }
                    else
                    {
                        var dictionary = new Dict { ["T"] = PdfFile.TextBytes(part) };
                        if (parent != null) dictionary["Parent"] = parent.Value;
                        node = (plan.Add(dictionary),dictionary,[]);
                        folder.Add(node.Id);
                    }
                    nodes.Add(path,node);
                }
                else if (i+1 == steps.Count || node.Patch.Get("FT") != null)
                    throw new InvalidDataException("Duplicate XFA field hierarchy.");
                folder = node.Kids;
                parent = node.Id;
                target = node.Patch;
            }
            added = true;
            var d = target!;
            string kind = field?.Type ?? instance.Kind switch
            {
                "exclGroup" or "checkButton" or "button" => "Btn", "choiceList" => "Ch", "signature" => "Sig", _ => "Tx"
            };
            int flags = field?.Flags ?? (instance.Kind switch
            {
                "passwordEdit" => 8193, "button" => 65537, "exclGroup" => 32769, _ => 1
            });
            d["FT"] = kind;
            if (flags != 0) d["Ff"] = flags;
            if (field?.MaxLength is int limit) d["MaxLen"] = limit;
            if (instance.Private || instance.Kind is "button" or "signature" or "imageEdit") continue;
            var values = XfaStored(instance);
            int[] selected = [];
            if (field != null && fieldChanges.TryGetValue(field.Name,out var updated))
            {
                values = updated.Values;
                selected = updated.Indices;
            }
            else if (field != null) selected = field.SelectedIndices.ToArray();
            if ((remaining -= values.Sum(x => (long)x.Length+1)) < 0) throw new InvalidDataException("XFA shadow data limit.");
            if (kind == "Btn")
            {
                var choices = field?.ExportValues.ToArray() ?? XfaOptions(instance).Exports;
                if (instance.Kind == "checkButton") choices = [choices.FirstOrDefault() ?? "1"];
                if (choices.Length != 0) d["Opt"] = choices.Select(s => (object)PdfFile.TextBytes(s)).ToArray();
                var current = values.FirstOrDefault() ?? "Off";
                int pos = selected.Length > 0 ? selected[0] : Array.IndexOf(choices,current);
                d["V"] = pos < 0 ? "Off" : XfaState(choices,pos);
                continue;
            }
            if (kind == "Ch")
            {
                var (labels,exports) = XfaOptions(instance);
                if (exports.Length != 0)
                    d["Opt"] = XfaChoicePairs(labels,exports);
                if (selected.Length == 0)
                    selected = new ChoiceItems(labels,exports).Match(values,[],true);
                if (selected.Length > 0) values = selected.Select(i => labels[i]).ToArray();
                if (selected.Length > 1 || exports.Distinct(StringComparer.Ordinal).Count() < exports.Length)
                    d["I"] = selected.Cast<object>().ToArray();
            }
            if (values.Length > 1) d["V"] = values.Select(v => (object)PdfFile.TextBytes(v)).ToArray();
            else if (values.Length == 1)
            {
                var raw = PdfFile.TextBytes(values[0]);
                d["V"] = raw.Length > 32767 && kind == "Tx" && Version != "2.0"
                    ? plan.Add(new Dict { Stream = PdfFile.Deflated(raw), ["Filter"] = "FlateDecode" }) : raw;
            }
        }
        if (!added) return;
        form["Fields"] = roots.ToArray();
        foreach (var node in nodes.Values)
            if (node.Kids.Count != 0) node.Patch["Kids"] = node.Kids.ToArray();
        var dr = ObjectPlan.Copy(file.Dictionary(acro.Get("DR")));
        var fonts = ObjectPlan.Copy(file.Dictionary(dr.Get("Font")));
        if (fonts.Count > 0 && file.Resolve(acro.Get("DA")) is byte[]) return;
        // Variable text fields need a DA and a matching entry in DR, even
        // when they have no annotation on the fixed PDF page.
        string resource = "FSXfa";
        while (fonts.ContainsKey(resource)) resource += "X";
        var encoding = PdfFontTables.Encoding("WinAnsiEncoding");
        var descriptor = new Dict
        {
            ["Type"]="FontDescriptor",["FontName"]="Helvetica",["Flags"]=32,
            ["FontBBox"]=new object[] {-166,-225,1000,931},["ItalicAngle"]=0,
            ["Ascent"]=718, ["Descent"]=-207,["CapHeight"]=718, ["StemV"]=88
        };
        fonts[resource] = plan.Add(new Dict
        {
            ["Type"]="Font",["Subtype"]="Type1",["BaseFont"]="Helvetica",["Encoding"]="WinAnsiEncoding",
            ["FirstChar"]=32,["LastChar"]=255,["FontDescriptor"]=plan.Add(descriptor),
            ["Widths"]=plan.Add(Enumerable.Range(32,224).Select(i =>
                (object)Math.Max(0,PdfFontTables.StandardWidth("Helvetica",encoding[i]))).ToArray())
        });
        dr["Font"] = fonts;
        form["DR"] = dr;
        form["DA"] = Encoding.ASCII.GetBytes("/"+resource+" 10 Tf 0 g");
    }

    static string XfaState(string[] choices,int i)
    {
        string value = choices[i];
        return value is not ("" or "Off") && value.Length <= 120 && value.All(c => c is >= ' ' and <= '~')
            ? value : "Choice"+i.ToString(CultureInfo.InvariantCulture);
    }
}
