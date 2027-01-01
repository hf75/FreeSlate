using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal const string ArchiveSchema = "http://www.aiim.org/pdfa/ns/id/";
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        // Adobe XMP Specification, September 2005, 4. The properties that everybody knows, and how their values are kept.
        static readonly Dictionary<(string Schema,string Name),string> Familiar = new[]
        {
            (DublinCore,"contributor:Bag coverage creator:Seq date:Seq description:Alt format identifier language:Bag publisher:Bag relation:Bag rights:Alt source subject:Bag title:Alt type:Bag"),
            (XmpBasic,"BaseURL CreateDate CreatorTool Identifier:Bag Label MetadataDate ModifyDate Nickname Rating"), (XmpPdf,"Keywords PDFVersion Producer"),
            ("http://ns.adobe.com/xap/1.0/rights/","Certificate Marked Owner:Bag UsageTerms:Alt WebStatement"), ("http://ns.adobe.com/xap/1.0/mm/","DocumentID InstanceID ManageTo ManageUI Manager RenditionClass RenditionParams VersionID")
        }.SelectMany(s => s.Item2.Split(' ').Select(p => p.Split(':')).Select(p => ((s.Item1,p[0]),p.Length > 1 ? p[1] : ""))).ToDictionary(p => p.Item1,p => p.Item2);

        static readonly Dictionary<string,string> Prefixes = new()
        {
            [DublinCore] = "dc",[XmpBasic] = "xmp",[XmpPdf] = "pdf",["http://ns.adobe.com/xap/1.0/rights/"] = "xmpRights",["http://ns.adobe.com/xap/1.0/mm/"] = "xmpMM"
        };

        /// <summary>6.6 of ISO 19005-2. The properties of the document, with a description of those that not everybody knows, and what the file is.</summary>
        internal void BuildArchiveMetadata(ObjectPlan plan,int part,PdfArchiveLevel level,ArchiveNotes notes,CancellationToken token)
        {
            XNamespace rdf = "http://www.w3.org/1999/02/22-rdf-syntax-ns#", meta = "adobe:ns:meta/";
            var properties = new List<PdfMetadataProperty>();
            var prefixes = new Dictionary<string,string>(Prefixes);
            try
            {
                properties.AddRange(MetadataProperties);
                if (DocumentPacket is { Length:>0 } packet)
                {
                    var known = LoadPacket(packet,token);
                    foreach (var declaration in known.Descendants().Attributes().Where(a => a.IsNamespaceDeclaration && a.Name.LocalName != "xmlns"))
                        if (!prefixes.ContainsKey(declaration.Value) && !prefixes.ContainsValue(declaration.Name.LocalName)) prefixes[declaration.Value] = declaration.Name.LocalName;
                    if (known.Descendants().Any(e => e.Parent?.Parent?.Name == rdf+"RDF" && e.Elements().Any(c => c.Name.Namespace != rdf) | e.Attribute(rdf+"parseType")?.Value == "Resource" | e.Descendants(rdf+"li").Any(l => l.HasElements || l.Attributes().Any(a => a.Name.Namespace != XNamespace.Xml && !a.IsNamespaceDeclaration)) && !e.Name.NamespaceName.StartsWith("http://www.aiim.org/",StringComparison.Ordinal)))
                        notes.Changed(PdfArchiveTopic.Metadata,null,"Properties that are made of several parts, for instance the history of the document, are left out.");
                }
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or XmlException) { notes.Changed(PdfArchiveTopic.Metadata,null,"Metadata that could not be read is left out."); }

            // What the older kind of properties says, which the document can have alone.
            var effective = new List<(string Schema,string Name,XElement Value)>();
            foreach (var (key,schema,name) in Correspondence)
            {
                if (key == "Trapped" || InfoOrXmp(key) is not { Length:>0 } value) continue;
                if (key is "CreationDate" or "ModDate" && Instant(value) is not { } moment) continue;
                else if (key is "CreationDate" or "ModDate") value = Instant(value)!;
                if (properties.Any(p => p.Namespace == schema && p.Name == name) && MetadataChoices.First(c => c.Name == key).Selected == "Xmp" && !(key is "CreationDate" or "ModDate")) continue;
                properties.RemoveAll(p => p.Namespace == schema && p.Name == name);
                properties.Add(new(schema,name,value,Familiar[(schema,name)] == "Alt" ? "x-default" : null));
            }
            properties.RemoveAll(p => p.Namespace == DublinCore && p.Name == "format");
            properties.Add(new(DublinCore,"format","application/pdf"));
            bool accessible = XmpValue("http://www.aiim.org/pdfua/ns/id/","part") == "1" && IsTagged;

            var all = new XElement(rdf+"RDF",new XAttribute(XNamespace.Xmlns+"rdf",rdf));
            var described = new List<(string Schema,string Prefix,List<(string Name,string Type)> Properties)>();
            int number = 1;
            foreach (var schema in properties.Where(p => p.Value.Length != 0 && !p.Namespace.StartsWith("http://www.aiim.org/",StringComparison.Ordinal)).GroupBy(p => p.Namespace))
            {
                token.ThrowIfCancellationRequested();
                if (!prefixes.TryGetValue(schema.Key,out var prefix)) prefixes[schema.Key] = prefix = "ns"+number++.ToString(CultureInfo.InvariantCulture);
                XNamespace space = schema.Key;
                var description = new XElement(rdf+"Description",new XAttribute(rdf+"about",""),new XAttribute(XNamespace.Xmlns+prefix,space));
                var own = new List<(string,string)>();
                foreach (var property in schema.GroupBy(p => p.Name))
                {
                    bool familiar = Familiar.TryGetValue((schema.Key,property.Key),out var container);
                    container ??= property.First() is { Language:not null } ? "Alt" : property.First().Container is { } kept and ("Seq" or "Bag" or "Alt") ? kept : property.Count() > 1 ? "Bag" : "";
                    try { _ = XmlConvert.VerifyNCName(property.Key); }
                    catch (XmlException) { continue; }
                    var values = property.Select(p => p with { Value = Clean(p.Value) }).ToArray();
                    var element = container.Length == 0 ? new XElement(space+property.Key,values[0].Value) : new XElement(space+property.Key,new XElement(rdf+container,
                        (container == "Alt" && values.All(v => v.Language != "x-default") ? values.Prepend(values[0] with { Language = "x-default" }) : values)
                            .DistinctBy(v => container == "Alt" ? v.Language ?? "x-default" : v.Value)
                            .Select(v => new XElement(rdf+"li",container == "Alt" ? new XAttribute(XNamespace.Xml+"lang",v.Language ?? "x-default") : null,v.Value))));
                    description.Add(element);
                    if (!familiar) own.Add((property.Key,container switch { "" => "Text", "Alt" => "Lang Alt", "Seq" => "seq Text", _ => "bag Text" }));
                }
                if (!description.HasElements) continue;
                all.Add(description);
                if (own.Count != 0) described.Add((schema.Key,prefix,own));
            }
            if (accessible)
            {
                XNamespace space = "http://www.aiim.org/pdfua/ns/id/";
                all.Add(new XElement(rdf+"Description",new XAttribute(rdf+"about",""),new XAttribute(XNamespace.Xmlns+"pdfuaid",space),new XElement(space+"part","1")));
                described.Add((space.NamespaceName,"pdfuaid",[("part","Integer")]));
            }
            if (described.Count != 0) all.Add(Extension(rdf,described));
            // A file that does not keep the rules does not say so either.
            if (notes.Problems.Count == 0)
            {
                XNamespace space = PdfFile.ArchiveSchema;
                all.Add(new XElement(rdf+"Description",new XAttribute(rdf+"about",""),new XAttribute(XNamespace.Xmlns+"pdfaid",space),
                    new XElement(space+"part",part.ToString(CultureInfo.InvariantCulture)),new XElement(space+"conformance",level.ToString())));
            }
            var tree = new XElement(meta+"xmpmeta",new XAttribute(XNamespace.Xmlns+"x",meta),all);
            var objects = new PdfFile.PlannedObjects(file,plan);
            objects.Set(file.ReferenceTo(file.Catalog),"Metadata",objects.Add(new Dict { ["Type"] = "Metadata",["Subtype"] = "XML",
                Stream = Encoding.UTF8.GetBytes("<?xpacket begin=\"\uFEFF\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\n"+tree+"\n<?xpacket end=\"w\"?>\n") }));
        }

        static string Clean(string text) => string.Concat(text.Where((c,i) => XmlConvert.IsXmlChar(c) || char.IsHighSurrogate(c) && i+1 < text.Length && char.IsLowSurrogate(text[i+1]) || char.IsLowSurrogate(c) && i > 0 && char.IsHighSurrogate(text[i-1])));

        // XMP writes dates in the form of ISO 8601.
        static string? Instant(string text)
        {
            if ((text.StartsWith("D:",StringComparison.Ordinal) ? PdfMetadataDate.Parse(text,true) : PdfMetadataDate.Parse(text) ?? PdfMetadataDate.Parse(text,true)) is not { } date) return null;
            string said = date.Year.ToString("0000",CultureInfo.InvariantCulture);
            string Two(int value) => value.ToString("00",CultureInfo.InvariantCulture);
            if (date.Month is not int month) return said;
            said += "-"+Two(month);
            if (date.Day is not int day) return said;
            said += "-"+Two(day);
            if (date.Hour is not int hour) return said;
            said += $"T{Two(hour)}:{Two(date.Minute ?? 0)}:{Two(date.Second ?? 0)}";
            int zone = date.EffectiveOffsetMinutes ?? 0;
            return said+(zone == 0 ? "Z" : $"{(zone < 0 ? '-' : '+')}{Two(Math.Abs(zone)/60)}:{Two(Math.Abs(zone)%60)}");
        }

        // 6.6.2.3.3. What the properties of other programs are.
        static XElement Extension(XNamespace rdf,List<(string Schema,string Prefix,List<(string Name,string Type)> Properties)> schemas)
        {
            XNamespace extension = "http://www.aiim.org/pdfa/ns/extension/", schema = "http://www.aiim.org/pdfa/ns/schema#", property = "http://www.aiim.org/pdfa/ns/property#";
            XAttribute Resource() => new(rdf+"parseType","Resource");
            return new(rdf+"Description",new XAttribute(rdf+"about",""),
                new XAttribute(XNamespace.Xmlns+"pdfaExtension",extension),new XAttribute(XNamespace.Xmlns+"pdfaSchema",schema),new XAttribute(XNamespace.Xmlns+"pdfaProperty",property),
                new XElement(extension+"schemas",new XElement(rdf+"Bag",schemas.Select(s => new XElement(rdf+"li",Resource(),
                    new XElement(schema+"schema",s.Prefix == "pdfuaid" ? "PDF/UA identification" : "Properties of "+s.Schema),new XElement(schema+"namespaceURI",s.Schema),new XElement(schema+"prefix",s.Prefix),
                    new XElement(schema+"property",new XElement(rdf+"Seq",s.Properties.Select(p => new XElement(rdf+"li",Resource(),
                        new XElement(property+"name",p.Name),new XElement(property+"valueType",p.Type),new XElement(property+"category",p.Type == "Integer" ? "internal" : "external"),
                        new XElement(property+"description",p.Type == "Integer" ? "The part of ISO 14289 the file conforms to" : "As the document says it")))))))))) ;
        }
    }
}
