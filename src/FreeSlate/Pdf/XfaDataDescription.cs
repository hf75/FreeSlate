using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class XfaCheck
    {
        static readonly XNamespace Dd="http://ns.adobe.com/data-description/";
        static readonly XNamespace Xsi="http://www.w3.org/2001/XMLSchema-instance";
        static readonly XNamespace Data=XfaData;
        static readonly XName Group=Dd+"group", Association=Dd+"association";

        // XFA 3.3 chapter 21 is a description of XML instance data, not an
        // XSD. Keep schema, keys and candidate matches local to this packet.
        // Never interpret strings as XPath or open a schema location.
        sealed class DataShape(XElement source)
        {
            public readonly XElement Definition=source;
            public readonly List<DataShape> Children=[];
            public readonly HashSet<XName> Required=[];
            public readonly List<DataLink> References=[];
            public readonly HashSet<(string Name,XName Target)> Forward=[];
            public readonly HashSet<string> Keys=new(StringComparer.Ordinal);
            public XName Name => Definition.Name;
            public string Model="ordered";
            public int Min=1,Max=1;
            public Column? Primary;
        }

        sealed record Column(bool Attribute,XName Name);
        sealed record DataLink(string Name,XName Target,Column? Key,string? MappedBy);
        sealed record Mapping(DataShape Rule,XElement Value,Mapping? Previous);

        void CheckData(XElement packet)
        {
            var descriptions = new Dictionary<string,DataShape>(StringComparer.Ordinal);
            var roots = new Dictionary<XName,List<(string Name,DataShape Rule)>>();
            var data=new List<XElement>();
            foreach (var child in packet.Elements())
            {
                Step();
                if (child.Name==Data+"data") data.Add(child);
                else if (child.Name==Dd+"dataDescription")
                {
                    if (child.Elements().Take(2).ToArray() is not [var schema] || schema.Name.Namespace==Dd)
                    {
                        Issue("dataDescription","A data description requires exactly one instance root declaration.");
                        continue;
                    }
                    var shape=ReadShape(schema);
                    string name=(string?)child.Attribute("name") ?? "";
                    if (string.IsNullOrWhiteSpace(name) || !descriptions.TryAdd(name,shape))
                        Issue("descriptionName","A data description name must be present and unique.");
                    if (!roots.TryGetValue(shape.Name,out var same)) roots.Add(shape.Name,same=[]);
                    same.Add((name,shape));
                    CheckLinks(shape);
                }
                else if (child.Name==XName.Get("Signature",SignatureNs)) XmlSignature(child);
                else if (child.Name.Namespace==Data || child.Name.LocalName=="data")
                    Issue("dataPacket","A datasets child does not have the expected XML data name.");
                else Issue("dataExtension","A supplemental dataset schema or packet was not interpreted.",true);
            }
            if (data.Count>1) Issue("dataRepeat","Only one XFA data container is permitted in a datasets packet.");
            string? primary=(string?)packet.Parent?.Elements().FirstOrDefault(e=>e.Name.LocalName=="template")?
                .Elements().FirstOrDefault(e=>e.Name.LocalName=="subform")?.Attribute("name");
            var matched=new List<(DataShape Shape,XElement Data)>();
            foreach (var wrapper in data)
            {
                if (wrapper.Nodes().OfType<XText>().Any(t=>!string.IsNullOrWhiteSpace(t.Value)))
                    Issue("dataText","Instance data must have an XML element as its root.");
                foreach (var row in wrapper.Descendants())
                {
                    Step();
                    dataNodes++;
                    if (row.Attribute(Data+"dataNode")?.Value is not (null or "dataGroup" or "dataValue"))
                        Issue("dataNode","The type hint in the XFA data namespace is not recognized.");
                    if (row.Attribute(Xsi+"nil")?.Value is not (null or "true" or "false" or "0" or "1"))
                        Issue("nil","The nil attribute requires an XML boolean.");
                }
                foreach (var row in wrapper.Elements())
                {
                    Step();
                    if (roots.TryGetValue(row.Name,out var choices))
                    {
                        DataShape? shape=choices.Count==1 ? choices[0].Rule :
                            primary!=null && descriptions.TryGetValue(primary,out var preferred) && preferred.Name==row.Name
                                ? preferred : null;
                        if (shape==null)
                            Issue("descriptionAmbiguous","More than one data description can apply to this record.",true);
                        else VerifyRow(shape,row,matched);
                    }
                    else if (primary!=null && descriptions.ContainsKey(primary))
                        Issue("dataRoot","The record root differs from its default data description.");
                }
            }
            // Resolve references after all primary keys, including forward
            // references, have been seen. The key values never leave this pass.
            foreach (var (rule,row) in matched)
                foreach (var link in rule.References)
                {
                    Step();
                    if (link.Key==null || ReadColumn(row,link.Key) is not { } foreign) continue;
                    if (targets.GetValueOrDefault(rule)?.GetValueOrDefault(link) is { } target &&
                        !target.Keys.Contains(foreign))
                        Issue("foreignKey","An association key has no target record.");
                }
            targets.Clear();
            keysByRow.Clear();
            keyContents.Clear();
        }

        readonly Dictionary<DataShape,Dictionary<DataLink,DataShape>> targets=[];

        DataShape ReadShape(XElement definition)
        {
            Step();
            var node=new DataShape(definition);
            string? Property(string name) => (string?)definition.Attribute(Dd+name);
            int Count(string key)
            {
                if (Property(key) is not { } value) return 1;
                if (Integer(value,out int n)) return n;
                Issue("dataOccurrence","Occurrence limits must be integers.");
                return 1;
            }
            node.Min=Count("minOccur");
            node.Max=Count("maxOccur");
            if (node.Min<0 || node.Max is 0 or < -1 || node.Max!=-1 && node.Min>node.Max)
            {
                Issue("dataOccurrence","A data declaration has inconsistent occurrence limits.");
                node.Min=node.Max=1;
            }
            if (node.Max==-1) node.Max=int.MaxValue;
            if (Property("model") is { } model)
            {
                if (model is "choice" or "ordered" or "unordered") node.Model=model;
                else Issue("dataModel","Unknown data description content model.");
            }
            if (Property("nullType") is not (null or "empty" or "exclude" or "xsi") ||
                Property("nullType")=="exclude" && node.Min!=0)
                Issue("nullType","Invalid null mapping or a non-optional excluded declaration.");
            if (Property("reqAttrs") is { } required)
                foreach (string value in Tokens(required))
                {
                    Step();
                    if (Qualified(definition,value,true) is not { } name || definition.Attribute(name)==null)
                        Issue("requiredAttribute","The description lists an undeclared required attribute.");
                    else node.Required.Add(name);
                }
            if (Property("additions") is { } additions)
            {
                if (!additions.StartsWith("$template(",StringComparison.Ordinal) || !additions.EndsWith(')') ||
                    additions.Length<=11 || string.IsNullOrWhiteSpace(additions[10..^1]))
                    Issue("additions","An additions marker needs a nonempty template designator list.");
                else foreach (string name in Tokens(additions[10..^1]))
                {
                    Step();
                    if (name.Contains('@') ? Qualified(definition,name.Replace("@",""),true) is not { } attr ||
                        definition.Attribute(attr)==null : Qualified(definition,name,false)!=definition.Name)
                        Issue("additions","An additions designator refers to an absent declaration.");
                }
            }
            if (Property("primaryKey") is { } key) node.Primary=ReadColumnName(definition,key);
            var names=new HashSet<string>(StringComparer.Ordinal);
            foreach (var child in definition.Elements())
            {
                Step();
                if (child.Name==Association)
                {
                    string? id=(string?)child.Attribute(Dd+"name"), foreign=(string?)child.Attribute(Dd+"key"),
                        reverse=(string?)child.Attribute(Dd+"mappedBy");
                    var target=Qualified(child,(string?)child.Attribute(Dd+"target") ?? "",false);
                    if (string.IsNullOrWhiteSpace(id) || !names.Add(id) || target==null ||
                        (foreign==null)==(reverse==null) || child.HasElements || child.Value.Trim().Length!=0)
                        Issue("association","An association requires a unique name, a target and exactly one key direction.");
                    else
                    {
                        var column=foreign==null ? null : ReadColumnName(definition,foreign);
                        if (column!=null) node.Forward.Add((id,target));
                        node.References.Add(new(id,target,column,reverse));
                    }
                    continue;
                }
                if (child.Name.Namespace==Dd && child.Name!=Group)
                {
                    Issue("dataDescription","Unexpected reserved element in a data description.");
                    continue;
                }
                var item=ReadShape(child);
                if (node.Model=="unordered" && item.Max>1)
                    Issue("dataUnordered","An unordered declaration cannot repeat a direct member.");
                node.Children.Add(item);
            }
            foreach (var attr in definition.Attributes().Where(a=>a.Name.Namespace==Dd))
                if (attr.Name.LocalName is not ("reqAttrs" or "primaryKey" or "additions" or "minOccur" or "maxOccur" or "nullType" or "model"))
                    Issue("descriptionProperty","Unexpected property in the data description namespace.");
            return node;
        }

        static IEnumerable<string> Tokens(string value)
        {
            // Avoid materialising a large array of substrings from one attribute.
            int start=0;
            for (int i=0;i<=value.Length;i++)
                if (i==value.Length || char.IsWhiteSpace(value[i]))
                {
                    if (i>start) yield return value[start..i];
                    start=i+1;
                }
        }

        XName? Qualified(XElement context,string text,bool attribute)
        {
            Step();
            if (text.Length==0 || text.Length>4096) return null;
            int colon=text.IndexOf(':');
            if (colon==0) return null;
            try
            {
                if (colon<0) return (attribute ? XNamespace.None : context.GetDefaultNamespace())+
                    XmlConvert.VerifyNCName(text);
                string prefix=XmlConvert.VerifyNCName(text[..colon]);
                string local=XmlConvert.VerifyNCName(text[(colon+1)..]);
                return context.GetNamespaceOfPrefix(prefix) is { } ns ? ns+local : null;
            }
            catch (XmlException) { return null; }
        }

        // XElement.Element and Attribute scan a linked list. Index only
        // records used by a key or association so repeated lookups remain
        // bounded even for many references to the last column of a wide row.
        readonly Dictionary<XElement,Dictionary<Column,XObject>> keysByRow=[];
        long keyUnits=32_000_000;
        XObject? Lookup(XElement row,Column column)
        {
            if (!keysByRow.TryGetValue(row,out var keys))
            {
                keysByRow[row]=keys=[];
                foreach (var attribute in row.Attributes())
                {
                    Step();
                    keys.TryAdd(new(true,attribute.Name),attribute);
                }
                foreach (var child in row.Elements())
                {
                    Step();
                    keys.TryAdd(new(false,child.Name),child);
                }
            }
            return keys.GetValueOrDefault(column);
        }

        Column? ReadColumnName(XElement origin,string value)
        {
            bool attribute=value.StartsWith('@');
            if (Qualified(origin,attribute ? value[1..] : value,attribute) is { } name &&
                Lookup(origin,new(attribute,name))!=null)
                return new(attribute,name);
            Issue("column","The declared key must refer to an attribute or child in the same record.");
            return null;
        }

        readonly Dictionary<XObject,string> keyContents=[];
        string? ReadColumn(XElement row,Column column)
        {
            if (Lookup(row,column) is not { } entry) return null;
            if (!keyContents.TryGetValue(entry,out var text))
                keyContents[entry]=text=entry is XAttribute attribute ? attribute.Value : ((XElement)entry).Value;
            if ((keyUnits-=text.Length)<0) throw new InvalidDataException("PDF XFA key work limit.");
            return text;
        }

        void CheckLinks(DataShape root)
        {
            var names=new Dictionary<XName,DataShape?>();
            var pending=new Stack<DataShape>();
            var linked=new List<DataShape>();
            pending.Push(root);
            while (pending.TryPop(out var node))
            {
                Step();
                if (node.Name!=Group && !names.TryAdd(node.Name,node)) names[node.Name]=null;
                if (node.References.Count!=0) linked.Add(node);
                foreach (var child in node.Children) pending.Push(child);
            }
            foreach (var table in linked)
            {
                var links=new Dictionary<DataLink,DataShape>();
                targets.Add(table,links);
                foreach (var link in table.References)
                {
                    Step();
                    if (!names.TryGetValue(link.Target,out var other))
                        Issue("associationTarget","An association refers to an undeclared record.");
                    else if (other==null)
                        Issue("associationAmbiguous","An association has more than one candidate table.",true);
                    else if (link.MappedBy is { } inverse)
                    {
                        if (!other.Forward.Contains((inverse,table.Name)))
                            Issue("reverseKey","The inverse relation has no corresponding forward declaration.");
                    }
                    else if (other.Primary==null)
                        Issue("associationTarget","The target of a forward association must declare a primary key.");
                    else links.Add(link,other);
                }
            }
        }

        void VerifyRow(DataShape root,XElement item,List<(DataShape,XElement)> matched)
        {
            var queue=new Stack<(DataShape,XElement)>();
            queue.Push((root,item));
            while (queue.TryPop(out var work))
            {
                Step();
                var (node,row)=work;
                if (node.Primary!=null)
                {
                    if (ReadColumn(row,node.Primary) is not { } value || !node.Keys.Add(value))
                        Issue("primaryKey","A primary key is missing or repeated within a declared table.");
                }
                if (node.References.Count>0) matched.Add(work);
                foreach (var attr in node.Required)
                {
                    Step();
                    if (row.Attribute(attr)==null)
                        Issue("instanceAttribute","A data record lacks a required attribute.");
                }
                if (row.Attribute(Xsi+"nil")?.Value is "true" or "1") continue;
                if (node.Children.Count==0 && !row.HasElements) continue;
                var children=row.Elements().ToArray();
                var possibilities=MatchGroup(node,children,0,null);
                if (!possibilities.TryGetValue(children.Length,out var trail))
                {
                    Issue("instanceModel","The record does not satisfy its declared child order or occurrence constraints.");
                    continue;
                }
                for (;trail!=null;trail=trail.Previous)
                {
                    Step();
                    queue.Push((trail.Rule,trail.Value));
                }
            }
        }

        // A state holds the next unread sibling and a persistent list of
        // matches. Repetition consumes data or stops. A nullable group can
        // pad a minimum without iterating up to a declared integer bound.
        Dictionary<int,Mapping?> Repeat(DataShape node,XElement[] input,int start,Mapping? path)
        {
            Step();
            Dictionary<int,Mapping?> result=[], current=new(){{start,path}};
            if (node.Min==0) result[start]=path;
            bool nullable=false;
            for (int i=1;i<=node.Max && current.Count!=0;i++)
            {
                Dictionary<int,Mapping?> next=[];
                foreach (var (position,trail) in current)
                {
                    Step();
                    if (node.Name==Group)
                    {
                        foreach (var (end,matched) in MatchGroup(node,input,position,trail))
                        {
                            Step();
                            if (end==position)
                            {
                                nullable=true;
                                result.TryAdd(end,matched);
                            }
                            else next.TryAdd(end,matched);
                        }
                    }
                    else if (position<input.Length && input[position].Name==node.Name)
                        next.TryAdd(position+1,new(node,input[position],trail));
                }
                current=next;
                if (i>=node.Min || nullable)
                    foreach (var (end,matched) in current) result.TryAdd(end,matched);
            }
            return result;
        }

        Dictionary<int,Mapping?> MatchGroup(DataShape node,XElement[] input,int at,Mapping? path)
        {
            Step();
            if (node.Model=="unordered") return MatchUnordered(node,input,at,path);
            bool choice=node.Model=="choice";
            Dictionary<int,Mapping?> current=new(){{at,path}}, combined=[];
            foreach (var child in node.Children)
            {
                Step();
                if (!choice) combined=[];
                foreach (var (offset,previous) in current)
                    foreach (var (end,trail) in Repeat(child,input,offset,previous))
                    {
                        Step();
                        combined.TryAdd(end,trail);
                    }
                if (!choice)
                {
                    current=combined;
                    if (current.Count==0) break;
                }
            }
            if (node.Children.Count==0) return current;
            return combined;
        }

        Dictionary<int,Mapping?> MatchUnordered(DataShape node,XElement[] input,int at,Mapping? path)
        {
            var members=node.Children;
            Dictionary<int,Mapping?> result=[];
            // Ordinary unordered records need no search. Arbitrary optional
            // members can be absent, and no direct member can repeat.
            var names=new Dictionary<XName,DataShape>();
            int required=0;
            foreach (var part in members)
            {
                Step();
                if (part.Name==Group || !names.TryAdd(part.Name,part)) break;
                if (part.Min!=0) required++;
            }
            if (names.Count==members.Count)
            {
                if (required==0) result.Add(at,path);
                while (at<input.Length && names.Remove(input[at].Name,out var part))
                {
                    Step();
                    if (part.Min!=0) required--;
                    path=new(part,input[at++],path);
                    if (required==0) result.Add(at,path);
                }
                return result;
            }

            if (members.Count>64) throw new InvalidDataException("XFA nested unordered group size limit.");
            var states=new Stack<(int Position,ulong Used,Mapping? History)>();
            var seen=new HashSet<(int,ulong)>();
            states.Push((at,0,path));
            while (states.TryPop(out var state))
            {
                Step();
                var (position,used,history)=state;
                if (!seen.Add((position,used))) continue;
                bool done=true;
                for (int i=0;i<members.Count;i++)
                {
                    Step();
                    ulong bit=1UL<<i;
                    if ((used&bit)!=0) continue;
                    var child=members[i];
                    bool optional=false;
                    foreach (var (end,after) in Repeat(child,input,position,history))
                    {
                        if (end==position) optional=true;
                        else states.Push((end,used|bit,after));
                    }
                    if (!optional) done=false;
                }
                if (done) result.TryAdd(position,history);
            }
            return result;
        }
    }
}
