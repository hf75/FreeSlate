using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class XfaCheck
    {
        sealed class GrammarEntry(string kind)
        {
            public readonly string Content=kind;
            public readonly Dictionary<string,string[]> Attributes=new(StringComparer.Ordinal);
            public readonly Dictionary<string,int> Children=new(StringComparer.Ordinal);
            public readonly HashSet<string> Choice=new(StringComparer.Ordinal);
        }

        // XFA 3.3 chapters 17–20, 22 and 29–31. Entries describe XML names
        // and cardinality. Host actions never participate in this pass.
        static class Vocabulary
        {
            public static readonly Dictionary<(string Packet,string Name),GrammarEntry> Entries = Read();

            static Dictionary<(string,string),GrammarEntry> Read()
            {
                var entries=new Dictionary<(string,string),GrammarEntry>();
                using var input=new StreamReader(typeof(PdfDocument).Assembly.GetManifestResourceStream("PdfXfa.tsv")!);
                _=input.ReadLine();
                while (input.ReadLine() is { } line)
                {
                    var fields=line.Split('\t');
                    var rule=new GrammarEntry(fields[3]);
                    foreach (var attribute in fields[4].Split(' ',StringSplitOptions.RemoveEmptyEntries))
                    {
                        var parts=attribute.Split('=',2);
                        rule.Attributes.Add(parts[0],parts.Length==1 ? [] : parts[1].Split('|'));
                    }
                    foreach (var child in fields[5].Split(' ',StringSplitOptions.RemoveEmptyEntries))
                    {
                        var parts=child.Split('*');
                        int limit=parts.Length==1 ? 1 : parts[1]=="n" ? int.MaxValue :
                            int.Parse(parts[1],CultureInfo.InvariantCulture);
                        rule.Children.Add(parts[0],limit);
                    }
                    foreach (var child in fields[6].Split(' ',StringSplitOptions.RemoveEmptyEntries))
                        rule.Choice.Add(child);
                    entries.Add((fields[0],fields[1]),rule);
                }
                return entries;
            }
        }

        static bool Integer(string s,out int result) =>
            int.TryParse(s,NumberStyles.AllowLeadingSign,CultureInfo.InvariantCulture,out result);
        static bool Number(ReadOnlySpan<char> value) =>
            double.TryParse(value,NumberStyles.AllowDecimalPoint|NumberStyles.AllowLeadingSign,
                CultureInfo.InvariantCulture,out var number) && double.IsFinite(number);
        static bool Measure(string s)
        {
            var value=s.AsSpan();
            if (value.Length>2 && value[^2..] is "in" or "pt" or "mm" or "cm" or "mp" or "em")
                value=value[..^2];
            return Number(value);
        }

        static bool AttributeValue(string[] allowed,string value) => allowed switch
        {
            [] => true,
            ["angle"] => Number(value),
            ["int"] => Integer(value,out _),
            ["measure"] => Measure(value),
            _ => allowed.Contains(value,StringComparer.Ordinal)
        };

        // For untrusted data avoid error messages containing the attribute
        // value, user-selected node names, document IDs, URIs or scripts.
        void CheckGrammar(string packet,XElement root,HashSet<string> ids)
        {
            var rootNs=root.Name.Namespace;
            var todo=new Stack<XElement>();
            todo.Push(root);
            while (todo.TryPop(out var item))
            {
                Step();
                string name=item.Name.LocalName;
                if (!Vocabulary.Entries.TryGetValue((packet,name),out var rule)) continue;
                elements++;
                foreach (var attr in item.Attributes())
                {
                    Step();
                    if (attr.IsNamespaceDeclaration || attr.Name.Namespace==XNamespace.Xml) continue;
                    if (attr.Name.Namespace!=XNamespace.None && attr.Name.Namespace!=rootNs)
                    {
                        Issue("extensionAttribute","An XML attribute in an additional namespace was not interpreted.",true);
                        continue;
                    }
                    string key=attr.Name.LocalName;
                    if (!rule.Attributes.TryGetValue(key,out var options))
                    {
                        if (packet=="config") Issue("agentAttribute","An application configuration property was not interpreted.",true);
                        else Issue("attribute","The element does not declare this XFA attribute.");
                        continue;
                    }
                    attributes++;
                    string value=attr.Value;
                    if (!AttributeValue(options,value))
                        Issue("attributeValue","An XFA attribute has an invalid type or enumerated value.");
                    if (key=="id" && (string.IsNullOrWhiteSpace(value) || !ids.Add(value)))
                        Issue("identifier","A declared XFA identifier must be nonempty and unique.");
                    if (key is "href" or "usehref" && value.Length>0 && value[0]!='#' && !value.StartsWith(".#",StringComparison.Ordinal))
                        InactiveResource();
                }
                if (packet=="template" && name=="script") scripts++;
                if (rule.Content=="any") continue; // exData carries its own XML payload.
                if (rule.Content=="elements" && !(packet=="config" && name=="agent") &&
                    item.Nodes().OfType<XText>().Any(t=>!string.IsNullOrWhiteSpace(t.Value)))
                    Issue("characters","A structured XFA element has unexpected character content.");
                if (item.HasElements)
                {
                    int choices=0;
                    var counts=new Dictionary<string,int>(StringComparer.Ordinal);
                    foreach (var child in item.Elements())
                    {
                        Step();
                        string key=child.Name.LocalName;
                        if (child.Name.Namespace!=rootNs || !rule.Children.TryGetValue(key,out int maximum))
                        {
                            if (packet=="config" && (name is "agent" or "config" or "present" or "acrobat" ||
                                child.Name.Namespace!=rootNs))
                                Issue("customConfiguration","An application-specific configuration part was not interpreted.",true);
                            else Issue("child","An XFA child is outside the vocabulary of its parent.");
                            continue;
                        }
                        if ((counts[key]=counts.GetValueOrDefault(key)+1)>maximum)
                            Issue("cardinality","A child exceeds the permitted number of occurrences.");
                        if (rule.Choice.Contains(key) && ++choices>1)
                            Issue("choice","Multiple mutually exclusive XFA properties are present.");
                        todo.Push(child);
                    }
                }
                Semantics(packet,item,name);
            }
        }

        static int Value(XElement element,string name,int fallback) =>
            element.Attribute(name) is { } a && Integer(a.Value,out int v) ? v : fallback;

        void Semantics(string packet,XElement item,string name)
        {
            if (packet=="config")
            {
                if (!item.HasElements && !ConfigurationValue(name,item.Value.Trim()))
                    Issue("configuration","A configuration property has an invalid value.");
                if (name=="agent" && string.IsNullOrWhiteSpace((string?)item.Attribute("name")))
                    Issue("agent","An unnamed XCI agent cannot be associated with an application.",true);
                if (name=="uri" && !string.IsNullOrWhiteSpace(item.Value)) InactiveResource();
                return;
            }
            if (packet=="connectionSet")
            {
                if (name is "soapAddress" or "wsdlAddress" or "uri" && !string.IsNullOrWhiteSpace(item.Value))
                    InactiveResource();
                return;
            }
            if (packet=="sourceSet")
            {
                if (name=="connectString" && !string.IsNullOrWhiteSpace(item.Value)) InactiveResource();
                if (name is "integer" or "boolean") TypedValue(item,name);
                return;
            }
            if (packet!="template") return;
            if (item.Attribute("rotate") is { } angle && (!Integer(angle.Value,out int degrees) || degrees%90!=0))
                Issue("rotation","Template rotation must be a multiple of 90 degrees.");
            if (Value(item,"colSpan",1) is 0 or < -1)
                Issue("columns","An XFA column span must be positive or extend to the last column.");
            switch (name)
            {
                case "occur":
                    bool page=item.Parent?.Name.LocalName is "pageArea" or "pageSet";
                    int min=Value(item,"min",page ? 0 : 1);
                    int max=Value(item,"max",page && item.Attribute("min")==null ? -1 : min);
                    int first=Value(item,"initial",min);
                    if (min<0 || max < -1 || max>=0 && max<min ||
                        !page && (first<min || max>=0 && first>max))
                        Issue("occurrences","The minimum, initial and maximum instance counts are inconsistent.");
                    break;
                case "boolean" or "integer" or "decimal" or "float" or "date" or "time" or "dateTime":
                    TypedValue(item,name);
                    break;
                case "image":
                    if (item.Attribute("href")==null && item.Attribute("transferEncoding")?.Value is null or "base64" &&
                        !Base64(item.Value))
                        Issue("imageData","An inline image requires correctly encoded data.");
                    break;
                case "text":
                    int length=Value(item,"maxChars",0);
                    if (length<0 || length>0 && item.Value.EnumerateRunes().Count()>length)
                        Issue("textLength","Template text is inconsistent with its character limit.");
                    break;
                case "stipple":
                    if (Value(item,"rate",50) is <0 or >100)
                        Issue("stipple","A stipple percentage is outside the permitted range.");
                    break;
                case "color":
                    if (item.Attribute("value") is { } rgb && item.Attribute("cSpace")?.Value is null or "SRGB" &&
                        (rgb.Value.Split(',',4) is not [var r,var g,var b] || !Channel(r) || !Channel(g) || !Channel(b)))
                        Issue("colour","A template RGB colour must have three byte components.");
                    break;
                case "bind":
                    if ((string?)item.Attribute("match")=="dataRef" && string.IsNullOrWhiteSpace((string?)item.Attribute("ref")))
                        Issue("binding","A data reference binding requires an expression.");
                    break;
            }
            static bool Channel(string value) => byte.TryParse(value,NumberStyles.Integer,CultureInfo.InvariantCulture,out _);
        }

        void TypedValue(XElement item,string name)
        {
            string value=item.Value.Trim();
            if (value.Length==0) return; // A null/unfilled value is allowed.
            if (name=="decimal")
            {
                int integral=Value(item,"leadDigits",-1),fraction=Value(item,"fracDigits",2);
                var digits=value.AsSpan(value[0] is '-' or '+' ? 1 : 0);
                int split=digits.IndexOf('.');
                if (integral < -1 || fraction < -1 ||
                    integral>=0 && (split<0 ? digits.Length : split)>integral ||
                    fraction>=0 && split>=0 && digits.Length-split-1>fraction)
                    Issue("digits","A decimal violates its leading or fractional digit limit.");
            }
            var ci=CultureInfo.InvariantCulture;
            bool valid=name switch
            {
                "boolean" => value is "1" or "0",
                "integer" => Integer(value,out _),
                "decimal" => Number(value),
                "float" => double.TryParse(value,NumberStyles.Float,ci,out var number) && double.IsFinite(number),
                "date" => DateOnly.TryParseExact(value,["yyyyMMdd","yyyy-MM-dd","yyyy-MM","yyyyMM","yyyy"],
                    ci,DateTimeStyles.None,out _),
                "time" => CanonicalTime(value),
                "dateTime" => value.IndexOf('T') is >0 and var split &&
                    DateOnly.TryParseExact(value[..split],["yyyyMMdd","yyyy-MM-dd"],ci,DateTimeStyles.None,out _) &&
                    CanonicalTime(value[(split+1)..]),
                _ => true
            };
            if (!valid) Issue("scalar","A typed XML value has invalid lexical content.");
        }

        static bool CanonicalTime(string value)
        {
            if (value.EndsWith('Z')) value=value[..^1];
            else if (value.AsSpan().IndexOfAny('+','-') is >=0 and var at)
            {
                string zone=value[(at+1)..];
                if (!TimeOnly.TryParseExact(zone,["HH:mm","HHmm"],CultureInfo.InvariantCulture,
                    DateTimeStyles.None,out _)) return false;
                value=value[..at];
            }
            return TimeOnly.TryParseExact(value,
                ["HH","HH:mm","HHmm","HH:mm:ss","HHmmss","HH:mm:ss.FFFFFFF","HHmmss.FFFFFFF"],
                CultureInfo.InvariantCulture,DateTimeStyles.None,out _);
        }

        static bool ConfigurationValue(string key,string value)
        {
            if (value.Length==0) return true;
            return key switch
            {
                "autoSave" => value is "enabled" or "disabled",
                "dynamicRender" => value is "forbidden" or "required",
                "validate" => ActivitySet(value,["preSubmit","prePrint","preSave","preExecute"]),
                "validateApprovalSignatures" => ActivitySet(value,["docReady","postSign"]),
                "attributes" => value is "preserve" or "delegate" or "ignore",
                "ifEmpty" => value is "dataValue" or "dataGroup" or "ignore" or "remove",
                "whitespace" => value is "preserve" or "ltrim" or "normalize" or "rtrim" or "trim",
                "presence" => value is "preserve" or "dissolve" or "dissolveStructure" or "ignore" or "remove",
                "renderPolicy" => value is "server" or "client",
                "runScripts" => value is "both" or "none" or "client" or "server",
                "incrementalLoad" => value is "none" or "forwardOnly",
                "mode" => value is "append" or "overwrite",
                "validationMessaging" => value is "allMessagesIndividually" or "allMessagesTogether"
                    or "firstMessageOnly" or "noMessages",
                "adjustData" or "suppressBanner" or "addSilentPrint" or "addViewerPreferences" or
                "compressLogicalStructure" or "compressObjectStream" or "encrypt" or "formFieldFilling" or
                "incrementalMerge" or "interactive" or "linearized" or "modifyAnnots" or "tagged" or
                "pickTrayByPDFSize" or "plaintextMetadata" or "print" or "printHighQuality" or
                "contentCopy" or "documentAssembly" or "change" or "embed" => value is "0" or "1",
                "msgId" or "startPage" or "copies" or "numberOfCopies" or "currentPage" or "adobeExtensionLevel"
                    or "part" or "level" or "subsetBelow" => Integer(value,out _),
                _ => true
            };
        }

        static bool ActivitySet(string content,string[] allowed)
        {
            if (content.Length>4096) return false;
            return content.Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries).All(allowed.Contains);
        }
    }
}
