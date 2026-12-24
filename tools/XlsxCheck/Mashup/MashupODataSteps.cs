using System.Net;
using System.Text;
using FreeSlate.Mashup;

namespace XlsxCheck.Mashup;

/// <summary>
/// Services of the protocol OData as they are met beside the one Excel was asked about (questions/m/qe-odata.txt): version 3,
/// entities that come along with others, links a service writes itself, pages without end, and what is no service.
/// </summary>
sealed class MashupODataSteps : SmallSteps
{
    public override string Name => "m-odata";

    const string Version3 = """
        <edmx:Edmx Version="1.0" xmlns:edmx="http://schemas.microsoft.com/ado/2007/06/edmx"><edmx:DataServices><Schema Namespace="Old" Alias="Self" xmlns="http://schemas.microsoft.com/ado/2009/11/edm">
          <EntityType Name="Base" Abstract="true"><Key><PropertyRef Name="Id"/></Key><Property Name="Id" Type="Edm.Int32" Nullable="false"/></EntityType>
          <EntityType Name="Product" BaseType="Self.Base"><Property Name="Price" Type="Edm.Decimal"/><Property Name="Made" Type="Edm.DateTime"/><Property Name="Opens" Type="Edm.Time"/><Property Name="Count" Type="Edm.Int64"/>
            <NavigationProperty Name="Supplier" Relationship="Self.Made_By" FromRole="Products" ToRole="Supplier"/></EntityType>
          <EntityType Name="Supplier"><Key><PropertyRef Name="Name"/></Key><Property Name="Name" Type="Edm.String" Nullable="false"/><NavigationProperty Name="Products" Relationship="Self.Made_By" FromRole="Supplier" ToRole="Products"/></EntityType>
          <Association Name="Made_By"><End Role="Products" Type="Self.Product" Multiplicity="*"/><End Role="Supplier" Type="Self.Supplier" Multiplicity="0..1"/></Association>
          <EntityContainer Name="All"><EntitySet Name="Products" EntityType="Self.Product"/><EntitySet Name="Suppliers" EntityType="Self.Supplier"/></EntityContainer>
        </Schema></edmx:DataServices></edmx:Edmx>
        """;

    const string Version4 = """
        <edmx:Edmx Version="4.0" xmlns:edmx="http://docs.oasis-open.org/odata/ns/edmx"><edmx:DataServices><Schema Namespace="A.B" xmlns="http://docs.oasis-open.org/odata/ns/edm">
          <TypeDefinition Name="Weight" UnderlyingType="Edm.Decimal"/>
          <EntityType Name="Node"><Key><PropertyRef Name="Id"/></Key><Property Name="Id" Type="Edm.Guid" Nullable="false"/><Property Name="Kg" Type="A.B.Weight"/><Property Name="Real" Type="Edm.Double"/>
            <NavigationProperty Name="Next" Type="Collection(A.B.Node)"/><NavigationProperty Name="Up" Type="A.B.Node"/></EntityType>
          <EntityType Name="Loop" BaseType="A.B.Loop"><Property Name="x" Type="Edm.String"/></EntityType>
          <Function Name="Near"><Parameter Name="text" Type="Edm.String"/><Parameter Name="day" Type="Edm.Date"/><ReturnType Type="Collection(Edm.String)"/></Function>
          <EntityContainer Name="All"><EntitySet Name="Nodes" EntityType="A.B.Node"/><EntitySet Name="Loops" EntityType="A.B.Loop"/><FunctionImport Name="Near" Function="A.B.Near"/></EntityContainer>
        </Schema></edmx:DataServices></edmx:Edmx>
        """;

    /// <summary>What addresses answer, and which were asked for.</summary>
    sealed class Service : IMashupHost
    {
        public readonly List<string> Asked = [];
        public readonly Dictionary<string, string> Sent = new(StringComparer.OrdinalIgnoreCase);

        static readonly Dictionary<string, string> Answers = new()
        {
            ["/3/"] = """{"odata.metadata": "http://a/3/$metadata", "value": [{"name": "Products", "url": "Products"}, {"name": "Suppliers", "url": "Suppliers"}]}""",
            ["/3/$metadata"] = Version3,
            ["/3/Products"] = """{"odata.metadata": "http://a/3/$metadata#Products", "value": [{"Id": 1, "Price": "12.50", "Made": "2024-01-02T03:04:05", "Opens": "PT8H30M", "Count": "9007199254740993"}, {"Id": 2, "Price": null, "Supplier@odata.navigationLinkUrl": "Products(2)/Maker"}], "odata.nextLink": "Products?$skiptoken=1"}""",
            ["/3/Products?$skiptoken=1"] = """{"odata.metadata": "http://a/3/$metadata#Products", "value": [{"Id": 3}]}""",
            ["/3/Products(1)/Supplier"] = """{"odata.metadata": "http://a/3/$metadata#Suppliers/@Element", "Name": "O'Neil"}""",
            ["/3/Products(2)/Maker"] = """{"odata.metadata": "http://a/3/$metadata#Suppliers/@Element", "Name": "Other"}""",
            ["/3/Suppliers('O''Neil')/Products"] = """{"odata.metadata": "http://a/3/$metadata#Products", "value": [{"Id": 1}]}""",
            ["/4/$metadata"] = Version4,
            ["/4/Nodes"] = """
                {"@odata.context": "$metadata#Nodes", "value": [{"@odata.id": "http://a/4/All(1)", "Id": "a-1", "Kg": 1.50, "Real": "INF", "Next": [{"Id": "a-2", "Kg": 2}], "Next@odata.nextLink": "More", "Up": {"Id": "a-3"}}, {"Id": "b-1", "Real": "x", "Up": null}]}
                """,
            ["/4/More"] = """{"@odata.context": "$metadata#Nodes", "value": [{"Id": "a-4"}]}""",
            ["/4/All(1)"] = """{"@odata.context": "$metadata#Nodes/$entity", "Id": "a-1"}""",
            ["/4/Nodes(b-1)/Next"] = """{"@odata.context": "../$metadata#Nodes", "value": []}""",
            ["/4/Loops"] = """{"@odata.context": "$metadata#Loops", "value": [{"x": "1"}]}""",
            ["/4/Near(text='a%20%26%20''b''',day=2024-02-29)"] = """{"@odata.context": "$metadata#Collection(Edm.String)", "value": ["near"]}""",
            ["/4/"] = """{"@odata.context": "$metadata", "value": [{"name": "Near", "kind": "FunctionImport", "url": "Near"}]}""",
            ["/round"] = """{"@odata.context": "4/$metadata#Nodes", "value": [{"Id": "1"}], "@odata.nextLink": "/round2"}""",
            ["/round2"] = """{"@odata.context": "4/$metadata#Nodes", "value": [{"Id": "2"}], "@odata.nextLink": "/round"}""",
            ["/plain"] = """{"value": [{"a": 1, "a@odata.type": "#Int32"}, {"b": 2}]}""",
            ["/unknown"] = """{"@odata.context": "4/$metadata#Nothing", "value": [{"a": 1}]}""",
            ["/broken"] = """{"@odata.context": "broken/$metadata#Nodes", "value": []}""",
            ["/broken/$metadata"] = "<a><b></a>",
            ["/entity"] = """{"@odata.context": "entity/$metadata#Nodes", "value": []}""",
            ["/entity/$metadata"] = """<!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>""",
            ["/page"] = "<html></html>",
            ["/half"] = """{"value": [1, """,
        };

        public ValueTask<MashupResponse> Send(MashupRequest request, CancellationToken cancel)
        {
            var path = request.Url["http://a".Length..];
            Asked.Add(path);
            foreach (var (name, value) in request.Headers)
                Sent[name] = value;
            if (path == "/refused")
                return new(new MashupResponse([], 403));
            return new(Answers.TryGetValue(path, out var text) ? new MashupResponse(Encoding.UTF8.GetBytes(text)) : new MashupResponse("""{"error": {"message": "Not here."}}"""u8.ToArray(), path == "/busy" ? 503 : 404));
        }
    }

    public override void Run(string folder)
    {
        string Of(string formula, Service? service = null)
        {
            var engine = new MashupEngine(service ?? new());
            try
            {
                return ((MText)engine.Evaluate($"Text.FromBinary(Json.FromValue({formula.Replace("feed(", "OData.Feed(\"http://a", StringComparison.Ordinal)}))")).Text;
            }
            catch (MException error)
            {
                return $"{error.Reason}: {error.Message}";
            }
        }

        // Version 3.
        Is("what it offers", """["Products","Suppliers"]""", Of("feed(/3/\")[Name]"));
        Is("values as texts, a type made of another, pages", """[[1,12.50,9007199254740993,"2024-01-02T03:04:05","08:30:00"],[2,null,null,null,null],[3,null,null,null,null]]""", Of("Table.ToRows(feed(/3/Products\")[[Id], [Price], [Count], [Made], [Opens]])"));
        Is("its types", """["Int32.Type","Decimal.Type","DateTime.Type","Time.Type","Int64.Type","Record.Type"]""", Of("Table.Schema(feed(/3/Products\"))[TypeName]"));
        Is("an end of an association", "\"O'Neil\"", Of("feed(/3/Products\"){0}[Supplier][Name]"));
        Is("a link the service writes", "\"Other\"", Of("feed(/3/Products\"){1}[Supplier][Name]"));
        Is("there is none", "null", Of("feed(/3/Products\"){2}[Supplier][Name]"));
        Is("a key that is a text with a sign in it", "1", Of("feed(/3/Products\"){0}[Supplier][Products]{0}[Id]"));
        Is("rows of a table in the cells", """["O'Neil","Other",null]""", Of("Table.ExpandRecordColumn(feed(/3/Products\"), \"Supplier\", {\"Name\"})[Name]"));

        // Version 4.
        Is("entities that come along, and the pages behind them", """["a-2","a-4"]""", Of("feed(/4/Nodes\"){0}[Next][Id]"));
        Is("one that comes along", "\"a-3\"", Of("feed(/4/Nodes\"){0}[Up][Id]"));
        Is("null that comes along", "null", Of("feed(/4/Nodes\"){1}[Up]"));
        Is("another name for a type", "[1.5,null]", Of("feed(/4/Nodes\")[Kg]"));
        Is("without end", "true", Of("feed(/4/Nodes\"){0}[Real] = #infinity"));
        Is("a value that is none is an error of its cell", "DataFormat.Error: The service gives a value that is no Edm.Double.", Of("feed(/4/Nodes\"){1}[Real]"));
        Is("the rest of the row is there", "\"b-1\"", Of("feed(/4/Nodes\"){1}[Id]"));
        var asked = new Service();
        Is("an address by a key that is no text", "[]", Of("feed(/4/Nodes\"){1}[Next][Id]", asked));
        Is("what was asked for", "/4/Nodes /4/$metadata /4/Nodes(b-1)/Next", string.Join(' ', asked.Asked));
        Is("a type made of itself", """["1"]""", Of("feed(/4/Loops\")[x]"));
        Is("a function", """["near"]""", Of("feed(/4/\"){[Name = \"Near\"]}[Data](\"a & 'b'\", #date(2024, 2, 29))"));

        // What is asked, and once.
        asked = new();
        Is("rows are counted", "6", Of("let t = feed(/3/Products\") in Table.RowCount(t) + Table.RowCount(t)", asked));
        Is("each page is asked for once", "/3/Products /3/$metadata /3/Products?$skiptoken=1", string.Join(' ', asked.Asked));
        asked = new();
        Is("what entities lead to", "[\"record\",\"record\",\"record\"]", Of("List.Transform(feed(/3/Products\")[Supplier], each if _ is record then \"record\" else \"other\")", asked));
        Is("is not asked for before somebody looks", "/3/Products /3/$metadata /3/Products?$skiptoken=1", string.Join(' ', asked.Asked));
        asked = new();
        Is("the first row", "1", Of("Table.FirstN(feed(/3/Products\"), 1)[Id]{0}", asked));
        Is("needs no second page", "/3/Products /3/$metadata", string.Join(' ', asked.Asked));
        asked = new();
        _ = Of("feed(/3/\", [Mine = \"x\"], [ODataVersion = 4, ApiKeyName = \"k\"])", asked);
        Is("the headers", "x 4.0 none", $"{asked.Sent.GetValueOrDefault("Mine")} {asked.Sent.GetValueOrDefault("OData-MaxVersion")} {asked.Sent.GetValueOrDefault("MaxDataServiceVersion", "none")}");

        // What is no service, or a bad one.
        Is("pages in a circle", "DataFormat.Error: The pages of the service lead back to one that was read.", Of("feed(/round\")[Id]"));
        Is("nothing said of what it is", "DataFormat.Error: The address gives no answer of the protocol OData in JSON.", Of("feed(/plain\")"));
        Is("a set it does not describe", "[[1]]", Of("Table.ToRows(feed(/unknown\"))"));
        Is("a description that is none", true, Of("feed(/broken\")").StartsWith("DataFormat.Error: The description of the service cannot be read.", StringComparison.Ordinal));
        Is("one with entities of its own", true, Of("feed(/entity\")").StartsWith("DataFormat.Error: The description of the service cannot be read.", StringComparison.Ordinal));
        Is("a page", "DataSource.Error: The address gives no answer of the protocol OData in JSON.", Of("feed(/page\")"));
        Is("half of an answer", "DataSource.Error: The address gives no answer of the protocol OData in JSON.", Of("feed(/half\")"));
        Is("nothing there", "DataSource.NotFound: The service answers 404 (NotFound): Not here.", Of("feed(/none\")"));
        Is("not now", "DataSource.Error: The service answers 503 (ServiceUnavailable): Not here.", Of("feed(/busy\")"));
        Is("not for everybody", "DataSource.Error: The service answers 403 (Forbidden)", Of("try feed(/refused\") otherwise 1"));
        Is("headers twice", true, Of("feed(/3/\", [a = \"1\"], [Headers = [b = \"2\"]])").StartsWith("Expression.Error", StringComparison.Ordinal));
        Is("an option there is none", true, Of("feed(/3/\", null, [Other = 1])").StartsWith("Expression.Error", StringComparison.Ordinal));
    }
}
