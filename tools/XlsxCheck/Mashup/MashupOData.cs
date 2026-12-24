using System.Globalization;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace XlsxCheck.Mashup;

/// <summary>A small service of the protocol OData (version 4), with a value of every kind there is.</summary>
static partial class MashupOData
{
    const string Metadata = """
        <?xml version="1.0" encoding="utf-8"?>
        <edmx:Edmx Version="4.0" xmlns:edmx="http://docs.oasis-open.org/odata/ns/edmx">
          <edmx:DataServices>
            <Schema Namespace="Shop" xmlns="http://docs.oasis-open.org/odata/ns/edm">
              <EnumType Name="Color"><Member Name="Red" Value="0"/><Member Name="Green" Value="1"/></EnumType>
              <ComplexType Name="Address"><Property Name="Street" Type="Edm.String"/><Property Name="Zip" Type="Edm.Int32"/></ComplexType>
              <EntityType Name="Customer">
                <Key><PropertyRef Name="Id"/></Key>
                <Property Name="Id" Type="Edm.Int32" Nullable="false"/>
                <Property Name="Name" Type="Edm.String" Nullable="false" MaxLength="40"/>
                <Property Name="Active" Type="Edm.Boolean"/>
                <Property Name="Since" Type="Edm.DateTimeOffset"/>
                <Property Name="Born" Type="Edm.Date"/>
                <Property Name="Opens" Type="Edm.TimeOfDay"/>
                <Property Name="Took" Type="Edm.Duration"/>
                <Property Name="Credit" Type="Edm.Decimal" Precision="12" Scale="2"/>
                <Property Name="Rate" Type="Edm.Double"/>
                <Property Name="Small" Type="Edm.Single"/>
                <Property Name="Big" Type="Edm.Int64"/>
                <Property Name="Short" Type="Edm.Int16"/>
                <Property Name="Tiny" Type="Edm.Byte"/>
                <Property Name="Code" Type="Edm.Guid"/>
                <Property Name="Picture" Type="Edm.Binary"/>
                <Property Name="Color" Type="Shop.Color"/>
                <Property Name="Address" Type="Shop.Address"/>
                <Property Name="Tags" Type="Collection(Edm.String)"/>
                <Property Name="Places" Type="Collection(Shop.Address)"/>
                <NavigationProperty Name="Orders" Type="Collection(Shop.Order)" Partner="Customer"/>
                <NavigationProperty Name="Friend" Type="Shop.Customer"/>
              </EntityType>
              <EntityType Name="Order">
                <Key><PropertyRef Name="Number"/><PropertyRef Name="Line"/></Key>
                <Property Name="Number" Type="Edm.String" Nullable="false"/>
                <Property Name="Line" Type="Edm.Int32" Nullable="false"/>
                <Property Name="Amount" Type="Edm.Decimal"/>
                <NavigationProperty Name="Customer" Type="Shop.Customer" Partner="Orders"/>
              </EntityType>
              <EntityType Name="Thing" OpenType="true"><Key><PropertyRef Name="Id"/></Key><Property Name="Id" Type="Edm.Int32" Nullable="false"/></EntityType>
              <EntityType Name="Better" BaseType="Shop.Thing" OpenType="true"><Property Name="Level" Type="Edm.Int32"/></EntityType>
              <Function Name="First"><Parameter Name="count" Type="Edm.Int32" Nullable="false"/><ReturnType Type="Collection(Shop.Customer)"/></Function>
              <Function Name="Total"><ReturnType Type="Edm.Decimal"/></Function>
              <EntityContainer Name="Container">
                <EntitySet Name="Customers" EntityType="Shop.Customer"><NavigationPropertyBinding Path="Orders" Target="Orders"/><NavigationPropertyBinding Path="Friend" Target="Customers"/></EntitySet>
                <EntitySet Name="Orders" EntityType="Shop.Order"><NavigationPropertyBinding Path="Customer" Target="Customers"/></EntitySet>
                <EntitySet Name="Things" EntityType="Shop.Thing"/>
                <Singleton Name="Best" Type="Shop.Customer"/>
                <FunctionImport Name="First" Function="Shop.First" EntitySet="Customers" IncludeInServiceDocument="true"/>
                <FunctionImport Name="Total" Function="Shop.Total" IncludeInServiceDocument="true"/>
              </EntityContainer>
            </Schema>
          </edmx:DataServices>
        </edmx:Edmx>
        """;

    static JsonObject[] Customers() =>
    [
        new() { ["Id"] = 1, ["Name"] = "Ann", ["Active"] = true, ["Since"] = "2024-02-03T04:05:06Z", ["Born"] = "1990-01-02", ["Opens"] = "08:30:00", ["Took"] = "P1DT2H3M4.5S", ["Credit"] = 12.50, ["Rate"] = 0.1, ["Small"] = 1.5, ["Big"] = 9007199254740993, ["Short"] = -3, ["Tiny"] = 200, ["Code"] = "00000000-0000-0000-0000-000000000001", ["Picture"] = "AQID", ["Color"] = "Red", ["Address"] = new JsonObject { ["Street"] = "Main 1", ["Zip"] = 12345 }, ["Tags"] = new JsonArray("a", "b"), ["Places"] = new JsonArray(new JsonObject { ["Street"] = "Side 2", ["Zip"] = null }) },
        Empty(2, "Bob"),
        Empty(3, "Cy \"the\" O'Neil"),
        Empty(4, "Dora & Ö"),
        Empty(5, ""),
    ];

    static JsonObject Empty(int id, string name) => new() { ["Id"] = id, ["Name"] = name, ["Active"] = null, ["Since"] = null, ["Born"] = null, ["Opens"] = null, ["Took"] = null, ["Credit"] = null, ["Rate"] = null, ["Small"] = null, ["Big"] = null, ["Short"] = null, ["Tiny"] = null, ["Code"] = null, ["Picture"] = null, ["Color"] = null, ["Address"] = null, ["Tags"] = new JsonArray(), ["Places"] = new JsonArray() };

    static (int Customer, JsonObject Order)[] Orders() =>
    [
        (1, new() { ["Number"] = "A", ["Line"] = 1, ["Amount"] = 10 }),
        (1, new() { ["Number"] = "A", ["Line"] = 2, ["Amount"] = 2.5 }),
        (3, new() { ["Number"] = "B/7", ["Line"] = 1, ["Amount"] = null }),
    ];

    static JsonObject[] Things() =>
    [
        new() { ["Id"] = 1, ["Weight"] = 2.5, ["When@odata.type"] = "#Date", ["When"] = "2024-05-06" },
        new() { ["@odata.type"] = "#Shop.Better", ["Id"] = 2, ["Level"] = 7, ["Note"] = "x", ["Inner"] = new JsonObject { ["a"] = 1 } },
    ];

    [GeneratedRegex(@"^(\w+)(?:\((.*)\))?$")]
    private static partial Regex Segment();

    public static MashupWeb.Response Answer(MashupWeb.Request request)
    {
        var root = "http://" + request.Header("Host") + "/odata/";
        var parts = request.Path.Split('/', StringSplitOptions.RemoveEmptyEntries).Skip(1).ToArray();
        if (parts.Length == 0)
            return Json(new JsonObject { ["@odata.context"] = root + "$metadata", ["value"] = new JsonArray(Listed("Customers", "EntitySet"), Listed("Orders", "EntitySet"), Listed("Things", "EntitySet"), Listed("Best", "Singleton"), Listed("First", "FunctionImport"), Listed("Total", "FunctionImport")) });
        if (parts[0] == "$metadata")
            return new(200, Encoding.UTF8.GetBytes(Metadata), ("Content-Type", "application/xml"), ("OData-Version", "4.0"));
        var (name, key) = Segment().Match(parts[0]) is { Success: true } match ? (match.Groups[1].Value, match.Groups[2].Success ? match.Groups[2].Value : null) : ("", null);
        switch (name)
        {
            case "Customers" when key == null:
                return Set("Customers", Customers(), 2);
            case "Customers":
                var id = int.Parse(key.Replace("Id=", ""), CultureInfo.InvariantCulture);
                var customer = Customers().FirstOrDefault(c => (int)c["Id"]! == id);
                if (customer == null)
                    return Failed(404, "There is no such customer.");
                return parts.Length == 1 ? One("Customers/$entity", customer) : parts[1] switch
                {
                    "Orders" => Set("Orders", [.. Orders().Where(o => o.Customer == id).Select(o => o.Order)], 100),
                    "Friend" => id == 1 ? One("Customers/$entity", Customers()[1]) : new(204, []),
                    // A value with properties stands there itself, any other as "value".
                    var property when customer[property] is JsonObject inner => One($"Customers({id})/{property}", inner),
                    // Null is no content.
                    var property when customer.ContainsKey(property) && customer[property] == null => new(204, []),
                    var property when customer.ContainsKey(property) => One($"Customers({id})/{property}", new() { ["value"] = customer[property]?.DeepClone() }),
                    _ => Failed(404, "There is no such property."),
                };
            case "Orders" when key == null:
                return Set("Orders", [.. Orders().Select(o => o.Order)], 100);
            case "Orders" when parts.Length == 2 && parts[1] == "Customer":
                return One("Customers/$entity", Customers()[key.Contains('A') ? 0 : 2]);
            case "Things":
                return Set("Things", Things(), 100);
            case "Best" when parts.Length > 1:
                return Set("Orders", [.. Orders().Where(o => o.Customer == 1).Select(o => o.Order)], 100);
            case "Best":
                return One("Best", Customers()[0]);
            case "First":
                return Set("Customers", [.. Customers().Take(int.Parse(key!.Replace("count=", ""), CultureInfo.InvariantCulture))], 100);
            case "Total":
                return One("Edm.Decimal", new() { ["value"] = 12.5 });
            default:
                return Failed(404, "There is nothing of this name.");
        }

        MashupWeb.Response Set(string set, JsonObject[] rows, int page)
        {
            foreach (var (option, _) in request.Query)
            {
                if (option is not ("$top" or "$skip" or "$select" or "$count" or "$skiptoken"))
                    return Failed(501, "This service does not know " + option);
            }
            IEnumerable<JsonObject> some = rows;
            if (Number("$skip") is { } skip)
                some = some.Skip(skip);
            if (Number("$top") is { } top)
                some = some.Take(top);
            var all = some.ToList();
            var from = Number("$skiptoken") ?? 0;
            var made = new JsonObject { ["@odata.context"] = root + "$metadata#" + set };
            if (request.Option("$count") == "true")
                made["@odata.count"] = rows.Length;
            var select = request.Option("$select")?.Split(',');
            made["value"] = new JsonArray([.. all.Skip(from).Take(page).Select(row => select == null ? row : new JsonObject(row.Where(p => select.Contains(p.Key)).Select(p => KeyValuePair.Create(p.Key, p.Value?.DeepClone()))))]);
            if (from + page < all.Count)
            {
                var others = request.Query.Where(q => q.Name != "$skiptoken").Select(q => $"{Uri.EscapeDataString(q.Name)}={Uri.EscapeDataString(q.Value)}");
                made["@odata.nextLink"] = $"{root}{parts[0]}?{string.Join('&', others.Append("$skiptoken=" + (from + page)))}";
            }
            return Json(made);

            int? Number(string option) => request.Option(option) is { } text ? int.Parse(text, CultureInfo.InvariantCulture) : null;
        }

        MashupWeb.Response One(string context, JsonObject row)
        {
            var made = new JsonObject { ["@odata.context"] = root + "$metadata#" + context };
            foreach (var (property, value) in row)
                made[property] = value?.DeepClone();
            return Json(made);
        }

        static JsonObject Listed(string name, string kind) => new() { ["name"] = name, ["kind"] = kind, ["url"] = name };
    }

    static MashupWeb.Response Json(JsonObject made, int status = 200) => new(status, Encoding.UTF8.GetBytes(made.ToJsonString()), ("Content-Type", "application/json; odata.metadata=minimal"), ("OData-Version", "4.0"));

    static MashupWeb.Response Failed(int status, string message) => Json(new() { ["error"] = new JsonObject { ["code"] = "x" + status, ["message"] = message } }, status);
}
