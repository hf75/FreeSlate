namespace FreeSlate.Mashup;

/// <summary>
/// The names this Excel's library has and this one has no function for: a formula may name them, their types are known, and
/// a call is an error that says what is missing. It comes first of all groups, so a group that makes one of them replaces
/// what stands here. The signatures are Excel's answers (questions/m/signatures.txt).
/// </summary>
static class MissingLibrary
{
    public static void Add(LibraryBuilder to)
    {
        foreach (var line in Signatures.AsSpan().EnumerateLines())
        {
            var end = line.IndexOf('(');
            to.Missing(line[..end].ToString(), line[end..].ToString());
        }
        Names(to);
    }

    /// <summary>What the functions of tables, web pages and databases are given as choices, and some types.</summary>
    static void Names(LibraryBuilder to)
    {
        to.Choices("JoinKind", "Inner", "LeftOuter", "RightOuter", "FullOuter", "LeftAnti", "RightAnti", "LeftSemi", "RightSemi");
        to.Choices("JoinSide", "Left", "Right");
        to.Choices("JoinAlgorithm", "Dynamic", "PairwiseHash", "SortMerge", "LeftHash", "RightHash", "LeftIndex", "RightIndex");
        to.Choices("GroupKind", "Local", "Global");
        to.Choices("RankKind", "Competition", "Dense", "Ordinal");
        to.Choices("ExtraValues", "List", "Error", "Ignore");
        to.Choices("LimitClauseKind", "None", "Top", "LimitOffset", "Limit", "AnsiSql2008");
        to.Choices("AccessControlKind", "Deny", "Allow");
        to.Choices("SapHanaDistribution", "Off", "Connection", "Statement", "All");
        to.Choices("SapHanaRangeOperator", "GreaterThan", "LessThan", "GreaterThanOrEquals", "LessThanOrEquals", "Equals", "NotEquals");
        to.Choices("SapBusinessWarehouseExecutionMode", ("BasXml", 64), ("BasXmlGzip", 65), ("DataStream", 66));
        foreach (var method in (string[])["Get", "Post", "Put", "Patch", "Delete", "Head"])
            to.Value("WebMethod." + method, MText.Of(method.ToUpperInvariant()));
        to.Value("WebMethod.Type", MType.Text);
        to.Value("ODataOmitValues.Nulls", MText.Of("nulls"));
        to.Value("ODataOmitValues.Type", MType.Text);
        to.Value("Certificate.Type", MType.Text);
        to.Value("AccessControlEntry.Type", LibraryBuilder.Type("[AccessControlKind = number, Action = function, Condition = function (context as [IdentityProvider = function () as any, User = [IdentityProvider = function () as any, Token = any], ActionArguments = list]) as logical]"));
        to.Value("AccessControlEntry.ConditionContextType", LibraryBuilder.Type("[IdentityProvider = function () as any, User = [IdentityProvider = function () as any, Token = any], ActionArguments = list]"));
        to.Value("Identity.Type", LibraryBuilder.Type("[IdentityProvider = function () as any, Token = any]"));
        to.Value("IdentityProvider.Type", LibraryBuilder.Type("function () as any"));
        // Excel has these names too, and nothing behind them.
        foreach (var name in (string[])["Excel.RichDocument", "Office.InferChartPropertiesGenerator", "PowerPoint.Presentation"])
            to.Value(name, MNull.Value);
    }

    const string Signatures = """
        OData.Feed(serviceUri as text, optional headers as nullable record, optional options as any) as any
        Pdf.Tables(pdf as binary, optional options as nullable [optional Implementation = nullable text, optional StartPage = nullable Int32.Type, optional EndPage = nullable Int32.Type, optional MultiPageTables = nullable logical, optional EnforceBorderLines = nullable logical]) as table [Id = text, Name = text, Kind = text, Data = table] key Id
        SqlExpression.ToExpression(sql as text, environment as record) as text
        Value.Firewall(key as text) as any
        """;
}
