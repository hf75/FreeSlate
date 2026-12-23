namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>The words that mean something to the language itself.</summary>
enum DaxWord : byte
{
    None,
    Var,
    Return,
    Define,
    Measure,
    Column,
    Table,
    Function,
    Evaluate,
    Order,
    By,
    Asc,
    Desc,
    Start,
    At,
    In,
    Not,
    True,
    False,
    With,
    Visual,
    Shape,
    Axis,
    Rows,
    Columns,
    Group,
    Total,
    Densify,
    RowPages,
}

static class DaxWords
{
    static readonly Dictionary<string, DaxWord> words = new(StringComparer.OrdinalIgnoreCase)
    {
        ["VAR"] = DaxWord.Var, ["RETURN"] = DaxWord.Return, ["DEFINE"] = DaxWord.Define, ["MEASURE"] = DaxWord.Measure,
        ["COLUMN"] = DaxWord.Column, ["TABLE"] = DaxWord.Table, ["FUNCTION"] = DaxWord.Function, ["EVALUATE"] = DaxWord.Evaluate,
        ["ORDER"] = DaxWord.Order, ["BY"] = DaxWord.By, ["ASC"] = DaxWord.Asc, ["DESC"] = DaxWord.Desc,
        ["START"] = DaxWord.Start, ["AT"] = DaxWord.At, ["IN"] = DaxWord.In, ["NOT"] = DaxWord.Not,
        ["TRUE"] = DaxWord.True, ["FALSE"] = DaxWord.False, ["WITH"] = DaxWord.With, ["VISUAL"] = DaxWord.Visual,
        ["SHAPE"] = DaxWord.Shape, ["AXIS"] = DaxWord.Axis, ["ROWS"] = DaxWord.Rows, ["COLUMNS"] = DaxWord.Columns,
        ["GROUP"] = DaxWord.Group, ["TOTAL"] = DaxWord.Total, ["DENSIFY"] = DaxWord.Densify, ["ROWPAGES"] = DaxWord.RowPages,
    };

    public static DaxWord Of(ReadOnlySpan<char> word) => words.GetAlternateLookup<ReadOnlySpan<char>>().TryGetValue(word, out var known) ? known : DaxWord.None;

    /// <summary>
    /// What the engine in Excel takes for words of its languages, DAX and MDX and that of its queries for data mining. Measured with a variable of each
    /// name, of 984 words that are functions or reserved in one of these languages: many a function is not among them, so that formulas have variables
    /// called Year, Today or Product.
    /// </summary>
    static readonly HashSet<string> reserved = new("""
        absolute action add addcalculatedmembers addcolumns after aggregate all allexcept allmembers allnoblankrow allselected alter ancestor ancestors and as asc ascendants at
        average averagea averagex avg axis basc bdesc before before_and_after begin binary blank boolean bottomcount bottompercent bottomsum by cache calculate calculatetable
        calculation calculationcurrentpass calculationpassvalue calculations call case catalog cell chapters children clear close closingbalancemonth closingbalancequarter
        closingbalanceyear closingperiod coalesceempty column columns commit condition contains correlation count counta countax countblank countrows countx cousin covariance
        covariancen create crossjoin cube current currentcube currentmember customdata datatable date datesbetween datesinperiod datesmtd datesqtd datesytd default_member
        defaultmember define delete dense desc descendants description dimension dimensions distinct distinctcount divide double drilldownlevel drilldownlevelbottom
        drilldownleveltop drilldownmember drilldownmemberbottom drilldownmembertop drilluplevel drillupmember drop dynamic earlier earliest else empty end endofmonth endofquarter
        endofyear error evaluate except excludeempty exists extract false filter firstchild firstdate firstnonblank firstsibling for freeze from generate generateall global group
        grouping hasonefilter hasonevalue having head hidden hierarchize hierarchy if iif in includeempty insert intersect into is isancestor isempty isfiltered isgeneration
        isleaf issibling issubtotal item join keepfilters key kpi lag language lastchild lastdate lastnonblank lastperiods lastsibling lead leaves level levels linkmember
        linregintercept linregpoint linregr2 linregslope linregvariance log lookupcube lookupvalue max maxa maxx measure median member members membertostr min mina minx model mtd
        name nametoset natural nest nextday nextmember nextmonth nextquarter nextyear no_properties non nonemptycrossjoin not not_related_to_facts null of on open
        openingbalancemonth openingbalancequarter openingbalanceyear openingperiod openquery openrowset or order pages parallelperiod parent pass path pathcontains pathitem
        pathitemreverse pathlength percent periodstodate post predict previousday previousmonth previousquarter previousyear prevmember properties property qtd rank rankx read
        recursive related relatedtable relative return returns rollback rollup rollupchildren rollupgroup root row rows sameperiodlastyear scope sections select self
        self_and_after self_and_before self_before_after sequence session set settoarray settostr shape skip start startofmonth startofquarter startofyear statement static stddev
        stddevp stdev stdevp storage stripcalculatedmembers strtomember strtoset strtotuple strtoval strtovalue structure subset sum summarize sumx switch table tail text then
        this to toggledrillstate top topcount topn toppercent topsum totalmtd totalqtd totals totalytd tran transaction true tupletostr type under union unique uniquename update
        url use use_equal_allocation use_weighted_allocation use_weighted_increment userelationship username using validmeasure value values var variance variancep varp visual
        visualtotals when where with work write wtd xor ytd
        """.Split([' ', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries), StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether no variable can have the name.</summary>
    public static bool IsReserved(string name) => reserved.Contains(name);

    /// <summary>Whether a table of the name can stand without quotation marks (measured).</summary>
    /// <param name="alone">Whether no column follows: COUNTROWS(Date) can be read, SUM(Date[Day]) wants 'Date'[Day].</param>
    public static bool IsPlain(string name, bool alone) => !reserved.Contains(name) || name.ToUpperInvariant() switch
    {
        "RETURNS" => true,
        "DATE" or "TEXT" or "DOUBLE" or "BOOLEAN" or "LOG" => alone,
        _ => false,
    };
}
