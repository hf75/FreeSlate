using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Calc;

// The fields of rich values: FIELDVALUE, and what files write for the notation =A1.Population.
static partial class Functions
{
    /// <summary>
    /// The functions that look at rich values or pass them on as they are (measured for every one of them); to all others
    /// an entity, a picture or a link is #VALUE!. The functions that decide themselves what they calculate (IF, LET) pass them too.
    /// </summary>
    static readonly string[] richly =
    [
        "ARRAYTOTEXT", "AVERAGEIF", "AVERAGEIFS", "BYCOL", "BYROW", "CELL", "CHOOSECOLS", "CHOOSEROWS", "COLUMNS", "COUNTIF", "COUNTIFS", "DROP", "ERROR.TYPE", "EXACT",
        "EXPAND", "FILTER", "GROUPBY", "HLOOKUP", "HSTACK", "HYPERLINK", "INDEX", "ISBLANK", "ISERR", "ISERROR", "ISLOGICAL", "ISNA", "ISNONTEXT", "ISNUMBER",
        "ISTEXT", "LOOKUP", "MAKEARRAY", "MAP", "MATCH", "MAXIFS", "MINIFS", "PIVOTBY", "REDUCE", "ROWS", "SCAN", "SORT", "SORTBY", "SUMIF", "SUMIFS", "TAKE", "TOCOL",
        "TOROW", "TRANSPOSE", "TRIMRANGE", "TYPE", "UNIQUE", "VALUETOTEXT", "VLOOKUP", "VSTACK", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH",
    ];

    /// <summary>The function files write for =A1.Population: _FV(A1,"Population"), with a third argument TRUE for =A1.[Population].</summary>
    public const string FieldNotation = "_FV";

    static void RegisterFields()
    {
        foreach (var name in richly)
            Known(name).Flags |= FunctionFlags.TakesRich;
        Set("FIELDVALUE", FieldValue, FunctionFlags.TakesErrors | FunctionFlags.TakesRich);
        Set(FieldNotation, FieldValue, FunctionFlags.TakesErrors | FunctionFlags.TakesRich);
    }

    /// <summary>
    /// FIELDVALUE(value, field name): the value of a field of an entity, or of a number, a text or a logical value that has
    /// fields; the name in either case, but to the letter otherwise (measured: " Name" and "Mayor.Age" are no fields).
    /// What has no such field is #FIELD!, whatever it is: a number, a text, an empty cell, an error too (measured:
    /// FIELDVALUE(1/0,"Name")); an error for the name is that error. A field of several values spills them; asked of
    /// several entities at once it gives the first of them for each (measured).
    /// </summary>
    static Value FieldValue(ref Args a)
    {
        var name = a.Text(1);
        if (a.Failed)
            return a.Failure;
        var value = a[0].IsReference || a[0].IsArray ? a.E.One(a[0]) : a[0];
        if (value.Rich is not { } rich || !rich.HasField(name))
            return Value.Of(new RichValue(RichStructure.FieldError, [(double)RichMaker.ErrorTypeOf(CellError.Field), name, 0.0], CellValue.From(CellError.Field)));
        var field = rich.Field(name);
        if (field.Rich is not { Kind: RichKind.Array } several)
            return Value.From(field);
        var values = new ArrayValue(several.Rows, several.Columns);
        for (var r = 0; r < several.Rows; r++)
        {
            for (var c = 0; c < several.Columns; c++)
                values[r, c] = Value.From(several[r, c]);
        }
        return Value.Of(values);
    }
}
