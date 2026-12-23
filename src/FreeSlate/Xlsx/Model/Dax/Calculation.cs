namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>Columns and tables of the model that formulas give.</summary>
static class Calculation
{
    /// <summary>The values a formula gives for the rows of a table, as the data of a column.</summary>
    /// <param name="isLookedAt">Whether only the formula is of interest: then all values are blanks.</param>
    public static ModelData Column(Program program, Run run, TableStore table, Syntax formula, string name, bool isLookedAt = false)
    {
        var binder = new Binder(program, table) { Calculated = table };
        try
        {
            var value = binder.Over(Schema.Of(table), out var place, () => binder.Scalar(formula));
            if (value.Type.Column() is not { } type)
                throw new DaxException(DaxError.Meaning, "The values of a column are of one type, but the formula gives several.", formula.Start, formula.Length);
            if (isLookedAt)
                return ModelData.From(type, Enumerable.Repeat(ModelValue.Blank, table.Rows));
            var body = binder.Finish(value, name);
            var frame = new Frame(run, body.Rows, body.Variables);
            var all = new FilterContext(program.Store, [], null);
            var values = value.Values(RowBlock.Over(frame, all, place, TableValue.Of(table, null, all)));
            return ModelData.From(type, values.Select(v => Fit(v, type, run)));
        }
        catch (DaxException e)
        {
            throw e.In(name);
        }
    }

    /// <summary>The columns of the table a formula gives, with their names.</summary>
    public static (string Name, ModelData Data)[] Table(Program program, Run run, Syntax formula, string name)
    {
        var binder = new Binder(program, null);
        try
        {
            var table = binder.Table(formula);
            var body = binder.Finish(table, name);
            var rows = table.Evaluate(new Frame(run, body.Rows, body.Variables), new FilterContext(program.Store, [], null));
            var columns = new (string, ModelData)[table.Schema.Columns.Length];
            for (var c = 0; c < columns.Length; c++)
            {
                var info = table.Schema.Columns[c];
                if (info.Type.Column() is not { } type)
                    throw new DaxException(DaxError.Meaning, $"The column {info.Name} has values of several types.", formula.Start, formula.Length);
                var vector = rows.Columns[c];
                columns[c] = (info.Name, ModelData.From(type, Enumerable.Range(0, rows.Count).Select(row => Fit(vector[row], type, run))));
            }
            return columns;
        }
        catch (DaxException e)
        {
            throw e.In(name);
        }
    }

    /// <summary>A value of the type a column keeps; numbers that are none are blanks there.</summary>
    static ModelValue Fit(in ModelValue value, ModelType type, Run run) =>
        value.IsBlank ? default : value.Type == type ? value : Conversion.To(value, DaxTypes.Of(type), run);
}
