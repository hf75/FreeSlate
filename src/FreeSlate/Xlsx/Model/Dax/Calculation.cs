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

    /// <summary>What a calculation of a visual gives for each of its cells, and how it is shown: the filters are those of the cell, and no row is at hand.</summary>
    public static (ModelData Data, string Format) Cells(Program program, Run run, Visual visual, Syntax formula, string name, bool isLookedAt)
    {
        var binder = new Binder(program, visual.Table) { Calculated = visual.Table, Visual = visual };
        try
        {
            var value = binder.Over(visual.Places.Schema, out var place, () => new CalculateNode(binder.Change([]), binder.Inside(() => binder.Scalar(formula))));
            var values = new ModelValue[visual.Table.Rows];
            if (!isLookedAt)
            {
                var body = binder.Finish(value, name);
                var (frame, all) = (new Frame(run, body.Rows, body.Variables), new FilterContext(program.Store, [], null));
                values = value.Values(RowBlock.Over(frame, all, place, visual.Places.Evaluate(frame, all)));
            }
            return (Data(value.Type, values, formula, run), value.Format);
        }
        catch (DaxException e)
        {
            throw e.In(name);
        }
    }

    /// <summary>What a formula gave as a table whose columns are its own.</summary>
    public static MadeTable Made(string name, Schema schema, TableValue rows, Syntax formula, Run run)
    {
        var columns = new List<MadeColumn>();
        for (var c = 0; c < schema.Columns.Length; c++)
        {
            var (info, vector) = (schema.Columns[c], rows.Columns[c]);
            if (columns.Exists(o => DataModel.Same(o.Name, info.Name)))
                throw new DaxException(DaxError.Name, $"The table has two columns of the name {info.Name}.", formula.Start, formula.Length);
            var values = new ModelValue[rows.Count];
            vector.Read(null, values);
            columns.Add(new MadeColumn(info.Name, Data(info.Type, values, formula, run), info.Format));
        }
        return new MadeTable(name, rows.Count, [.. columns]);
    }

    /// <summary>The values of a column of a query. Where the formula could give several types it is the one they have.</summary>
    static ModelData Data(DaxType type, ModelValue[] values, Syntax formula, Run run)
    {
        if (type.Column() is not { } own)
        {
            var types = values.Where(v => !v.IsBlank).Select(v => v.Type).Distinct().Take(2).ToArray();
            own = types.Length < 2 ? types.FirstOrDefault() : throw new DaxException(DaxError.Meaning, "The values of a column are of one type, but the formula gives several.", formula.Start, formula.Length);
        }
        return ModelData.From(own, values.Select(v => Fit(v, own, run)));
    }

    /// <summary>A value of the type a column keeps; numbers that are none are blanks there.</summary>
    static ModelValue Fit(in ModelValue value, ModelType type, Run run) =>
        value.IsBlank ? default : value.Type == type ? value : Conversion.To(value, DaxTypes.Of(type), run);
}
