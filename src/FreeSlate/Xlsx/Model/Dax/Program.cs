namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// The measures of a model as formulas call them, each made ready when it is first called; for a query those it defines take the place of the
/// model's of the same name.
/// </summary>
sealed class Program
{
    public readonly ModelStore Store;

    readonly Dictionary<string, Measure> measures = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Variables a query defines for all its formulas.</summary>
    public readonly Dictionary<string, SharedVariable> Variables = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Tables a query defines, which stand for what their formulas give.</summary>
    public readonly Dictionary<string, SharedVariable> Tables = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Functions a query defines.</summary>
    public readonly Dictionary<string, FunctionSyntax> Functions = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether a formula used something the engine in Excel does not know yet.</summary>
    public bool Newer;

    public Program(ModelStore store)
    {
        Store = store;
        foreach (var table in store.Tables)
        {
            foreach (var measure in table.Table!.Measures)
                measures[measure.Name] = new Measure(measure.Name, table, measure.Formula, null) { Format = measure.Format };
        }
    }

    /// <summary>A measure a query defines: with the name of one of the model it stands for that one, in every formula.</summary>
    public void Define(string name, TableStore home, Syntax formula) => measures[name] = new Measure(name, home, null, formula);

    public Measure? Find(string name) => measures.GetValueOrDefault(name);

    /// <summary>A measure and what calculates it.</summary>
    public sealed class Measure(string name, TableStore home, string? text, Syntax? syntax)
    {
        public readonly string Name = name;
        public readonly TableStore Home = home;

        /// <summary>How its results are shown, as the model writes it.</summary>
        public string Format = "";

        Body? body;
        DaxException? error;
        bool open, isNewer;

        /// <summary>The formula made ready.</summary>
        /// <exception cref="DaxException">It cannot be: it is wrong, or calls itself.</exception>
        public Body Body(Program program)
        {
            program.Newer |= isNewer;
            if (body != null)
                return body;
            if (error != null)
                throw new DaxException(error.Error, error.Message, error.Position, error.Length).In(error.Object ?? $"[{Name}]");
            if (open)
                throw new DaxException(DaxError.Circle, $"The measure [{Name}] needs its own result.");
            open = true;
            var before = program.Newer;
            program.Newer = false;
            try
            {
                var binder = new Binder(program, Home);
                return body = binder.Finish(binder.Scalar(syntax ?? DaxParser.Formula(text!)), $"[{Name}]");
            }
            catch (DaxException e)
            {
                error = e.In($"[{Name}]");
                throw;
            }
            finally
            {
                open = false;
                isNewer = program.Newer;
                program.Newer |= before;
            }
        }
    }
}

/// <summary>Something a query defines once for all its formulas: the place where its value is kept, and what gives it.</summary>
sealed class SharedVariable(int place, Node value)
{
    public readonly int Place = place;
    public readonly Node Value = value;
}
