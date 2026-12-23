using System.Runtime.InteropServices;
using FreeSlate.Xlsx.Model.Storage;

namespace FreeSlate.Xlsx.Model;

/// <summary>
/// The values of a column, one for each row of its table. Each distinct value is kept once, and for each row where among them
/// its value stands: columns of millions of rows mostly have few distinct ones, and what filters or groups looks at these.
/// </summary>
public sealed class ModelData
{
    readonly int[] codes;
    readonly ModelValue[] distinct;

    ModelData(ModelType type, int[] codes, ModelValue[] distinct) => (Type, this.codes, this.distinct) = (type, codes, distinct);

    public ModelType Type { get; }

    /// <summary>How many rows there are.</summary>
    public int Count => codes.Length;

    /// <summary>The value of a row, counted from 0.</summary>
    public ModelValue this[int row] => distinct[codes[row]];

    /// <summary>For each row the place of its value in <see cref="Distinct"/>.</summary>
    public ReadOnlySpan<int> Codes => codes;

    /// <summary>The distinct values: a blank first, whether a row has one or not, then the others in the order in which the rows bring them.</summary>
    public ReadOnlySpan<ModelValue> Distinct => distinct;

    /// <summary>The same as arrays, for those who only read them.</summary>
    internal int[] CodeArray => codes;

    internal ModelValue[] DistinctArray => distinct;

    /// <summary>Whether a row has no value.</summary>
    public bool HasBlank => codes.AsSpan().Contains(0);

    /// <summary>A column without rows.</summary>
    public static ModelData Empty(ModelType type) => new(type, [], [ModelValue.Blank]);

    /// <summary>A column of the values given; each is of the type or a blank.</summary>
    /// <exception cref="ArgumentException">A value is of another type.</exception>
    public static ModelData From(ModelType type, IEnumerable<ModelValue> values)
    {
        ArgumentNullException.ThrowIfNull(values);
        var builder = new Builder(type);
        foreach (var value in values)
            builder.Add(value);
        return builder.ToData();
    }

    /// <summary>A column whose distinct values and places are there already, as a file keeps them. The blank is the first of the distinct ones.</summary>
    /// <exception cref="ArgumentException">The first distinct value is no blank, or a place is outside.</exception>
    internal static ModelData From(ModelType type, int[] codes, ModelValue[] distinct)
    {
        if (distinct.Length == 0 || !distinct[0].IsBlank)
            throw new ArgumentException("The first of the distinct values is the blank.", nameof(distinct));
        foreach (var code in codes)
        {
            if ((uint)code >= (uint)distinct.Length)
                throw new ArgumentException("A row has a place outside the distinct values.", nameof(codes));
        }
        return new ModelData(type, codes, distinct);
    }

    /// <summary>
    /// The values as the engine behind Excel keeps them once it has loaded them: texts without blanks at their end, and of those that differ in the
    /// case of letters only the one that comes first ("Pen" for "pen" too).
    /// </summary>
    /// <param name="calculated">Whether a formula gives them: those texts keep the blanks at their end (measured: Items[Name] &amp; " " is "Pen ").</param>
    internal ModelData Loaded(bool calculated = false)
    {
        if (Type is not (ModelType.Text or ModelType.DecimalNumber or ModelType.Date))
            return this;
        var known = Type == ModelType.Text ? new HashSet<ModelValue>(distinct.Length) : null;
        foreach (var value in distinct.AsSpan(1))
        {
            var (kept, key) = ColumnNumbers.Kept(value, !calculated);
            if (kept != value || known?.Add(key) == false)
                return ColumnNumbers.Of(this, !calculated).ToData();
        }
        return this;
    }

    /// <summary>Collects the values of a column row by row.</summary>
    public sealed class Builder(ModelType type)
    {
        readonly List<int> codes = [];
        readonly List<ModelValue> distinct = [ModelValue.Blank];
        readonly Dictionary<ModelValue, int> places = [];

        public int Count => codes.Count;

        public void Add(ModelValue value)
        {
            if (value.IsBlank)
            {
                codes.Add(0);
                return;
            }
            if (value.Type != type)
                throw new ArgumentException($"A value of type {value.Type} in a column of type {type}.", nameof(value));
            ref var place = ref CollectionsMarshal.GetValueRefOrAddDefault(places, value, out var known);
            if (!known)
            {
                place = distinct.Count;
                distinct.Add(value);
            }
            codes.Add(place);
        }

        public ModelData ToData() => new(type, [.. codes], [.. distinct]);
    }
}
