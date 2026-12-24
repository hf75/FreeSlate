using System.Text;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// What addresses and files gave formulas (WEBSERVICE, IMPORTTEXT). The engine reads none itself: the sources of the workbook's connections do, as for queries.
/// </summary>
sealed class WebAnswers(Workbook book, OutsideValues outside, Answers answers)
{
    // How many sources there were when formulas asked last, and what they show while there is none.
    int sources;
    readonly OutsideValue nobody = new(Value.BadValue) { Lasting = true };

    /// <summary>The value a formula asks for; null where no source could answer and the file has a value for the formula to keep.</summary>
    /// <param name="key">What is one answer however many formulas want it.</param>
    /// <param name="function">The function that asks, which the sources are told.</param>
    /// <param name="made">Makes the value of what a source gave.</param>
    /// <param name="none">The value where none gave anything.</param>
    public Value? Read(Evaluator evaluator, object key, string function, string address, Func<byte[], Value> made, Value none)
    {
        if (sources > 0)
            return answers.Read(evaluator, key, cancel => Ask([.. book.Connections.Sources], function, address, made, none, cancel));
        var kept = !outside.Alone(evaluator);
        outside.Read(evaluator, kept ? outside.Kept : nobody);
        return kept ? (Value?)null : none;
    }

    static async ValueTask<Value> Ask(IConnectionSource[] sources, string function, string address, Func<byte[], Value> made, Value none, CancellationToken cancel)
    {
        var request = new ConnectionRequest(null, address, "", []) { Function = function };
        try
        {
            foreach (var source in sources)
            {
                if (await source.Fetch(request, cancel).ConfigureAwait(false) is { } answer)
                    return made(answer);
            }
        }
        catch (Exception)
        {
            // Whatever went wrong on the way: there is no answer (measured with addresses nobody answers for).
        }
        return none;
    }

    /// <summary>An answer as a text; #VALUE! where it is longer than a cell may hold (documented).</summary>
    public static Value Text(byte[] answer)
    {
        using var reader = new StreamReader(new MemoryStream(answer), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        var text = reader.ReadToEnd();
        return text.Length > Operators.LongestText ? Value.BadValue : Value.Of(text);
    }

    /// <summary>Notices sources that came or went: formulas nobody answered before ask again.</summary>
    public void Look()
    {
        if (sources == book.Connections.Sources.Count)
            return;
        if (sources == 0)
        {
            outside.Renewed(outside.Kept);
            outside.Renewed(nobody);
        }
        sources = book.Connections.Sources.Count;
    }
}
