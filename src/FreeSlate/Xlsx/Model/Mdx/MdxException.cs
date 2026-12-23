namespace FreeSlate.Xlsx.Model;

/// <summary>An expression or a query in MDX that has no answer: it is none, names something the model does not have, or a measure in it fails.</summary>
public sealed class MdxException : Exception
{
    /// <param name="message">What is wrong, in English.</param>
    /// <param name="position">Where in the text the fault is, counted from 0; -1 where that is not known.</param>
    /// <param name="inner">What led to it.</param>
    public MdxException(string message, int position = -1, Exception? inner = null) : base(message, inner) => Position = position;

    /// <summary>Where in the text the fault is, counted from 0; -1 where that is not known.</summary>
    public int Position { get; }

    /// <summary>Whether something is named that the model does not have, or no longer.</summary>
    public bool IsMissing { get; internal init; }

    /// <summary>What went wrong when a measure was calculated; null for other faults.</summary>
    public DaxException? Measure => InnerException as DaxException;

    /// <summary>Whether two members of one hierarchy were to be in a tuple: cube functions have an error of their own for it.</summary>
    internal bool IsTwice { get; init; }

    /// <summary>Whether a limit was passed: then nothing goes on, while other faults are those of a single cell.</summary>
    internal bool IsLimit { get; init; }
}
