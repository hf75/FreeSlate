using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Evaluate one ISO 32000 function object in the active revision.
    /// Each row supplies the inputs to one independent invocation. The returned
    /// numbers include function domain and range clipping, before conversion
    /// to any particular colour space or device. Requires extraction rights.</summary>
    public IReadOnlyList<double[]> EvaluateFunction(int objectNumber,IReadOnlyList<double[]> inputs,
        CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(inputs);
        CheckExtraction();
        cancellationToken.ThrowIfCancellationRequested();
        if (file.ActiveObject(objectNumber) is not Dict fn || fn.Get("FunctionType")==null)
            throw new ArgumentException("Expected a PDF function object.",nameof(objectNumber));
        return new PdfFunctions(file).Sample(fn,inputs,cancellationToken);
    }
}
