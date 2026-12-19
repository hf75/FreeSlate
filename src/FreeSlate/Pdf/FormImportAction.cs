namespace FreeSlate;

/// <summary>Local representations recognized by the built-in form data readers.</summary>
public enum PdfFormDataFormat { Fdf, Xfdf }

public sealed partial class PdfDocument
{
    // An action names a source, never its credentials or an authorization to
    // fetch it. The application supplies the data after dispatch returns.
    void CheckImportRequest(PdfActionRequest request, bool modernFormat)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(request);
        if (request.Action?.Type != "ImportData" || string.IsNullOrEmpty(request.File))
            throw new ArgumentException("Expected a PDF import-data request with a file specification.",nameof(request));
        if (inActionCallback) throw new InvalidOperationException("Apply the form import after dispatch.");
        if (!AccessRights.CanFillForms) throw new UnauthorizedAccessException("PDF permissions prohibit form filling.");
        if (modernFormat && Version != "2.0")
            throw new NotSupportedException("A legacy import-data action specifies FDF.");
    }

    /// <summary>Complete an accepted import-data request using caller-supplied
    /// bytes. Only field values are applied. The input is left open and no
    /// address, script, attachment or launch instruction is activated.</summary>
    public void ApplyImportData(PdfActionRequest request,Stream input,PdfFormDataFormat format)
    {
        ArgumentNullException.ThrowIfNull(input);
        CheckImportRequest(request,format!=PdfFormDataFormat.Fdf);
        switch (format)
        {
            case PdfFormDataFormat.Fdf: ReadFdf(input); break;
            case PdfFormDataFormat.Xfdf: ReadXfdf(input); break;
            default: throw new ArgumentOutOfRangeException(nameof(format));
        }
    }

    /// <summary>PDF 2.0 also allows a format decoded by the host. Pass its
    /// qualified names and lists of plain values. As with FDF the entire
    /// update is rejected on failure, including a failure of a later field.</summary>
    public void ApplyImportData(PdfActionRequest request,IReadOnlyDictionary<string,IReadOnlyList<string>> values)
    {
        ArgumentNullException.ThrowIfNull(values);
        CheckImportRequest(request,true);
        if (values.Count>65536) throw new InvalidDataException("Too many imported fields.");
        var updates = new List<PdfFdfField>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        var unchanged = new PdfFdfFlagChange(null,0,0);
        int budget = 32_000_000;
        foreach (var (key,items) in values)
        {
            if (string.IsNullOrEmpty(key) || key.Length>65536 || !names.Add(key) ||
                updates.Count>=65536 || items is not { Count: >=0 and <=65536 } ||
                (budget-=key.Length+items.Count+1)<0)
                throw new InvalidDataException("Invalid imported field.");
            var text = new string[items.Count];
            for (int i=0; i<text.Length; i++)
            {
                if (items[i] is not { Length: <=1048576 } item || (budget-=item.Length)<0)
                    throw new InvalidDataException("Invalid imported value.");
                text[i] = item;
            }
            updates.Add(new(key,text,null,unchanged,unchanged,null));
        }
        ImportFdfValues(updates);
    }
}
