namespace FreeSlate;

/// <summary>Catalog MarkInfo, ISO 32000-1 Table 321 and ISO 32000-2
/// Table 353. Declared flags retain explicit false. Missing flags have
/// no declaration and default to false. These are author declarations,
/// independent of the result of a structure validation.</summary>
public sealed record PdfMarkInformation(bool Present,bool? DeclaredMarked,
    bool? DeclaredUserProperties,bool? DeclaredSuspects)
{
    public bool Marked => DeclaredMarked ?? false;
    public bool UserProperties => DeclaredUserProperties ?? false;
    /// <summary>Reports the author's flag even in PDF 2.0, where it is
    /// deprecated. A true value can indicate uncertain logical order.</summary>
    public bool Suspects => DeclaredSuspects ?? false;
}

public sealed partial class PdfDocument
{
    /// <summary>Read the original mark information dictionary. A malformed
    /// value has no usable declaration. Validation reports its type error.</summary>
    public PdfMarkInformation MarkInformation
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            var info=file.Dictionary(file.Catalog.Get("MarkInfo"));
            if (info==null || info.Stream!=null) return new(false,null,null,null);
            bool? Flag(string name)=>file.Resolve(info.Get(name)) as bool?;
            return new(true,Flag("Marked"),Flag("UserProperties"),Flag("Suspects"));
        }
    }
}
