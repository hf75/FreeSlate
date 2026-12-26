namespace FreeSlate.Vba;

/// <summary>
/// Errors that objects tell by numbers of the system's where a program calls a member with CallByName: it sees numbers of the language then, while a call written in the program gives the number itself,
/// whether the member was known when it was compiled or not. Measured with shapes, charts and their parts: the same call is −2147024809 for a variable As Shape and one As Object, and 5 with
/// CallByName. So do the objects of Excel and of the library its programs share; those of other libraries give the system's number both ways (measured with the lists of dialogs and with streams), and so
/// do the parts of XML (CustomXMLPart and what belongs to it, measured), though they are of the shared library.
/// </summary>
static class LateErrors
{
    /// <summary>The number a program sees for one of the system's; others stay what they are.</summary>
    static int Number(int number) => number switch
    {
        unchecked((int)0x80070057) => VbaErrors.InvalidCall,
        unchecked((int)0x80070005) => VbaErrors.PermissionDenied,
        // Whatever else the system says is an error of automation: not found, no such documents, no such types of content.
        unchecked((int)0x80004005) or unchecked((int)0x80070490) or unchecked((int)0x80041050) or unchecked((int)0x80041403) => VbaErrors.Automation,
        _ => number,
    };

    public static bool IsOther(VbaException e, VbaObject target) => e.Number < 0 && Number(e.Number) != e.Number && target.Type.Library?.Name is "Excel" or "Office" && !target.Type.Name.StartsWith("CustomXML", StringComparison.Ordinal);

    public static VbaException Of(VbaException e) => new(Number(e.Number), inner: e);
}
