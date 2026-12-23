namespace FreeSlate.Vba;

/// <summary>
/// Errors that objects tell by numbers of the system's where a program calls a member by its name (an object declared As Object, CallByName): it sees numbers of the language then, while a call whose
/// member was known when the program was compiled gives the number itself. Measured with shapes: the same call is −2147024809 with a variable As Shape and 5 with one As Object.
/// </summary>
static class LateErrors
{
    /// <summary>The number a program sees for one of the system's; others stay what they are.</summary>
    static int Number(int number) => number switch
    {
        unchecked((int)0x80070057) => VbaErrors.InvalidCall,
        unchecked((int)0x80070005) => VbaErrors.PermissionDenied,
        unchecked((int)0x80004005) => VbaErrors.Automation,
        _ => number,
    };

    public static bool IsOther(VbaException e) => e.Number < 0 && Number(e.Number) != e.Number;

    public static VbaException Of(VbaException e) => new(Number(e.Number), inner: e);
}
