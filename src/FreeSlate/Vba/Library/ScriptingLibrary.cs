namespace FreeSlate.Vba.Library;

static class ScriptingLibrary
{
    public static readonly VbaLibrary Library = new("Scripting", l => { }, "Microsoft Scripting Runtime");
}
