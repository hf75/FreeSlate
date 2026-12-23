namespace FreeSlate.Vba.Library;

static class StreamLibrary
{
    public static readonly VbaLibrary Library = new("ADODB", l => { }, "Microsoft ActiveX Data Objects 6.1 Library");
}
