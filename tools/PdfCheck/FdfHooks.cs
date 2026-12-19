using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using FreeSlate;

// Protocol test only. Records order and hashes without evaluating programs.
sealed class FdfHooks(PdfDocument doc,string mode,CancellationTokenSource source) : IPdfActionHost
{
    readonly List<string> offered=[];
    readonly List<object> phases=[];
    public bool Allow(PdfActionNotice action)
    {
        offered.Add(action.Trigger);
        return action.Type=="JavaScript" && mode!="deny-"+action.Trigger;
    }
    public bool Handle(PdfActionRequest request)
    {
        string phase=request.Action.Trigger;
        bool reentered=false;
        try { doc.SetFieldValues("given",["not allowed"]); reentered=true; }
        catch (InvalidOperationException) {}
        phases.Add(new { Phase=phase, request.Name, Reentered=reentered,
            Current=doc.Fields.Single(f=>f.Name=="given").Values.FirstOrDefault(),
            Digest=Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(request.Script!))) });
        if (mode=="throw-"+phase) throw new InvalidDataException();
        if (mode=="cancel-"+phase) source.Cancel();
        return mode!="refuse-"+phase;
    }

    public static int Run(PdfDocument doc,string[] args)
    {
        using var source=new CancellationTokenSource();
        var host=new FdfHooks(doc,args[3],source);
        doc.SetFieldValues("given",["edited"]);
        string? failure=null;
        try
        {
            using var input=File.OpenRead(args[2]);
            var data=PdfFdfDocument.Open(input);
            if (args[3]=="passive") doc.ImportFdf(data);
            else doc.ImportFdf(data,host,source.Token);
        }
        catch (Exception ex) { failure=ex.GetType().Name; }
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            Failure=failure, Offered=host.offered, Phases=host.phases,
            Current=doc.Fields.Single(f=>f.Name=="given").Values.FirstOrDefault()
        }));
        return 0;
    }
}
