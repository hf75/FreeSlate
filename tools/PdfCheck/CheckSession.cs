using System.Text;
using System.Text.Json;

// Test-only worker. Each operation reads a PDF and at most one local JSON request.
// Call the ordinary CLI implementation for each job so streams and documents
// are reopened even when a test rewrites its input at the same path.
static class CheckSession
{
    // The test runner supplies no output path. A single ordinary 72 dpi
    // display job can return the three artefacts through the same pipe.
    internal sealed class Payload
    {
        internal byte[] Png=[], Json=[], Html=[];
        internal byte[]? Revision;
    }

    static bool Allowed(string[]? job)
    {
        if (job is not [_,_,..] || job.Any(x=>x==null) || job.Length>128 ||
            !Path.IsPathFullyQualified(job[1]) || !File.Exists(job[1])) return false;
        if (job is ["validate" or "requirements" or "history",_] or ["history",_,"--validate"]) return true;
        if (job[0] is "items" or "comments" or "links" or "bookmarks" or "controls" or "settings")
            return job.Skip(2).All(value=>int.TryParse(value,out int page) && page>0);
        if (job[0]=="versions") return job.Length is 3 or 4 && Path.IsPathFullyQualified(job[2]) && File.Exists(job[2]);
        // The replay host only records requests. The two-document target
        // option and the rasterizing transition command stay out of process.
        if (job is ["replay",_,_,_,..]) return job.All(value=>!value.StartsWith("--",StringComparison.Ordinal));
        if (job is ["check-page",_,var number]) return int.TryParse(number,out int n) && n>0;
        if (job is ["structure-layout" or "check-revision" or "check-full-copy" or "check-edit" or "check-word" or "check-workbook" or "check-slides",_,var layout])
            return Path.IsPathFullyQualified(layout) && File.Exists(layout) &&
                string.Equals(Path.GetExtension(layout),".json",StringComparison.OrdinalIgnoreCase);
        if (job[0]!="inspect") return false;
        int i=job.Length>2 && int.TryParse(job[2],out _) ? 3 : 2;
        while (i<job.Length)
        {
            // Restrict both the option and its arity. No file options,
            // external inputs, profiles, credentials or export commands.
            int count=job[i++] switch
            {
                "--assistive" or "--expand" => 0,
                "--reset" or "--areas" or "--lang" or "--visible-pages" or "--config" or "--usage" or
                    "--zoom" or "--layer-name" or "--layer-title" or "--layer-org" => 1,
                "--layer" or "--activate-layer" or "--activate" or "--set" or "--select" or
                    "--edit" or "--edit-selection" or "--preview-edit" or "--rich" => 2,
                "--input" or "--note" or "--appearance" or "--event" => 3,
                _ => -1
            };
            if (count<0 || i+count>job.Length) return false;
            while (count-->0) if (job[i++].StartsWith("--",StringComparison.Ordinal)) return false;
        }
        return true;
    }

    internal static int Serve(Func<string[],Payload?,int> run)
    {
        var stdout=Console.Out;
        var stderr=Console.Error;
        using var wire=new BinaryWriter(Console.OpenStandardOutput(),Encoding.UTF8,leaveOpen:true);
        while (Console.ReadLine() is { } line)
        {
            using var output=new StringWriter(stdout.FormatProvider);
            using var error=new StringWriter(stderr.FormatProvider);
            int code;
            Payload? page=null;
            try
            {
                var job=JsonSerializer.Deserialize<string[]>(line);
                if (job==null || !Allowed(job))
                    throw new ArgumentException("Expected a read-only document probe.");
                if (job[0]=="check-page")
                {
                    page=new();
                    job=["render",job[1],"-","72",job[2],"--check-view"];
                }
                else if (job[0]=="check-revision")
                {
                    page=new();
                    job=["amend",job[1],"-",job[2]];
                }
                else if (job[0]=="check-full-copy")
                {
                    page=new();
                    job=["full-copy",job[1],"-",job[2]];
                }
                else if (job[0]=="check-edit")
                {
                    page=new();
                    job=["edit",job[1],"-",job[2]];
                }
                else if (job[0]=="check-word")
                {
                    page=new();
                    job=["word",job[1],"-",job[2]];
                }
                else if (job[0]=="check-workbook")
                {
                    page=new();
                    job=["workbook",job[1],"-",job[2]];
                }
                else if (job[0]=="check-slides")
                {
                    page=new();
                    job=["slides",job[1],"-",job[2]];
                }
                Console.SetOut(output);
                Console.SetError(error);
                try { code=run(job,page); }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // The CLI lets some rejected commands exit unhandled.
                    // Retry those separately with the exact process semantics.
                    code=int.MinValue;
                }
            }
            catch (Exception ex) when (ex is ArgumentException or JsonException)
            {
                code=2;
                error.WriteLine(ex.Message);
            }
            finally
            {
                Console.SetOut(stdout);
                Console.SetError(stderr);
            }
            byte[] result=Encoding.UTF8.GetBytes(output.ToString());
            byte[] detail=Encoding.UTF8.GetBytes(error.ToString());
            wire.Write(code);
            wire.Write(result.Length);
            wire.Write(detail.Length);
            wire.Write(result);
            wire.Write(detail);
            if (page?.Revision is { } revision && code==0)
            {
                wire.Write(revision.Length);
                wire.Write(revision);
            }
            else if (page!=null && code==0)
            {
                wire.Write(page.Png.Length);
                wire.Write(page.Json.Length);
                wire.Write(page.Html.Length);
                wire.Write(page.Png);
                wire.Write(page.Json);
                wire.Write(page.Html);
            }
            wire.Flush();
        }
        return 0;
    }
}
