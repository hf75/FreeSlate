using System.Text.Json;
using FreeSlate;
using FreeSlate.Skia;

internal static class LinearSessionCommand
{
    // Observe real calls independently of the session's cache counters.
    internal sealed class Probe(Stream file,long origin) : Stream
    {
        public int Extra;
        public List<PdfHintRange> Reads = [];
        public override long Position { get=>file.Position; set=>file.Position=value; }
        public override long Length=>file.Length+Extra;
        public override bool CanSeek=>true;
        public override bool CanRead=>true;
        public override bool CanWrite=>false;
        public override long Seek(long offset,SeekOrigin where)=>file.Seek(offset,where);
        public override void Flush() { }
        public override void SetLength(long length)=>throw new NotSupportedException();
        public override void Write(byte[] data,int offset,int size)=>throw new NotSupportedException();
        public override int Read(byte[] data,int offset,int size)=>Read(data.AsSpan(offset,size));
        public override int Read(Span<byte> buffer)
        {
            int at=checked((int)(Position-origin));
            int n=file.Read(buffer);
            Reads.Add(new(at,n));
            return n;
        }
    }

    public static int Run(string[] args,string? password)
    {
        int origin=0;
        var pages=args[3].Split(',').Select(int.Parse).ToArray();
        if (args.Skip(4).FirstOrDefault(s=>s.StartsWith("--offset=")) is { } pos) origin=int.Parse(pos[9..]);
        using var file=File.OpenRead(args[1]);
        using var probe=new Probe(file,origin) { Position=origin };
        using var doc=PdfDocument.TryOpenLinearized(probe,password);
        if (probe.Position!=origin) throw new InvalidOperationException("Input moved on open.");
        if (doc==null) return 3;
        var results=new List<object>();
        var output=args[2];
        if (output!="-") Directory.CreateDirectory(output);
        int start=doc.BytesRead;
        int? named=null,legacy=null,bead=null,threadPage=null;
        if (args.Contains("--navigate"))
        {
            named=doc.PageForDestination("end"u8.ToArray());
            legacy=doc.PageForDestination("middle");
            bead=doc.FirstBead(0);
            threadPage=doc.PageForObject(bead??0);
        }
        bool cancelled=false,changed=false,reentry=false;
        if (args.Contains("--contract"))
        {
            try
            {
                probe.Extra++;
                doc.ReadPage(1);
            }
            catch (InvalidDataException) { changed=true; }
            finally { probe.Extra--; }
            using var cancel=new CancellationTokenSource();
            try
            {
                doc.ReadPage(pages[0],update=>
                {
                    try { doc.ReadPage(1); }
                    catch (InvalidOperationException) { reentry=true; }
                    cancel.Cancel();
                },cancel.Token);
            }
            catch (OperationCanceledException) { cancelled=true; }
            if (probe.Position!=origin) throw new InvalidOperationException("Input moved on cancellation.");
        }
        foreach (int number in pages)
        {
            var plan=doc.Plan(number);
            int before=doc.BytesRead;
            var stages=new List<object>();
            string? Paint(PdfPageResult? page,string suffix)
            {
                if (page==null || output=="-") return null;
                if (Math.Ceiling(page.Scene.Width)*Math.Ceiling(page.Scene.Height)>80000000)
                    throw new InvalidDataException("Pixel limit.");
                var png=SkiaScene.Png(page.Scene,.75,(int)Math.Ceiling(page.Scene.Width),(int)Math.Ceiling(page.Scene.Height));
                string name=$"step-{results.Count}-{suffix}.png";
                using var sink=File.Open(Path.Combine(output,name),FileMode.CreateNew,FileAccess.Write);
                sink.Write(png);
                return name;
            }
            void Update(PdfLinearProgress frame)
            {
                stages.Add(new { frame.Page,frame.Stage,frame.BytesRead,frame.Beads,frame.Links,
                    Text=frame.Drawing?.Text,Image=Paint(frame.Drawing,stages.Count.ToString()) });
            }
            var result=doc.ReadPage(number,args.Contains("--progress") ? Update : null);
            if (probe.Position!=origin || doc.BytesRead!=probe.Reads.Sum(x=>x.Length))
                throw new InvalidOperationException("Unbalanced linearized input.");
            results.Add(new { Number=number,Before=before,Plan=plan,Stages=stages,result.BytesRead,result.Page.Text,
                Image=Paint(result.Page,"final"),result.Warnings });
        }
        doc.Dispose();
        bool closed=false;
        try { doc.ReadPage(1); }
        catch (ObjectDisposedException) { closed=true; }
        Console.WriteLine(JsonSerializer.Serialize(new { doc.Header,Start=start,doc.BytesRead,doc.RangeRequests,
            probe.Reads,Results=results,Named=named,Legacy=legacy,Bead=bead,ThreadPage=threadPage,
            Cancelled=cancelled,Changed=changed,Reentry=reentry,Closed=closed,Position=probe.Position }));
        return 0;
    }
}
