using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A physical colourant stored as its own page, ISO 32000
    /// 14.11.4. The one-based page numbers keep the exact order declared
    /// by the producer. Component is a zero-based tint index, if supplied.</summary>
    public sealed record PdfPageSeparation(int Page,string DeviceColorant,IReadOnlyList<int> Pages,
        string? ColorSpace,int? Component);

    public sealed partial class PdfDocument
    {
        Dictionary<int,PdfPageSeparation>? separations;

        /// <summary>All stored separations of the same original page.
        /// Composite pages return an empty list.</summary>
        public IReadOnlyList<PdfPageSeparation> PageSeparations(int page)
        {
            CheckExtraction();
            if (file.Resolve(Page(page).Page.Get("SeparationInfo"))==null) return [];
            var map=separations ??= ReadPageSeparations();
            return Array.AsReadOnly(map[page].Pages.Select(index=>map[index]).ToArray());
        }

        Dictionary<int,PdfPageSeparation> ReadPageSeparations()
        {
            var report=file.Diagnostics;
            var result=new Dictionary<int,PdfPageSeparation>();
            Dictionary<Dict,int>? live=null;
            var arrays=new Dictionary<object?[],(IReadOnlyList<int> Pages,HashSet<int> Members)>();
            var sequences=new Dictionary<string,IReadOnlyList<int>>(StringComparer.Ordinal);
            Interpreter? check=null;
            int budget=2_000_000;
            void Charge(int units=1)
            {
                report?.Cancellation.ThrowIfCancellationRequested();
                if ((budget-=units)<0) throw new InvalidDataException("Page separation directory limit.");
            }
            void Error(int number,string code,string detail)
            {
                if (report==null) throw new InvalidDataException(detail);
                var (previous,owner)=(report.Page,report.ObjectNumber);
                report.Page=number;
                report.ObjectNumber=pages[number-1].Page.Number;
                report.Add("14.11.4","separation."+code,detail);
                (report.Page,report.ObjectNumber)=(previous,owner);
            }
            // Intern ordered lists so a single shared array of n plates
            // does not cause n squared lookups or comparisons.
            (IReadOnlyList<int>,HashSet<int>) Group(object?[] refs,int page)
            {
                if (arrays.TryGetValue(refs,out var known)) return known;
                Charge(refs.Length);
                var members=new HashSet<int>();
                var order=new List<int>();
                if (live==null)
                {
                    live=[];
                    for (int j=0;j<pages.Count;j++) live[pages[j].Page]=j+1;
                }
                foreach (var raw in refs)
                {
                    if (raw is not Reference r || file.Dictionary(r) is not { } target ||
                        !live.TryGetValue(target,out int number))
                    {
                        Error(page,"page","Separation groups require indirect references to document pages.");
                        continue;
                    }
                    if (!members.Add(number))
                        Error(page,"duplicate","A page occurs more than once in a separation group.");
                    order.Add(number);
                }
                string id=string.Join(',',order);
                if (!sequences.TryGetValue(id,out var group)) sequences[id]=group=order.AsReadOnly();
                return arrays[refs]=(group,members);
            }

            for (int i=0;i<pages.Count;i++)
            {
                var page=pages[i];
                if (file.Resolve(page.Page.Get("SeparationInfo")) is not { } info) continue;
                Charge();
                int number=i+1;
                if (info is not Dict { Stream:null } d)
                {
                    Error(number,"dictionary","Expected a separation dictionary.");
                    continue;
                }
                if (file.Resolve(d.Get("Pages")) is not object?[] {Length:>0} refs)
                {
                    Error(number,"pages","Expected an array of related separation pages.");
                    continue;
                }
                var (group,members)=Group(refs,number);
                if (!members.Contains(number))
                    Error(number,"self","The separation directory must include its own page.");

                string? ink=file.Resolve(d.Get("DeviceColorant")) switch
                {
                    string name=>name,
                    byte[] data when data.Length<=16384=>Encoding.Latin1.GetString(data),
                    _=>null
                };
                if (string.IsNullOrEmpty(ink))
                {
                    Error(number,"colorant","Expected a device colourant name or byte string.");
                    continue;
                }
                string? kind=null;
                int? component=null;
                if (file.Resolve(d.Get("ColorSpace")) is { } raw)
                {
                    if (raw is not object?[] {Length:4 or 5} space ||
                        (kind=file.Name(space[0])) is not ("Separation" or "DeviceN") ||
                        kind=="Separation" && space.Length!=4)
                        Error(number,"space","Expected a Separation or DeviceN colour space array.");
                    else
                    {
                        object?[] names=kind=="Separation" ? [space[1]] : file.Array(space[1]);
                        Charge(names.Length);
                        int slot=Array.FindIndex(names,item=>file.Name(item)==ink);
                        if (slot<0) Error(number,"match","DeviceColorant does not occur in the colour space.");
                        else component=slot;
                        if (report!=null)
                        {
                            check ??= new Interpreter(file,fonts,hidden,page,_=>null);
                            var (previous,owner)=(report.Page,report.ObjectNumber);
                            report.Page=number;
                            report.ObjectNumber=d.Number ?? page.Page.Number;
                            try { check.CheckResourceColor("SeparationInfo",space); }
                            finally { (report.Page,report.ObjectNumber)=(previous,owner); }
                        }
                    }
                }
                result[number]=new(number,ink,group,kind,component);
            }
            foreach (var group in sequences.Values)
                foreach (int number in group)
                {
                    Charge();
                    if (!result.TryGetValue(number,out var member) || !ReferenceEquals(member.Pages,group))
                        Error(number,"group","Every separation of an original page must declare the identical ordered Pages array.");
                }
            return result;
        }

        void CheckPageSeparations()
        {
            var groups=ReadPageSeparations();
            if (groups.Count==0) return;
            file.SeparationInks=[];
            foreach (var (index,plate) in groups) file.SeparationInks[pages[index-1].Page]=plate.DeviceColorant;
        }

        internal uint[]? SeparationRamp(PdfPageSeparation plate,CancellationToken cancellation)
        {
            if (plate.Component is not int index) return null;
            var page=Page(plate.Page);
            var info=file.Dictionary(page.Page.Get("SeparationInfo"))!;
            var space=file.Array(info.Get("ColorSpace"));
            return new Interpreter(file,fonts,hidden,page,_=>null).SeparationRamp(space,index,cancellation);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal Dictionary<Dict,string>? SeparationInks;
    }

    sealed partial class Interpreter
    {
        // Check the paint actually used by an operation. Merely declaring
        // another ink in a shared resource or setting it without painting
        // cannot establish that more than one colourant was used.
        string? checkInk=file.SeparationInks?.GetValueOrDefault(page.Page);

        void CheckPlatePaint(object? space,double[]? values,int depth=0)
        {
            if (checkInk==null || values==null || maskDepth>0 || depth>8) return;
            string name=SpaceName(space);
            bool wrong=false;
            switch (name)
            {
                case "I" or "Indexed":
                    if (file.Array(space) is {Length:>=4} map &&
                        PaletteSample(map,values.FirstOrDefault()) is { } sample)
                        CheckPlatePaint(map[1],sample,depth+1);
                    return;
                case "DeviceCMYK" or "CMYK":
                    for (int i=0;i<Math.Min(4,values.Length);i++)
                        if (values[i]>0 && ProcessPlates[i]!=checkInk) wrong=true;
                    break;
                case "Separation" or "DeviceN":
                    if (file.Array(space) is not {Length:>=2} colors) return;
                    object?[] names=name=="Separation" ? [colors[1]] : file.Array(colors[1]);
                    for (int i=0;i<Math.Min(names.Length,values.Length);i++)
                    {
                        if (values[i]<=0) continue;
                        string ink=file.Name(names[i]);
                        if (ink is not ("None" or "All") && ink!=checkInk) wrong=true;
                    }
                    break;
            }
            if (!wrong) return;
            file.Violation("14.11.4","separation.paint","A mark paints a different colourant on a preseparated page.");
            checkInk=null;
        }

        // Use the specified tint transform even when an output device
        // recognizes this colourant as one of its native process inks.
        internal uint[] SeparationRamp(object?[] space,int index,CancellationToken cancellation)
        {
            int components=file.Name(space[0])=="Separation" ? 1 : file.Array(space[1]).Length;
            if (components is <1 or >PdfFile.MaxColorComponents || index<0 || index>=components)
                throw new InvalidDataException("Invalid device colourant component.");
            var tint=PrepareFunction(space[3]);
            var alternate=file.Resolve(space[2]);
            int channels=Components(alternate);
            var rgb=new uint[256];
            var input=new double[components];
            for (int i=0;i<rgb.Length;i++)
            {
                cancellation.ThrowIfCancellationRequested();
                input[index]=i/255d;
                var values=tint(input);
                if (channels<=0 || values.Length!=channels || !values.All(double.IsFinite))
                    throw new InvalidDataException("Invalid separation tint result.");
                rgb[i]=Color(alternate,values)&0xffffff;
            }
            return rgb;
        }
    }
}
