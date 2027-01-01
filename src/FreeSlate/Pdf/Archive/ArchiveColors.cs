using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class ArchivePrograms
    {
        // How many colors those spaces have that are used without a profile, for every dictionary of resources.
        readonly Dictionary<Reference,HashSet<int>> uses = [];
        readonly Dictionary<string,List<(object?[] Space,string Name)>> spots = [];
        readonly Dictionary<Reference,bool> profiles = [];
        readonly Dictionary<int,object?[]> known = [];
        PdfFunctions? functions;
        // The colors that the output intent of the document is for.
        int meant = 3;

        static int Components(string space) => space switch { "DeviceGray" or "G" => 1, "DeviceRGB" or "RGB" => 3, _ => 4 };

        // 6.2.4.3. Gray can be told from any profile, other colors only from one of their own kind.
        bool Plain(int components) => components == 1 || components == meant;

        void Uses(Reference resources,int components)
        {
            if (Plain(components)) return;
            if (!uses.TryGetValue(resources,out var found)) uses[resources] = found = [];
            found.Add(components);
        }

        // 6.2.3. What the colors look like that have no profile. There is one profile for all purposes.
        void Intent()
        {
            var all = objects.Array(objects.Dictionary(catalog)!.Get("OutputIntents")).Where(i => objects.Dictionary(i) is { Stream:null }).ToArray();
            foreach (var raw in all.OrderBy(i => objects.Name(objects.Dictionary(i)!.Get("S")) switch { "GTS_PDFA1" => 0, "GTS_PDFX" => 1, _ => 2 }))
            {
                var intent = objects.Dictionary(raw)!;
                if (intent.Get("DestOutputProfile") is not Reference r || objects.Dictionary(r) is not { Stream:not null } stream || Kind(file.Decode(stream),"prtr","mntr") is not int components) continue;
                meant = components;
                if (objects.Number(stream.Get("N")) != components) objects.Set(r,"N",components);
                // 6.2.3. Others can stay if they name the same profile.
                var rest = all.Where(i => objects.Dictionary(i) is { } d && objects.Name(d.Get("S")) != "GTS_PDFA1" && d.Get("DestOutputProfile") is Reference p && objects.Final(p) == objects.Final(r) && !d.ContainsKey("DestOutputProfileRef"));
                var own = ObjectPlan.Copy(intent,"DestOutputProfileRef","MixingHints","SpectralData");
                (own["Type"],own["S"]) = ("OutputIntent","GTS_PDFA1");
                if (objects.Resolve(own.Get("OutputConditionIdentifier")) is not byte[]) own["OutputConditionIdentifier"] = PdfFile.TextBytes("Custom");
                if (objects.Name(intent.Get("S")) == "GTS_PDFA1" && own.Count == intent.Count && all.Length == 1+rest.Count()) return;
                objects.Set(catalog,"OutputIntents",rest.Prepend(objects.Add(own)).ToArray());
                return;
            }
            if (all.Length != 0) notes.Changed(PdfArchiveTopic.Color,null,"The statement for which printer the colors are meant is left out. It had no profile that could be used.");
            objects.Set(catalog,"OutputIntents",new object?[] { objects.Add(new Dict
            {
                ["Type"] = "OutputIntent",["S"] = "GTS_PDFA1",["OutputConditionIdentifier"] = PdfFile.TextBytes("sRGB IEC61966-2.1"),["Info"] = PdfFile.TextBytes("sRGB IEC61966-2.1"),
                ["RegistryName"] = PdfFile.TextBytes("http://www.color.org"),["DestOutputProfile"] = Profile(3)[1]
            }) });
        }

        // How many colors a profile is for that ISO 19005-2, 6.2.4.2 allows. None if it cannot be used.
        static int? Kind(byte[] profile,params ReadOnlySpan<string> classes)
        {
            if (profile.Length < 132 || profile[8] is < 2 or > 4) return null;
            string Word(int at) => System.Text.Encoding.Latin1.GetString(profile,at,4);
            int? components = Word(16) switch { "GRAY" => 1, "RGB " or "Lab " => 3, "CMYK" => 4, _ => null };
            return components is int n && classes.Contains(Word(12)) && IccProfile.Parse(profile,n) != null ? n : null;
        }

        // A space with a profile, which stands for the plain one.
        object?[] Profile(int components)
        {
            if (known.TryGetValue(components,out var space)) return space;
            byte[]? supplied = components == 4 ? options.PressProfile : null;
            var stream = PageOverlay.Stream(supplied ?? (components switch { 1 => ProfileWriting.Gray, 3 => ProfileWriting.Screen, _ => ProfileWriting.Press }));
            stream["N"] = components;
            return known[components] = ["ICCBased",objects.Add(stream)];
        }

        // 8.6.5.6. Whoever uses the plain colors with these resources means the ones with a profile.
        void Defaults()
        {
            foreach (var (resources,found) in uses)
            {
                var own = objects.Own(resources,"ColorSpace",create:true)!.Value;
                foreach (int components in found)
                {
                    string name = components == 3 ? "DefaultRGB" : "DefaultCMYK";
                    if (!objects.Dictionary(own)!.ContainsKey(name)) objects.Set(own,name,Profile(components));
                    if (components == 4 && options.PressProfile == null) notes.Changed(PdfArchiveTopic.Color,null,"Colors made of cyan, magenta, yellow and black say now what they look like on a screen.");
                }
            }
        }

        // A space that is meant as it is, whatever the resources say.
        object? Certain(object? raw)
        {
            if (objects.Resolve(raw) is string name && name is "DeviceGray" or "DeviceRGB" or "DeviceCMYK") return Plain(Components(name)) ? raw : Profile(Components(name));
            return Space(raw,null,0);
        }

        /// <summary>6.2.4. A color space as an archive can have it. The same one if nothing about it changes.</summary>
        /// <param name="resources">Whose default spaces hold for the plain ones in it.</param>
        object? Space(object? raw,Reference? resources,int depth)
        {
            Charge();
            if (depth > 16) throw new InvalidDataException("PDF nesting limit.");
            var value = objects.Resolve(raw);
            if (value is string name)
            {
                if (name is not ("DeviceGray" or "DeviceRGB" or "DeviceCMYK" or "G" or "RGB" or "CMYK")) return raw;
                if (resources is { } r) Uses(r,Components(name));
                else if (!Plain(Components(name))) return Profile(Components(name));
                return raw;
            }
            if (value is not object?[] { Length:>0 } items) return raw;
            object?[]? copy = null;
            void Put(int at,object? next)
            {
                if (at < items.Length && !PdfFile.PlannedObjects.Same(next,items[at])) (copy ??= (object?[])items.Clone())[at] = next;
            }
            switch (objects.Name(items[0]))
            {
                case "ICCBased" when items.Length > 1:
                    if (items[1] is not Reference profile || !Valid(objects.Final(profile)))
                    {
                        int components = objects.Natural(objects.Dictionary(items[1])?.Get("N")) is int n and (1 or 3 or 4) ? n : 3;
                        notes.Changed(PdfArchiveTopic.Color,page,"A color profile that cannot be read has made way for a usual one.");
                        Put(1,Profile(components)[1]);
                    }
                    break;
                case "Indexed" or "I" or "Pattern" when items.Length > 1: Put(1,Space(items[1],resources,depth+1)); break;
                case "Separation" when items.Length > 3:
                    Put(2,Space(items[2],resources,depth+1));
                    Put(1,Spot(copy ?? items));
                    break;
                case "DeviceN" when items.Length > 3:
                    Put(2,Space(items[2],resources,depth+1));
                    if (objects.Array(items[1]).Length > 32) notes.Problem(PdfArchiveTopic.Color,page,"A color is made of more inks than an archive can have.");
                    if (Inks(copy ?? items,resources,depth) is { } inks) copy = inks;
                    break;
                case "DeviceGray" or "DeviceRGB" or "DeviceCMYK" when items.Length == 1: return Space(items[0],resources,depth+1);
            }
            if (copy == null) return raw;
            if (raw is not Reference own) return copy;
            objects.Become(own,copy);
            return raw;
        }

        bool Valid(Reference profile)
        {
            if (profiles.TryGetValue(profile,out bool valid)) return valid;
            if (objects.Dictionary(profile) is { Stream:not null } stream)
            {
                int? components = null;
                try { components = Kind(file.Decode(stream),"prtr","mntr","scnr","spac"); }
                catch (Exception e) when (e is InvalidDataException or NotSupportedException) { }
                valid = components != null && objects.Number(stream.Get("N")) == components;
            }
            return profiles[profile] = valid;
        }

        // 6.2.4.4. Inks with the same name look the same. What looks different gets another name.
        string Spot(object?[] separation)
        {
            string name = objects.Name(separation[1]);
            if (name is "All" or "None") return name;
            if (!spots.TryGetValue(name,out var all)) spots[name] = all = [];
            foreach (var (space,called) in all)
                if (objects.Alike(space[2],objects,separation[2]) && objects.Alike(space[3],objects,separation[3])) return called;
            string other = all.Count == 0 ? name : $"{name} {all.Count+1}";
            if (all.Count != 0) notes.Changed(PdfArchiveTopic.Color,page,$"The ink {name} had different colors and has more than one name now.");
            all.Add((separation,other));
            return other;
        }

        // Every ink of a mixture that is none of the usual four says what it looks like alone.
        object?[]? Inks(object?[] mixture,Reference? resources,int depth)
        {
            var names = objects.Array(mixture[1]).Select(objects.Name).ToArray();
            var attributes = mixture.Length > 4 ? objects.Dictionary(mixture[4]) : null;
            var colorants = objects.Dictionary(attributes?.Get("Colorants"));
            var process = objects.Array(objects.Dictionary(attributes?.Get("Process"))?.Get("Components")).Select(objects.Name).ToHashSet();
            var next = new Dict();
            foreach (var (at,name) in names.Index())
            {
                if (name is "None" or "All" || next.ContainsKey(name) || process.Contains(name) || name is "Cyan" or "Magenta" or "Yellow" or "Black") continue;
                object? own = colorants?.Get(name);
                if (spots.TryGetValue(name,out var all) && all.Count != 0) next[name] = all[0].Space;
                else if (objects.Resolve(own) is object?[] { Length:>3 }) next[name] = Space(own,resources,depth+1);
                else if (Alone(mixture,names.Length,at) is { } function)
                {
                    object?[] separation = ["Separation",name,mixture[2],function];
                    Spot(separation);
                    next[name] = separation;
                }
                else notes.Problem(PdfArchiveTopic.Color,page,$"Nobody can tell what the ink {name} looks like alone.");
            }
            if (next.Count == 0 || colorants != null && next.All(n => PdfFile.PlannedObjects.Same(n.Value,colorants.Get(n.Key)))) return null;
            var kept = ObjectPlan.Copy(colorants);
            foreach (var (name,space) in next) kept[name] = space;
            var more = ObjectPlan.Copy(attributes);
            more["Colorants"] = kept;
            return [..mixture[..4],more];
        }

        // 7.10.2. A function of one ink, read off the one for all of them.
        Reference? Alone(object?[] mixture,int count,int at)
        {
            try
            {
                var run = (functions ??= new(file)).Prepare(mixture[3]);
                const int steps = 256;
                var found = new double[steps][];
                for (int i = 0; i < steps; i++)
                {
                    var inks = new double[count];
                    inks[at] = i/(steps-1d);
                    found[i] = run(inks);
                }
                int colors = found[0].Length;
                if (colors is 0 or > 32) return null;
                var ranges = new double[2*colors];
                for (int c = 0; c < colors; c++)
                {
                    (ranges[2*c],ranges[2*c+1]) = (found.Min(f => f[c]),found.Max(f => f[c]));
                    if (ranges[2*c] >= 0 && ranges[2*c+1] <= 1) (ranges[2*c],ranges[2*c+1]) = (0,1);
                    if (ranges[2*c+1]-ranges[2*c] < 1e-6) ranges[2*c+1] = ranges[2*c]+1;
                }
                var samples = new byte[2*steps*colors];
                for (int i = 0; i < steps; i++)
                    for (int c = 0; c < colors; c++)
                        System.Buffers.Binary.BinaryPrimitives.WriteUInt16BigEndian(samples.AsSpan(2*(i*colors+c)),(ushort)Math.Round(Math.Clamp((found[i][c]-ranges[2*c])/(ranges[2*c+1]-ranges[2*c]),0,1)*65535));
                var function = PageOverlay.Stream(samples);
                (function["FunctionType"],function["Domain"],function["Range"],function["Size"],function["BitsPerSample"]) =
                    (0,new object?[] { 0,1 },ranges.Select(v => (object?)v).ToArray(),new object?[] { steps },16);
                return objects.Add(function);
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException) { return null; }
        }

        // 6.2.8.3. The colors that a picture in JPEG 2000 says itself.
        void Jpx(Reference r,Dict picture)
        {
            if (objects.Resolve(picture.Get("Filter")) is object?[] { Length:>1 }) return;
            var data = picture.Stream!;
            if (data.Length < 12 || !data.AsSpan(4,4).SequenceEqual("jP  "u8)) return;
            int channels = 0, spaces = 0, exact = 0, enumerated = 0;
            bool foreign = false;
            void Boxes(int at,int end,int depth)
            {
                while (at+8 <= end)
                {
                    Charge();
                    long length = System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(at));
                    int header = 8;
                    if (length == 1 && at+16 <= end) (length,header) = ((long)Math.Min(long.MaxValue,System.Buffers.Binary.BinaryPrimitives.ReadUInt64BigEndian(data.AsSpan(at+8))),16);
                    if (length == 0) length = end-at;
                    if (length < header || length > end-at) return;
                    var (from,to) = (at+header,at+(int)length);
                    var kind = data.AsSpan(at+4,4);
                    if (kind.SequenceEqual("jp2h"u8) && depth == 0) Boxes(from,to,1);
                    else if (kind.SequenceEqual("ihdr"u8) && to-from >= 14) channels = data[from+8]<<8|data[from+9];
                    else if (kind.SequenceEqual("bpcc"u8)) foreign = true;
                    else if (kind.SequenceEqual("colr"u8) && to-from >= 3)
                    {
                        spaces++;
                        if (data[from+2] == 1) exact++;
                        if (data[from] == 1 && to-from >= 7) enumerated = (int)System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(from+3));
                        else if (data[from] is not (1 or 2 or 3)) foreign = true;
                    }
                    at = to;
                }
            }
            Boxes(0,data.Length,0);
            if (enumerated == 12 && !picture.ContainsKey("ColorSpace") && !Plain(4)) objects.Set(r,"ColorSpace",Profile(4));
            if (foreign || enumerated == 19 || channels is < 1 or > 4 || spaces > 1 && exact != 1) notes.Problem(PdfArchiveTopic.Picture,page,"A picture in JPEG 2000 is stored in a way that an archive cannot have.");
        }
    }
}
