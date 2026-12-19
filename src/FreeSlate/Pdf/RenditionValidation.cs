using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // The supported integer range in 1.7 and the explicit 32-bit rule
    // in 2.0 agree here. Larger ticks use a signed big-endian byte string.
    internal bool TryMovieTime(object? value, out PdfMovieTime? movieTime)
    {
        movieTime=null;
        int? scale=null;
        if (value is object?[] pair)
        {
            if (pair.Length!=2 || Resolve(pair[1]) is not { } ticks || !IntegerValue(ticks,1)) return false;
            scale=(int)(double)ticks;
            value=Resolve(pair[0]);
        }
        long units;
        if (IntegerValue(value)) units=(long)(double)value!;
        else if (value is byte[] { Length:8 } bytes)
        {
            units=BinaryPrimitives.ReadInt64BigEndian(bytes);
            if (units<=int.MaxValue) return false;
        }
        else return false;
        movieTime=new(units,scale);
        return true;
    }

    internal bool MovieSize(object? value, bool floating, out double width, out double height)
    {
        width=height=0;
        if (value is not object?[] { Length:2 } size || Resolve(size[0]) is not double w ||
            Resolve(size[1]) is not double h || !double.IsFinite(w+h) ||
            w<0 || h<0 || floating && (w==0 || h==0)) return false;
        (width,height)=(w,h);
        return true;
    }

    sealed partial class MediaChecks
    {
        static readonly UTF8Encoding utf8=new(false,true);

        // These two tree roots are already checked by 7.9.6. Walk their
        // values as documents can include items not used by an action.
        IEnumerable<object?> Directory(string key,string clause)
        {
            if (Value(file.Catalog,"Names") is not Dict names || Value(names,key) is not Dict root) yield break;
            trees.Add(root);
            foreach (var (_,entry) in Names(names,key,clause)) yield return file.Resolve(entry);
        }

        readonly HashSet<string> renditionNames = new(StringComparer.Ordinal);

        internal IEnumerable<object?> NamedRenditions()
        {
            const string clause = "13.2.3.1";
            if (Value(file.Catalog,"Names") is not Dict names || Value(names,"Renditions") is not Dict root) yield break;
            trees.Add(root);
            foreach (var (key,raw) in Names(names,"Renditions",clause))
            {
                var value = file.Resolve(raw);
                if (value is Dict { Stream:null } entry)
                {
                    if (raw is not Reference)
                        Error(entry,clause,"renditionReference","Named renditions must be indirect objects.");
                    if (Value(entry,"N") is not byte[] name || Text(name) != Text(key))
                        report.Advise("RenditionName","Use a rendition name matching its directory key.",entry.Number,clause);
                }
                yield return value;
            }
        }

        internal void SlideShows()
        {
            const string c="13.5";
            foreach (var item in Directory("AlternatePresentations",c))
            {
                if (item is not Dict { Stream:null } d)
                {
                    Error(file.Catalog,c,"slideShow","A slideshow must be a dictionary.");
                    continue;
                }
                Type(d,c,"SlideShow",true);
                Need(d,c,"Subtype",Value(d,"Subtype") is "Embedded");
                var start=Value(d,"StartResource") as byte[];
                bool found=false;
                if (Value(d,"Resources")==null) Need(d,c,"Resources",false);
                foreach (var (key,raw) in Names(d,"Resources",c))
                {
                    if ((remaining-=key.Length)<0) throw new InvalidDataException("Media resource name budget.");
                    try { utf8.GetCharCount(key); }
                    catch (DecoderFallbackException)
                    {
                        Error(d,c,"resourceName","Slideshow resource names must be UTF-8.");
                    }
                    if (start!=null && key.AsSpan().SequenceEqual(start)) found=true;
                    if (file.Resolve(raw) is not Dict resource || Value(resource,"Type") is not string { Length:>0 } kind)
                        Error(d,c,"resourceType","Missing slideshow resource type.");
                    else if (kind=="Filespec") file.NoteFileSpec(resource,d.Number);
                    else if (modern && kind=="EmbeddedFile")
                        // EC3 #481 revises an informative note. Keep the
                        // directly named stream available as a typed resource.
                        report.Advise("SlideShowFileSpec","Use a file specification to name an embedded slideshow file.",
                            resource.Number,c);
                }
                Need(d,c,"StartResource",found);
            }
        }

        void FileSpec(Dict d,string clause,bool required)
        {
            if (Value(d,"F") is Dict { Stream:null } spec) file.NoteFileSpec(spec,d.Number);
            else Need(d,clause,"F",Value(d,"F") is byte[] || !required && Value(d,"F")==null);
        }

        internal void Sound(Dict d)
        {
            FileSpec(d,"13.3",false);
            if (Value(d,"CP")!=null) Need(d,"13.3","CO",Value(d,"CO") is string);
        }

        bool Pair(object? value,int min=0) => value is object?[] pair && pair.Length==2 &&
            file.IntegerValue(file.Resolve(pair[0]),min) && file.IntegerValue(file.Resolve(pair[1]),min);

        bool MovieTime(object? value) => file.TryMovieTime(value,out _);

        void Movie(Dict owner)
        {
            const string c="13.4";
            if (Dictionary(owner,c,"Movie") is { } movie)
            {
                FileSpec(movie,c,true);
                bool floating=Value(owner,"A") is Dict activation && Value(activation,"FWScale")!=null;
                var size=Value(movie,"Aspect");
                if (size!=null || floating) Need(movie,c,"Aspect",file.MovieSize(size,floating,out _,out _));
                Optional(movie,c,"Rotate",v=>file.IsInteger(v) && (double)v%90==0);
                Optional(movie,c,"Poster",v=>v is bool || v is Dict { Stream:not null } img && Value(img,"Subtype") is "Image");
            }
            if (Value(owner,"A") is null or bool || Dictionary(owner,c,"A") is not { } d) return;
            Optional(d,c,"Start",MovieTime);
            Optional(d,c,"Duration",MovieTime);
            Optional(d,c,"Rate",v=>v is double);
            Optional(d,c,"Volume",v=>v is >= -1d and <=1d);
            Flags(d,c,"ShowControls","Synchronous");
            Optional(d,c,"Mode",v=>v is "Once" or "Open" or "Repeat" or "Palindrome");
            Optional(d,c,"FWScale",v=>Pair(v,1));
            Optional(d,c,"FWPosition",v=>Vector(v,2,true));
        }

        bool Ascii(object? item)
        {
            if (item is not byte[] data) return false;
            if ((remaining-=data.Length)<0) throw new InvalidDataException("Media string budget.");
            return data.AsSpan().IndexOfAnyInRange((byte)128,byte.MaxValue)<0;
        }

        bool Language(object? item,bool empty)
        {
            if (item is not byte[] bytes) return false;
            string tag=Text(bytes);
            return tag.Length==0?empty:PdfLanguage.Valid(tag);
        }

        void Localized(Dict d,string k)
        {
            const string c="14.9.2.4";
            var a=Items(d,c,k);
            bool valid=a.Length%2==0;
            var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i=0;i+1<a.Length;i+=2)
            {
                Charge();
                if (file.Resolve(a[i]) is byte[] bytes)
                {
                    string tag=Text(bytes);
                    // The single default may occur anywhere in the array.
                    valid &= seen.Add(tag) && (tag.Length==0 || PdfLanguage.Valid(tag));
                }
                else valid=false;
                if (file.Resolve(a[i+1]) is byte[] text) Text(text);
                else valid=false;
            }
            Need(d,c,k,valid);
        }

        IEnumerable<Dict> Requirements(Dict d,string c)
        {
            foreach (string k in new[]{"MH","BE"})
                if (Dictionary(d,c,k) is { } child) yield return child;
        }

        void Software(Dict d)
        {
            const string c="13.2.7.4";
            Type(d,c,"SoftwareIdentifier");
            // Classify the decoded UTF-8 bytes. Unicode product suffixes
            // can use several octets per character after the vendor prefix.
            Need(d,c,"U",Value(d,"U") is byte[] uri && Ascii(uri) &&
                PdfDocument.SoftwareName(uri,modern) is { } product &&
                PdfDeveloperRegistry.Classify(Encoding.Latin1.GetString(utf8.GetBytes(product)),modern)=="Second");
            Flags(d,c,"LI","HI");
            void Parts(int count)
            {
                token.ThrowIfCancellationRequested();
                if ((budget-=count)<0) throw new InvalidDataException("Media version array limit.");
            }
            bool lower = file.MediaVersion(Value(d,"L"),true,Parts,out var lo);
            bool upper = file.MediaVersion(Value(d,"H"),false,Parts,out var hi);
            Need(d,c,"L",lower);
            Need(d,c,"H",upper && (!lower || CompareMediaVersions(lo,hi)<=0));
            var names = new HashSet<string>(StringComparer.Ordinal);
            foreach (var raw in Items(d,c,"OS"))
            {
                Charge();
                if (file.Resolve(raw) is not byte[] bytes)
                {
                    Need(d,c,"OS",false);
                    continue;
                }
                if ((remaining-=bytes.Length)<0) throw new InvalidDataException("Media operating system size limit.");
                Need(d,c,"OS",names.Add(Encoding.Latin1.GetString(bytes)));
            }
        }

        bool Players(Dict d)
        {
            const string c="13.2.7.2";
            if (Dictionary(d,c,"PL") is not { } list) return false;
            Type(list,c,"MediaPlayers");
            bool available=false;
            foreach (var k in new[]{"MU","A","NU"})
                foreach (var player in Objects(list,c,k))
                {
                    const string p="13.2.7.3";
                    if (k!="NU") available=true;
                    Type(player,p,"MediaPlayerInfo");
                    if (Dictionary(player,p,"PID",true) is { } product) Software(product);
                    Dictionary(player,p,"MH");
                    Dictionary(player,p,"BE");
                }
            return available;
        }

        void Limit(Dict d,string c,string k,int max) =>
            Optional(d,c,k,v=>file.IntegerValue(v) && (double)v<=max);

        void Criteria(Dict d)
        {
            const string c="13.2.3.1";
            Type(d,c,"MediaCriteria");
            Flags(d,c,"A","C","O","S");
            Optional(d,c,"R",file.IsInteger);
            foreach (var k in new[]{"D","Z"})
                if (Dictionary(d,c,k) is { } criterion)
                {
                    Type(criterion,c,k=="D"?"MinBitDepth":"MinScreenSize");
                    var test=Value(criterion,"V");
                    // 1.7 Table 269 explicitly permits zero. 2.0 Table 280
                    // requires a positive depth. Screen sizes allow zero in both.
                    Need(criterion,c,"V",k=="D"?file.IntegerValue(test,modern ? 1 : 0):Pair(test));
                    Limit(criterion,c,"M",6);
                }
            foreach (var id in Objects(d,c,"V")) Software(id);
            if (Value(d,"P")!=null)
            {
                var a=Items(d,c,"P");
                Need(d,c,"P",a.Length<=2 && a.All(raw=>file.Resolve(raw) is string s &&
                    s is [>='1' and <='9','.',>='0' and <='9']));
            }
            foreach (var raw in Items(d,c,"L"))
            {
                Charge();
                Need(d,c,"L",Language(file.Resolve(raw),false));
            }
        }

        void Time(Dict owner,string c)
        {
            if (Dictionary(owner,c,"T",true) is not { } span) return;
            const string clause="13.2.6.3";
            Type(span,clause,"Timespan");
            Need(span,clause,"S",Value(span,"S") is "S");
            Need(span,clause,"V",Value(span,"V") is >=0.0);
        }

        void Offset(Dict d)
        {
            const string c="13.2.6.2";
            Type(d,c,"MediaOffset");
            switch (Value(d,"S"))
            {
                case "T": Time(d,c); break;
                case "F": Need(d,c,"F",file.IntegerValue(Value(d,"F"))); break;
                case "M":
                    if (Value(d,"M") is byte[] data) Text(data);
                    else Need(d,c,"M",false);
                    break;
                default: Need(d,c,"S",false); break;
            }
        }

        void Play(Dict d,bool noInput)
        {
            const string c="13.2.5";
            Type(d,c,"MediaPlayParams");
            if (!Players(d) && noInput)
                Error(d,"13.2.3.2","player","A rendition without a clip requires an explicit player.");
            foreach (var options in Requirements(d,c))
            {
                Optional(options,c,"V",v=>file.IntegerValue(v));
                Flags(options,c,"C","A");
                Limit(options,c,"F",5);
                Optional(options,c,"RC",v=>v is >=0d);
                if (Dictionary(options,c,"D") is { } duration)
                {
                    Type(duration,c,"MediaDuration");
                    Need(duration,c,"S",Value(duration,"S") is "I" or "F" or "T");
                    if (Value(duration,"S") is "T") Time(duration,c);
                }
            }
        }

        void Screen(Dict d)
        {
            const string c="13.2.6.1";
            Type(d,c,"MediaScreenParams");
            object? mode=null;
            Dict? floating=null;
            bool dimensions=false;
            foreach (var options in Requirements(d,c))
            {
                Limit(options,c,"W",3);
                mode??=Value(options,"W");
                Optional(options,c,"B",v=>Vector(v,3,true));
                Optional(options,c,"O",v=>v is >=0d and <=1d);
                Limit(options,c,"M",6);
                if (Dictionary(options,c,"F") is not { } f) continue;
                floating??=f;
                Type(f,c,"FWParams");
                // Merge the required dimension field across the two
                // dictionaries, but check each explicit value's type.
                if (Value(f,"D") is { } size)
                {
                    dimensions=true;
                    Need(f,c,"D",Pair(size));
                }
                Limit(f,c,"RT",3);
                Limit(f,c,"P",8);
                Limit(f,c,"O",2);
                Flags(f,c,"T","UC");
                Limit(f,c,"R",2);
                Localized(f,"TT");
            }
            if (mode is 0.0) Need(d,c,"F",floating!=null);
            if (floating!=null) Need(floating,c,"D",dimensions);
        }

        internal void Rendition(Dict d,bool clip)
        {
            Charge();
            if (!clip)
            {
                if (Value(d,"N") is byte[] name)
                {
                    Need(d,"13.2.3.1","N",name is [0xfe,0xff,..] && name.Length%2==0);
                    // The graph visitor calls this once per distinct rendition.
                    if (!renditionNames.Add(Text(name)))
                        report.Advise("RenditionDuplicateName","Give distinct renditions unique names.",d.Number,"13.2.3.1");
                }
                foreach (var entry in Requirements(d,"13.2.3.1"))
                    if (Dictionary(entry,"13.2.3.1","C") is { } criteria) Criteria(criteria);
                if (Value(d,"S") is "MR")
                {
                    if (Dictionary(d,"13.2.3.2","P") is { } play) Play(play,Value(d,"C")==null);
                    if (Dictionary(d,"13.2.3.2","SP") is { } screen) Screen(screen);
                }
                return;
            }
            Localized(d,"Alt");
            if (Value(d,"S") is "MCS")
            {
                foreach (var entry in Requirements(d,"13.2.4.3"))
                    foreach (string key in new[]{"B","E"})
                        if (Dictionary(entry,"13.2.4.3",key) is { } edge) Offset(edge);
                return;
            }
            const string c="13.2.4.2";
            bool players=Players(d);
            if (Value(d,"CT") is byte[] content)
            {
                bool typed = Ascii(content) && MediaContentType.TryParse(Encoding.ASCII.GetString(content),out _);
                if (modern) Need(d,c,"CT",typed);
                else if (!typed)
                    report.Advise("MediaContentType","Prefer a complete MIME content type for media clips.",d.Number,c);
                if (Value(d,"PL")==null)
                    report.Advise("MediaPlayerList","Consider identifying compatible players alongside a clip content type.",d.Number,c);
            }
            else if (!players && Value(d,"D") is Dict { Stream:null })
                Error(d,c,"player","A file clip needs a content type or a player.");
            if (Dictionary(d,c,"P") is { } permissions)
            {
                Type(permissions,c,"MediaPermissions");
                Optional(permissions,c,"TF",Ascii);
            }
            foreach (var entry in Requirements(d,c))
                Optional(entry,c,"BU",v=>v is byte[] raw && Ascii(raw) &&
                    PdfMediaPlan.ValidMediaUrl(Encoding.ASCII.GetString(raw)));
        }
    }
}
