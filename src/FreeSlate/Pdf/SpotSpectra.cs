using System.Xml;
using System.Xml.Linq;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>One patch measured on the specified background. Tint
    /// is a percentage. Wavelengths and increments are in nanometres.
    /// Reflectance factors are retained without clipping them to 0..1.</summary>
    public sealed record PdfInkMeasurement(string Background,double Tint,string ObjectId,string ColorSpecification,
        string? SpectrumName,string? Illumination,string? Backing,int StartWavelength,int Increment,
        IReadOnlyList<double> Samples);

    /// <summary>A spot ink selected by a SpectralData key. Level describes
    /// the coverage of the measurements rather than a certification.</summary>
    public sealed record PdfSpotInk(string Name,string SubstrateName,string SubstrateType,
        string Level,IReadOnlyList<PdfInkMeasurement> Measurements);

    public sealed partial class PdfDocument
    {
        /// <summary>Read the unambiguous spectral series in the selected
        /// effective output intent. Malformed or missing entries are omitted.
        /// Use validation for diagnostics or CheckOutputSpectra for a separate
        /// comparison with a caller-provided set of local schemas.</summary>
        public IReadOnlyList<PdfSpotInk> OutputSpectralData(int page,int index,CancellationToken cancellation=default)
        {
            var entry=IntentAt(page,index);
            cancellation.ThrowIfCancellationRequested();
            if (file.Resolve(entry.Get("SpectralData")) is not { } raw) return [];
            if (raw is not Dict { Stream:null } spectra) throw new InvalidDataException("Expected spectral data.");
            var result=new List<PdfSpotInk>();
            int keys=1_000_000,remaining=4_000_000;
            foreach (var (ink,reference) in spectra)
            {
                cancellation.ThrowIfCancellationRequested();
                if (--keys<0) throw new InvalidDataException("Spectral colourant limit.");
                if (file.Dictionary(reference) is not { Stream:not null } d ||
                    file.SpotSpectrum(d,ink,cancellation) is not { } item) continue;
                foreach (var patch in item.Measurements)
                    if ((remaining-=patch.Samples.Count)<0) throw new InvalidDataException("Reflectance sample limit.");
                result.Add(item);
            }
            return result.AsReadOnly();
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        readonly Dictionary<Dict,Dictionary<string,PdfSpotInk?>> spotStreams=[];
        long spotBytes;

        internal PdfSpotInk? SpotSpectrum(Dict stream,string ink,CancellationToken cancellation)
        {
            if (Resolve(stream.Get("F"))!=null) return null;
            if (!spotStreams.TryGetValue(stream,out var names))
            {
                if (spotStreams.Count>=4096) throw new InvalidDataException("Spectral stream count limit.");
                var data=Decode(stream);
                if (spotBytes+data.Length>64L<<20) throw new InvalidDataException("Spectral XML size limit.");
                try { names=SpotSpectra.Read(data,cancellation); }
                catch (Exception ex) when (ex is XmlException or FormatException or OverflowException) { names=[]; }
                spotStreams.Add(stream,names);
                spotBytes+=data.Length;
            }
            return names.GetValueOrDefault(PdfNameText.Display(ink));
        }
    }

    // ISO 17972-4. The spot extension links tint sets to the core's
    // object and specification collections. These cross-references are
    // outside the individual schema definitions.
    static class SpotSpectra
    {
        static readonly XNamespace Core="http://colorexchangeformat.com/CxF3-core";
        static readonly XNamespace Sic="http://colorexchangeformat.com/CxF3-SpotInkCharacterisation";

        sealed record Condition(string Id,int Start,int Increment,string? Illumination,string? Backing);
        sealed record Spectrum(string? Name,Condition Spec,int Start,IReadOnlyList<double> Samples);

        static XElement Single(XElement parent,XName name)
        {
            using var children=parent.Elements(name).GetEnumerator();
            if (!children.MoveNext()) throw new FormatException();
            var value=children.Current;
            return !children.MoveNext() ? value : throw new FormatException();
        }

        static string Required(XElement item,string attribute)=>
            (string?)item.Attribute(attribute) is { } value && !string.IsNullOrWhiteSpace(value)
                ? value : throw new FormatException();

        static string Id(XElement item,string attribute)=>XmlConvert.VerifyNCName(Required(item,attribute).Trim());

        static void Date(XElement date)
        {
            var text=date.Value.Trim();
            if (date.HasElements || !text.Contains('T')) throw new FormatException();
            _=XmlConvert.ToDateTime(text,XmlDateTimeSerializationMode.RoundtripKind);
        }

        static int Start(XElement x)
        {
            int n=XmlConvert.ToInt16(Required(x,"StartWL"));
            return n is >=360 and <=400 ? n : throw new FormatException();
        }

        static Dictionary<string,Condition> Conditions(XElement resources)
        {
            var map=new Dictionary<string,Condition>(StringComparer.Ordinal);
            var ids=new HashSet<string>(StringComparer.Ordinal);
            foreach (var node in Single(resources,Core+"ColorSpecificationCollection").Elements(Core+"ColorSpecification"))
            {
                string key=Id(node,"Id");
                if (!ids.Add(key)) throw new FormatException();
                var spec=Single(node,Core+"MeasurementSpec");
                if (Single(spec,Core+"MeasurementType").Value!="Spectrum_Reflectance") continue;
                var geometry=Single(spec,Core+"GeometryChoice").Elements().Take(2).ToArray();
                if (geometry.Length!=1 || geometry[0].Name.Namespace!=Core ||
                    geometry[0].Name.LocalName is not ("SingleAngle" or "SphereGeometry" or "MultiAngle" or "UnknownGeometry"))
                    throw new FormatException();
                if (geometry[0].Name==Core+"SingleAngle")
                {
                    if (Single(geometry[0],Core+"SingleAngleConfiguration").Value is not ("Annular" or "Uniplanar") ||
                        !double.IsFinite(XmlConvert.ToDouble(Single(geometry[0],Core+"IlluminationAngle").Value)) ||
                        !double.IsFinite(XmlConvert.ToDouble(Single(geometry[0],Core+"MeasurementAngle").Value)))
                        throw new FormatException();
                }
                var range=Single(spec,Core+"WavelengthRange");
                int step=XmlConvert.ToInt16(Required(range,"Increment"));
                var light=spec.Element(Core+"Device")?.Element(Core+"DeviceIllumination")?.Value;
                if (step<=0 || light is not (null or "M0_Incandescent" or "M1_Daylight" or "M2_UVExcluded" or
                    "M3_Polarized" or "Flash" or "LED" or "Ambient" or "Custom")) throw new FormatException();
                map.Add(key,new(key,Start(range),step,light,spec.Element(Core+"Backing")?.Value));
            }
            return map;
        }

        static Dictionary<string,Dictionary<string,Spectrum>> Objects(XElement resources,
            Dictionary<string,Condition> conditions,CancellationToken cancellation)
        {
            var map=new Dictionary<string,Dictionary<string,Spectrum>>(StringComparer.Ordinal);
            foreach (var obj in Single(resources,Core+"ObjectCollection").Elements(Core+"Object"))
            {
                cancellation.ThrowIfCancellationRequested();
                var byName=new Dictionary<string,Spectrum>(StringComparer.Ordinal);
                if (!map.TryAdd(Id(obj,"Id"),byName)) throw new FormatException();
                _=Required(obj,"ObjectType");
                _=Required(obj,"Name");
                Date(Single(obj,Core+"CreationDate"));
                foreach (var value in obj.Elements(Core+"ColorValues").Elements(Core+"ReflectanceSpectrum"))
                {
                    if (value.HasElements || !conditions.TryGetValue(Id(value,"ColorSpecification"),out var spec))
                        throw new FormatException();
                    var samples=new List<double>();
                    string text=value.Value;
                    foreach (var word in text.AsSpan().SplitAny(" \t\r\n"))
                    {
                        if (word.Start.Equals(word.End)) continue;
                        if ((samples.Count&1023)==0) cancellation.ThrowIfCancellationRequested();
                        double sample=XmlConvert.ToDouble(text[word]);
                        if (sample is not (>-0.1 and <3.0)) throw new FormatException();
                        samples.Add(sample);
                    }
                    var name=(string?)value.Attribute("Name");
                    int start=value.Attribute("StartWL")==null ? spec.Start : Start(value);
                    if (samples.Count==0 || !byName.TryAdd(name??"",new(name,spec,start,samples.AsReadOnly())))
                        throw new FormatException();
                }
                // A reference without a name picks the sole spectrum or
                // the one unnamed spectrum alongside explicitly named ones.
                if (byName.Count==1) byName.TryAdd("",byName.Values.First());
            }
            return map;
        }

        static PdfSpotInk Ink(XElement ink,string name,Dictionary<string,Dictionary<string,Spectrum>> objects,
            CancellationToken cancellation,ref int remaining)
        {
            var patches=new List<PdfInkMeasurement>();
            HashSet<double>? paper=null,black=null;
            string? illumination=null,backing=null;
            foreach (var set in ink.Elements())
            {
                if (set.Name!=Sic+"MeasurementSet") throw new FormatException();
                string background=Required(set,"Background");
                var levels=new HashSet<double>();
                switch (background)
                {
                    case "Substrate" when paper==null: paper=levels; break;
                    case "Process_Black" when black==null: black=levels; break;
                    case "Other": break;
                    default: throw new FormatException();
                }
                foreach (var row in set.Elements())
                {
                    cancellation.ThrowIfCancellationRequested();
                    if (row.Name!=Sic+"Measurement" || row.HasElements) throw new FormatException();
                    var key=Id(row,"ObjectRef");
                    var label=row.Attribute("ReflectanceSpectrumNameRef")==null ? "" : Id(row,"ReflectanceSpectrumNameRef");
                    double tint=XmlConvert.ToDouble(Required(row,"TintLevel"));
                    if (tint is not (>=0 and <=100) || !levels.Add(tint) ||
                        !objects.TryGetValue(key,out var spectra) || !spectra.TryGetValue(label,out var value))
                        throw new FormatException();
                    var spec=value.Spec;
                    if ((remaining-=value.Samples.Count+(value.Name?.Length??0)+(spec.Backing?.Length??0)+spec.Id.Length)<0)
                        throw new InvalidDataException("Spot measurement limit.");
                    illumination??=spec.Illumination;
                    backing??=spec.Backing;
                    if (spec.Illumination!=null && illumination!=spec.Illumination || spec.Backing!=null && backing!=spec.Backing)
                        throw new FormatException();
                    patches.Add(new(background,tint,key,spec.Id,value.Name,spec.Illumination,spec.Backing,value.Start,
                        spec.Increment,value.Samples));
                }
                if (levels.Count==0) throw new FormatException();
            }
            // ISO 17972-4:2018, 5.2 and 5.3.2. A solid alone can
            // describe a single patch. A tint ramp includes the substrate.
            if (paper==null || !paper.Contains(100) || paper.Count>1 && !paper.Contains(0) ||
                black!=null && (paper.Count<3 || !paper.SetEquals(black))) throw new FormatException();
            string level=black!=null ? "CxF/X-4" : paper.Count>=3 ? "CxF/X-4a" : "CxF/X-4b";
            return new(name,Required(ink,"SubstrateName"),Required(ink,"SubstrateType"),level,patches.AsReadOnly());
        }

        internal static Dictionary<string,PdfSpotInk?> Read(byte[] data,CancellationToken cancellation)
        {
            var settings=new XmlReaderSettings
            {
                DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=8_000_000
            };
            using var input=new MemoryStream(data,writable:false);
            int nodes=250_000;
            // Bound depth and allocation before building indexes. No DTD,
            // schema location, link, or external object is followed.
            using (var preflight=XmlReader.Create(input,settings))
                while (preflight.Read())
                {
                    cancellation.ThrowIfCancellationRequested();
                    if ((nodes-=1+preflight.AttributeCount)<0 || preflight.Depth>128)
                        throw new InvalidDataException("Spectral XML limit.");
                }
            input.Position=0;
            using var reader=XmlReader.Create(input,settings);
            var root=XElement.Load(reader);
            if (root.Name!=Core+"CxF") throw new FormatException();
            var info=Single(root,Core+"FileInformation");
            if (info.Element(Core+"CreationDate") is { } created) Date(created);
            var resources=Single(root,Core+"Resources");
            var objects=Objects(resources,Conditions(resources),cancellation);
            var custom=Single(root,Core+"CustomResources");
            var names=new Dictionary<string,PdfSpotInk?>(StringComparer.Ordinal);
            int remaining=8_000_000;
            foreach (var ink in root.Descendants(Sic+"SpotInkCharacterisation"))
            {
                cancellation.ThrowIfCancellationRequested();
                string name=Required(ink,"SpotInkName");
                if (ink.Parent!=custom || names.ContainsKey(name))
                {
                    names[name]=null;
                    continue;
                }
                try { names.Add(name,Ink(ink,name,objects,cancellation,ref remaining)); }
                catch (Exception ex) when (ex is XmlException or FormatException or OverflowException) { names[name]=null; }
            }
            return names;
        }
    }
}
