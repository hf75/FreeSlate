using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A group invocation in paint order. Indices start at zero. Shared
    /// forms can have different effective spaces at different invocation sites.</summary>
    public sealed record PdfGroupBlendingSpace(int Index, int? Parent, int? ObjectNumber, string Kind,
        bool Isolated, string? Declared, string Effective, int Components, int? ProfileObject, string Selection);

    public sealed partial class PdfDocument
    {
        /// <summary>Report the actual page, group and mask colour-space decisions
        /// in the current display configuration, including the selected output intent.</summary>
        public IReadOnlyList<PdfGroupBlendingSpace> GroupBlendingSpaces(int page,
            CancellationToken cancellationToken = default)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            cancellationToken.ThrowIfCancellationRequested();
            List<PdfGroupBlendingSpace> result = [];
            RenderPage(Page(page),page,false,groupTrace:result,traceToken:cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return result.AsReadOnly();
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        internal List<PdfGroupBlendingSpace>? GroupTrace { get; init; }
        internal CancellationToken TraceToken { get; init; }

        // PDF 2.0 11.7.2, Annex P. Keep one slot per channel count. A
        // four-channel intermediate group does not hide an earlier RGB
        // ancestor from a grandchild. A mask starts a separate hierarchy.
        readonly record struct Ancestor(object? Space,Dict? Definition,IccProfile? Forward);
        readonly record struct BlendAncestors(Ancestor Gray,Ancestor Rgb,Ancestor Cmyk)
        {
            public object? Nearest(int n) => n switch { 1 => Gray.Space, 3 => Rgb.Space, 4 => Cmyk.Space, _ => null };
            public IccProfile? Inherited(Dict definition) =>
                Gray.Definition == definition ? Gray.Forward :
                Rgb.Definition == definition ? Rgb.Forward :
                Cmyk.Definition == definition ? Cmyk.Forward : null;
            public BlendAncestors With(int n,Ancestor entry) => n switch
            {
                1 => this with { Gray = entry },
                3 => this with { Rgb = entry },
                4 => this with { Cmyk = entry },
                _ => this
            };
        }

        BlendAncestors ancestors;
        int? currentGroup;
        Dict? outputBlendProfile;
        object? PaintSpace(int count) => DefaultSpace(count) ?? ancestors.Nearest(count);
        bool ProcessProfile(ProcessSpace target) =>
            target == NativeCmyk || target.Subtractive && target.Profile != null &&
            (file.Version == "2.0" || TargetCalibration(target.Space,Device?.Profile));

        bool CieBlend(object? space)
        {
            string name = SpaceName(space);
            if (name is "CalGray" or "CalRGB") return true;
            if (name != "ICCBased" || file.Dictionary(file.Array(space).ElementAtOrDefault(1))
                is not { Stream: not null } profile || Profile(profile) == null) return false;
            var bytes = file.Decode(profile);
            return bytes.Length >= 20 && !bytes.AsSpan(16,4).SequenceEqual("Lab "u8);
        }

        // The ordinary display assumes RGB. A caller can instead simulate a
        // selected local output condition. Only use an invertible, compatible
        // profile for compositing. One-way profiles still describe sources.
        object? IntentBlend(int requested)
        {
            if (SelectedOutputIntent is not int index || file.Version != "2.0" ||
                Device is { NativeOutputIntent:false }) return null;
            var entries = file.Array(file.Resolve(page.Page.Get("OutputIntents")) ?? file.Catalog.Get("OutputIntents"));
            if ((uint)index >= entries.Length) throw new ArgumentOutOfRangeException(nameof(SelectedOutputIntent));
            if (file.Dictionary(entries[index]) is not { } entry) return null;
            try
            {
                if (file.IntentProfile(entry) is not { Length: >= 132 } bytes) return null;
                var kind = bytes.AsSpan(16,4);
                int n = kind.SequenceEqual("RGB "u8) ? 3 : kind.SequenceEqual("CMYK"u8) ? 4 :
                    kind.SequenceEqual("GRAY"u8) ? 1 : 0;
                if (n == 0 || requested != 0 && n != requested ||
                    Device?.Profile is { } dest && n != dest.Components) return null;
                if (IccProfile.Parse(bytes,n,intent,CompensateIcc,destination:true) is not { } reverse) return null;
                var profile = file.Dictionary(entry.Get("DestOutputProfile")) ??
                    new Dict { Stream = bytes, CryptProcessed = true, ["N"] = (double)n };
                if (file.Num(profile.Get("N")) != n || Profile(profile) == null) return null;
                groupDestinations[(profile,intent,CompensateIcc)] = reverse;
                outputBlendProfile = profile;
                return new object?[]{"ICCBased",profile};
            }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or OverflowException)
            {
                return null;
            }
        }

        object? SelectGroupSpace(Dict owner, Dict resources, object? raw, bool isolated, string kind)
        {
            TraceToken.ThrowIfCancellationRequested();
            bool top = kind == "Page", mask = kind == "SoftMask";
            bool modern = file.Version == "2.0";
            object? space = raw;
            string source = "Declared";
            if (space is string name && !BuiltInSpace(name))
                space = Resource(resources,"ColorSpace",name) ?? name;
            if (!isolated || raw == null)
            {
                space = null;
                source = top || mask ? "Device" : "Parent";
            }
            int channels = DeviceChannels(SpaceName(space));
            if (channels != 0)
            {
                var mapped = GroupColor(space,resources);
                if (mapped != null && !ReferenceEquals(space,mapped) && (!modern || CieBlend(mapped)))
                {
                    space = mapped;
                    source = "Default";
                }
                else if (modern && ancestors.Nearest(channels) is { } ancestor)
                {
                    space = ancestor;
                    source = "Ancestor";
                }
            }
            if (top && (space == null || DeviceChannels(SpaceName(space)) != 0) &&
                IntentBlend(channels) is { } simulated)
            {
                space = simulated;
                source = "OutputIntent";
            }
            if (modern && space != null && source != "Ancestor" && CieBlend(space))
            {
                var definition = SpaceName(space) == "ICCBased" ?
                    file.Dictionary(file.Array(space).ElementAtOrDefault(1)) : null;
                ancestors = ancestors.With(Components(space),new(space,definition,Profile(definition)));
            }
            if (GroupTrace is { } log)
            {
                if (log.Count >= 100_000) throw new InvalidDataException("Group colour report limit.");
                var parent = currentGroup is int p && source == "Parent" ? log[p] : null;
                string effective = space == null ? parent?.Effective ?? "DeviceRGB" : SpaceName(space);
                int? profile = effective == "ICCBased" ?
                    parent?.ProfileObject ?? file.Dictionary(file.Array(space).ElementAtOrDefault(1))?.Number : null;
                int count = space == null ? parent?.Components ?? 3 : Components(space);
                var item = new PdfGroupBlendingSpace(log.Count,currentGroup,owner.Number,kind,isolated,
                    raw == null ? null : SpaceName(raw),effective,count,profile,source);
                currentGroup = item.Index;
                log.Add(item);
            }
            return space;
        }
    }
}
