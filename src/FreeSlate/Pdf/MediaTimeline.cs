namespace FreeSlate;

/// <summary>Information supplied by a media decoder. Null duration is appropriate
/// for a still image or form. Frame starts and markers are absolute seconds.
/// Null Markers means marker seeking is unsupported. An empty map means
/// marker seeking is supported and the selected medium has no markers.</summary>
public sealed record PdfMediaTiming(double? Duration, double? FrameRate = null, double? TimeScale = null,
    IReadOnlyDictionary<string,double>? Markers = null, IReadOnlyList<double>? FrameStarts = null)
{
    internal void Validate()
    {
        if (Duration is double t && (!double.IsFinite(t) || t < 0) ||
            FrameRate is double rate && (!double.IsFinite(rate) || rate <= 0) ||
            TimeScale is double scale && (!double.IsFinite(scale) || scale <= 0))
            throw new ArgumentOutOfRangeException(nameof(Duration));
        if (FrameStarts == null) return;
        if (FrameStarts.Count > 10_000_000) throw new InvalidDataException("Media frame count limit.");
        double last = 0;
        for (int i = 0; i < FrameStarts.Count; i++)
        {
            double at = FrameStarts[i];
            if (!double.IsFinite(at) || at < last || at > Duration || i == 0 && at != 0)
                throw new InvalidDataException("Invalid media frame timestamps.");
            last = at;
        }
    }
}

public sealed record PdfMediaOffset(string Kind, double Value, string? Marker, bool Required)
{
    internal double Locate(PdfMediaTiming info, double start, double end, double fallback)
    {
        double absolute;
        switch (Kind)
        {
            case "M":
                if (Required && info.Markers == null)
                    throw new NotSupportedException("Required marker seeking is unavailable.");
                if (Marker != null && info.Markers != null && info.Markers.TryGetValue(Marker, out double point) &&
                    double.IsFinite(point) && point >= start && point <= end) return point;
                return fallback;
            case "T": absolute = start + Value; break;
            case "F" when info.FrameStarts is { Count: > 0 } frames:
                // Offset zero is the first frame of the inner clip. For a
                // variable-rate stream use the frame containing that start.
                int lo = 0, hi = frames.Count;
                while (lo + 1 < hi)
                {
                    int mid = lo + (hi - lo) / 2;
                    if (frames[mid] <= start) lo = mid;
                    else hi = mid;
                }
                absolute = Value == 0 ? start : Value >= frames.Count - lo ? end : frames[lo + (int)Value];
                break;
            case "F" when info.FrameRate is double rate: absolute = start + Value / rate; break;
            default:
                if (Required) throw new NotSupportedException("Required media offset cannot be resolved.");
                return fallback;
        }
        return Math.Min(end, absolute);
    }
}

public sealed record PdfMediaSection(PdfMediaOffset? Begin, PdfMediaOffset? End);
public sealed record PdfMovieTime(long Units, int? Scale)
{
    internal double Seconds(PdfMediaTiming info)
    {
        if (Units == 0) return 0;
        double scale = Scale ?? info.TimeScale ?? throw new NotSupportedException("Movie time scale is unavailable.");
        return Units / scale;
    }
}

public sealed partial record PdfMediaPlan(int MediaIndex, int? AssetIndex, string Name, string ContentType, string Player)
{
    public string? Alternative { get; init; }
    public string? BaseUrl { get; init; }
    public string TemporaryFile { get; init; } = "TEMPNEVER";
    public bool CanUseTemporaryFile { get; init; }
    public bool UserControls { get; init; }
    public bool AutoPlay { get; init; } = true;
    public double Volume { get; init; } = 1;
    public int Fit { get; init; } = 5;
    public string DurationKind { get; init; } = "I";
    public double? DurationSeconds { get; init; }
    public double Repeats { get; init; } = 1;
    public string Mode { get; init; } = "Once";
    public double Rate { get; init; } = 1;
    public bool Synchronous { get; init; }
    public bool Mix { get; init; }
    public int Rotation { get; init; }
    public PdfMovieTime? Start { get; init; }
    public PdfMovieTime? Duration { get; init; }
    public PdfMediaWindow Window { get; init; } = new();
    public int? Configuration { get; init; }
    public int? Instance { get; init; }
    public int? RenditionObject { get; init; }
    public int? ActionObject { get; init; }
    /// <summary>Inner section first. Each pair of offsets refers to the same previous range.</summary>
    public IReadOnlyList<PdfMediaSection> Sections { get; init; } = [];
    internal object? Identity { get; init; }
    internal object? Root { get; init; }

    /// <summary>Resolve media time only after the intrinsic clock is known.
    /// No content is opened or played by this method.</summary>
    public PdfMediaTimeline Resolve(PdfMediaTiming timing)
    {
        timing.Validate();
        double begin = 0;
        double end = timing.Duration ?? double.PositiveInfinity;
        if (timing.Duration.HasValue)
        {
            foreach (var section in Sections)
            {
                double b = section.Begin?.Locate(timing, begin, end, begin) ?? begin;
                double e = section.End?.Locate(timing, begin, end, end) ?? end;
                begin = b;
                end = Math.Max(begin, e);
            }
            if (Start != null) begin = Math.Min(end, begin + Start.Seconds(timing));
            if (Duration != null) end = Math.Min(end, begin + Duration.Seconds(timing));
        }
        double simple = DurationKind switch
        {
            "I" => end - begin,
            "T" when DurationSeconds is double seconds && double.IsFinite(seconds) && seconds >= 0 => seconds,
            "F" => double.PositiveInfinity,
            _ => throw new InvalidDataException("Invalid media duration.")
        };
        if (Repeats < 0 || !double.IsFinite(Repeats) || !double.IsFinite(Rate) ||
            !double.IsFinite(Volume) || Volume < 0 || !double.IsFinite(begin))
            throw new InvalidDataException("Invalid media play parameters.");
        double total = simple == 0 || end == begin ? 0 :
            Repeats == 0 || double.IsPositiveInfinity(simple) ? double.PositiveInfinity : simple * Repeats;
        return new(this, begin, Finite(end), Finite(simple), Finite(total));
        static double? Finite(double n) => double.IsFinite(n) ? n : null;
    }
}

/// <summary>Time is measured in media seconds. A null end or duration is indefinite.
/// ActiveDuration includes all iterations and any frozen tail of each iteration.</summary>
public sealed record PdfMediaTimeline(PdfMediaPlan Plan, double Begin, double? End, double? SimpleDuration,
    double? ActiveDuration)
{
    public PdfMediaPosition At(double elapsed)
    {
        if (!double.IsFinite(elapsed) || elapsed < 0) throw new ArgumentOutOfRangeException(nameof(elapsed));
        bool finished = ActiveDuration is double limit && elapsed >= limit;
        if (finished) elapsed = ActiveDuration!.Value;
        double iteration = 0, local = elapsed;
        if (SimpleDuration is double duration and > 0)
        {
            iteration = Math.Floor(elapsed / duration);
            if (!double.IsFinite(iteration)) throw new InvalidDataException("Media iteration limit.");
            local = elapsed % duration;
            if (finished && elapsed > 0)
            {
                double count = Plan.Repeats;
                iteration = Math.Ceiling(count) - 1;
                local = duration * (count - iteration);
            }
        }
        bool reverse = Plan.Rate < 0 ^ (Plan.Mode == "Palindrome" && iteration % 2 == 1);
        double length = End.HasValue ? End.Value - Begin : 0;
        bool frozen = End == null || local >= length;
        double at = reverse && End.HasValue ? End.Value - Math.Min(local, length) : Begin + Math.Min(local, length);
        return new(elapsed, at, iteration, reverse, frozen, finished);
    }
}

public sealed record PdfMediaPosition(double Elapsed, double SourceTime, double Iteration, bool Reverse,
    bool Frozen, bool Finished);

public enum PdfPlaybackState { Stopped, Playing, Paused, Ended, Closed }

/// <summary>Explicit, deterministic playback clock. The host supplies elapsed wall
/// time and presents frames. The session itself cannot start a codec or open a device.</summary>
public sealed class PdfMediaSession : IDisposable
{
    readonly PdfDocument document;
    public PdfMediaTimeline Timeline { get; }
    public PdfPlaybackState State { get; private set; }
    public PdfMediaPosition Position { get; private set; }
    public double Volume { get; private set; }
    /// <summary>A synchronous host yields control on completion or dismissal.</summary>
    public bool RetainsControl => Timeline.Plan.Synchronous &&
        State is PdfPlaybackState.Playing or PdfPlaybackState.Paused;
    public bool ControllerVisible => State == PdfPlaybackState.Ended ? Timeline.Plan.Mode == "Open" :
        Timeline.Plan.UserControls && State is PdfPlaybackState.Playing or PdfPlaybackState.Paused;
    public bool Audible => State == PdfPlaybackState.Playing && !Position.Frozen && Volume > 0 && Timeline.Plan.Rate != 0;

    internal PdfMediaSession(PdfDocument owner, PdfMediaTimeline timeline)
    {
        (document, Timeline) = (owner, timeline);
        Position = timeline.At(0);
        Volume = timeline.Plan.Volume;
    }

    void EnsureOpen() => ObjectDisposedException.ThrowIf(State == PdfPlaybackState.Closed, this);

    public void Activate()
    {
        EnsureOpen();
        Position = Timeline.At(0);
        State = Position.Finished ? PdfPlaybackState.Ended : Timeline.Plan.AutoPlay ?
            PdfPlaybackState.Playing : PdfPlaybackState.Paused;
    }

    public void Play()
    {
        EnsureOpen();
        if (State is PdfPlaybackState.Ended or PdfPlaybackState.Stopped) Position = Timeline.At(0);
        State = Position.Finished ? PdfPlaybackState.Ended : PdfPlaybackState.Playing;
    }

    public void Pause()
    {
        EnsureOpen();
        if (State == PdfPlaybackState.Playing) State = PdfPlaybackState.Paused;
    }

    public void Stop()
    {
        EnsureOpen();
        Position = Timeline.At(0);
        State = PdfPlaybackState.Stopped;
    }

    public void Seek(double elapsed)
    {
        EnsureOpen();
        Position = Timeline.At(elapsed);
        if (Position.Finished) State = PdfPlaybackState.Ended;
        else if (State != PdfPlaybackState.Playing) State = PdfPlaybackState.Paused;
    }

    public void SetVolume(double ratio)
    {
        EnsureOpen();
        if (!double.IsFinite(ratio) || ratio < 0) throw new ArgumentOutOfRangeException(nameof(ratio));
        Volume = ratio;
    }

    public PdfMediaPosition Elapse(double wallSeconds)
    {
        EnsureOpen();
        if (!double.IsFinite(wallSeconds) || wallSeconds < 0) throw new ArgumentOutOfRangeException(nameof(wallSeconds));
        if (State == PdfPlaybackState.Playing) Seek(Position.Elapsed + wallSeconds * Math.Abs(Timeline.Plan.Rate));
        return Position;
    }

    public void Dispose()
    {
        if (State == PdfPlaybackState.Closed) return;
        State = PdfPlaybackState.Closed;
        document.ForgetMedia(this);
    }
}

public sealed partial class PdfDocument
{
    readonly HashSet<PdfMediaSession> mediaSessions = [];
    CancellationTokenSource? mediaLifetime;

    /// <summary>Cancelled on document close, including while a host is
    /// presenting media in an independent window or awaiting a decoder.</summary>
    public CancellationToken MediaLifetime => disposed ? new(true) :
        (mediaLifetime ??= new CancellationTokenSource()).Token;

    /// <summary>Create a stopped session. Disposing the owning document closes
    /// every session associated with it, including paused and indefinite clocks.</summary>
    public PdfMediaSession OpenMedia(PdfMediaPlan plan, PdfMediaTiming timing)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        if (plan.Identity == null || plan.Identity != MediaOwner(plan.MediaIndex))
            throw new ArgumentException("Media plan belongs to another document.", nameof(plan));
        if (mediaSessions.Count >= 1024) throw new InvalidOperationException("PDF media session count limit.");
        var session = new PdfMediaSession(this, plan.Resolve(timing));
        mediaSessions.Add(session);
        return session;
    }

    internal void ForgetMedia(PdfMediaSession session) => mediaSessions.Remove(session);
    void CloseMedia()
    {
        foreach (var session in mediaSessions.ToArray()) session.Dispose();
        foreach (var session in richSessions.ToArray()) session.Dispose();
        foreach (var session in artworkSessions.ToArray()) session.Dispose();
        if (mediaLifetime is { } lifetime)
        {
            mediaLifetime = null;
            // Host callback failures must not prevent document cleanup.
            try { lifetime.Cancel(); }
            catch (AggregateException) { file.Warnings.Add("A media host failed during document close."); }
            finally { lifetime.Dispose(); }
        }
    }
}
