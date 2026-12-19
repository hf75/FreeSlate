namespace FreeSlate;

/// <summary>Screen geometry in physical pixels (top left origin).</summary>
public sealed record PdfMediaMonitor(PdfViewBox Bounds, int Depth, bool Primary = false);

/// <summary>Space in physical pixels reserved outside the playback area.
/// Hosts can account for borders, title bars, resize handles and controls.</summary>
public readonly record struct PdfMediaInsets(double Left, double Top, double Right, double Bottom)
{
    internal double Horizontal => Left + Right;
    internal double Vertical => Top + Bottom;
    internal bool Valid => Left >= 0 && Top >= 0 && Right >= 0 && Bottom >= 0 &&
        Horizontal <= int.MaxValue && Vertical <= int.MaxValue;
}

public sealed record PdfMediaSoftware(string Name, IReadOnlyList<int> Version, string OperatingSystem);

public sealed record PdfMediaPlayer(PdfMediaSoftware Software, IReadOnlyList<string> Types)
{
    public bool RequiresTemporaryFile { get; init; }
    public bool SupportsBaseUrl { get; init; }
    public bool CanPlayWithoutInput { get; init; }
    public double MaxVolume { get; init; } = 1;

    internal bool Accepts(string contentType)
    {
        if (contentType.Length == 0) return true;
        string type = contentType.Split(';', 2)[0].Trim();
        return Types.Any(t => t.Equals(type, StringComparison.OrdinalIgnoreCase) ||
            t.EndsWith("/*", StringComparison.Ordinal) && type.StartsWith(t[..^1], StringComparison.OrdinalIgnoreCase));
    }
}

/// <summary>Explicit capabilities and preferences used to evaluate a rendition.
/// Software identifiers are declarative. They are never used as executable names.</summary>
public sealed record PdfMediaEnvironment
{
    static PdfMediaSoftware Current => new("FSLT_FreeSlate", [1,0],
        OperatingSystem.IsWindows() ? "win32" : OperatingSystem.IsMacOS() ? "macos" : "linux");

    public PdfMediaSoftware Viewer { get; init; } = Current;
    public IReadOnlyList<PdfMediaPlayer> Players { get; init; } = [new(Current,
        ["audio/wav","audio/x-wav","audio/wave","audio/vnd.wave","audio/aiff","audio/x-aiff","audio/basic",
         "image/jpeg","image/png","image/gif","image/webp","image/bmp"])];
    public string Language { get; init; } = System.Globalization.CultureInfo.CurrentUICulture.Name;
    public string Version { get; init; } = "2.0";
    public bool AudioDescriptions { get; init; }
    public bool Captions { get; init; }
    public bool Overdubs { get; init; }
    public bool Subtitles { get; init; }
    public long Bandwidth { get; init; } = long.MaxValue;
    public IReadOnlyList<PdfMediaMonitor> Monitors { get; init; } = [];
    public PdfViewBox? Document { get; init; }
    /// <summary>Optional absolute location of the containing PDF. Used as
    /// the best-effort media base only when an embedded clip omits BU.</summary>
    public string? DocumentUrl { get; init; }
    public PdfViewBox? Application { get; init; }
    public PdfMediaInsets FloatingFrame { get; init; }
    public IReadOnlyList<int> Windows { get; init; } = [0,1,2,3];

    internal void Validate()
    {
        if (DocumentUrl != null && !PdfMediaPlan.ValidMediaUrl(DocumentUrl) ||
            !FloatingFrame.Valid || Monitors.Count > 128 || Players.Count > 128 || Windows.Count > 32 ||
            Monitors.Any(m => !m.Bounds.Valid || m.Depth < 1) ||
            Document is { Valid:false } || Application is { Valid:false } ||
            Players.Any(p => p.Software.Version.Any(i => i < 0) || !double.IsFinite(p.MaxVolume) || p.MaxVolume < 0))
            throw new ArgumentException("Invalid media environment.");
    }

    static double Area(PdfViewBox a, PdfViewBox b) =>
        Math.Max(0, Math.Min(a.Left+a.Width,b.Left+b.Width) - Math.Max(a.Left,b.Left)) *
        Math.Max(0, Math.Min(a.Top+a.Height,b.Top+b.Height) - Math.Max(a.Top,b.Top));

    public int? SelectMonitor(int selector)
    {
        if (selector is < 0 or > 6) throw new ArgumentOutOfRangeException(nameof(selector));
        if (Monitors.Count == 0) return null;
        int? chosen = null;
        double best = double.NegativeInfinity;
        for (int i = 0; i < Monitors.Count; i++)
        {
            var m = Monitors[i];
            if (selector == 2 && m.Primary) return i;
            var bounds = m.Bounds;
            double area = Document is { } doc ? Area(doc, bounds) : 0;
            double value = selector switch
            {
                1 => area <= 0 ? double.NegativeInfinity : -area,
                3 => m.Depth, 4 => bounds.Width * bounds.Height, 5 => bounds.Height, 6 => bounds.Width, _ => area
            };
            if (value > best) (best, chosen) = (value, i);
        }
        return chosen ?? 0;
    }

    internal PdfViewBox? Place(PdfMediaWindow window, double? x = null, double? y = null)
    {
        if (window.MonitorIndex is not int id) return null;
        var monitor = Monitors[id].Bounds;
        if (window.Kind == 1) return monitor;
        if (window.Kind != 0) return null;
        var reference = window.RelativeTo switch
        {
            0 => Document ?? monitor,
            1 => Application ?? Document ?? monitor,
            2 => Desktop(), _ => monitor
        };
        // Table 284 / 295. D measures the playback area but P anchors
        // the complete window, including decorations, exactly once.
        double width = window.Width + window.Frame.Horizontal;
        double height = window.Height + window.Frame.Vertical;
        var r = new PdfViewBox(reference.Left + (x ?? window.Position % 3 / 2.0) * (reference.Width - width),
            reference.Top + (y ?? window.Position / 3 / 2.0) * (reference.Height - height), width, height);
        if (window.Offscreen == 0 || !r.Valid || FullyCovered(r)) return r;
        if (window.Offscreen == 2) throw new NotSupportedException("Floating media would be offscreen.");
        var nearest = Monitors.MaxBy(m => Area(m.Bounds, r))!.Bounds;
        if (Area(nearest,r) == 0) nearest = monitor;
        double w = Math.Min(r.Width, nearest.Width), h = Math.Min(r.Height, nearest.Height);
        return new(Math.Clamp(r.Left, nearest.Left, nearest.Left + (nearest.Width - w)),
            Math.Clamp(r.Top, nearest.Top, nearest.Top + (nearest.Height - h)), w, h);
    }

    PdfViewBox Desktop()
    {
        double x = Monitors.Min(m => m.Bounds.Left), y = Monitors.Min(m => m.Bounds.Top);
        return new(x,y,Monitors.Max(m => m.Bounds.Left + m.Bounds.Width) - x,
            Monitors.Max(m => m.Bounds.Top + m.Bounds.Height) - y);
    }

    // Test the union, including overlaps and gaps. Summing monitor areas
    // double counts mirrored outputs and misses holes in the virtual desktop.
    bool FullyCovered(PdfViewBox target)
    {
        var cuts = Monitors.SelectMany(m => new[] { m.Bounds.Left, m.Bounds.Left + m.Bounds.Width })
            .Where(x => x > target.Left && x < target.Left + target.Width).Append(target.Left).Distinct().Order();
        var ordered = Monitors.Select(m => m.Bounds).OrderBy(box => box.Top).ToArray();
        foreach (double x in cuts)
        {
            double covered = target.Top;
            foreach (var m in ordered)
            {
                if (m.Left > x || m.Left + m.Width <= x || m.Top > covered) continue;
                covered = Math.Max(covered, m.Top + m.Height);
            }
            if (covered < target.Top + target.Height) return false;
        }
        return true;
    }
}

public sealed record PdfMediaWindow
{
    public int Kind { get; init; } = 3;
    public int? MonitorIndex { get; init; }
    public PdfMediaInsets Frame { get; init; }
    /// <summary>Initial outer bounds in physical pixels, when monitors are known.</summary>
    public PdfViewBox? Bounds { get; init; }
    public PdfViewBox? PlaybackBounds => Kind == 0 && Bounds is { } outer
        ? new(outer.Left + Frame.Left, outer.Top + Frame.Top,
            Math.Max(0,outer.Width - Frame.Horizontal), Math.Max(0,outer.Height - Frame.Vertical))
        : Bounds;
    public IReadOnlyList<double> Background { get; init; } = [0,0,0];
    public double Opacity { get; init; } = 1;
    public int Width { get; init; }
    public int Height { get; init; }
    public int RelativeTo { get; init; }
    public int Position { get; init; } = 4;
    public int Offscreen { get; init; } = 1;
    public int Resize { get; init; }
    public bool TitleBar { get; init; } = true;
    public bool UserClose { get; init; } = true;
    public string? Title { get; init; }

    /// <summary>Apply a floating-window resize gesture in physical pixels.
    /// Use the larger relative movement as the driving axis when the
    /// requested playback rectangle must retain its aspect ratio.</summary>
    public PdfViewBox ConstrainResize(PdfViewBox requested, PdfViewBox? previous = null)
    {
        if (Kind != 0 || Resize is < 0 or > 2 || Width < 0 || Height < 0 || !Frame.Valid)
            throw new InvalidOperationException("Invalid floating media window.");
        if (!requested.Valid || previous is { Valid:false }) throw new ArgumentOutOfRangeException(nameof(requested));
        var old = previous ?? Bounds ?? new PdfViewBox(requested.Left, requested.Top,
            Width + Frame.Horizontal, Height + Frame.Vertical);
        if (Resize == 0 || Resize == 1 && (Width == 0 || Height == 0)) return old;
        double width = Math.Max(0, requested.Width - Frame.Horizontal);
        double height = Math.Max(0, requested.Height - Frame.Vertical);
        if (Resize == 1)
        {
            double scale = Math.Abs(requested.Width - old.Width) / Width >=
                           Math.Abs(requested.Height - old.Height) / Height ? width / Width : height / Height;
            width = Width * scale;
            height = Height * scale;
        }
        var result = requested with { Width = width + Frame.Horizontal, Height = height + Frame.Vertical };
        return result.Valid ? result : old;
    }

    /// <summary>Destination relative to the upper left of the play area.
    /// The caller clips overflow (fit 1 or 4) or provides scrolling (fit 3).</summary>
    public static PdfViewBox Fit(int fit, double width, double height, double playWidth, double playHeight)
    {
        if (fit is < 0 or > 5 || !new PdfViewBox(0,0,width,height).Valid || !new PdfViewBox(0,0,playWidth,playHeight).Valid)
            throw new ArgumentOutOfRangeException(nameof(fit));
        if (fit == 2) return new(0,0,playWidth,playHeight);
        double scale = fit switch
        {
            1 => Math.Max(playWidth / width, playHeight / height),
            3 or 4 => 1,
            _ => Math.Min(playWidth / width, playHeight / height)
        };
        width *= scale;
        height *= scale;
        double x = (playWidth - width) / 2, y = (playHeight - height) / 2;
        return new(fit == 3 ? Math.Max(0,x) : x, fit == 3 ? Math.Max(0,y) : y, width, height);
    }
}
