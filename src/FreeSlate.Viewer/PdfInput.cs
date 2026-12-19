using System.Globalization;
using System.Text;
using System.Text.Json;
using FreeSlate.Rendering;
using FreeSlate.Skia;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // One session owns the original reader until the next successful load.
    // Serialise changes and page generation. A late render from a previous
    // file can neither update the new view nor dispatch a link on its behalf.
    sealed class PdfInputSession(PdfDocument doc) : IDisposable
    {
        public readonly PdfDocument Doc = doc;
        PdfCompatibilityReader? compatibility;
        public PdfCompatibilityReader Compatibility => compatibility ??= Doc.BeginCompatibilityReading();
        public bool Incomplete => compatibility?.FirstError!=null;
        public readonly string Id = Guid.NewGuid().ToString("N");
        public readonly SemaphoreSlim Gate = new(1,1);
        public IReadOnlyList<PdfAnnotationArea>[] Map = [];
        public int[] ZoomPages = [];
        public Dictionary<int,double> NaturalZoom = [];
        public double Zoom;
        public bool Active, PresentCollection, First;
        public string? DisplayTitle;
        public PdfViewerPreferences Preferences = new();
        public PdfPrintSettings Preset = new();
        public bool Closed;
        public PdfDocument.ViewEvents? Activity;
        public PdfActionResult? Opening;
        public PdfOpenFragment? Fragment;
        public int Current;
        public int[] Visible = [];
        public int EventJumps;
        public long LastJump;

        public void Prepare(double zoom, bool first, string? fragment)
        {
            _ = Compatibility;
            Doc.UseViewerFrame();
            Preferences = Doc.ViewerPreferences;
            Preset = Doc.PrintPreset;
            Zoom = zoom;
            First=first;
            if (Preferences.DisplayDocTitle)
            {
                try
                {
                    var text=new StringBuilder(240);
                    foreach (var rune in Doc.Title.EnumerateRunes())
                    {
                        if (Rune.GetUnicodeCategory(rune) is UnicodeCategory.Control or UnicodeCategory.Format or
                            UnicodeCategory.LineSeparator or UnicodeCategory.ParagraphSeparator) continue;
                        if (text.Length+rune.Utf16SequenceLength>240) break;
                        text.Append(rune.ToString());
                    }
                    var safe=text.ToString().Trim();
                    if (safe.Length>0) DisplayTitle=safe;
                }
                catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or UnauthorizedAccessException)
                {
                    // Ignore a malformed optional title and retain the file name.
                }
            }
            if (first)
            {
                try
                {
                    PresentCollection = Doc.Collection is { } portfolio &&
                        (portfolio.Layout != "H" || portfolio.InitialTarget != "Container") &&
                        Doc.RequirementAssessment.CanPresent;
                }
                catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or UnauthorizedAccessException)
                {
                    // A broken portfolio must not suppress the containing PDF.
                }
            }
            if (first && Doc.PageCount > 0 && Doc.OpenAction != null)
            {
                try { Opening = Doc.ApplyLocalDocumentAction("OpenAction"); }
                catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or UnauthorizedAccessException)
                {
                    // A broken optional action must not prevent page display.
                }
            }
            if (Doc.HasPageTriggers()) Activity = Doc.CreateViewEvents();
            ZoomPages = Doc.ZoomSensitivePages().ToArray();
            Map = Enumerable.Range(1,Doc.PageCount).Select(Areas).ToArray();
            for (int page=1; page<=Map.Length; page++)
            {
                try
                {
                    if (Doc.PreferredZoom(page) is double factor && factor is >= .05 and <= 64)
                        NaturalZoom[page]=factor;
                }
                catch (Exception ex) when (ex is InvalidDataException or NotSupportedException)
                {
                    // A broken optional capture hint must not prevent page display.
                }
            }
            if (first && !string.IsNullOrEmpty(fragment) && Doc.PageCount != 0)
                Fragment = PdfOpenFragment.Read(Doc,fragment,Opening?.Destination?.Page ?? 1,Map);
        }

        public IReadOnlyList<PdfAnnotationArea> Areas(int page)
        {
            try { return Doc.AnnotationAreas(page); }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException)
            {
                return [];
            }
        }

        public void Dispose()
        {
            if (!Active && !Closed)
            {
                Closed = true;
                Doc.Dispose();
            }
        }

        public async Task CloseAsync()
        {
            await Gate.WaitAsync();
            try { Activity?.Close(); }
            catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or UnauthorizedAccessException or ArgumentException)
            {
                System.Diagnostics.Debug.WriteLine(ex.Message);
            }
            finally { Active = false; Dispose(); Gate.Release(); }
        }
    }

    internal static string PdfOpeningStatus(PdfDocument? document, string ordinary)
    {
        if (document == null) return ordinary;
        if (!document.VersionCompatibility.Supported)
            return "Unbekannte PDF-Version. Die Anzeige kann unvollständig sein. Änderungen können nicht angehängt werden.";
        if (document.RequirementAssessment.Results.Any(x=>x.Support != "Supported"))
            return "Einige Anforderungen der PDF-Datei werden nicht erfüllt. Anzeige und Bearbeitung können eingeschränkt sein.";
        return ordinary;
    }

    PdfInputSession? pdfInput;
    internal event Action<PdfViewUpdate>? ViewEventsApplied;

    void ReleasePdf()
    {
        var old = pdfInput;
        pdfInput = null;
        ResetPdfWindow();
        ClearPdfPanel();
        ScenePages.FragmentMarks = [];
        ScenePages.SetPdfAreas(null,true);
        if (old != null) _ = old.CloseAsync();
    }

    void UsePdf(PdfInputSession? owner)
    {
        if (owner == null || view == null) return;
        owner.Active = true;
        pdfInput = owner;
        if (owner.Incomplete)
        {
            owner.PresentCollection=false;
            owner.Map=[];
            ScenePages.SetPdfAreas([],true);
            return;
        }
        if (owner.Opening is { } first && first.Applied.Any(a => a is "Hide" or "ResetForm" or "SetOCGState"))
        {
            view = view with { Changes = new PdfChanges(owner.Doc.CaptureLayerState(),owner.Doc.CaptureFormEdits(),owner.Zoom,
                owner.Doc.CaptureActionState(),Digest:owner.Doc.SourceSha256) };
        }
        if (view.Scenes != null)
        {
            ScenePages.FragmentMarks = owner.Fragment?.Marks ?? [];
            ScenePages.SetPdfAreas(owner.Map,true);
        }
        ConfigurePdfPanel(owner);
        if (owner.Compatibility.OpeningNotice!=null) RevealPdfWindow();
    }

    async Task WebPdfMapAsync(PdfInputSession session)
    {
        if (session != pdfInput || !scripted || view?.Scenes != null) return;
        var encoded = await Task.Run(() => JsonSerializer.Serialize(session.Map));
        var marks = JsonSerializer.Serialize(session.Fragment?.Marks ?? []);
        if (session == pdfInput && scripted)
            await Web.InvokeScript($"freeSlateViewer.controls('{session.Id}',{encoded},true,{marks})");
    }

    void WebPdfInput(string payload)
    {
        var pieces = payload.Split(' ',7);
        if (!scripted || view?.Scenes != null || pdfInput == null || pieces.Length is not (4 or 6) ||
            pieces is not [var id,var ev,var p,var i,..] || id != pdfInput.Id ||
            !Enum.TryParse<PdfAnnotationInput>(ev,out var kind) || !Enum.IsDefined(kind) ||
            !int.TryParse(p,out var page) || !int.TryParse(i,out var index) ||
            page < 0 || page > pdfInput.Map.Length || index < -1) return;
        PdfAnnotationRef? hit = page == 0 ? null : new(page,index);
        if (hit != null && !pdfInput.Map[page-1].Any(a => a.Index == index)) return;
        PdfPointerPosition? position = null;
        if (pieces.Length == 6)
        {
            if (!double.TryParse(pieces[4],NumberStyles.Float,CultureInfo.InvariantCulture,out double x) ||
                !double.TryParse(pieces[5],NumberStyles.Float,CultureInfo.InvariantCulture,out double y) ||
                !double.IsFinite(x+y)) return;
            position = new(x,y);
        }
        _ = PdfInputAsync(kind,hit,position:position);
    }

    void ScalePdf(double zoom)
    {
        if (!double.IsFinite(zoom) || zoom < .05 || pdfInput == null || Math.Abs(zoom-pdfInput.Zoom) < 1e-6) return;
        _ = PdfInputAsync(null,null,zoom);
    }

    void PageActivity(int current, int[] visible)
    {
        if (pdfInput is not { } session || current < 1 || current > session.Map.Length ||
            visible.Any(n => n < 1 || n > session.Map.Length) ||
            session.Current == current && session.Visible.SequenceEqual(visible)) return;
        session.Current = current;
        PdfOriginalZoom.IsVisible=session.NaturalZoom.ContainsKey(current);
        session.Visible = visible;
        if (session.Activity!=null) _ = PdfInputAsync(null,null,viewport:(current,visible));
        if (panelOpen && panelChoice==2) _=FillPdfPanelAsync();
    }

    void WebPageActivity(string data)
    {
        if (pdfInput == null || !scripted || view?.Scenes != null || data.Length > 65536 ||
            data.Split(' ',3) is not [var id,var p,var v] || pdfInput.Id != id || !int.TryParse(p,out var current)) return;
        var pages = new List<int>();
        foreach (var s in v.Split(',',StringSplitOptions.RemoveEmptyEntries))
        {
            if (!int.TryParse(s,out int number)) return;
            pages.Add(number);
        }
        PageActivity(current,pages.ToArray());
    }

    internal async Task PdfInputAsync(PdfAnnotationInput? kind, PdfAnnotationRef? target, double? zoom = null,
        PdfPointerPosition? position = null, (int Page,int[] Visible)? viewport = null,
        (int Index,bool Visible)? layer=null)
    {
        if (pdfInput is not { Incomplete:false } session) return;
        await session.Gate.WaitAsync();
        try
        {
            if (session != pdfInput || view is not { } shown) return;
            var pdf = session.Doc;
            bool web = shown.Scenes == null;
            PdfAnnotationUpdate? update = null;
            PdfViewUpdate? events = null;
            PdfViewTarget? jump = null;
            PdfChanges? restart = null;
            Dictionary<int,PageScene> changed = [];
            Dictionary<int,string> sections = [];
            Dictionary<int,IReadOnlyList<PdfAnnotationArea>> maps = [];
            await Task.Run(() =>
            {
                IEnumerable<int> redraw;
                if (layer is { } choice)
                {
                    pdf.SetLayerVisible(choice.Index,choice.Visible);
                    redraw=Enumerable.Range(1,pdf.PageCount);
                    restart=new(pdf.CaptureLayerState(),pdf.CaptureFormEdits(),session.Zoom,pdf.CaptureActionState(),Digest:pdf.SourceSha256);
                }
                else if (zoom is double scale)
                {
                    if (Math.Abs(scale-session.Zoom) < 1e-6) return;
                    pdf.ConfigureLayers(pdf.ActiveLayerConfiguration,zoom:scale);
                    session.Zoom = scale;
                    redraw = session.ZoomPages;
                }
                else if (viewport is { } at && session.Activity != null)
                {
                    var state = events = session.Activity.Show(at.Page,at.Visible,openAction:false);
                    redraw = state.Redraw ? Enumerable.Range(1,pdf.PageCount) : [];
                    if (state.Destination is { } dest && dest.Page != at.Page)
                        jump = pdf.ViewTarget(dest);
                    if (state.Redraw)
                    {
                        restart = new(pdf.CaptureLayerState(),pdf.CaptureFormEdits(),session.Zoom,pdf.CaptureActionState(),Digest:pdf.SourceSha256);
                    }
                }
                else
                {
                    update = pdf.DispatchAnnotationInput(kind!.Value,target,position);
                    redraw = update.RedrawPages;
                    jump = pdf.ViewTarget(update.Destination);
                    if (update.ChangedDocument || update.ChangedField != null)
                    {
                        restart = new(pdf.CaptureLayerState(),pdf.CaptureFormEdits(),session.Zoom,pdf.CaptureActionState(),Digest:pdf.SourceSha256);
                    }
                }
                foreach (int number in redraw)
                {
                    if (web)
                    {
                        var scene = pdf.Scene(number);
                        sections.Add(number,HtmlScene.Page(scene,PdfContentBounds.Measure(scene)));
                    }
                    else changed.Add(number,pdf.DisplayPage(number).Scene);
                    if (layer != null || zoom != null || viewport != null || update?.ChangedDocument == true) maps.Add(number,session.Areas(number));
                }
            });
            if (session != pdfInput || view == null) return;
            foreach (var (n,areas) in maps) session.Map[n-1] = areas;
            if (restart != null) view = view with { Changes = restart, Html = null };
            if (web && scripted)
            {
                foreach (var (number,html) in sections)
                {
                    if (session != pdfInput) return;
                    string encoded = JsonSerializer.Serialize(html);
                    string areas = maps.TryGetValue(number,out var items) ? JsonSerializer.Serialize(items) : "null";
                    await Web.InvokeScript($"freeSlateViewer.redraw('{session.Id}',{number},{encoded},{areas})");
                }
            }
            else if (!web && changed.Count > 0)
            {
                var scenes = ScenePages.Scenes.ToArray();
                foreach (var (number,scene) in changed) scenes[number-1] = scene;
                ScenePages.Update(scenes);
                if (maps.Count > 0) ScenePages.SetPdfAreas(session.Map,false);
            }
            if (session != pdfInput) return;
            if (panelOpen && (panelChoice==2 && layer==null && (restart!=null || zoom!=null) ||
                panelChoice==0 && (changed.Count>0 || sections.Count>0))) _=FillPdfPanelAsync();
            if (events != null) ViewEventsApplied?.Invoke(events);
            if (jump != null)
            {
                if (viewport != null)
                {
                    long now = Environment.TickCount64;
                    if (now-session.LastJump > 1200) session.EventJumps = 0;
                    session.LastJump = now;
                    if (++session.EventJumps > 8)
                    {
                        StatusText.Text = "Wiederholte PDF-Seitenwechsel wurden angehalten.";
                        return;
                    }
                }
                await NavigatePdfAsync(jump);
            }
            else if (update?.MediaIndex is int index)
            {
                RevealPdfWindow();
                await OfferPdfMediaAsync(session,index);
            }
            else if (update?.Attachment is { } attachment)
            {
                RevealPdfWindow();
                panelChoice=3;
                panelOpen=true;
                ApplyPdfPanel(attachment);
            }
            else if (update?.Uri != null) Follow(update.Uri);
            else if (update?.EditField != null && PdfOptionsButton.IsEnabled)
                _ = ShowPdfOptionsAsync(false, update.EditField);
        }
        catch (Exception ex) when (ex is ArgumentException or IOException or InvalidOperationException or
            InvalidDataException or UnauthorizedAccessException or NotSupportedException)
        {
            if (session == pdfInput) StatusText.Text = $"Die PDF-Eingabe konnte nicht verarbeitet werden. {ex.Message}";
        }
        finally { session.Gate.Release(); }
    }
}
