using System.Globalization;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;

namespace FreeSlate.Viewer;

// The parent suspends playback and navigation until the dialog and its
// writer have both stopped. The same source stays open after a copy.
sealed class PdfModelMarkupWindow : Window
{
    readonly PdfDocument document;
    readonly PdfArtworkSession scene;
    readonly string? password;
    readonly CancellationTokenSource cancel;
    readonly IReadOnlyList<PdfArtworkMarkup> comments;
    readonly PdfArtworkNoteAnchor suggestedAnchor;
    readonly ComboBox entries = new() { Name="PdfMarkupEntries", MaxDropDownHeight=210 };
    readonly ComboBox kinds = new() { Name="PdfMarkupKinds" };
    readonly TextBox author = new() { Name="PdfMarkupAuthor", MaxLength=4096, PlaceholderText="Name im Kommentar" };
    readonly TextBox message = new()
    {
        Name="PdfMarkupMessage", MaxLength=65536, AcceptsReturn=true, MinHeight=82, MaxHeight=160,
        TextWrapping=TextWrapping.Wrap, PlaceholderText="Kommentar für diese Ansicht"
    };
    readonly TextBox area = new() { Name="PdfMarkupArea", MaxLength=200 };
    readonly StackPanel projection = new() { Name="PdfMarkupProjection", Spacing=5 };
    readonly TextBox anchor = new() { Name="PdfMarkupAnchor", MaxLength=160 };
    readonly TextBox label = new() { Name="PdfMarkupLabel", MaxLength=160 };
    readonly TextBox title = new() { Name="PdfMarkupTitle", MaxLength=4096, PlaceholderText="Name der Messung" };
    readonly CheckBox remove = new() { Name="PdfMarkupDelete", Content="Kommentar in der Kopie entfernen" };
    readonly TextBlock notice = new() { Name="PdfMarkupNotice", TextWrapping=TextWrapping.Wrap };
    readonly Button save = new() { Name="PdfMarkupSave", Content="Kopie speichern …" };
    readonly StackPanel panel = new() { Spacing=6 };
    Task saving = Task.CompletedTask;
    internal Func<Task<string?>> SelectCopyPath { get; set; }

    internal PdfModelMarkupWindow(PdfDocument doc, PdfArtworkSession session, string? password,
        IReadOnlyList<PdfArtworkMarkup> comments, PdfArtworkNoteAnchor suggestedAnchor, CancellationToken token)
    {
        document=doc;
        scene=session;
        this.password=password;
        this.comments=comments;
        this.suggestedAnchor=suggestedAnchor;
        cancel=CancellationTokenSource.CreateLinkedTokenSource(token);
        SelectCopyPath=Pick;
        Title="PDF · 3D-Kommentare";
        Width=540; Height=680; MinWidth=350; MinHeight=330;
        ShowInTaskbar=false;
        WindowStartupLocation=WindowStartupLocation.CenterOwner;
        var grid=new Grid { RowDefinitions=new("*,Auto,Auto"), Margin=new(16) };
        grid.Children.Add(new ScrollViewer { Content=panel });
        Grid.SetRow(notice,1);
        grid.Children.Add(notice);
        var actions=new WrapPanel { Margin=new(0,10,0,0) };
        Grid.SetRow(actions,2);
        grid.Children.Add(actions);
        var close=new Button { Name="PdfMarkupClose", Content="Schließen", Margin=new(6,0,0,0) };
        actions.Children.Add(save);
        actions.Children.Add(close);
        Content=grid;
        static TextBlock Text(string text) => new() { Text=text, TextWrapping=TextWrapping.Wrap };
        panel.Children.Add(Text("Gespeicherte Ansicht · "+session.Current!.Name));
        panel.Children.Add(entries);
        panel.Children.Add(kinds);
        panel.Children.Add(author);
        panel.Children.Add(message);
        panel.Children.Add(Text("Seitenkoordinaten in der Reihenfolge links, unten, rechts, oben"));
        panel.Children.Add(area);
        projection.Children.Add(Text("Weltkoordinaten des Ankerpunkts (X Y Z)"));
        projection.Children.Add(anchor);
        projection.Children.Add(Text("Weltkoordinaten der Beschriftung (X Y Z)"));
        projection.Children.Add(label);
        projection.Children.Add(title);
        projection.Children.Add(Text("Ein Rechteck ohne Fläche zeigt nur die Beschriftung im Modell."));
        panel.Children.Add(projection);
        panel.Children.Add(remove);
        panel.Children.Add(Text("Die Kopie enthält diese Änderung und alle früheren Fassungen. "+
            "Gelöschte Kommentare bleiben dort wiederherstellbar. Weitere ungespeicherte Änderungen sind nicht enthalten."));
        entries.HorizontalAlignment=kinds.HorizontalAlignment=HorizontalAlignment.Stretch;
        var options=new List<string> { "Notiz", "Rechteck", "Ellipse", "Linie", "Beschriftung am Modell" };
        if (doc.Version!="2.0" || !doc.AccessRights.CanModify) options.RemoveAt(4);
        kinds.ItemsSource=options;
        entries.ItemsSource=new[] { "Neu anlegen" }.Concat(comments.Select(c=>
        {
            string body=c.Contents.Length>60 ? c.Contents[..60]+"…" : c.Contents;
            return $"#{c.AnnotationIndex+1} · {options[(int)c.Kind]} · {body.ReplaceLineEndings(" ")}";
        })).ToArray();
        entries.SelectionChanged+=(_,_)=>LoadEntry();
        kinds.SelectionChanged+=(_,_)=>LoadKind();
        remove.IsCheckedChanged+=(_,_)=>Refresh();
        entries.SelectedIndex=0;
        close.Click+=(_,_)=>Close();
        save.Click+=(_,_)=> { if (saving.IsCompleted) saving=Save(); };
        Closed+=(_,_)=>cancel.Cancel();
    }

    PdfArtworkMarkup? Selected => entries.SelectedIndex>0 ? comments[entries.SelectedIndex-1] : null;
    PdfArtworkMarkupKind Kind => (PdfArtworkMarkupKind)kinds.SelectedIndex;

    static string Numbers(params double[] values) =>
        string.Join(" ",values.Select(x=>x.ToString("R",CultureInfo.CurrentCulture)));
    static string Point(PdfPoint3 point) => Numbers(point.X,point.Y,point.Z);
    static double[] Parse(TextBox input,int length)
    {
        var items=(input.Text ?? "").Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries);
        if (items.Length!=length) throw new FormatException($"Bitte {length} Zahlen mit Leerzeichen trennen.");
        var values=new double[length];
        for (int i=0;i<length;i++)
            if (!double.TryParse(items[i].Replace(',','.'),NumberStyles.Float,CultureInfo.InvariantCulture,
                out values[i]) || !double.IsFinite(values[i]))
                throw new FormatException("Ungültige Koordinate.");
        return values;
    }

    static PdfPoint3 World(TextBox input)
    {
        var numbers=Parse(input,3);
        return new(numbers[0],numbers[1],numbers[2]);
    }

    void LoadEntry()
    {
        var item=Selected;
        remove.IsChecked=false;
        remove.IsVisible=item!=null;
        author.Text=item?.Author ?? "";
        message.Text=item?.Contents ?? "";
        kinds.SelectedIndex=(int)(item?.Kind ?? PdfArtworkMarkupKind.Text);
        LoadKind();
    }

    void LoadKind()
    {
        var rect=scene.Artwork.Rectangle;
        double side=Math.Min(20,Math.Min(rect.Width,rect.Height)*.25);
        var bounds=Selected?.Rectangle ?? (Kind==PdfArtworkMarkupKind.Projection ? default :
            new PdfPageRectangle(rect.Left,rect.Top-side,rect.Left+side,rect.Top));
        area.Text=Numbers(bounds.Left,bounds.Bottom,bounds.Right,bounds.Top);
        var point=Selected?.Anchor ?? suggestedAnchor;
        anchor.Text=Point(point.Position);
        label.Text=Point(point.TextPosition);
        title.Text=point.Title ?? "";
        projection.IsVisible=Kind==PdfArtworkMarkupKind.Projection;
        Refresh();
    }

    void Refresh()
    {
        bool edit=remove.IsChecked!=true;
        author.IsEnabled=message.IsEnabled=projection.IsEnabled=edit;
        kinds.IsEnabled=Selected==null;
        area.IsEnabled=edit && Selected?.Kind!=PdfArtworkMarkupKind.Line;
        save.Content=edit ? "Kopie speichern …" : "Kopie ohne Kommentar speichern …";
        notice.Text="";
    }

    PdfArtworkMarkup Edit()
    {
        if (!scene.AtPreset || entries.SelectedIndex<0 || kinds.SelectedIndex<0)
            throw new InvalidOperationException("Bitte erneut eine gespeicherte Ansicht auswählen.");
        var selected=Selected;
        if (selected!=null && remove.IsChecked==true) return selected with { Delete=true };
        if (string.IsNullOrWhiteSpace(author.Text) || string.IsNullOrWhiteSpace(message.Text))
            throw new ArgumentException("Bitte Namen und Kommentar eingeben.");
        var box=Parse(area,4);
        var bounds=new PdfPageRectangle(box[0],box[1],box[2],box[3]);
        if (box[0]>box[2] || box[1]>box[3] || Kind!=PdfArtworkMarkupKind.Projection &&
            (box[0]==box[2] || box[1]==box[3]))
            throw new FormatException("Bitte ein gültiges Seitenrechteck eingeben.");
        var edit=selected ?? PdfArtworkMarkup.AtCurrentView(scene,Kind,bounds,author.Text,message.Text);
        var point=Kind==PdfArtworkMarkupKind.Projection ? (edit.Anchor ?? suggestedAnchor) with
        {
            Position=World(anchor), TextPosition=World(label),
            Title=string.IsNullOrWhiteSpace(title.Text) ? null : title.Text.Trim()
        } : null;
        return edit with { Author=author.Text, Contents=message.Text, Rectangle=bounds, Anchor=point };
    }

    async Task<string?> Pick()
    {
        var file=await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title="PDF-Kopie mit 3D-Kommentaren speichern", DefaultExtension="pdf",
            FileTypeChoices=[new("PDF-Dokument") { Patterns=["*.pdf"] }],
            SuggestedFileName="3D-Kommentare.pdf"
        });
        return file?.TryGetLocalPath();
    }

    async Task Save()
    {
        var token=cancel.Token;
        try
        {
            save.IsEnabled=panel.IsEnabled=false;
            notice.Text="";
            var edit=Edit();
            if (await SelectCopyPath() is not { } target) return;
            token.ThrowIfCancellationRequested();
            if (!string.Equals(Path.GetExtension(target),".pdf",StringComparison.OrdinalIgnoreCase))
                throw new FormatException("Die Kopie benötigt die Dateiendung .pdf.");
            if (File.Exists(target)) throw new IOException();
            notice.Text="Die neue Fassung wird geprüft …";
            await Task.Run(()=>MainWindow.SavePdfCopy(target,false,stream=>
            {
                document.WriteArtworkMarkupCopy(stream,edit,password,cancellationToken:token);
                token.ThrowIfCancellationRequested();
            }),token);
            if (!token.IsCancellationRequested)
                notice.Text="Kopie gespeichert. Für weitere Änderungen an der Kopie öffne diese Datei.";
        }
        catch (OperationCanceledException) when (token.IsCancellationRequested) { }
        catch (IOException) { notice.Text="Bitte einen neuen Dateinamen in einem beschreibbaren Ordner wählen."; }
        catch (UnauthorizedAccessException) { notice.Text="Die Berechtigung zum Speichern dieser Änderung fehlt."; }
        catch (Exception ex) when (ex is not OutOfMemoryException) { notice.Text=ex.Message; }
        finally { save.IsEnabled=panel.IsEnabled=true; }
    }

    internal async Task Finish()
    {
        try { await saving; }
        finally { cancel.Dispose(); }
    }
}
