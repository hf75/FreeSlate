using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Media.Imaging;

namespace FreeSlate.Viewer;

internal sealed partial class PdfPortfolioWindow
{
    sealed record RowItem(PdfCollectionFolder? Folder, PdfCollectionItem? File, int Depth = 0)
    {
        internal string Name => Folder?.Name ?? File!.FileName;
        internal int Id => Folder?.Id ?? File!.Id;
        internal IReadOnlyDictionary<string,PdfCollectionValue> Values => Folder?.Values ?? File!.Values;
    }

    IBrush Palette(string key, IBrush fallback)
    {
        if (collection.Colors.GetValueOrDefault(key) is not [double r, double g, double b]) return fallback;
        static byte Channel(double n) => (byte)Math.Round(Math.Clamp(n,0,1)*255);
        return new SolidColorBrush(Color.FromRgb(Channel(r),Channel(g),Channel(b)));
    }

    string PathOf(int? id)
    {
        var path = new Stack<string>();
        var seen = new HashSet<int>();
        int length = 0;
        while (id is int key && seen.Add(key))
        {
            var node = session.Folder(key);
            if (length > 512) { path.Push("…"); break; }
            path.Push(node.Name);
            length += node.Name.Length + 5;
            id = node.ParentId;
        }
        return path.Count == 0 ? "Alle Dateien" : string.Join("  /  ",path);
    }

    async Task Visit(int? id)
    {
        session.Navigate(id);
        refreshing = true;
        search.Text = "";
        refreshing = false;
        offset = 0;
        initialEmpty = false;
        childPassword = null;
        await ShowEntries(true);
    }

    List<RowItem> Rows()
    {
        bool tree = mode == "Tree";
        var folders = session.Folders(tree);
        var items = session.Items(tree,search.Text);
        var children = folders.ToLookup(f => f.ParentId);
        var files = items.ToLookup(i => i.FolderId);
        var rows = new List<RowItem>(items.Count + folders.Count);
        var seen = new HashSet<int>();
        var pending = new Stack<(int? Id,int Depth,bool Files)>();
        pending.Push((session.CurrentFolderId,0,false));
        while (pending.TryPop(out var level))
        {
            if (level.Files)
            {
                foreach (var item in files[level.Id]) rows.Add(new(null,item,level.Depth));
                continue;
            }
            if (level.Depth > 0)
            {
                var node = session.Folder(level.Id!.Value);
                if (!seen.Add(node.Id)) continue;
                if (tree || string.IsNullOrEmpty(search.Text) || node.Name.Contains(search.Text,StringComparison.OrdinalIgnoreCase))
                    rows.Add(new(node,null,level.Depth-1));
                if (!tree) continue;
            }
            pending.Push((level.Id,level.Depth,true));
            foreach (var node in children[level.Id].Reverse())
                pending.Push((node.Id,level.Depth+1,false));
        }
        return rows;
    }

    static TextBlock Cell(string text, double width, IBrush brush, bool bold = false)
    {
        var label = new TextBlock
        {
            Text = text, Width = width, Foreground = brush, Margin = new(3),
            TextTrimming = TextTrimming.CharacterEllipsis, FontWeight = bold ? FontWeight.SemiBold : FontWeight.Normal
        };
        ToolTip.SetTip(label,text);
        return label;
    }

    Button Entry(RowItem row, PdfCollectionField[] fields)
    {
        bool folder = row.Folder != null;
        bool selected = !folder && row.Id == session.SelectedItemId;
        var button = new Button
        {
            Name = "Portfolio" + (folder ? "Folder" : "Item") + row.Id,
            Margin = new(2), Padding = new(5), BorderThickness = new(selected ? 2 : 1),
            HorizontalAlignment = HorizontalAlignment.Stretch, HorizontalContentAlignment = HorizontalAlignment.Left,
            Background = Palette("CardBackground",Brushes.White),
            BorderBrush = selected ? Brushes.DodgerBlue : Palette("CardBorder",Brushes.LightGray)
        };
        var primary = Palette("PrimaryText",Brushes.Black);
        var secondary = Palette("SecondaryText",Brushes.DimGray);
        string icon = folder ? "▸  " : selected ? "●  " : "    ";
        if (mode == "D")
        {
            var line = new StackPanel { Orientation = Orientation.Horizontal };
            line.Children.Add(Cell(icon + row.Name,164,primary,folder));
            foreach (var field in fields)
                line.Children.Add(Cell(row.Values.GetValueOrDefault(field.Key)?.Display ?? "",144,secondary));
            button.Content = line;
        }
        else if (mode == "Tree")
        {
            button.Margin = new(4 + 16 * Math.Min(12,row.Depth),1,1,1);
            button.Content = Cell(icon + row.Name,270,primary,folder);
        }
        else
        {
            var tile = new StackPanel { Width = 152 };
            var image = new Image { Width = 102, Height = 62, Stretch = Stretch.Uniform };
            string type = folder ? "Ordner" : Path.GetExtension(row.Name).TrimStart('.').ToUpperInvariant();
            if (type.Length is 0 or > 12) type = "Datei";
            var fallback = Cell(type,112,secondary,true);
            fallback.TextAlignment = TextAlignment.Center;
            fallback.HorizontalAlignment = HorizontalAlignment.Center;
            fallback.VerticalAlignment = VerticalAlignment.Center;
            var panel = new Grid { Height = 68 };
            panel.Children.Add(fallback);
            panel.Children.Add(image);
            tile.Children.Add(panel);
            thumbnailRequests.Add((image,row.Id,folder));
            tile.Children.Add(Cell(icon + row.Name,146,primary,true));
            if (mode == "T")
                foreach (var column in fields.Where(f => f.Subtype != "F").Take(2))
                    tile.Children.Add(Cell(row.Values.GetValueOrDefault(column.Key)?.Display ?? "",146,secondary));
            button.Content = tile;
        }
        button.Click += (_,_) => Dispatch(async () =>
        {
            if (folder) { await Visit(row.Id); return; }
            if (session.SelectedItemId != row.Id) childPassword = null;
            session.Select(row.Id);
            initialEmpty = false;
            if (mode == "Tree") offset = 0;
            if (!preview.IsVisible) split.SelectedIndex = 1;
            await ShowEntries(true);
        });
        return button;
    }

    async Task ShowEntries(bool render)
    {
        Configure();
        batch = mode == "D" ? Math.Min(Batch,Math.Max(1,4096/Math.Max(1,session.Fields.Count))) : Batch;
        var rows = Rows();
        path.Text = PathOf(session.CurrentFolderId);
        path.MaxWidth = 390;
        levelUp.IsEnabled = session.CurrentFolderId != session.RootFolderId;
        offset = Math.Clamp(offset,0,Math.Max(0,(rows.Count-1)/batch*batch));
        if (render && session.SelectedItemId is int selected && rows.FindIndex(i => i.File?.Id == selected) is int index && index >= 0)
            offset = index/batch*batch;
        int end = Math.Min(offset+batch,rows.Count);
        left.IsEnabled = offset > 0;
        right.IsEnabled = end < rows.Count;
        count.Text = rows.Count == 0 ? "Keine Einträge" : $"{offset+1}–{end} von {rows.Count}";
        left.IsVisible = right.IsVisible = rows.Count > batch;
        var fields = session.Fields.Where(f => f.Visible).ToArray();
        Panel panel = mode switch
        {
            "FilmStrip" => new StackPanel { Orientation = Orientation.Horizontal },
            "T" => new WrapPanel { Width = Math.Max(188,list.Bounds.Width > 0 ? list.Bounds.Width - 18 : 370) },
            "FreeForm" => new Canvas(),
            _ => new StackPanel()
        };
        panel.Background = Palette("Background",Brushes.WhiteSmoke);
        if (mode == "D")
        {
            var header = new StackPanel { Orientation = Orientation.Horizontal, Margin = new(8,3) };
            header.Children.Add(Cell("Eintrag",164,Brushes.Black,true));
            foreach (var field in fields) header.Children.Add(Cell(field.Name,144,Brushes.Black,true));
            panel.Children.Add(header);
        }
        foreach (var old in thumbnails) old.Dispose();
        thumbnails.Clear();
        thumbnailRequests.Clear();
        var random = new Random(347 + offset + (session.CurrentFolderId ?? 0));
        var order = Enumerable.Range(0,end-offset).ToArray();
        random.Shuffle(order);
        if (panel is Canvas canvas)
        {
            canvas.Width = 590;
            canvas.Height = 125 * ((end - offset + 2)/3);
        }
        for (int i = offset; i < end; i++)
        {
            var button = Entry(rows[i],fields);
            if (panel is Canvas)
            {
                int slot = order[i-offset];
                Canvas.SetLeft(button,194*(slot%3)+random.Next(18));
                Canvas.SetTop(button,125*(slot/3)+random.Next(8));
            }
            panel.Children.Add(button);
        }
        list.Content = panel;
        list.Offset = default;
        UpdateEditTargets();
        if (render) await ShowPreview(1);
        if (!closed && mode != "H" && thumbnailRequests.Count != 0)
            await ShowThumbnails();
    }

    async Task ShowThumbnails()
    {
        var requests = thumbnailRequests.ToArray();
        var pictures = await Task.Run(() =>
        {
            var images = new Dictionary<int,byte[]>();
            long budget = 16_000_000;
            int pages = 12;
            for (int i=0; i<requests.Length && !closed; i++)
            {
                var (_,id,folder) = requests[i];
                try
                {
                    if (folder)
                    {
                        if (session.Folder(id).HasThumbnail && doc.CollectionFolderThumbnail(id) is { } icon &&
                            (budget -= (long)icon.Width*icon.Height*4) >= 0) images[i] = icon.Png;
                    }
                    else if (session.Item(id).AttachmentIndex is int index)
                    {
                        var info = doc.Attachments[index];
                        if (info.HasThumbnail && doc.AttachmentThumbnail(index) is { } icon &&
                            (budget -= (long)icon.Width*icon.Height*4) >= 0) images[i] = icon.Png;
                        else if (pages > 0 && (info.MediaType == "application/pdf" ||
                                 info.Name.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase)) &&
                                 info.DeclaredSize is null or <= 8_388_608)
                        {
                            pages--;
                            using var child = doc.OpenCollectionItem(id);
                            if (child.RequirementAssessment.CanPresent && child.PageCount > 0)
                                images[i] = MainWindow.MediaBitmap(child.DisplayPage(1).Scene,154,96);
                        }
                    }
                }
                catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or
                    NotSupportedException or InvalidOperationException or ArgumentException or OverflowException)
                {
                    // A locked or unavailable preview still has a named, selectable card.
                }
                if (budget <= 0) break;
            }
            return images;
        });
        if (closed) return;
        foreach (var (index,data) in pictures)
        {
            var bitmap = new Bitmap(new MemoryStream(data,false));
            thumbnails.Add(bitmap);
            var image = requests[index].Target;
            image.Source = bitmap;
            if (image.Parent is Grid grid) grid.Children[0].IsVisible = false;
        }
    }

    sealed record Preview(byte[]? Bytes, string Label, int Number = 0, int Total = 0, bool Child = false, bool Locked = false);

    Preview ReadPreview(int? selected, int number)
    {
        if (initialEmpty) return new(null,"Keine Datei zum Anzeigen");
        Preview Render(PdfDocument source,string name,bool child)
        {
            if (!source.RequirementAssessment.CanPresent || source.PageCount == 0)
                return new(null,"Für diese PDF ist keine Vorschau verfügbar.");
            int n = Math.Clamp(number,1,source.PageCount);
            return new(MainWindow.MediaBitmap(source.DisplayPage(n).Scene,1360,1480),
                $"{name}   ·   Seite {n} von {source.PageCount}",n,source.PageCount,child && source.Collection != null);
        }
        if (selected is not int id) return Render(doc,"Hauptdokument",false);
        var item = session.Item(id);
        try
        {
            using var child = session.OpenItem(id,childPassword);
            return Render(child,item.FileName,true);
        }
        catch (PdfPasswordException) { return new(null,"Passwort für " + item.FileName,Locked:true); }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException)
        {
            if (item.AttachmentIndex is not int index)
                return new(null, item.FileName + "   ·   Keine gespeicherte Vorschau");
            if (doc.AttachmentThumbnail(index) is { } thumb)
                return new(thumb.Png,item.FileName + "   ·   Gespeichertes Vorschaubild");
            var info = doc.Attachments[index];
            if (info.MediaType is "image/png" or "image/jpeg" or "image/webp")
            {
                var bytes = doc.ReadAttachment(index);
                using var input = new MemoryStream(bytes,false);
                using var codec = SkiaSharp.SKCodec.Create(input);
                if (codec is { Info.Width: > 0, Info.Height: > 0 } &&
                    (long)codec.Info.Width*codec.Info.Height <= 16_000_000) return new(bytes,item.FileName);
            }
            return new(null,item.FileName + "   ·   Keine lokale PDF-Vorschau verfügbar");
        }
    }

    async Task ShowPreview(int number)
    {
        int? id = session.SelectedItemId;
        metadata.Children.Clear();
        page.Source = null;
        picture?.Dispose();
        picture = null;
        caption.Text = "";
        nested.IsVisible = unlock.IsVisible = retry.IsVisible = earlier.IsVisible = later.IsVisible = false;
        if (id is int key)
        {
            var item = session.Item(key);
            var title = Line("FileName");
            title.Text = item.Name;
            title.FontWeight = FontWeight.SemiBold;
            metadata.Children.Add(title);
            if (!string.IsNullOrEmpty(item.Description))
            {
                var desc = Line("Description");
                desc.Text = item.Description;
                metadata.Children.Add(desc);
            }
            foreach (var field in session.Fields.Where(f => f.Visible))
            {
                var row = Line("Value" + metadata.Children.Count);
                row.Text = field.Name + "    " + item.Values.GetValueOrDefault(field.Key)?.Display;
                metadata.Children.Add(row);
            }
        }
        var result = await Task.Run(() => ReadPreview(id,number));
        if (closed) return;
        caption.Text = result.Label;
        previewNumber = result.Number;
        nested.IsVisible = result.Child;
        unlock.IsVisible = retry.IsVisible = result.Locked;
        earlier.IsVisible = later.IsVisible = result.Total > 1;
        earlier.IsEnabled = result.Number > 1;
        later.IsEnabled = result.Number < result.Total;
        if (result.Bytes != null)
        {
            picture = new Bitmap(new MemoryStream(result.Bytes,false));
            page.Source = picture;
        }
    }
}
