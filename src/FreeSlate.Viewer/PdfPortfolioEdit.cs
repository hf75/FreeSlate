using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;

namespace FreeSlate.Viewer;

internal sealed partial class PdfPortfolioWindow
{
    readonly ComboBox column = new() { Name = "PortfolioField", Width = 164 };
    readonly TextBox value = new() { Name = "PortfolioData", Width = 195, PlaceholderText = "Wert" };
    readonly TextBox prefix = new() { Name = "PortfolioPrefix", Width = 82, PlaceholderText = "Präfix" };
    readonly TextBox name = new() { Name = "PortfolioName", Width = 164, PlaceholderText = "Ordnername" };
    readonly ComboBox move = new() { Name = "PortfolioTarget", Width = 210 };
    readonly Button remove = Command("Remove","Entfernen");
    readonly Button put = Command("Set","Wert übernehmen");
    readonly Button clear = Command("Clear","Wert löschen");
    readonly Button initial = Command("Initial","Als Startdatei");
    readonly Button relocate = Command("Move","Verschieben");
    readonly Button rename = Command("Rename","Ordner umbenennen");
    readonly CheckBox confirm = new() { Name = "PortfolioConfirm", Content = "Entfernen erlauben" };
    readonly TextBlock target = Line("Editing");
    PdfCollectionField[] editable = [];
    int[] destinations = [];
    int? selectedFolder => session.SelectedItemId == null ? session.CurrentFolderId : null;

    Control EditPanel()
    {
        var tools = new StackPanel { Spacing = 5, Margin = new(0,5) };
        var folder = Command("NewFolder","Neuer Ordner");
        var include = Command("Add","Datei hinzufügen …");
        var display = Command("KeepLayout","Ansicht übernehmen");
        var order = Command("KeepOrder","Sortierung übernehmen");
        var container = Command("Container","Hauptdokument als Start");
        editable = session.Fields.Where(f => f.Editable && f.Subtype is "S" or "D" or "N" or "F" or "Desc" or "ModDate" or "CreationDate").ToArray();
        column.ItemsSource = editable.Select(f => f.Name).ToArray();
        column.SelectedIndex = editable.Length > 0 ? 0 : -1;
        column.SelectionChanged += (_,_) => FillValue();
        tools.Children.Add(target);
        var cells = Row(column,prefix,value,put,clear);
        cells.IsVisible = editable.Length != 0;
        tools.Children.Add(cells);
        var folders = Row(name,folder,rename,move,relocate);
        folders.IsVisible = doc.Version == "2.0";
        tools.Children.Add(folders);
        tools.Children.Add(Row(include,confirm,remove,initial,container));
        tools.Children.Add(Row(display,order));
        var note = Line("Notice");
        note.Text = "Die Kopie enthält frühere Fassungen und die Bytes entfernter Dateien. " +
            "Separate Änderungen an Formularen und Ebenen werden hier nicht gespeichert.";
        tools.Children.Add(note);

        void Change(Action change) => Dispatch(async () =>
        {
            change();
            saved = false;
            await ShowEntries(true);
        });

        void Edit(bool empty)
        {
            if (column.SelectedIndex < 0 || (session.SelectedItemId ?? selectedFolder) is not int id) return;
            var key = editable[column.SelectedIndex].Key;
            string? data = empty ? null : value.Text ?? "";
            string? pre = empty || !prefix.IsEnabled ? null : prefix.Text;
            bool folder = selectedFolder.HasValue;
            Change(() => session.SetValue(id,key,data,pre,folder));
        }
        put.Click += (_,_) => Edit(false);
        clear.Click += (_,_) => Edit(true);
        initial.Click += (_,_) => Change(() => session.SetInitial(session.SelectedItemId));
        container.Click += (_,_) => Change(() => session.SetInitial(null));
        display.Click += (_,_) => Change(() =>
        {
            session.SetLayout(mode);
            if (doc.Version != "2.0") return;
            if (mode == "H") { session.SetSplit("N"); return; }
            double size = orientation == "H" ? main.Bounds.Height : main.Bounds.Width;
            double first = orientation == "H" ? browser.Bounds.Height : browser.Bounds.Width;
            var percentage = size > 5 ? (double?)Math.Clamp(100*first/(size - 5),0,100) : null;
            session.SetSplit(orientation,percentage);
        });
        order.Click += (_,_) => Change(() => session.OrderBy(session.Ordering,true));
        folder.Click += (_,_) => Change(() => { session.AddFolder(name.Text ?? ""); name.Text = ""; });
        rename.Click += (_,_) => Change(() => session.RenameFolder(session.CurrentFolderId!.Value, name.Text ?? ""));
        relocate.Click += (_,_) => Change(() =>
        {
            if (move.SelectedIndex < 0) return;
            int destination = destinations[move.SelectedIndex];
            if (session.SelectedItemId is int id) session.MoveItem(id,destination);
            else if (selectedFolder is int node) session.MoveFolder(node,destination);
        });
        remove.Click += (_,_) => Change(() =>
        {
            if (confirm.IsChecked != true) throw new InvalidOperationException("Bestätige das Entfernen für die Kopie.");
            if (session.SelectedItemId is int id) session.RemoveItem(id);
            else if (selectedFolder is int node)
            {
                var parent = session.Folder(node).ParentId;
                session.RemoveEmptyFolder(node);
                session.Navigate(parent);
            }
            confirm.IsChecked = false;
        });
        include.Click += (_,_) => Dispatch(async () =>
        {
            var picked = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
                { Title = "Datei in das PDF-Portfolio aufnehmen", AllowMultiple = false });
            if (closed || picked.FirstOrDefault()?.TryGetLocalPath() is not { } path) return;
            using var input = File.OpenRead(path);
            if (input.Length > 128*1024*1024) throw new InvalidOperationException("Die Datei ist größer als 128 MiB.");
            var bytes = new byte[(int)input.Length];
            await input.ReadExactlyAsync(bytes);
            if (closed) return;
            string mime = Path.GetExtension(path).ToLowerInvariant() switch
            {
                ".pdf" => "application/pdf", ".png" => "image/png", ".jpg" or ".jpeg" => "image/jpeg",
                ".txt" => "text/plain", ".xml" => "application/xml", _ => "application/octet-stream"
            };
            session.Select(session.AddFile(Path.GetFileName(path),bytes,mime));
            initialEmpty = false;
            saved = false;
            await ShowEntries(true);
        });
        save.Click += (_,_) => Dispatch(async () =>
        {
            var location = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                { Title = "Portfolio als neue PDF speichern", SuggestedFileName = "Portfolio.pdf", DefaultExtension = "pdf" });
            if (closed || location?.TryGetLocalPath() is not { } path) return;
            await WriteCopy(path);
            saved = true;
            status.Text = "Kopie geprüft und gespeichert unter " + path;
        });
        return new Expander
        {
            Name = "PortfolioEdit", Header = "Portfolio bearbeiten", IsEnabled = doc.AccessRights.CanModify,
            HorizontalAlignment = HorizontalAlignment.Stretch, HorizontalContentAlignment = HorizontalAlignment.Stretch,
            Content = new ScrollViewer { MaxHeight = 208, Content = tools }
        };
    }

    void UpdateEditTargets()
    {
        target.Text = session.SelectedItemId is int id ? "Datei   ·   " + session.Item(id).FileName :
            selectedFolder is int folder ? "Ordner   ·   " + session.Folder(folder).Name : "Hauptdokument";
        bool editable = selectedFolder.HasValue || session.SelectedItemId.HasValue;
        confirm.IsChecked = false;
        column.IsEnabled = editable;
        initial.IsEnabled = session.SelectedItemId != null;
        rename.IsEnabled = selectedFolder != null;
        remove.IsEnabled = editable && (session.SelectedItemId != null || selectedFolder != session.RootFolderId);
        relocate.IsEnabled = remove.IsEnabled && session.RootFolderId != null;
        var all = session.AllFolders;
        destinations = all.Select(f => f.Id).ToArray();
        move.ItemsSource = all.Select(i => all.Count <= 4096 ? PathOf(i.Id) : $"{i.Name}  ·  {i.Id}").ToArray();
        move.SelectedIndex = -1;
        FillValue();
    }

    void FillValue()
    {
        if (column.SelectedIndex < 0 || !column.IsEnabled)
        {
            put.IsEnabled = clear.IsEnabled = value.IsEnabled = prefix.IsEnabled = false;
            value.Text = prefix.Text = "";
            return;
        }
        var field = editable[column.SelectedIndex];
        var cells = session.SelectedItemId is int id ? session.Item(id).Values : session.Folder(selectedFolder!.Value).Values;
        var previous = cells.GetValueOrDefault(field.Key);
        put.IsEnabled = value.IsEnabled = true;
        clear.IsEnabled = field.Subtype != "F";
        prefix.IsEnabled = field.Subtype is "S" or "D" or "N";
        prefix.Text = previous?.Prefix ?? "";
        value.PlaceholderText = field.Subtype switch
        {
            "D" or "CreationDate" or "ModDate" => "D:JJJJMMTT",
            "N" => "Zahl mit Dezimalpunkt", _ => "Wert"
        };
        value.Text = previous?.Text ?? "";
    }

    internal Task WriteCopy(string path) => Task.Run(() =>
    {
        using var buffer = new MemoryStream();
        session.Save(buffer);
        buffer.Position = 0;
        using var copy = PdfDocument.Open(buffer,password);
        if (copy.Collection == null || copy.PageCount != doc.PageCount ||
            copy.Revisions.Count != doc.Revisions.Count + (session.Modified ? 1 : 0))
            throw new InvalidDataException("Die neue PDF-Fassung konnte nicht bestätigt werden.");
        using var target = File.Open(path,FileMode.CreateNew,FileAccess.Write,FileShare.None);
        buffer.WriteTo(target);
    });
}
