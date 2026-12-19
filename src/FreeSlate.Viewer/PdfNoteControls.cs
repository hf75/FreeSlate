using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    internal sealed class NoteControls : StackPanel
    {
        readonly PdfDocument doc;
        readonly CheckBox write = new() { Name = "PdfAddNote", Content = "Kommentar mitspeichern" };
        readonly TextBox author = new() { Name = "PdfNoteAuthor", PlaceholderText = "Name für den Kommentar", MaxLength = 256 };
        readonly TextBox message = new()
        {
            Name = "PdfNoteText", PlaceholderText = "Kommentar", AcceptsReturn = true, MinHeight = 60,
            MaxHeight = 140, TextWrapping = TextWrapping.Wrap, MaxLength = 16000
        };
        readonly ComboBox position = new()
        {
            Name = "PdfNotePosition", MinWidth = 144,
            ItemsSource = new[] { "Oben links", "Oben rechts", "Mitte", "Unten links", "Unten rechts" }
        };
        readonly ComboBox operation = new()
        {
            Name = "PdfNoteMode", MinWidth = 144,
            ItemsSource = new[] { "Neue Notiz", "Antwort", "Markieren", "Markierung entfernen", "Annehmen",
                "Ablehnen", "Abbrechen", "Abgeschlossen", "Bewertung entfernen" }, SelectedIndex = 0
        };
        static readonly string?[] States = [null,null,"Marked","Unmarked","Accepted","Rejected","Cancelled","Completed","None"];
        readonly ComboBox reply = new()
        {
            Name = "PdfNoteRecipient", PlaceholderText = "Kommentar auswählen",
            HorizontalAlignment = HorizontalAlignment.Stretch, MaxDropDownHeight = 240
        };
        readonly TextBlock details = new() { Name = "PdfNoteHistory", TextWrapping = TextWrapping.Wrap };
        readonly TextBlock dates = new() { Name = "PdfAnnotationDates", TextWrapping = TextWrapping.Wrap };
        readonly List<PdfPageComment> choices = [];
        int loaded;

        public NoteControls(PdfDocument source,TextBox page,Func<int> number)
        {
            doc = source;
            Spacing = 6;
            bool view = doc.AccessRights.CanCopy;
            write.IsVisible = doc.AccessRights.CanAnnotate && !doc.IsTagged && !doc.HasXfa &&
                string.CompareOrdinal(doc.Version,"1.5") >= 0 &&
                (doc.Signatures.Count == 0 || doc.SignatureRestrictions.EffectivePermission is null or 3);
            IsVisible = view || write.IsVisible;
            var load = new Button { Name = "PdfReadNotes", Content = "Kommentare und Änderungsangaben lesen", IsVisible = view };
            load.Click += (_,_) =>
            {
                try { ReadPage(number()); }
                catch (Exception e) { Clear(); details.Text = e.Message; }
            };
            page.PropertyChanged += (_,change) =>
            {
                if (change.Property == TextBox.TextProperty && (!int.TryParse(page.Text,out int p) || p != loaded)) Clear();
            };
            reply.SelectionChanged += (_,_) =>
            {
                int index = reply.SelectedIndex;
                if (index >= 0 && index < choices.Count)
                {
                    var item = choices[index];
                    details.Text = $"{item.Author}  {item.Subject}  {item.State}\n{item.Content}";
                }
            };
            var editor = new StackPanel { IsVisible = false, Spacing = 6 };
            write.IsCheckedChanged += (_,_) => editor.IsVisible = write.IsChecked == true;
            operation.IsVisible = view;
            operation.SelectionChanged += (_,_) => position.IsVisible = operation.SelectedIndex == 0;
            position.SelectedIndex = 0;
            if (doc.Signatures.Count > 0)
                editor.Children.Add(new TextBlock
                {
                    Name = "PdfSignedNoteHint",
                    Text = "Die Signatur gilt für eine frühere Fassung. Manche Prüfprogramme melden auch erlaubte Kommentare als verdächtige Änderung.",
                    TextWrapping = TextWrapping.Wrap
                });
            editor.Children.Add(operation);
            editor.Children.Add(position);
            editor.Children.Add(author);
            editor.Children.Add(message);
            Children.Add(load);
            Children.Add(reply);
            Children.Add(new ScrollViewer { Content = details, MaxHeight = 128 });
            Children.Add(new ScrollViewer { Content = dates, MaxHeight = 120 });
            Children.Add(write);
            Children.Add(editor);
            Clear();
        }

        public bool CanWrite => write.IsVisible;
        public bool Editing => CanWrite && write.IsChecked == true;

        void Clear()
        {
            loaded = 0;
            reply.SelectedIndex = -1;
            reply.ItemsSource = null;
            reply.IsVisible = false;
            details.Text = "";
            dates.Text = "";
            choices.Clear();
        }

        internal void ReadPage(int page)
        {
            Clear();
            var labels = new List<string>();
            foreach (var thread in doc.CommentThreads(page))
            {
                foreach (var item in thread.Messages)
                {
                    if (labels.Count >= 10000) throw new InvalidDataException("Zu viele Kommentare für diese Ansicht.");
                    choices.Add(item);
                    static string Short(string text) => (text.Length > 40 ? text[..39]+"…" : text).ReplaceLineEndings(" ");
                    labels.Add(new string(' ',Math.Min(6,item.Depth)*2) +
                        (item.Depth > 0 ? "↳ " : "")+$"{Short(item.Author)} · {Short(item.State.Length == 0 ? item.Content : item.State)}");
                }
            }
            var changed = doc.AnnotationModifications(page);
            if (changed.Count > 0)
                dates.Text = "Zuletzt geändert\n" + string.Join("\n",changed.Select(
                    row => $"{row.Index+1} · {row.Subtype}  {row.Modified}"));
            loaded = page;
            reply.IsVisible = choices.Count > 0;
            reply.ItemsSource = labels;
            if (choices.Count > 0) reply.SelectedIndex = 0;
            else details.Text = "Keine Kommentare auf dieser Seite.";
        }

        internal PdfNoteEdit Read(int page,int? clockwise)
        {
            if (string.IsNullOrWhiteSpace(author.Text)) throw new ArgumentException("Gib deinen Namen für den Kommentar ein.");
            int mode = operation.IsVisible ? operation.SelectedIndex : 0;
            if ((uint)mode >= (uint)States.Length) throw new ArgumentException("Wähle die Art des Kommentars.");
            if (States[mode] == null && string.IsNullOrWhiteSpace(message.Text)) throw new ArgumentException("Gib einen Kommentar ein.");
            int? index = null;
            if (mode != 0)
            {
                if (loaded != page || (uint)reply.SelectedIndex >= (uint)choices.Count)
                    throw new ArgumentException("Lies zuerst die Kommentare dieser Seite und wähle einen aus.");
                var selected = choices[reply.SelectedIndex];
                if (mode > 1 && selected.State.Length != 0) throw new ArgumentException("Wähle den ursprünglichen Kommentar aus.");
                index = selected.Index;
            }
            var info = doc.PageInfo(page);
            var box = Place(info,clockwise ?? info.Rotation,mode == 0 ? position.SelectedIndex : 0);
            return new(page,box,author.Text.Trim(),message.Text ?? "") { State = States[mode], ReplyTo = index };
        }

        // Text icons remain upright. The fixed point is the upper left of
        // Rect in default user space, even after rotating the paper.
        internal static PdfPageRectangle Place(PdfPageInfo info,int angle,int position)
        {
            double left = Math.Max(info.MediaBox[0],info.CropBox[0]), bottom = Math.Max(info.MediaBox[1],info.CropBox[1]);
            double right = Math.Min(info.MediaBox[2],info.CropBox[2]), top = Math.Min(info.MediaBox[3],info.CropBox[3]);
            double width = right-left, height = top-bottom;
            if (angle is 90 or 270) (width,height) = (height,width);
            double size = Math.Min(18/info.UserUnit,Math.Min(width,height)/5);
            if (!(size > 0 && double.IsFinite(size))) throw new ArgumentException("Ungültige Seitengröße.");
            double x = position switch { 1 or 4 => width-2*size, 2 => (width-size)/2, _ => size };
            double y = position switch { 3 or 4 => height-2*size, 2 => (height-size)/2, _ => size };
            var (a,b) = angle switch
            {
                90 => (left+y,bottom+x), 180 => (right-x,bottom+y), 270 => (right-y,top-x), _ => (left+x,top-y)
            };
            return new(a,b-size,a+size,b);
        }
    }
}
