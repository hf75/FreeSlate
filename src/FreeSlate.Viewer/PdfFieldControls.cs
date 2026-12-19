using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Controls.Primitives;
using Avalonia.Platform.Storage;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // Keep an item identity even where both the label and export value repeat.
    sealed record PdfOption(int Position, string Label)
    {
        public override string ToString() => Label;
    }

    // Equal alternate names must still select distinct field dictionaries.
    sealed record PdfFieldLabel(int Index, string Caption)
    {
        public override string ToString() => Caption;
    }

    static Func<bool> EditPdfField(PdfDocument doc, string name, StackPanel controls, TextBlock error,
        Action changed, Func<bool> formulas)
    {
        var field = doc.DisplayFields.First(f => f.Name == name);
        controls.Children.Clear();
        void Label(string text) => controls.Children.Add(new TextBlock { Text = text,TextWrapping = TextWrapping.Wrap });
        Label(string.Join(" · ", new[]
        {
            field.Pages.Count > 0 ? "Seite " + string.Join(", ",field.Pages) : "",
            field.MaxLength != null ? $"Maximal {field.MaxLength} Zeichen" : "",
            (field.Flags & 2) != 0 ? "Pflichtfeld" : ""
        }.Where(s => s.Length > 0)));
        if (!doc.CanFillField(name))
        {
            Label(field.Type=="Sig" ? "Signaturfeld" : "Schreibgeschützt");
            Label(field.FormattedValue ?? string.Join("\n", field.Values));
            if (field.Type=="Sig")
            {
                Uri? uri;
                try { uri = doc.SignatureChoices(name)?.EnrollmentAddress(false); }
                catch (InvalidDataException) { uri = null; }
                if (uri!=null)
                {
                    Label("Falls dir ein passendes Zertifikat fehlt, nennt das Dokument diese externe Adresse.");
                    controls.Children.Add(new SelectableTextBlock { Name = "PdfEnrollmentAddress",
                        Text = uri.AbsoluteUri, TextWrapping = TextWrapping.Wrap });
                    var enroll = new Button { Name = "PdfEnrollmentOpen", Content = "Im Browser öffnen…" };
                    controls.Children.Add(enroll);
                    enroll.Click += async (_,_) =>
                    {
                        if (TopLevel.GetTopLevel(enroll) is not { } window) return;
                        try
                        {
                            if (!await window.Launcher.LaunchUriAsync(uri)) error.Text = "Die Adresse konnte nicht geöffnet werden.";
                        }
                        catch (Exception) { error.Text = "Die Adresse konnte nicht geöffnet werden."; }
                    };
                }
            }
            return () => true;
        }

        bool editable = field.Type == "Ch" && (field.Flags & (3 << 17)) == (3 << 17);
        bool multiple = field.Type == "Ch" && (field.Flags & (1 << 21)) != 0;
        bool radio = field.Type == "Btn" && (field.Flags & (1 << 15)) != 0;
        bool secret = field.Type == "Tx" && (field.Flags & 8192) != 0;
        var current = field.Values.FirstOrDefault() ?? "";
        TextBox? text = null;
        SelectingItemsControl? choices = null;
        bool combo = field.Type == "Ch" && (field.Flags & (1 << 17)) != 0;
        if (field.Type == "Tx" || editable)
        {
            bool lines = !secret && (field.Flags & 4096) != 0;
            text = new TextBox
            {
                Name = "PdfFieldValue", Text = secret ? "" : current, AcceptsReturn = lines,
                TextWrapping = TextWrapping.Wrap, MinHeight = lines ? 110 : 0, PasswordChar = secret ? '●' : '\0'
            };
            AutomationProperties.SetName(text,field.DisplayName);
            controls.Children.Add(text);
            if (secret) Label("Das Passwort bleibt nur während der Bearbeitung im Speicher. Es wird nicht ins PDF geschrieben.");
            if (!secret && (field.Flags & (1 << 20)) != 0)
            {
                var choose = new Button { Name = "PdfFieldFile", Content = "Dateinamen auswählen…" };
                controls.Children.Add(choose);
                Label("Nur der Dateiname wird übernommen. FreeSlate liest und überträgt den Inhalt nicht.");
                choose.Click += async (_,_) =>
                {
                    if (TopLevel.GetTopLevel(choose) is not { } window || !choose.IsEnabled) return;
                    choose.IsEnabled = false;
                    try
                    {
                        var files = await window.StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
                        {
                            Title = "Dateinamen für das Formular auswählen", AllowMultiple = false
                        });
                        try
                        {
                            if (files.Count == 1 && TopLevel.GetTopLevel(choose) == window)
                                text.Text = files[0].Name;
                        }
                        finally { foreach (var file in files) file.Dispose(); }
                    }
                    catch (Exception)
                    {
                        if (TopLevel.GetTopLevel(choose) == window) error.Text = "Der Dateiname konnte nicht übernommen werden.";
                    }
                    finally { choose.IsEnabled = true; }
                };
            }
        }
        if (field.Type != "Tx")
        {
            var items = field.ExportValues.Select((value,i) =>
                new PdfOption(i,field.Choices.ElementAtOrDefault(i) ?? value)).ToArray();
            choices = combo ? new ComboBox() : new ListBox
            {
                MaxHeight = 210,
                SelectionMode = multiple ? SelectionMode.Multiple | SelectionMode.Toggle :
                    radio && (field.Flags & (1 << 14)) != 0 ? SelectionMode.Single : SelectionMode.Toggle
            };
            choices.Name = "PdfFieldOptions";
            choices.ItemsSource = items;
            choices.HorizontalAlignment = HorizontalAlignment.Stretch;
            AutomationProperties.SetName(choices,field.DisplayName);
            controls.Children.Add(choices);
            foreach (var i in field.SelectedIndices)
            {
                if (multiple && choices is ListBox list) list.Selection.Select(i);
                else { choices.SelectedIndex = i; break; }
            }
            if (choices is ListBox { SelectedIndex: >= 0 } selected) selected.ScrollIntoView(selected.SelectedIndex);
        }
        int[] Selected() => choices is ListBox box ? box.Selection.SelectedIndexes.Order().ToArray() :
            choices is { SelectedIndex: >= 0 } ? [choices.SelectedIndex] : [];
        string? original = text?.Text;
        int[] initial = Selected();
        bool Commit()
        {
            var indices = Selected();
            if (initial.SequenceEqual(indices) && original == text?.Text) return true;
            try
            {
                bool selected = text == null || editable && indices.Length != 0 && text.Text == field.ExportValues[indices[0]];
                if (formulas())
                {
                    var result = selected ? doc.EditSelection(name,indices,PdfFormulas.Standard)
                        : doc.EditField(name,[text!.Text ?? ""],PdfFormulas.Standard);
                    if (!result.Accepted)
                    {
                        error.Text = $"Feld „{field.DisplayName}“ prüfen. Das Formular hat die Eingabe abgelehnt.";
                        return false;
                    }
                }
                else if (selected) doc.SetFieldSelection(name,indices);
                else doc.SetFieldValue(name,text!.Text ?? "");
                original = text?.Text;
                initial = indices;
                error.Text = "";
                changed();
                return true;
            }
            catch (PdfFieldCapacityException)
            {
                error.Text = $"Der Text passt nicht in das Feld „{field.DisplayName}“. Bitte kürze die Eingabe.";
                return false;
            }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or UnauthorizedAccessException or
                InvalidDataException or NotSupportedException)
            {
                error.Text = $"Feld „{field.DisplayName}“ prüfen. {ex.Message}";
                return false;
            }
        }
        if (choices != null)
        {
            bool updating = false;
            choices.SelectionChanged += (_,_) =>
            {
                if (updating) return;
                if (text != null && choices.SelectedIndex >= 0) text.Text = field.ExportValues[choices.SelectedIndex];
                if ((field.Flags & (1 << 26)) != 0) Commit();
            };
            if (text != null) text.TextChanged += (_,_) =>
            {
                if (choices.SelectedIndex < 0 || text.Text == field.ExportValues[choices.SelectedIndex]) return;
                updating = true;
                try { choices.SelectedIndex = -1; }
                finally { updating = false; }
            };
        }
        return Commit;
    }
}
