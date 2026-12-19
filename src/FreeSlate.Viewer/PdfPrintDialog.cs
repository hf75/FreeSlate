using System.Globalization;
using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    internal static Window PrintSettingsWindow(PdfPrintSettings preset, bool enforce, int count)
    {
        var dialog = new Window
        {
            Title = "PDF für den Druck vorbereiten", Width = 500, Height = 535,
            MinWidth = 390, MinHeight = 380, ShowInTaskbar = false,
            WindowStartupLocation = WindowStartupLocation.CenterOwner
        };
        var body = new StackPanel { Spacing = 12 };
        void Field(string label,Control input)
        {
            AutomationProperties.SetName(input,label);
            body.Children.Add(new StackPanel
            {
                Spacing = 4, Children = { new TextBlock { Text=label,FontWeight=FontWeight.SemiBold }, input }
            });
        }
        var pages = new TextBox
        {
            Name="PdfPrintRanges", PlaceholderText="Alle Seiten", HorizontalAlignment=HorizontalAlignment.Stretch,
            Text=string.Join(", ",preset.PrintPageRange.Select(p=>p.First==p.Last ?
                p.First.ToString(CultureInfo.InvariantCulture) : FormattableString.Invariant($"{p.First}-{p.Last}")))
        };
        var copies = new NumericUpDown
        {
            Name="PdfPrintCopies",Value=preset.NumCopies,Minimum=1,Maximum=int.MaxValue,Increment=1,
            FormatString="0",HorizontalAlignment=HorizontalAlignment.Stretch
        };
        var scale = new ComboBox
        {
            Name="PdfPrintScale", ItemsSource=new[]{"Vorgabe des Druckprogramms","Originalgröße (100 %)"},
            SelectedIndex=preset.PrintScaling=="None" ? 1 : 0, IsEnabled=!enforce,
            HorizontalAlignment=HorizontalAlignment.Stretch
        };
        string?[] binding = [null,"Simplex","DuplexFlipLongEdge","DuplexFlipShortEdge"];
        var duplex = new ComboBox
        {
            Name="PdfPrintSides",ItemsSource=new[]{"Vorgabe des Druckers","Einseitig",
                "Beidseitig, lange Kante","Beidseitig, kurze Kante"},
            SelectedIndex=Math.Max(0,Array.IndexOf(binding,preset.Duplex)),
            HorizontalAlignment=HorizontalAlignment.Stretch
        };
        var tray = new CheckBox
        {
            Name="PdfPrintTray",IsThreeState=true,IsChecked=preset.PickTrayByPDFSize,
            Content="Papierfach nach PDF-Seitengröße auswählen"
        };
        ToolTip.SetTip(tray,"Ein Strich lässt die Auswahl dem Druckprogramm.");
        Field($"Seiten von 1 bis {count}  ·  z. B. 1, 3-5",pages);
        Field("Exemplare",copies);
        Field(enforce ? "Skalierung laut PDF verbindlich" : "Skalierung",scale);
        Field("Papierseiten",duplex);
        body.Children.Add(tray);
        body.Children.Add(new TextBlock
        {
            Text="Die Druckkopie enthält alle Seiten und diese Vorgaben. Prüfe sie im Druckprogramm, bevor du den Druck startest.",
            TextWrapping=TextWrapping.Wrap
        });
        var issue = new TextBlock { Name="PdfPrintIssue", TextWrapping=TextWrapping.Wrap, IsVisible=false };
        var ok = new Button { Name="PdfPrintPrepare", Content="Druckkopie öffnen", IsDefault=true };
        var cancel = new Button { Name="PdfPrintCancel", Content="Abbrechen", IsCancel=true };
        cancel.Click+=(_,_)=>dialog.Close();
        ok.Click+=(_,_) =>
        {
            void Invalid(string text,Control input)
            {
                issue.Text=text;
                issue.IsVisible=true;
                input.Focus();
            }
            if (copies.Value is not decimal n || n<1 || n>int.MaxValue || n!=decimal.Truncate(n))
            {
                Invalid("Gib eine ganze Zahl ab 1 ein.",copies);
                return;
            }
            List<PdfPrintPageRange> chosen = [];
            if (!string.IsNullOrWhiteSpace(pages.Text))
                foreach (string part in pages.Text.Split(',',StringSplitOptions.TrimEntries))
                {
                    var pair = part.Split('-',StringSplitOptions.TrimEntries);
                    if (pair.Length>2 || !int.TryParse(pair[0],NumberStyles.None,CultureInfo.InvariantCulture,out int first) ||
                        !int.TryParse(pair[^1],NumberStyles.None,CultureInfo.InvariantCulture,out int last) ||
                        first<1 || last>count || first>last)
                    {
                        Invalid($"Gib einzelne Seiten oder aufsteigende Bereiche zwischen 1 und {count} ein.",pages);
                        return;
                    }
                    chosen.Add(new(first,last));
                }
            dialog.Close(new PdfPrintSettings
            {
                PrintScaling=enforce || scale.SelectedIndex==1 ? "None" : "AppDefault",
                Duplex=binding[Math.Clamp(duplex.SelectedIndex,0,3)],PickTrayByPDFSize=tray.IsChecked,
                NumCopies=(int)n,PrintPageRange=chosen
            });
        };
        var footer = new StackPanel
        {
            Spacing=10,Margin=new Thickness(0,12,0,0),Children =
            {
                issue,
                new StackPanel { Orientation=Orientation.Horizontal,HorizontalAlignment=HorizontalAlignment.Right,
                    Spacing=8, Children={cancel,ok} }
            }
        };
        DockPanel.SetDock(footer,Dock.Bottom);
        dialog.Content=new DockPanel
        {
            Margin=new Thickness(22),Children={footer,new ScrollViewer { Content=body }}
        };
        return dialog;
    }
}
