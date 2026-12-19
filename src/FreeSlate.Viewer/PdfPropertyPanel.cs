using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Layout;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    static PdfStructureElement[] PropertyOwners(PdfDocument doc)
    {
        if (!doc.AccessRights.CanCopy) return [];
        try
        {
            return doc.StructurePreorder().Select(position => position.Element)
                .Where(element => element.UserProperties.Count != 0).ToArray();
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or NotSupportedException or
            InvalidOperationException or ArgumentException or OverflowException) { return []; }
    }

    static Control PropertyPanel(PdfStructureElement[] owners,Action<int> jump)
    {
        // Only consume the presentation view. The raw attribute array can
        // also contain hidden values and unformatted private structures.
        var selector=new ComboBox { Name="PdfPropertyOwner", HorizontalAlignment=HorizontalAlignment.Stretch };
        var display=new ListBox { Name="PdfObjectProperties" };
        var show=new Button { Name="PdfPropertyPage", Content="Zur Seite", Margin=new Thickness(0,8,0,0) };
        AutomationProperties.SetName(selector,"Strukturelement");
        AutomationProperties.SetName(display,"Benutzereigenschaften");
        var area=new DockPanel { Margin=new Thickness(0,12) };
        DockPanel.SetDock(selector,Dock.Top);
        DockPanel.SetDock(show,Dock.Bottom);
        area.Children.Add(selector);
        area.Children.Add(show);
        area.Children.Add(display);

        static string Caption(PdfStructureElement element,int index)
        {
            string label=string.IsNullOrWhiteSpace(element.Title) ? element.RoleLabel : element.Title;
            return element.Page is int page ? $"{index+1}. {label} · Seite {page}" : $"{index+1}. {label}";
        }
        void Open()
        {
            int n=selector.SelectedIndex;
            if (n>=0 && n<owners.Length && owners[n].Page is int page)
                jump(page);
        }
        selector.ItemsSource=owners.Select(Caption).ToArray();
        selector.SelectionChanged+=(_,_) =>
        {
            int n=selector.SelectedIndex;
            var value=n>=0 && n<owners.Length ? owners[n] : null;
            show.IsEnabled=value?.Page!=null;
            display.ItemsSource=value?.UserProperties.Select(p=>$"{p.Name} · {p.DisplayValue}").ToArray();
        };
        show.Click+=(_,_)=>Open();
        display.DoubleTapped+=(_,_)=>Open();
        selector.SelectedIndex=0;
        return area;
    }
}
