using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Templates;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    sealed record BookmarkRow(int Index,PdfBookmark Item,bool Expanded);

    // Keep a flat virtualized view of the visible portion. Expanding one
    // branch does not discard the state of any of its descendants.
    static Control BookmarkPanel(IReadOnlyList<PdfBookmark> entries,Action<int?,PdfDestination?> jump)
    {
        var open=entries.Select(x=>x.InitiallyOpen).ToArray();
        var view=new ListBox { Name="PdfOutline", Focusable=true };
        var go=new Button { Name="PdfOutlineJump", Content="Zur Seite", IsEnabled=false };
        var branch=new Button { Name="PdfOutlineToggle", Content="Aufklappen", IsEnabled=false };
        var footer=new StackPanel
        {
            Orientation=Orientation.Horizontal, Spacing=8, Margin=new Thickness(0,8,0,0),
            Children={go,branch}
        };
        List<BookmarkRow> rows=[];
        void Refresh(int? select)
        {
            var next=new List<BookmarkRow>();
            int closed=int.MaxValue, active=-1;
            for (int i=0;i<entries.Count;i++)
            {
                var item=entries[i];
                if (item.Level>closed) continue;
                if (i==select) active=next.Count;
                closed=item.HasChildren && !open[i] ? item.Level : int.MaxValue;
                next.Add(new(i,item,open[i]));
            }
            rows=next;
            view.ItemsSource=rows;
            if (active>=0)
            {
                view.SelectedIndex=active;
                view.ScrollIntoView(active);
            }
        }
        void Toggle(BookmarkRow row)
        {
            if (!row.Item.HasChildren) return;
            open[row.Index]=!open[row.Index];
            Refresh(row.Index);
            view.Focus();
        }
        void Navigate()
        {
            if (view.SelectedItem is not BookmarkRow row) return;
            if (row.Item.Page.HasValue) jump(row.Item.Page,row.Item.Destination);
            else Toggle(row);
        }
        view.ItemTemplate=new FuncDataTemplate<BookmarkRow>((row,_) =>
        {
            // Avalonia clears a recycled container before assigning the next row.
            if (row is null) return null;
            var item=row.Item;
            var line=new DockPanel { Margin=new Thickness(Math.Min(120,item.Level*16),0,0,0) };
            Control arrow;
            if (item.HasChildren)
            {
                var toggle=new Button
                {
                    Name=$"PdfOutlineBranch{row.Index}", Width=26, Height=26,
                    Padding=new Thickness(0), Content=row.Expanded ? "▾" : "▸",
                    HorizontalContentAlignment=HorizontalAlignment.Center,
                    VerticalContentAlignment=VerticalAlignment.Center
                };
                AutomationProperties.SetName(toggle,item.Title+(row.Expanded ? " zuklappen" : " aufklappen"));
                toggle.Click+=(_,e)=>{ e.Handled=true; Toggle(row); };
                toggle.DoubleTapped+=(_,e)=>e.Handled=true;
                arrow=toggle;
            }
            else arrow=new Border { Width=26 };
            DockPanel.SetDock(arrow,Dock.Left);
            line.Children.Add(arrow);
            if (item.Page.HasValue)
            {
                var page=new TextBlock { Text=item.Page.Value.ToString(),VerticalAlignment=VerticalAlignment.Center,
                    Opacity=.8,Margin=new Thickness(12,0,4,0) };
                DockPanel.SetDock(page,Dock.Right);
                line.Children.Add(page);
            }
            var title=new TextBlock
            {
                Text=item.Title,TextTrimming=TextTrimming.CharacterEllipsis,Margin=new Thickness(8,0,0,0),
                FontWeight=item.Bold ? FontWeight.Bold : FontWeight.Normal,
                FontStyle=item.Italic ? FontStyle.Italic : FontStyle.Normal,
                VerticalAlignment=VerticalAlignment.Center
            };
            if (item.Color is uint rgb && rgb!=0) title.Foreground=new SolidColorBrush(Color.FromUInt32(0xff000000|rgb));
            ToolTip.SetTip(title,item.Title);
            line.Children.Add(title);
            return line;
        });
        view.SelectionChanged+=(_,_) =>
        {
            var row=view.SelectedItem as BookmarkRow;
            go.IsEnabled=row?.Item.Page!=null;
            branch.IsEnabled=row?.Item.HasChildren==true;
            branch.Content=row?.Expanded==true ? "Zuklappen" : "Aufklappen";
        };
        // Handle tree navigation before the flat ListBox moves the selection.
        view.AddHandler(KeyDownEvent,(_,e) =>
        {
            if (view.SelectedItem is not BookmarkRow row) return;
            if (e.Key==Key.Enter) Navigate();
            else if (e.Key==Key.Right && row.Item.HasChildren)
            {
                if (!row.Expanded) Toggle(row);
                else view.SelectedIndex++;
            }
            else if (e.Key==Key.Left && row.Expanded) Toggle(row);
            else if (e.Key==Key.Left && row.Item.ParentIndex is int parent)
                view.SelectedIndex=rows.FindIndex(r=>r.Index==parent);
            else return;
            e.Handled=true;
        },RoutingStrategies.Tunnel);
        view.DoubleTapped+=(_,_)=>Navigate();
        go.Click+=(_,_)=>Navigate();
        branch.Click+=(_,_)=>{ if (view.SelectedItem is BookmarkRow row) Toggle(row); };
        Refresh(null);
        DockPanel.SetDock(footer,Dock.Bottom);
        return new DockPanel { Children={footer,view} };
    }
}
