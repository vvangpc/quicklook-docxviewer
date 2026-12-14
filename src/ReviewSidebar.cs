using System;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;

namespace QuickLook.Plugin.PatentDocxViewer
{
    internal sealed partial class ReviewPane
    {
        private Button filterButton, copyButton;
        private ContextMenu filterMenu;

        private Border SidebarPanel(ListBox entries)
        {
            var title = new TextBlock
            {
                Text = "修订和批注", TextTrimming = TextTrimming.CharacterEllipsis,
                FontSize = 15, FontWeight = FontWeights.SemiBold,
                Foreground = ReviewPalette.Ink, VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(14, 0, 2, 0)
            };
            var heading = new DockPanel { Margin = new Thickness(0, 0, 7, 0) };
            filterButton = IconButton("ReviewFilter", "筛选", "M2,3 H18 L12,10 V16 L8,18 V10 Z", OpenFilter);
            copyButton = IconButton("ReviewCopy", "复制当前筛选的意见", "M7,7 H17 V18 H7 Z M4,14 H2 V2 H13 V4", CopySummary);
            heading.Children.Add(copyButton);
            heading.Children.Add(filterButton);
            heading.Children.Add(title);
            var header = new Border
            {
                Height = 46, Child = heading, BorderThickness = new Thickness(0, 0, 0, 1), BorderBrush = ReviewPalette.Line
            };
            var panel = new DockPanel();
            SetDock(header, Dock.Top);
            panel.Children.Add(header);
            panel.Children.Add(entries);
            return new Border
            {
                Background = ReviewPalette.Sidebar, BorderBrush = ReviewPalette.Line,
                BorderThickness = new Thickness(1, 0, 0, 0), Child = panel
            };
        }

        // WPF templates are dispatcher-bound. Only share styles without per-window state.
        [ThreadStatic] private static DataTemplate rowTemplate;
        [ThreadStatic] private static Style rowStyle;

        private ListBox CreateSidebar()
        {
            var entries = new ListBox
            {
                Background = Brushes.Transparent, BorderThickness = new Thickness(0),
                ItemTemplate = rowTemplate ?? (rowTemplate = SidebarTemplate()),
                ItemContainerStyle = rowStyle ?? (rowStyle = SidebarRowStyle())
            };
            AutomationProperties.SetAutomationId(entries, "ReviewSidebar");
            AutomationProperties.SetName(entries, "修订和批注");
            ScrollViewer.SetCanContentScroll(entries, true);
            ScrollViewer.SetHorizontalScrollBarVisibility(entries, ScrollBarVisibility.Disabled);
            ScrollViewer.SetVerticalScrollBarVisibility(entries, ScrollBarVisibility.Auto);
            VirtualizingPanel.SetIsVirtualizing(entries, true);
            VirtualizingPanel.SetVirtualizationMode(entries, VirtualizationMode.Recycling);
            entries.SelectionChanged += (s, e) =>
            {
                if (entries.SelectedIndex != current) GoTo(entries.SelectedIndex);
            };
            // A reader can scroll the document away from its selected review point.
            // Let another click on the same row return there as well.
            entries.PreviewMouseLeftButtonDown += (s, e) =>
            {
                var origin = e.OriginalSource as DependencyObject;
                var row = origin == null ? null : ItemsControl.ContainerFromElement(entries, origin) as ListBoxItem;
                if (row != null && row.IsSelected) GoTo(entries.SelectedIndex);
            };
            entries.PreviewKeyDown += (s, e) =>
            {
                if (e.Key != Key.Enter || entries.SelectedIndex < 0) return;
                GoTo(entries.SelectedIndex);
                e.Handled = true;
            };
            return entries;
        }

        private static void ShowRowTip(object sender, ToolTipEventArgs args)
        {
            var row = (ListBoxItem)sender;
            var entry = row.Content as ReviewEntry;
            string text = entry == null ? null : entry.Hover();
            if (string.IsNullOrEmpty(text)) { args.Handled = true; return; }
            row.ToolTip = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap, MaxWidth = 460,
                MaxHeight = 330, TextTrimming = TextTrimming.CharacterEllipsis };
        }

        private static Button IconButton(string id, string name, string path, Action action)
        {
            var icon = new System.Windows.Shapes.Path {
                Width = 20, Height = 20, Data = Geometry.Parse(path), Stroke = ReviewPalette.Ink,
                StrokeLineJoin = PenLineJoin.Round, StrokeThickness = 1.6
            };
            var button = new Button {
                Content = icon, Width = 31, Height = 31, ToolTip = name, BorderThickness = new Thickness(0),
                Background = Brushes.Transparent, Cursor = Cursors.Hand
            };
            AutomationProperties.SetAutomationId(button, id);
            AutomationProperties.SetName(button, name);
            DockPanel.SetDock(button, Dock.Right);
            button.Click += (s, e) => action();
            return button;
        }

        internal bool FilterOpen { get { return filterMenu != null && filterMenu.IsOpen; } }

        internal void CloseFilter()
        {
            if (filterMenu != null) filterMenu.IsOpen = false;
        }

        private MenuItem Option(string label, bool selected, Action apply)
        {
            var item = new MenuItem { Header = label, IsCheckable = true, IsChecked = selected,
                Padding = new Thickness(6, 5, 12, 5) };
            item.Click += (s, e) =>
            {
                CloseFilter();
                apply();
                ApplyFilter();
            };
            return item;
        }

        // Author enumeration and menu creation are deferred until the first click.
        private void OpenFilter()
        {
            if (FilterOpen) { CloseFilter(); return; }
            filterMenu = BuildFilterMenu();
            filterMenu.IsOpen = true;
        }

        internal ContextMenu BuildFilterMenu()
        {
            var menu = new ContextMenu { PlacementTarget = filterButton, MinWidth = 185,
                Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom,
                Background = Brushes.White, Foreground = ReviewPalette.Ink, FontSize = 14,
                FontFamily = new FontFamily("Microsoft YaHei UI") };
            menu.Closed += (s, e) => { if (filterMenu == menu) filterMenu = null; };
            menu.Items.Add(Option("全部  " + (filter.Comments + filter.Changes),
                filter.Kind == ReviewKind.All, () => filter.Kind = ReviewKind.All));
            menu.Items.Add(Option("仅批注  " + filter.Comments,
                filter.Kind == ReviewKind.Comments, () => filter.Kind = ReviewKind.Comments));
            menu.Items.Add(Option("仅修订  " + filter.Changes,
                filter.Kind == ReviewKind.Changes, () => filter.Kind = ReviewKind.Changes));
            menu.Items.Add(new Separator());
            var authors = new MenuItem { Header = "作者", Padding = new Thickness(6, 5, 12, 5) };
            authors.Items.Add(Option("全部作者", filter.Author == null, () => filter.Author = null));
            foreach (var author in ReviewFilter.Authors(source))
            {
                var name = author.Length == 0 ? "未署名" : author.Replace("_", "__");
                authors.Items.Add(Option(name, filter.Author == author, () => filter.Author = author));
            }
            if (filter.Author != null) authors.Header = "作者 · " + (filter.Author.Length == 0 ? "未署名" : filter.Author.Replace("_", "__"));
            menu.Items.Add(authors);
            menu.Items.Add(new Separator());
            menu.Items.Add(Option("隐藏已解决批注", filter.HideResolved, () => filter.HideResolved = !filter.HideResolved));
            menu.Items.Add(Option("隐藏格式修改", filter.HideFormat, () => filter.HideFormat = !filter.HideFormat));
            return menu;
        }

        private static DataTemplate SidebarTemplate()
        {
            var stack = new FrameworkElementFactory(typeof(StackPanel));
            stack.SetValue(FrameworkElement.MarginProperty, new Thickness(13, 9, 12, 10));

            var label = new FrameworkElementFactory(typeof(TextBlock));
            label.SetBinding(TextBlock.TextProperty, new Binding("Label"));
            label.SetValue(TextBlock.FontSizeProperty, 12.0);
            label.SetValue(TextBlock.FontWeightProperty, FontWeights.SemiBold);
            label.SetValue(TextBlock.ForegroundProperty, ReviewPalette.Muted);
            label.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
            stack.AppendChild(label);

            var preview = new FrameworkElementFactory(typeof(TextBlock));
            preview.SetBinding(TextBlock.TextProperty, new Binding("Preview"));
            preview.SetValue(FrameworkElement.MarginProperty, new Thickness(0, 3, 0, 0));
            preview.SetValue(TextBlock.FontSizeProperty, 14.0);
            preview.SetValue(TextBlock.ForegroundProperty, ReviewPalette.Ink);
            preview.SetValue(TextBlock.TextWrappingProperty, TextWrapping.Wrap);
            preview.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
            preview.SetValue(TextBlock.LineStackingStrategyProperty, LineStackingStrategy.BlockLineHeight);
            preview.SetValue(TextBlock.LineHeightProperty, 21.0);
            preview.SetValue(FrameworkElement.MaxHeightProperty, 42.0);
            stack.AppendChild(preview);
            return new DataTemplate { VisualTree = stack };
        }

        private static Style SidebarRowStyle()
        {
            var border = new FrameworkElementFactory(typeof(Border));
            border.SetValue(Border.BorderThicknessProperty, new Thickness(3, 0, 0, 0));
            border.SetValue(Border.BorderBrushProperty, new TemplateBindingExtension(Control.BorderBrushProperty));
            border.SetValue(Border.BackgroundProperty, new TemplateBindingExtension(Control.BackgroundProperty));
            border.AppendChild(new FrameworkElementFactory(typeof(ContentPresenter)));

            var style = new Style(typeof(ListBoxItem));
            var spokenName = new MultiBinding { StringFormat = "{0}，{1}" };
            spokenName.Bindings.Add(new Binding("Label"));
            spokenName.Bindings.Add(new Binding("Preview"));
            style.Setters.Add(new Setter(AutomationProperties.NameProperty, spokenName));
            style.Setters.Add(new Setter(Control.TemplateProperty, new ControlTemplate(typeof(ListBoxItem)) { VisualTree = border }));
            style.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.Transparent));
            style.Setters.Add(new Setter(Control.BorderBrushProperty, Brushes.Transparent));
            style.Setters.Add(new Setter(FrameworkElement.CursorProperty, Cursors.Hand));
            style.Setters.Add(new Setter(ToolTipService.ToolTipProperty, ""));
            style.Setters.Add(new Setter(ToolTipService.InitialShowDelayProperty, 400));
            style.Setters.Add(new EventSetter(ToolTipService.ToolTipOpeningEvent,
                new ToolTipEventHandler(ShowRowTip)));
            var hover = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
            hover.Setters.Add(new Setter(Control.BackgroundProperty, ReviewPalette.Hover));
            style.Triggers.Add(hover);
            var relatedRow = new DataTrigger { Binding = new Binding("Related"), Value = true };
            relatedRow.Setters.Add(new Setter(Control.BackgroundProperty, ReviewPalette.Edit));
            relatedRow.Setters.Add(new Setter(Control.BorderBrushProperty, ReviewPalette.Active));
            style.Triggers.Add(relatedRow);
            var selected = new Trigger { Property = ListBoxItem.IsSelectedProperty, Value = true };
            selected.Setters.Add(new Setter(Control.BackgroundProperty, ReviewPalette.Edit));
            selected.Setters.Add(new Setter(Control.BorderBrushProperty, ReviewPalette.Active));
            style.Triggers.Add(selected);
            return style;
        }
    }
}
