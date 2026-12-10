using System.Linq;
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
        private static Border SidebarPanel(ListBox entries)
        {
            var title = new TextBlock
            {
                Text = "修订和批注", FontSize = 15, FontWeight = FontWeights.SemiBold,
                Foreground = Ink, VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(16, 0, 8, 0)
            };
            var header = new Border
            {
                Height = 46, Child = title, BorderThickness = new Thickness(0, 0, 0, 1), BorderBrush = Line
            };
            var panel = new DockPanel();
            SetDock(header, Dock.Top);
            panel.Children.Add(header);
            panel.Children.Add(entries);
            return new Border
            {
                Background = ColorBrush(248, 249, 251), BorderBrush = Line,
                BorderThickness = new Thickness(1, 0, 0, 0), Child = panel
            };
        }

        private ListBox CreateSidebar()
        {
            var entries = new ListBox
            {
                Background = Brushes.Transparent, BorderThickness = new Thickness(0),
                ItemTemplate = SidebarTemplate(), ItemContainerStyle = SidebarRowStyle(),
                ItemsSource = manuscript.Points.Select((point, index) => new ReviewEntry(manuscript, index)).ToArray()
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

        private static DataTemplate SidebarTemplate()
        {
            var stack = new FrameworkElementFactory(typeof(StackPanel));
            stack.SetValue(FrameworkElement.MarginProperty, new Thickness(13, 9, 12, 10));

            var label = new FrameworkElementFactory(typeof(TextBlock));
            label.SetBinding(TextBlock.TextProperty, new Binding("Label"));
            label.SetValue(TextBlock.FontSizeProperty, 12.0);
            label.SetValue(TextBlock.FontWeightProperty, FontWeights.SemiBold);
            label.SetValue(TextBlock.ForegroundProperty, Muted);
            label.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
            stack.AppendChild(label);

            var preview = new FrameworkElementFactory(typeof(TextBlock));
            preview.SetBinding(TextBlock.TextProperty, new Binding("Preview"));
            preview.SetValue(FrameworkElement.MarginProperty, new Thickness(0, 3, 0, 0));
            preview.SetValue(TextBlock.FontSizeProperty, 14.0);
            preview.SetValue(TextBlock.ForegroundProperty, Ink);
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
            var hover = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
            hover.Setters.Add(new Setter(Control.BackgroundProperty, ColorBrush(237, 240, 244)));
            style.Triggers.Add(hover);
            var selected = new Trigger { Property = ListBoxItem.IsSelectedProperty, Value = true };
            selected.Setters.Add(new Setter(Control.BackgroundProperty, Edit));
            selected.Setters.Add(new Setter(Control.BorderBrushProperty, Active));
            style.Triggers.Add(selected);
            return style;
        }
    }
}
