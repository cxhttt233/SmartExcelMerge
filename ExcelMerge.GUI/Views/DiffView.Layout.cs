using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.Collections.ObjectModel;
using System.ComponentModel;
using ExcelMerge.GUI.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using FastWpfGrid;
using ExcelMerge.GUI.Models;
using ExcelMerge;

namespace ExcelMerge.GUI.Views
{
    public partial class DiffView
    {
        private void OpenDiagnosticLog_Click(object sender, RoutedEventArgs e)
        {
            var folder = RuntimeLog.DirectoryPath;
            RuntimeLog.Write("LOG_OPEN", "User opened diagnostics folder");
            try
            {
                System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + RuntimeLog.CurrentLogFile + "\"");
            }
            catch
            {
                MessageBox.Show("诊断日志位于：\\n" + folder, "SmartMerge · 诊断日志");
            }
        }

        private readonly Dictionary<string, ViewLayoutSnapshot> sessionViewLayouts =
            new Dictionary<string, ViewLayoutSnapshot>(StringComparer.OrdinalIgnoreCase);
        private string activeViewLayoutKey;
        private bool viewLayoutWasReset;

        private string GetViewLayoutKey(string sourceSheet, string targetSheet)
        {
            return Path.GetFullPath(SrcPathTextBox.Text) + "|" + sourceSheet + "|" +
                   Path.GetFullPath(DstPathTextBox.Text) + "|" + targetSheet;
        }

        private void RememberCurrentViewLayout()
        {
            var model = SrcDataGrid.Model as DiffGridModel;
            if (model != null && !string.IsNullOrEmpty(activeViewLayoutKey))
                sessionViewLayouts[activeViewLayoutKey] = model.CaptureLayout();
        }

        // Never apply saved model indexes to a different row/column alignment.
        private void RestoreSessionViewLayout(string sourceSheet, string targetSheet)
        {
            viewLayoutWasReset = false;
            activeViewLayoutKey = GetViewLayoutKey(sourceSheet, targetSheet);
            ViewLayoutSnapshot snapshot;
            if (!sessionViewLayouts.TryGetValue(activeViewLayoutKey, out snapshot))
                return;

            var models = BothDiffModels().ToList();
            if (models.Count != 2 || !models.All(model => model.TryRestoreLayout(snapshot)))
            {
                sessionViewLayouts.Remove(activeViewLayoutKey);
                viewLayoutWasReset = true;
            }
        }

        private static string ShortenPreview(string value)
        {
            value = (value ?? "").Replace("\r", " ").Replace("\n", " ").Trim();
            return value.Length > 34 ? value.Substring(0, 34) + "…" : value;
        }

        private static string ExcelColumnLetters(int index)
        {
            var result = "";
            for (int x = index + 1; x > 0; x = (x - 1) / 26)
                result = (char)('A' + (x - 1) % 26) + result;
            return result;
        }

        private void RestoreSelectedHiddenRows_Click(object sender, RoutedEventArgs e)
        {
            var model = SrcDataGrid.Model as DiffGridModel;
            if (model == null) return;

            var entries = model.GetManuallyHiddenRows().Select(i => new HiddenItemOption
            {
                Index = i,
                Label = string.Format("第 {0} 行  ·  {1}", i + 1,
                    ShortenPreview(string.Join(" | ", Enumerable.Range(0, Math.Min(3, model.ColumnCount))
                        .Select(c => model.GetCellText(i, c)))))
            }).ToList();
            if (entries.Count == 0)
            {
                MessageBox.Show("没有手动隐藏的行。", "SmartMerge");
                return;
            }

            var dialog = new RestoreHiddenItemsWindow("行", entries) { Owner = Window.GetWindow(this) };
            if (dialog.ShowDialog() != true) return;
            foreach (var item in BothDiffModels())
            {
                if (dialog.RestoreAll) item.RestoreUserRows();
                else item.RestoreSelectedRows(dialog.SelectedIndices);
            }
            RefreshViewLayoutStatus();
        }

        private void RestoreSelectedHiddenColumns_Click(object sender, RoutedEventArgs e)
        {
            var model = SrcDataGrid.Model as DiffGridModel;
            if (model == null) return;

            var entries = model.GetManuallyHiddenColumns().Select(i => new HiddenItemOption
            {
                Index = i,
                Label = string.Format("{0} 列  ·  {1}", ExcelColumnLetters(i),
                    ShortenPreview(model.GetRawColumnHeaderText(i)))
            }).ToList();
            if (entries.Count == 0)
            {
                MessageBox.Show("没有手动隐藏的列。", "SmartMerge");
                return;
            }

            var dialog = new RestoreHiddenItemsWindow("列", entries) { Owner = Window.GetWindow(this) };
            if (dialog.ShowDialog() != true) return;
            foreach (var item in BothDiffModels())
            {
                if (dialog.RestoreAll) item.RestoreUserColumns();
                else item.RestoreSelectedColumns(dialog.SelectedIndices);
            }
            RefreshViewLayoutStatus();
        }

        // Resolve the actual pane even when the command lives in a nested context submenu.
        private FastGridControl GetLayoutTargetGrid(object sender)
        {
            DependencyObject node = sender as DependencyObject;
            while (node != null)
            {
                var contextMenu = node as ContextMenu;
                if (contextMenu != null)
                    return contextMenu.PlacementTarget as FastGridControl ?? copyTargetGrid;

                var menuItem = node as MenuItem;
                if (menuItem != null)
                {
                    var owner = ItemsControl.ItemsControlFromItemContainer(menuItem);
                    if (owner != null && !ReferenceEquals(owner, node))
                    {
                        node = owner;
                        continue;
                    }
                }
                node = LogicalTreeHelper.GetParent(node);
            }
            return copyTargetGrid;
        }

        private static List<int> SelectedRows(FastGridControl grid)
        {
            if (grid == null) return new List<int>();
            var selected = grid.GetSelectedModelCells().Where(c => c.Row.HasValue)
                .Select(c => c.Row.Value).Distinct().ToList();
            if (!selected.Any() && grid.CurrentModelCell.Row.HasValue)
                selected.Add(grid.CurrentModelCell.Row.Value);
            return selected;
        }

        private static List<int> SelectedColumns(FastGridControl grid)
        {
            if (grid == null) return new List<int>();
            var selected = grid.GetSelectedModelCells().Where(c => c.Column.HasValue)
                .Select(c => c.Column.Value).Distinct().ToList();
            if (!selected.Any() && grid.CurrentModelCell.Column.HasValue)
                selected.Add(grid.CurrentModelCell.Column.Value);
            return selected;
        }

        private void RefreshViewLayoutStatus()
        {
            var model = SrcDataGrid.Model as DiffGridModel;
            if (model == null || ViewLayoutStatusTextBlock == null) return;

            bool hasLayoutChanges = model.ManuallyHiddenRowCount > 0 || model.ManuallyHiddenColumnCount > 0 ||
                model.PinnedRowCount > 0 || model.PinnedColumnCount > 0;
            bool hasFilters = columnFilters != null && columnFilters.Count > 0;

            if (!hasLayoutChanges)
            {
                ViewLayoutStatusTextBlock.Text = viewLayoutWasReset
                    ? "行列对应关系变化，已安全重置布局" : string.Empty;
                ViewLayoutStatusTextBlock.ToolTip = viewLayoutWasReset
                    ? "两表记录的对齐关系发生变化。为了避免隐藏或固定错误记录，已舍弃本次会话的旧视图安排。"
                    : "视图调整和列筛选只影响显示，不会修改源文件。";
                viewLayoutWasReset = false;
            }
            else
            {
                ViewLayoutStatusTextBlock.Text = string.Format(
                    "视图调整：隐藏 {0} 行 / {1} 列，置顶 {2} 行 / 置左 {3} 列",
                    model.ManuallyHiddenRowCount, model.ManuallyHiddenColumnCount,
                    model.PinnedRowCount, model.PinnedColumnCount);
                ViewLayoutStatusTextBlock.ToolTip =
                    "本次会话可在同一对文件和工作表重新比较后恢复视图；记录位置变化时为了安全会自动重置。所有设置只影响显示。";
            }

            if (hasFilters)
            {
                ViewLayoutStatusTextBlock.Text = (string.IsNullOrEmpty(ViewLayoutStatusTextBlock.Text)
                    ? string.Empty : ViewLayoutStatusTextBlock.Text + "；") + "列筛选 " + columnFilters.Count + " 项";
                ViewLayoutStatusTextBlock.ToolTip = ViewLayoutStatusTextBlock.ToolTip + "当前筛选条件可通过列标题再次打开并修改，也可从‘视图’菜单清除全部列筛选。";
            }
        }

        private IEnumerable<DiffGridModel> BothDiffModels()
        {
            var src = SrcDataGrid.Model as DiffGridModel;
            var dst = DstDataGrid.Model as DiffGridModel;
            if (src != null) yield return src;
            if (dst != null) yield return dst;
        }

        private void HideSelectedRows_Click(object sender, RoutedEventArgs e)
        {
            var indices = SelectedRows(GetLayoutTargetGrid(sender));
            if (indices.Count == 0) return;

            var models = BothDiffModels().ToList();
            if (models.Count == 0) return;
            if (!models[0].HideUserRows(indices))
            {
                MessageBox.Show("没有可隐藏的行，或该操作会隐藏全部行。", "SmartMerge");
                return;
            }
            foreach (var model in models.Skip(1)) model.HideUserRows(indices);
            RefreshViewLayoutStatus();
        }

        private void HideSelectedColumns_Click(object sender, RoutedEventArgs e)
        {
            var indices = SelectedColumns(GetLayoutTargetGrid(sender));
            if (indices.Count == 0) return;

            var models = BothDiffModels().ToList();
            if (models.Count == 0) return;
            if (!models[0].HideUserColumns(indices))
            {
                MessageBox.Show("没有可隐藏的列，或该操作会隐藏全部列。", "SmartMerge");
                return;
            }
            foreach (var model in models.Skip(1)) model.HideUserColumns(indices);
            RefreshViewLayoutStatus();
        }

        private void PinSelectedRows_Click(object sender, RoutedEventArgs e)
        {
            var indices = SelectedRows(GetLayoutTargetGrid(sender));
            if (indices.Count == 0) return;
            foreach (var model in BothDiffModels()) model.PinRows(indices);
            RefreshViewLayoutStatus();
        }

        private void PinSelectedColumns_Click(object sender, RoutedEventArgs e)
        {
            var indices = SelectedColumns(GetLayoutTargetGrid(sender));
            if (indices.Count == 0) return;
            foreach (var model in BothDiffModels()) model.PinColumns(indices);
            RefreshViewLayoutStatus();
        }

        private void ShowUserRows_Click(object sender, RoutedEventArgs e)
        {
            foreach (var model in BothDiffModels()) model.RestoreUserRows();
            RefreshViewLayoutStatus();
        }

        private void ShowUserColumns_Click(object sender, RoutedEventArgs e)
        {
            foreach (var model in BothDiffModels()) model.RestoreUserColumns();
            RefreshViewLayoutStatus();
        }

        private void RestoreRowOrder_Click(object sender, RoutedEventArgs e)
        {
            foreach (var model in BothDiffModels()) model.RestoreRowOrder();
            RefreshViewLayoutStatus();
        }

        private void RestoreColumnOrder_Click(object sender, RoutedEventArgs e)
        {
            foreach (var model in BothDiffModels()) model.RestoreColumnOrder();
            RefreshViewLayoutStatus();
        }

        private void RestoreViewLayout_Click(object sender, RoutedEventArgs e)
        {
            foreach (var model in BothDiffModels())
            {
                model.RestoreUserRows();
                model.RestoreUserColumns();
                model.RestoreRowOrder();
                model.RestoreColumnOrder();
            }
            RefreshViewLayoutStatus();
        }

        private struct ColumnFilterKey : IEquatable<ColumnFilterKey>
        {
            public readonly bool IsSource;
            public readonly int Column;

            public ColumnFilterKey(bool isSource, int column)
            {
                IsSource = isSource;
                Column = column;
            }

            public bool Equals(ColumnFilterKey other)
            {
                return IsSource == other.IsSource && Column == other.Column;
            }

            public override bool Equals(object obj)
            {
                return obj is ColumnFilterKey && Equals((ColumnFilterKey)obj);
            }

            public override int GetHashCode()
            {
                return (IsSource ? 1 : 0) * 397 ^ Column;
            }
        }

        private sealed class ColumnFilterOption : INotifyPropertyChanged
        {
            private bool isSelected;

            public ColumnFilterOption(string value, bool selected)
            {
                Value = value ?? string.Empty;
                Display = Value.Length == 0 ? "(空白)" : Value;
                IsSelected = selected;
            }

            public string Value { get; private set; }
            public string Display { get; private set; }

            public bool IsSelected
            {
                get { return isSelected; }
                set
                {
                    if (isSelected == value) return;
                    isSelected = value;
                    var handler = PropertyChanged;
                    if (handler != null)
                        handler(this, new PropertyChangedEventArgs(nameof(IsSelected)));
                }
            }

            public event PropertyChangedEventHandler PropertyChanged;
        }

        private readonly Dictionary<ColumnFilterKey, HashSet<string>> columnFilters =
            new Dictionary<ColumnFilterKey, HashSet<string>>();
        private string columnFilterContextKey;
        private Popup columnFilterPopup;

        private string BuildColumnFilterContextKey(string sourceSheet, string destinationSheet)
        {
            string sourcePath = SrcPathTextBox.Text ?? string.Empty;
            string destinationPath = DstPathTextBox.Text ?? string.Empty;
            try { if (!string.IsNullOrEmpty(sourcePath)) sourcePath = Path.GetFullPath(sourcePath); }
            catch { }
            try { if (!string.IsNullOrEmpty(destinationPath)) destinationPath = Path.GetFullPath(destinationPath); }
            catch { }
            return sourcePath + "|" + (sourceSheet ?? string.Empty) + "|" +
                   destinationPath + "|" + (destinationSheet ?? string.Empty);
        }

        private void EnsureColumnFilterContext(string sourceSheet, string destinationSheet)
        {
            var key = BuildColumnFilterContextKey(sourceSheet, destinationSheet);
            if (!string.Equals(columnFilterContextKey, key, StringComparison.OrdinalIgnoreCase))
            {
                columnFilters.Clear();
                columnFilterContextKey = key;
            }
        }

        private void Grid_ColumnHeaderClick(object sender, ColumnClickEventArgs e)
        {
            var grid = sender as FastGridControl;
            if (grid == null || e == null)
                return;

            e.Handled = true;
            ShowColumnFilterPopup(grid, e.Column);
        }

        private void ShowColumnFilterPopup(FastGridControl grid, int column)
        {
            var model = grid == SrcDataGrid
                ? SrcDataGrid.Model as DiffGridModel
                : DstDataGrid.Model as DiffGridModel;
            if (model == null || column < 0 || column >= model.ColumnCount)
                return;

            if (columnFilterPopup != null)
            {
                columnFilterPopup.IsOpen = false;
                columnFilterPopup = null;
            }

            var values = Enumerable.Range(0, model.RowCount)
                .Select(row => model.GetCellText(row, column, false) ?? string.Empty)
                .Distinct(StringComparer.Ordinal)
                .OrderBy(value => value, StringComparer.OrdinalIgnoreCase)
                .ThenBy(value => value, StringComparer.Ordinal)
                .ToList();

            if (values.Count == 0)
            {
                MessageBox.Show("该列没有可筛选的数据。", "SmartMerge");
                return;
            }

            var key = new ColumnFilterKey(grid == SrcDataGrid, column);
            HashSet<string> existing;
            bool hasExisting = columnFilters.TryGetValue(key, out existing);
            var options = new ObservableCollection<ColumnFilterOption>(
                values.Select(value => new ColumnFilterOption(value,
                    !hasExisting || existing.Contains(value))));

            var header = model.GetRawColumnHeaderText(column);
            if (string.IsNullOrWhiteSpace(header))
                header = ExcelColumnLetters(column);

            var panel = new StackPanel { Width = 330, Margin = new Thickness(9) };
            panel.Children.Add(new TextBlock
            {
                Text = (key.IsSource ? "左侧" : "右侧") + " · " + ExcelColumnLetters(column) + "列筛选  " + ShortenPreview(header),
                FontWeight = FontWeights.SemiBold,
                Margin = new Thickness(2, 1, 2, 7),
                TextTrimming = TextTrimming.CharacterEllipsis
            });

            var searchBox = new TextBox
            {
                Margin = new Thickness(1, 0, 1, 7),
                Height = 26,
                VerticalContentAlignment = VerticalAlignment.Center,
                ToolTip = "输入文字可快速定位筛选项"
            };
            panel.Children.Add(searchBox);

            var list = new ListBox
            {
                ItemsSource = options,
                MinHeight = 90,
                MaxHeight = 280,
                BorderThickness = new Thickness(1),
                BorderBrush = new SolidColorBrush(Color.FromRgb(220, 224, 228))
            };
            var checkBoxFactory = new FrameworkElementFactory(typeof(CheckBox));
            checkBoxFactory.SetBinding(CheckBox.ContentProperty, new Binding(nameof(ColumnFilterOption.Display)));
            checkBoxFactory.SetBinding(CheckBox.IsCheckedProperty, new Binding(nameof(ColumnFilterOption.IsSelected))
            {
                Mode = BindingMode.TwoWay,
                UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged
            });
            checkBoxFactory.SetValue(CheckBox.MarginProperty, new Thickness(5, 3, 5, 3));
            checkBoxFactory.SetBinding(CheckBox.ToolTipProperty, new Binding(nameof(ColumnFilterOption.Value)));
            list.ItemTemplate = new DataTemplate { VisualTree = checkBoxFactory };
            VirtualizingStackPanel.SetIsVirtualizing(list, true);
            VirtualizingStackPanel.SetVirtualizationMode(list, VirtualizationMode.Recycling);
            ScrollViewer.SetCanContentScroll(list, true);

            var view = CollectionViewSource.GetDefaultView(options);
            view.Filter = item =>
            {
                var option = item as ColumnFilterOption;
                var query = searchBox.Text ?? string.Empty;
                return option != null && (query.Length == 0 ||
                    option.Display.IndexOf(query, StringComparison.CurrentCultureIgnoreCase) >= 0 ||
                    option.Value.IndexOf(query, StringComparison.CurrentCultureIgnoreCase) >= 0);
            };
            searchBox.TextChanged += (s, e) => view.Refresh();
            panel.Children.Add(list);

            var actionRow = new WrapPanel { Margin = new Thickness(0, 7, 0, 1) };
            var selectAllButton = new Button { Content = "全选", MinWidth = 54, Margin = new Thickness(2) };
            selectAllButton.Click += (s, e) =>
            {
                foreach (var option in options)
                    if (view.Filter == null || view.Filter(option)) option.IsSelected = true;
            };
            actionRow.Children.Add(selectAllButton);

            var clearSelectionButton = new Button { Content = "全不选", MinWidth = 60, Margin = new Thickness(2) };
            clearSelectionButton.Click += (s, e) =>
            {
                foreach (var option in options) option.IsSelected = false;
            };
            actionRow.Children.Add(clearSelectionButton);

            var clearFilterButton = new Button { Content = "清除本列", MinWidth = 68, Margin = new Thickness(2) };
            clearFilterButton.Click += (s, e) =>
            {
                columnFilters.Remove(key);
                CloseColumnFilterPopup();
                ApplyColumnFilters();
            };
            actionRow.Children.Add(clearFilterButton);

            var applyButton = new Button { Content = "应用", MinWidth = 54, Margin = new Thickness(2), IsDefault = true };
            applyButton.Click += (s, e) =>
            {
                var selected = new HashSet<string>(options.Where(option => option.IsSelected)
                    .Select(option => option.Value), StringComparer.Ordinal);
                if (selected.Count == options.Count)
                    columnFilters.Remove(key);
                else
                    columnFilters[key] = selected;

                CloseColumnFilterPopup();
                ApplyColumnFilters();
            };
            actionRow.Children.Add(applyButton);

            var cancelButton = new Button { Content = "取消", MinWidth = 54, Margin = new Thickness(2), IsCancel = true };
            cancelButton.Click += (s, e) => CloseColumnFilterPopup();
            actionRow.Children.Add(cancelButton);
            panel.Children.Add(actionRow);

            columnFilterPopup = new Popup
            {
                Child = new Border
                {
                    Background = Brushes.White,
                    BorderBrush = new SolidColorBrush(Color.FromRgb(185, 192, 200)),
                    BorderThickness = new Thickness(1),
                    CornerRadius = new CornerRadius(4),
                    Child = panel
                },
                PlacementTarget = grid,
                Placement = PlacementMode.RelativePoint,
                StaysOpen = false,
                AllowsTransparency = true,
                PopupAnimation = PopupAnimation.Fade
            };
            var headerRect = grid.GetColumnHeaderRectangle(column);
            var headerBottom = grid.PointFromScreen(headerRect.BottomLeft);
            columnFilterPopup.HorizontalOffset = Math.Max(0, headerBottom.X);
            columnFilterPopup.VerticalOffset = Math.Max(0, headerBottom.Y + 3);
            columnFilterPopup.IsOpen = true;
        }

        private void CloseColumnFilterPopup()
        {
            if (columnFilterPopup == null) return;
            columnFilterPopup.IsOpen = false;
            columnFilterPopup = null;
        }

        private void ApplyColumnFilters()
        {
            var source = SrcDataGrid.Model as DiffGridModel;
            var destination = DstDataGrid.Model as DiffGridModel;
            if (source == null || destination == null)
                return;

            var invalidKeys = columnFilters.Keys.Where(key =>
                key.Column < 0 || key.Column >= (key.IsSource ? source.ColumnCount : destination.ColumnCount)).ToList();
            foreach (var invalidKey in invalidKeys)
                columnFilters.Remove(invalidKey);
            var validFilters = columnFilters.ToList();

            var hiddenRows = new HashSet<int>();
            var rowCount = Math.Min(source.RowCount, destination.RowCount);
            for (var row = 0; row < rowCount; row++)
            {
                foreach (var filter in validFilters)
                {
                    var model = filter.Key.IsSource ? source : destination;
                    var value = model.GetCellText(row, filter.Key.Column, false) ?? string.Empty;
                    if (!filter.Value.Contains(value))
                    {
                        hiddenRows.Add(row);
                        break;
                    }
                }
            }

            source.SetFilterHiddenRows(hiddenRows);
            destination.SetFilterHiddenRows(hiddenRows);
            source.SetActiveFilterColumns(validFilters.Where(pair => pair.Key.IsSource).Select(pair => pair.Key.Column));
            destination.SetActiveFilterColumns(validFilters.Where(pair => !pair.Key.IsSource).Select(pair => pair.Key.Column));

            SrcDataGrid.FirstVisibleRowScrollIndex = 0;
            DstDataGrid.FirstVisibleRowScrollIndex = 0;
            RefreshViewLayoutStatus();

        }

        private void ClearAllColumnFilters_Click(object sender, RoutedEventArgs e)
        {
            columnFilters.Clear();
            CloseColumnFilterPopup();
            ApplyColumnFilters();
        }

        private void ExcelReadModeComboBox_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (isInitializingExcelReadMode || ExcelReadModeComboBox == null || App.Instance == null ||
                App.Instance.Setting == null || ExcelReadModeComboBox.SelectedIndex < 0)
                return;

            var useFast = ExcelReadModeComboBox.SelectedIndex == 0;
            if (ExcelWorkbook.UseFastContentOnlyReader == useFast)
                return;

            App.Instance.Setting.UseFastContentOnlyReader = useFast;
            ExcelWorkbook.UseFastContentOnlyReader = useFast;
            App.Instance.Setting.Save();

            if (isLoaded)
                ExecuteDiff();
        }
    }
}
