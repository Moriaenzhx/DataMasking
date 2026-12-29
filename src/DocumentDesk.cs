using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using Microsoft.Win32;

namespace dataMasking
{
    internal sealed class DocumentDesk
    {
        internal readonly Window Window;
        internal readonly ObservableCollection<DocumentItem> Items = new ObservableCollection<DocumentItem>();
        private readonly ListBox files, cells;
        private readonly ComboBox mode, pages, worksheets;
        private readonly TextBox sub, words, before, after;
        private readonly PreviewMarks highlights;
        private readonly CheckBox numbers, original, changesOnly;
        private CancellationTokenSource job, pending, pageJob;
        private bool restoring, closed, syncing;
        private DocumentItem Selected { get { return files.SelectedItem as DocumentItem; } }
        internal bool Busy { get { return job != null || pending != null; } }
        private T C<T>(string name) where T : FrameworkElement { return (T)Window.FindName(name); }
        private Button B(string name) { return C<Button>(name); }
        private void Label(string name, string text) { C<TextBlock>(name).Text = text; }
        private void Show(string name, bool value) { C<FrameworkElement>(name).Visibility = value ? Visibility.Visible : Visibility.Collapsed; }
        private void Status(string text) { Label("Status", text); }

        internal DocumentDesk(Window owner)
        {
            Window = Program.LoadWindow("Documents.xaml");
            Window.Owner = owner;
            Window.Resources.MergedDictionaries.Add(owner.Resources);
            C<Grid>("Workspace").SizeChanged += (s, e) =>
                C<ScrollViewer>("RulesScroll").MaxHeight = Math.Max(150, e.NewSize.Height - 173);
            files = C<ListBox>("Files"); files.ItemsSource = Items;
            mode = C<ComboBox>("Mode"); pages = C<ComboBox>("Page");
            sub = C<TextBox>("Sub"); words = C<TextBox>("Words");
            before = C<TextBox>("Before"); after = C<TextBox>("After");
            highlights = new PreviewMarks(after);
            C<Grid>("ResultLayer").Children.Add(highlights);
            numbers = C<CheckBox>("Numbers"); original = C<CheckBox>("Original");
            worksheets = C<ComboBox>("Worksheets");
            cells = C<ListBox>("Cells");
            changesOnly = C<CheckBox>("ChangesOnly");
            worksheets.SelectionChanged += (s, e) => ShowSheet();
            changesOnly.Click += (s, e) => ShowSheet();
            cells.SelectionChanged += (s, e) => B("MarkCell").IsEnabled = cells.SelectedItem != null;
            before.AddHandler(ScrollViewer.ScrollChangedEvent, new ScrollChangedEventHandler((s, e) => SyncScroll(after, e)));
            after.AddHandler(ScrollViewer.ScrollChangedEvent, new ScrollChangedEventHandler((s, e) => SyncScroll(before, e)));
            files.SelectionChanged += (s, e) => { if (!restoring) SelectFile(); };
            mode.SelectionChanged += async (s, e) => await UpdateRulesAsync(false);
            numbers.Click += async (s, e) => await UpdateRulesAsync(false);
            sub.TextChanged += async (s, e) => await UpdateRulesAsync(false);
            words.TextChanged += async (s, e) => await UpdateRulesAsync(false);
            pages.SelectionChanged += (s, e) =>
            {
                if (restoring || Selected == null || pages.SelectedIndex < 0) return;
                Selected.PageIndex = pages.SelectedIndex;
                ShowPage();
            };
            original.Click += (s, e) => ShowPage();
            B("Prev").Click += (s, e) => pages.SelectedIndex--;
            B("Next").Click += (s, e) => pages.SelectedIndex++;
            B("Add").Click += async (s, e) => await ChooseAsync();
            B("Remove").Click += (s, e) =>
            {
                int index = files.SelectedIndex;
                if (index < 0 || Busy) return;
                Items.RemoveAt(index);
                files.SelectedIndex = Math.Min(index, Items.Count - 1);
                Status("已从列表移除，原文件保留。");
            };
            B("Mark").Click += (s, e) => AddKeyword(before.SelectedText);
            B("MarkCell").Click += (s, e) =>
            {
                var cell = cells.SelectedItem as CellPreview;
                if (cell != null) AddKeyword(cell.Before);
            };
            B("Reroll").Click += async (s, e) => await UpdateRulesAsync(true);
            B("ApplyAll").Click += async (s, e) => await ApplyToOthersAsync();
            B("Review").Click += async (s, e) => await ReviewAsync();
            B("Save").Click += async (s, e) => await SaveAsync(false);
            B("SaveAll").Click += async (s, e) => await SaveAsync(true);
            B("Stop").Click += (s, e) => { if (job != null) { job.Cancel(); Status("正在停止…"); } };
            Window.PreviewDragOver += (s, e) =>
            {
                e.Effects = !Busy && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
                e.Handled = true;
            };
            Window.PreviewDrop += async (s, e) =>
            {
                e.Handled = true;
                if (!Busy) await AddFilesAsync(e.Data.GetData(DataFormats.FileDrop) as string[]);
            };
            Window.PreviewKeyDown += async (s, e) =>
            {
                if (Keyboard.Modifiers != ModifierKeys.Control) return;
                if (e.Key == Key.O) { e.Handled = true; await ChooseAsync(); }
                if (e.Key == Key.S) { e.Handled = true; await SaveAsync(false); }
                if (e.Key == Key.V && !Busy && !(Keyboard.FocusedElement is TextBox))
                {
                    try
                    {
                        if (!Clipboard.ContainsFileDropList()) return;
                        e.Handled = true;
                        await AddFilesAsync(Clipboard.GetFileDropList().Cast<string>());
                    }
                    catch (Exception ex) { Status(ex.GetBaseException().Message); }
                }
            };
            Window.Closing += (s, e) =>
            {
                if (job == null) return;
                e.Cancel = true; job.Cancel(); Status("正在停止，完成后即可关闭。");
            };
            Window.Closed += (s, e) =>
            {
                closed = true;
                if (pending != null) pending.Cancel();
                if (pageJob != null) pageJob.Cancel();
            };
            SelectFile();
        }

        private void AddKeyword(string value)
        {
            string text = value.Trim();
            if (text.Length == 0 || text.IndexOfAny(new[] { '\n', '\r' }) >= 0)
            { Status("请选择一段单行文字，或在额外关键词中输入。"); return; }
            string next = words.Text.TrimEnd() + (String.IsNullOrWhiteSpace(words.Text) ? "" : Environment.NewLine) + text;
            if (next.Length > words.MaxLength) { Status("关键词总长度不能超过 2048 字。"); return; }
            words.Text = next;
        }

        private void SyncScroll(TextBox target, ScrollChangedEventArgs e)
        {
            if (syncing || e.VerticalChange == 0 || Math.Abs(target.VerticalOffset - e.VerticalOffset) < 1) return;
            syncing = true;
            try { target.ScrollToVerticalOffset(e.VerticalOffset); }
            finally { syncing = false; }
        }

        private void Refresh()
        {
            var item = Selected;
            bool ready = item != null && (item.IsPdf ? item.Pages != null : item.Data != null);
            bool pdf = ready && item.IsPdf;
            Label("FileCount", "文件列表  ·  " + Items.Count);
            B("Add").IsEnabled = !Busy;
            files.IsEnabled = !Busy;
            B("Remove").IsEnabled = !Busy && item != null;
            C<Grid>("Workspace").IsEnabled = job == null;
            C<StackPanel>("Settings").IsEnabled = ready;
            B("Reroll").IsEnabled = !Busy && mode.SelectedIndex == 0 && (pdf || numbers.IsChecked == true);
            Show("Reroll", mode.SelectedIndex == 0 && (pdf || numbers.IsChecked == true));
            B("Save").IsEnabled = !Busy && item != null && item.CanSave;
            B("SaveAll").IsEnabled = !Busy && Items.Any(d => d.CanSave);
            Show("SaveAll", Items.Count > 1);
            Show("Stop", job != null);
            Show("Sub", mode.SelectedIndex == (int)Method.Substitute);
            Show("TextRules", !pdf); Show("PdfHint", pdf);
            C<ComboBoxItem>("Cover").Content = pdf ? "实色遮盖" : "星号遮盖";
            Label("WordHint", mode.SelectedIndex == 1 ? "数字和关键词都替换为指定文字。" : "关键词用星号遮盖。留空只处理数字。");
            B("ApplyAll").Content = pdf ? "同步到全部 PDF" : "同步到 Word、Excel 和文本";
            B("ApplyAll").IsEnabled = ready && !Busy && item.Error == null;
            Show("ApplyAll", item != null && Items.Any(other => other != item && other.IsPdf == item.IsPdf));
            B("Review").IsEnabled = !Busy;
        }

        private void SelectFile()
        {
            var item = Selected;
            if (pageJob != null) pageJob.Cancel();
            C<Image>("Sheet").Source = null;
            restoring = true;
            try
            {
                var rules = item == null ? new MaskRules(Method.RandomDigits, true, "已隐藏", "") : item.Rules;
                mode.SelectedIndex = (int)rules.Mode;
                sub.Text = rules.Replacement;
                numbers.IsChecked = rules.Numbers;
                words.Text = rules.Keywords;
                original.IsChecked = false;
                pages.ItemsSource = item == null ? null : item.Pages;
                if (item != null && item.Pages != null) pages.SelectedIndex = item.PageIndex;
            }
            finally { restoring = false; }
            RenderSelection();
        }

        private void RenderSelection()
        {
            var item = Selected;
            bool pdf = item != null && item.Pages != null;
            var text = item == null ? null : item.Result;
            if (item != null) item.Notify();
            Label("Filename", item == null ? "文档预览" : item.Name);
            Label("Hits", item == null ? "等待导入" : item.Error != null ? "处理失败" : "处理 " + item.Count + " 处");
            Label("Description", pdf ? item.Pages.Count + " 页  ·  按页识别，导出图片型 PDF" : text == null ? "" : text.Description);
            bool excel = text != null && text.Sheets != null;
            Show("ExcelPanel", excel); Show("TextPanel", text != null && !excel);
            Show("PdfPanel", pdf); Show("Empty", text == null && !pdf);
            Label("Empty", item == null ? "点击「添加文档」或拖入文件\n\nExcel、PDF、Word、TXT、Markdown、日志、CSV、TSV" :
                item.Error ?? "正在读取文档…");
            Label("Notice", pdf ? "导出后无法选择或搜索原文字。请核对扫描页、图表和小字，未选区域的页面需先确认。" :
                excel ? "处理所有工作表（含隐藏内容）。公式仅保留处理后的已保存结果，无结果时留空。宏、链接、批注和图表会移除，样式会简化。" :
                item != null && item.OutputType == ".docx" ? "这里只预览文字。导出保留常规段落和表格，图片与嵌入对象会移除，文本框转为行内文字。" :
                "支持多选或拖入文件。请核对脱敏结果，未命中的文件不会导出。");
            cells.ItemsSource = null;
            worksheets.ItemsSource = excel ? text.Sheets : null;
            if (excel)
            {
                worksheets.SelectedIndex = item.SheetIndex;
                text = null;
            }
            if (before.Text != (text == null ? "" : text.Before)) before.Text = text == null ? "" : text.Before;
            after.Text = text == null ? "" : text.After;
            highlights.Set(text);
            after.ScrollToVerticalOffset(before.VerticalOffset);
            if (pdf) ShowPage();
            Refresh();
        }

        private void ShowSheet()
        {
            var sheet = worksheets.SelectedItem as SheetPreview;
            if (sheet == null || Selected == null) return;
            Selected.SheetIndex = worksheets.SelectedIndex;
            Label("SheetStats", "改动 " + sheet.Changes + " / " + sheet.Cells.Count + " 项");
            cells.ItemsSource = changesOnly.IsChecked == true ? sheet.Cells.Where(c => c.Changed).ToList() : sheet.Cells;
            Show("NoCells", cells.Items.Count == 0);
            Label("NoCells", sheet.Cells.Count == 0 ? "此工作表没有可预览的值" : "此工作表没有改动");
            if (cells.Items.Count > 0) cells.ScrollIntoView(cells.Items[0]);
        }

        private async void ShowPage()
        {
            var item = Selected;
            if (item == null || item.Pages == null || closed) return;
            if (pageJob != null) pageJob.Cancel();
            var task = pageJob = new CancellationTokenSource();
            var page = item.Pages[item.PageIndex];
            var image = C<Image>("Sheet");
            image.Source = null;
            Label("PageHint", "正在生成预览…");
            B("Prev").IsEnabled = item.PageIndex > 0;
            B("Next").IsEnabled = item.PageIndex + 1 < item.Pages.Count;
            try
            {
                var edits = page.Item.Capture();
                bool raw = original.IsChecked == true;
                var pixels = await Task.Run(() =>
                {
                    var picture = PdfPages.Open(item.Data, page.Item, task.Token);
                    return raw ? picture.Image : Painter.Render(picture, edits, task.Token);
                });
                if (task.IsCancellationRequested || closed) return;
                image.Source = pixels;
                Label("PageHint", page.Source + "  ·  " + (page.NeedsReview ? "请复核本页，确认后可导出。" :
                    raw ? "原页" : "脱敏预览  ·  " + edits.Count + " 处"));
            }
            catch (OperationCanceledException) { }
            catch (Exception e) { if (pageJob == task) Label("PageHint", "无法预览。" + e.GetBaseException().Message); }
            finally { if (pageJob == task) pageJob = null; task.Dispose(); }
        }

        private async Task RunAsync(Func<CancellationToken, Task> process)
        {
            if (closed || Busy) return;
            job = new CancellationTokenSource();
            Refresh();
            try { await process(job.Token); }
            catch (OperationCanceledException) { Status("已停止。已完成的副本会保留。"); }
            catch (Exception e) { Status("无法完成。" + e.GetBaseException().Message); }
            finally { job.Dispose(); job = null; Refresh(); }
        }
        private Action<string> Progress(CancellationToken token)
        {
            var current = job;
            return text => Window.Dispatcher.BeginInvoke(new Action(() =>
            {
                if (job == current && !token.IsCancellationRequested) Status(text);
            }));
        }

        private async Task ChooseAsync()
        {
            if (Busy) return;
            var dialog = new OpenFileDialog { Title = "添加文档", Multiselect = true, CheckFileExists = true, Filter = DocumentItem.Filter };
            if (dialog.ShowDialog(Window) == true) await AddFilesAsync(dialog.FileNames);
        }
        internal Task AddFilesAsync(IEnumerable<string> paths)
        {
            if (paths == null || Busy) { Status("当前任务完成后可继续添加文档。"); return Task.FromResult(0); }
            return RunAsync(async token =>
            {
                var known = new HashSet<string>(Items.Select(d => d.Input), StringComparer.OrdinalIgnoreCase);
                int added = 0, skipped = 0, failed = 0;
                foreach (string path in paths)
                {
                    token.ThrowIfCancellationRequested();
                    if (!DocumentItem.Supports(path) || !known.Add(Path.GetFullPath(path))) { skipped++; continue; }
                    var item = new DocumentItem(path);
                    Status("本机读取  ·  " + item.Name);
                    var report = Progress(token);
                    try { await Task.Run(() => item.LoadAsync(report, token)); }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception e)
                    {
                        item.Error = "无法读取。" + e.GetBaseException().Message;
                        item.Data = null;
                        failed++;
                    }
                    Items.Add(item);
                    if (added++ == 0) { files.SelectedItem = item; files.ScrollIntoView(item); }
                    Refresh();
                }
                Status("已添加 " + added + " 份" + (failed > 0 ? "  ·  失败 " + failed + " 份，请查看对应条目" : "") +
                    (skipped > 0 ? "  ·  跳过 " + skipped + " 份重复或不支持的文件" : "") + "。");
            });
        }

        private async Task UpdateRulesAsync(bool reroll)
        {
            var item = Selected;
            if (restoring || closed || job != null || item == null || item.Data == null) return;
            if (pending != null) pending.Cancel();
            var task = pending = new CancellationTokenSource();
            var rules = new MaskRules((Method)mode.SelectedIndex, numbers.IsChecked == true, sub.Text, words.Text);
            item.Exported = null;
            Refresh();
            Status("正在更新预览…");
            try
            {
                if (!reroll) await Task.Delay(200, task.Token);
                if (rules.Mode == Method.Substitute && rules.Replacement.Length == 0)
                    throw new InvalidDataException("请填写替换文字。");
                if (item.IsPdf) item.ApplyPdfSettings(rules, reroll);
                else
                {
                    var result = await Task.Run(() => TextMask.Process(item.Data, item.Extension, rules, task.Token));
                    task.Token.ThrowIfCancellationRequested();
                    item.Result = result;
                }
                item.Rules = rules; item.Error = null;
                Status(item.Count == 0 ? "未命中内容。可添加关键词或检查设置。" : "规则已应用到当前文件。");
            }
            catch (OperationCanceledException) { }
            catch (Exception ex)
            {
                if (pending != task) return;
                item.Result = null; item.Error = ex.GetBaseException().Message; item.Rules = rules;
                Status(item.Error);
            }
            finally
            {
                if (pending == task) { pending = null; if (!closed) RenderSelection(); }
                task.Dispose();
            }
        }

        private Task ApplyToOthersAsync()
        {
            var current = Selected;
            return RunAsync(async token =>
            {
                int count = 0, failed = 0;
                foreach (var item in Items.Where(d => d != current && d.IsPdf == current.IsPdf && d.Data != null))
                {
                    token.ThrowIfCancellationRequested();
                    try
                    {
                        if (item.IsPdf) item.ApplyPdfSettings(current.Rules, false);
                        else item.Result = await Task.Run(() => TextMask.Process(item.Data, item.Extension, current.Rules, token));
                        item.Error = null;
                        count++;
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception e) { item.Result = null; item.Error = e.GetBaseException().Message; failed++; }
                    item.Rules = current.Rules; item.Exported = null; item.Notify();
                }
                Status("已同步到另外 " + count + " 份文件。" + (failed == 0 ? "" : failed + " 份失败，请查看对应条目。"));
            });
        }

        internal async Task<Workbench> CreateEditorAsync(DocumentItem item, int index, CancellationToken token)
        {
            var page = item.Pages[index].Item;
            var picture = await Task.Run(() => PdfPages.Open(item.Data, page, token));
            var editor = Program.CreateWindow();
            editor.Window.Owner = Window;
            editor.Window.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            editor.LoadPageReview(picture, page, index + 1, item.Pages.Count);
            return editor;
        }
        private async Task ReviewAsync()
        {
            var item = Selected;
            await RunAsync(async token =>
            {
                while (item.PageIndex < item.Pages.Count)
                {
                    var page = item.Pages[item.PageIndex];
                    Status("正在打开第 " + (item.PageIndex + 1) + " 页…");
                    var editor = await CreateEditorAsync(item, item.PageIndex, token);
                    token.ThrowIfCancellationRequested();
                    editor.Window.ShowDialog();
                    BatchDesk.SaveReview(page.Item, editor);
                    if (editor.ReviewChanged) item.Exported = null;
                    if (!editor.FinishedReview || !editor.AdvanceReview) break;
                    item.PageIndex++;
                }
                Status("页面调整已保存到当前文档。");
            });
            SelectFile();
            pages.Items.Refresh();
        }
        private async Task SaveAsync(bool all)
        {
            if (Busy || Selected == null) return;
            if (all)
            {
                string folder = FolderPicker.Choose(Window, "选择脱敏文档的输出文件夹");
                if (folder != null) await ExportAsync(folder, true);
            }
            else if (Selected.CanSave)
            {
                string ext = Selected.OutputType;
                var dialog = new SaveFileDialog { Title = "另存脱敏副本", FileName = "脱敏文档" + ext, DefaultExt = ext,
                    Filter = "脱敏文档 (*" + ext + ")|*" + ext, AddExtension = true, OverwritePrompt = false };
                if (dialog.ShowDialog(Window) == true) await ExportAsync(dialog.FileName, false);
            }
        }
        internal Task ExportAsync(string target, bool all)
        {
            return RunAsync(async token =>
            {
                int written = 0, skipped = 0, failed = 0;
                string failure = "";
                foreach (var item in Items)
                {
                    if (!all && item != Selected) continue;
                    token.ThrowIfCancellationRequested();
                    if (!item.CanSave) { skipped++; continue; }
                    string path = target;
                    if (all)
                    {
                        string prefix = "脱敏文档-" + (Items.IndexOf(item) + 1).ToString("000");
                        path = Path.Combine(target, prefix + item.OutputType);
                        for (int n = 2; File.Exists(path); n++) path = Path.Combine(target, prefix + "-" + n + item.OutputType);
                    }
                    var report = Progress(token);
                    Status("正在导出  ·  " + item.Name);
                    try
                    {
                        await Task.Run(() => item.Save(path, report, token));
                        item.Exported = path; item.Notify(); written++;
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception e) { failed++; failure = item.Name + " · " + e.GetBaseException().Message; }
                }
                Status("已导出 " + written + " 份" + (skipped > 0 ? "  ·  跳过 " + skipped + " 份未就绪文件" : "") +
                    (failed > 0 ? "  ·  失败 " + failed + " 份  ·  " + failure : "  ·  " + target));
            });
        }
    }
}
