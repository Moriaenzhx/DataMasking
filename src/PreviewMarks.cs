using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;

namespace dataMasking
{
    // Highlight only the displayed content. Copy and save always use the unstyled result.
    internal sealed class PreviewMarks : FrameworkElement
    {
        private readonly TextBox view;
        private readonly Brush fill = new SolidColorBrush(Color.FromArgb(45, 48, 189, 142));
        private TextResult result;
        private readonly List<Rect> rectangles = new List<Rect>();
        private bool queued;
        internal PreviewMarks(TextBox target)
        {
            IsHitTestVisible = false;
            view = target;
            view.AddHandler(ScrollViewer.ScrollChangedEvent, new ScrollChangedEventHandler((s, e) => QueueLayout()));
            view.SizeChanged += (s, e) => QueueLayout();
            view.IsVisibleChanged += (s, e) => QueueLayout();
        }
        internal void Set(TextResult value)
        {
            result = value;
            QueueLayout();
        }
        private void QueueLayout()
        {
            if (queued) return;
            queued = true;
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(LocateMarks));
        }
        protected override void OnRender(DrawingContext dc)
        {
            foreach (var box in rectangles) dc.DrawRoundedRectangle(fill, null, box, 3, 3);
        }
        private void LocateMarks()
        {
            queued = false;
            rectangles.Clear();
            try { MeasureVisible(); }
            finally { InvalidateVisual(); }
        }
        private void MeasureVisible()
        {
            if (result == null || !view.IsVisible || view.LineCount <= 0) return;
            // Character rectangles follow the actual line height, even on scaled displays.
            int start = Math.Max(0, view.GetCharacterIndexFromPoint(new Point(0, 0), true));
            int end = view.GetCharacterIndexFromPoint(new Point(view.ActualWidth - 1, view.ActualHeight - 1), true) + 1;
            if (end <= start) end = view.Text.Length;
            end = Math.Min(end, view.Text.Length);
            foreach (var mark in result.Marks)
            {
                if (mark.Start >= end) break;
                int i = Math.Max(start, mark.Start);
                int limit = Math.Min(end, mark.Start + mark.Length);
                while (i < limit)
                {
                    var left = view.GetRectFromCharacterIndex(i);
                    if (left.IsEmpty || left.Top >= view.ActualHeight) break;
                    int next = limit;
                    var right = view.GetRectFromCharacterIndex(next - 1, true);
                    if (right.IsEmpty || Math.Abs(right.Top - left.Top) > 1)
                    {
                        int low = i + 1, high = next;
                        while (low < high)
                        {
                            int mid = low + (high - low) / 2;
                            var candidate = view.GetRectFromCharacterIndex(mid, true);
                            if (!candidate.IsEmpty && Math.Abs(candidate.Top - left.Top) < 1) low = mid + 1;
                            else high = mid;
                        }
                        next = low;
                        right = view.GetRectFromCharacterIndex(next - 1, true);
                    }
                    if (!left.IsEmpty && !right.IsEmpty)
                    {
                        double h = Math.Min(left.Height, view.FontSize * 1.4);
                        var box = new Rect(Math.Min(left.X, right.X) - 1.5, left.Y + (left.Height - h) * .5,
                            Math.Abs(right.X - left.X) + 3, h);
                        rectangles.Add(box);
                    }
                    i = next;
                }
            }
        }
    }
}
