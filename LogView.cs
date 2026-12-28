using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;

namespace BWG_WasteScraper
{
    // แสดง log บนหน้าจอแบบแบ่งหมวดและมีสี (ยังเลือก/คัดลอกข้อความได้) เรียกจาก thread ไหนก็ได้
    internal sealed class LogView
    {
        private static readonly Brush Text = Hex("#2E2229"), Muted = Hex("#8A7A83"), Accent = Hex("#6F5BA8"),
            Good = Hex("#2E8B63"), Amber = Hex("#A86400"), Bad = Hex("#C62F3B"),
            SectionBg = Hex("#F3EFFB"), WarnBg = Hex("#FFF6E3"), BadBg = Hex("#FDECEE"), GoodBg = Hex("#EAF6F0");
        private static readonly FontFamily Mono = new("Consolas");

        private readonly RichTextBox _box;

        public LogView(RichTextBox box) => _box = box;

        public void Clear() => _box.Dispatcher.Invoke(() => _box.Document.Blocks.Clear());

        // ขั้นตอนทั่วไป
        public void Info(string text) => Line("•", Muted, text, Muted);
        public void Done(string text) => Line("✓", Good, text, Text);

        // เรื่องที่ผู้ใช้ควรอ่าน
        public void Warn(string text) => Line("!", Amber, text, Amber, WarnBg);
        public void Error(string text) => Line("✕", Bad, text, Bad, BadBg);

        // หัวข้อโรงงาน
        public void Section(int no, int total, string name) => Add(p =>
        {
            p.Margin = new Thickness(0, 14, 0, 4);
            p.Padding = new Thickness(10, 7, 10, 7);
            p.Background = SectionBg;
            p.Inlines.Add(new Run($"โรงงาน {no}/{total}   ") { Foreground = Accent });
            p.Inlines.Add(new Run(name) { Foreground = Text, FontWeight = FontWeights.Bold });
        });

        // หัวข้อแท็บ
        public void Tab(string name, int count) => Add(p =>
        {
            p.Margin = new Thickness(10, 8, 0, 2);
            p.Inlines.Add(new Run(name) { Foreground = Accent, FontWeight = FontWeights.Bold });
            p.Inlines.Add(new Run($"   {count:N0} คำขอ") { Foreground = Muted });
        });

        // คำขอ 1 รายการ: ลำดับ  เลขที่คำขอ  สถานะ  ผลพิจารณา
        public void Request(int no, int total, string requestNumber, string status, IReadOnlyList<string> results) => Add(p =>
        {
            var width = total.ToString().Length;
            p.Margin = new Thickness(10, 1, 0, 1);
            p.Inlines.Add(new Run($"{no.ToString().PadLeft(width)}/{total}  ") { Foreground = Muted, FontFamily = Mono });
            p.Inlines.Add(new Run(requestNumber.PadRight(14)) { Foreground = Text, FontFamily = Mono, FontWeight = FontWeights.Bold });
            p.Inlines.Add(new Run(status) { Foreground = Muted });

            // ยังไม่มีผลเลยสักรายการ ไม่ต้องแสดงให้รก
            if (results.All(r => r == "")) return;

            p.Inlines.Add(new Run("   ผล: ") { Foreground = Muted });
            var first = true;
            foreach (var g in results.GroupBy(r => r))
            {
                if (!first) p.Inlines.Add(new Run(", ") { Foreground = Muted });
                first = false;
                var label = g.Key == "" ? "ยังไม่มีผล" : g.Key;
                if (results.Count > 1) label += $" {g.Count()}";
                p.Inlines.Add(new Run(label) { Foreground = ResultBrush(g.Key), FontWeight = FontWeights.SemiBold });
            }
        });

        // สรุปท้ายการทำงาน
        public void Summary(string title, bool ok, IEnumerable<(string Label, string Value)> rows) => Add(p =>
        {
            p.Margin = new Thickness(0, 16, 0, 4);
            p.Padding = new Thickness(12, 9, 12, 9);
            p.Background = ok ? GoodBg : WarnBg;
            p.Inlines.Add(new Run(title) { Foreground = ok ? Good : Amber, FontWeight = FontWeights.Bold, FontSize = 15 });
            foreach (var (label, value) in rows)
            {
                p.Inlines.Add(new LineBreak());
                p.Inlines.Add(new Run($"{label}: ") { Foreground = Muted });
                p.Inlines.Add(new Run(value) { Foreground = Text, FontWeight = FontWeights.SemiBold });
            }
        });

        // ข้อความ error ของ Playwright ยาวหลายบรรทัด บนจอแสดงแค่บรรทัดแรก
        public static string FirstLine(string text) => text.Trim().Split('\n')[0].Trim();

        // ชื่อโรงงานใน dropdown อาจมีการขึ้นบรรทัด
        public static string OneLine(string text) => Regex.Replace(text, @"\s+", " ").Trim();

        private static Brush ResultBrush(string result) =>
            result == "" ? Muted
            : result.StartsWith("ไม่") ? Bad
            : result.StartsWith("อนุญาต") || result.StartsWith("อนุมัติ") ? Good
            : Amber;

        private void Line(string mark, Brush markBrush, string text, Brush textBrush, Brush? background = null) => Add(p =>
        {
            p.Margin = new Thickness(10, background == null ? 1 : 3, 0, background == null ? 1 : 3);
            if (background != null) { p.Background = background; p.Padding = new Thickness(8, 4, 8, 4); }
            p.Inlines.Add(new Run(mark + "  ") { Foreground = markBrush, FontWeight = FontWeights.Bold });
            p.Inlines.Add(new Run(text) { Foreground = textBrush });
        });

        private void Add(Action<Paragraph> build) => _box.Dispatcher.Invoke(() =>
        {
            // เลื่อนตามเฉพาะตอนที่ผู้ใช้อยู่ท้าย log ถ้าเลื่อนขึ้นไปอ่านอยู่จะไม่ดึงกลับลงมา
            var atEnd = _box.VerticalOffset + _box.ViewportHeight >= _box.ExtentHeight - 24;
            var p = new Paragraph();
            build(p);
            _box.Document.Blocks.Add(p);
            if (atEnd) _box.ScrollToEnd();
        });

        private static Brush Hex(string hex)
        {
            var b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex));
            b.Freeze();
            return b;
        }
    }
}
