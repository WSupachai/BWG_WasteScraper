using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace BWG_WasteScraper
{
    // คำขอที่มีอยู่ในฐานข้อมูลแล้ว ใช้ตัดสินใจว่าโหมดติดตามผลต้องเปิดดูอีกหรือไม่
    internal record TrackedRequest(int AcceptanceId, string RequestNumber, string OperatorName, DateTime? SubmittedAt, bool Settled);

    internal static class ReviewTracking
    {
        // ผลที่ถือว่าจบแล้ว ไม่ต้องตามต่อ
        // ผลอื่นทั้งหมด (เช่น "เอกสารไม่ครบ" หรือข้อความที่ไม่รู้จัก) ถือว่ายังไม่จบ เพื่อไม่ให้ตกหล่น
        private static readonly string[] FinalResults = { "อนุญาต", "ไม่อนุญาต", "อนุมัติ", "ไม่อนุมัติ", Declined };

        // ผู้รับดำเนินการไม่ตอบรับ = คำขอไม่ถูกส่งไปพิจารณา จึงไม่มีผลให้รอ
        // รายการของเสียที่ไม่ตอบรับจะเก็บคำนี้เป็น ReviewResult ด้วย (DetailScraper)
        public const string Declined = "ไม่ตอบรับ";

        // ช่องสถานะในตาราง: บรรทัดแรกเป็นสถานะ บรรทัดถัดไปเป็นวันที่ เช่น "ไม่ตอบรับ" + "28/12/2569 17:16 น."
        public static bool IsDeclinedRow(string statusCell) => LogView.FirstLine(statusCell) == Declined;

        // ติดตามเฉพาะคำขอที่ยื่นตั้งแต่วันนี้เป็นต้นไป เปลี่ยนได้ที่ "FollowUpFrom" ใน config.json (ปี ค.ศ. yyyy-MM-dd)
        private static readonly DateTime DefaultStart = new(2026, 12, 28);

        public static DateTime StartDate(string? configValue)
        {
            if (string.IsNullOrWhiteSpace(configValue)) return DefaultStart;
            if (!DateTime.TryParseExact(configValue.Trim(), "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture,
                                        System.Globalization.DateTimeStyles.None, out var date))
                throw new FormatException($"FollowUpFrom ใน config.json ไม่ถูกต้อง: \"{configValue}\" ต้องเป็นปี ค.ศ. เช่น 2026-12-28");
            if (date > DateTime.Today)
                throw new FormatException($"FollowUpFrom ใน config.json เป็นวันในอนาคต: {configValue} (ใช้ปี ค.ศ.)");
            return date;
        }

        // เลขที่คำขอที่ผู้ใช้พิมพ์ คั่นด้วยจุลภาค ช่องว่าง หรือขึ้นบรรทัด / Invalid = ที่รูปแบบผิดหรือเป็นเดือนในอนาคต
        public static (List<string> Numbers, List<string> Invalid) ParseRequestNumbers(string text)
        {
            var all = Regex.Split(text, @"[\s,;]+").Where(x => x != "").Distinct().ToList();
            var valid = all.Where(x => Regex.IsMatch(x, "^(0[1-9]|1[0-2])25[0-9]{2}-[0-9]+$") && SubmittedMonth(x) <= DateTime.Today).ToList();
            return (valid, all.Except(valid).ToList());
        }

        // เลขที่คำขอขึ้นต้นด้วยเดือนและปี พ.ศ. ที่ยื่น เช่น 112569-3156
        private static DateTime SubmittedMonth(string requestNumber) =>
            new(int.Parse(requestNumber[2..6]) - 543, int.Parse(requestNumber[..2]), 1);

        // ช่วงวันที่ยื่นที่ครอบคลุมทุกเลข: ถ้ามีในฐานใช้วันที่ยื่นจริง ถ้าไม่มีใช้ทั้งเดือนตามเลขที่
        // เผื่อวันสิ้นสุดอีก 1 วัน กันเว็บตัดที่เที่ยงคืน และมีคำขอที่ยื่นหลังเที่ยงคืนวันสิ้นเดือนแต่ใช้เลขของเดือนเดิม
        public static (DateTime From, DateTime To) SearchRange(IEnumerable<string> numbers, IReadOnlyList<TrackedRequest> tracked)
        {
            var ranges = numbers.Select(n => tracked.FirstOrDefault(t => t.RequestNumber.Trim() == n)?.SubmittedAt is DateTime at
                ? (From: at.Date, To: at.Date.AddDays(1)) : (From: SubmittedMonth(n), To: SubmittedMonth(n).AddMonths(1))).ToList();
            var to = ranges.Max(x => x.To);
            return (ranges.Min(x => x.From), to > DateTime.Today ? DateTime.Today : to);
        }

        public static bool IsSettled(string? requestStatus, string? itemStatus, string? response, string? reviewResult)
        {
            var result = (reviewResult ?? "").Trim();
            if (FinalResults.Any(result.StartsWith)) return true;
            if (result != "") return false;
            return requestStatus?.Trim() == Declined || itemStatus?.Trim() == Declined || response?.Trim() == Declined;
        }

        public static bool IsSettled(AcceptanceDetail d) =>
            d.Items.Count > 0 && d.Items.All(x => IsSettled(d.Status, x.Status, x.Response, x.ReviewResult));
    }
}
