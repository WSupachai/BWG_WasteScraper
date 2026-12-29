using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace BWG_WasteScraper
{
    // รายการของเสียในคำขอที่มีผลแล้ว (จาก Acceptance_HD/DT) Result/Reason ว่างได้
    internal record ReviewedItem(string RequestNumber, int? ItemNo, string OperatorRegNo, string WasteCode, string WasteName,
                                 decimal? Quantity, string Result, string Reason);

    // รายการของอีกโปรแกรม (vw_ElicenceDT)
    internal record LicenceItem(string DetailId, string RequestNumber, string EUCode, string DiwWasteName, string WasteName,
                                decimal? Quantity, string TsdfRegNo14, string StatusList);

    // รหัสเหตุผล (ReasonsForDenial): เว็บใช้ ReasonNo แต่ table ปลายทางเก็บ ReasonsId ซึ่งเป็นคนละเลข เช่น 99 → 23
    internal record ReasonCode(string ReasonsId, int ReasonNo);

    internal record DenialPlanRow(string Action, string RequestNumber, int? ItemNo, string WasteName,
                                  string ReasonsId, string Remark, int Row, string DetailId, string Note);

    // StatusList ใน tbCusWasteDetail ที่ต้องเปลี่ยน / ที่ควรให้คนตรวจ (Note ไม่ว่าง)
    internal record StatusPlanRow(string RequestNumber, int? ItemNo, string WasteName, string DetailId, string Old, string New, string Note);

    // คำนวณว่าจะเพิ่มแถวไหนใน CustWasteDetail_ReasonsForDenial — คำนวณอย่างเดียว ไม่เขียนฐานข้อมูล
    internal static class DenialPlan
    {
        public const string Insert = "เพิ่ม", HasReason = "มีแล้ว", Check = "ตรวจก่อน", Skip = "ข้าม";
        public const string Pending = "อยู่ระหว่างพิจารณา";
        private const int OtherReasonNo = 99;   // "อื่นๆ"

        // "99, 22 - ข้อความ" → [99, 22] + ข้อความ / "02" → [2]
        // อ่านเฉพาะเลขหน้า "-" ตัวแรก เลขในเนื้อความ (เช่น "1." หรือ "รายการที่ 8 และ 9") ไม่นับ
        public static (List<int> Codes, string Text) Parse(string reason)
        {
            var m = Regex.Match(reason, @"^\s*(\d{1,3}(?:\s*,\s*\d{1,3})*)\s*(?:-\s*(.*))?$", RegexOptions.Singleline);
            if (!m.Success) return (new(), reason.Trim());
            return (m.Groups[1].Value.Split(',').Select(x => int.Parse(x.Trim())).Distinct().ToList(), m.Groups[2].Value.Trim());
        }

        public static List<DenialPlanRow> Build(IReadOnlyList<ReviewedItem> items, IReadOnlyList<LicenceItem> licences,
                                                IReadOnlyList<ReasonCode> codes, IReadOnlySet<string> existingDetails)
        {
            var plan = new List<DenialPlanRow>();
            var codeByNo = codes.GroupBy(x => x.ReasonNo).ToDictionary(g => g.Key, g => g.First());

            foreach (var (it, found, problem) in Match(items, licences))
            {
                if (it.Reason.Trim() == "") continue;

                DenialPlanRow Line(string action, string note, string reasonsId = "", string remark = "", int row = 0, string detail = "") =>
                    new(action, it.RequestNumber, it.ItemNo, it.WasteName, reasonsId, remark, row, detail, note);

                if (found == null)
                {
                    plan.Add(Line(Skip, problem));
                    continue;
                }

                var detailId = found.DetailId;
                var nameProblem = NameProblem(it, found);   // ชื่อไม่ตรง ต้องให้คนตรวจ

                // มีเหตุผลอยู่แล้ว = มีคนจัดการแล้ว ไม่เขียนทับและไม่เพิ่มต่อ
                if (existingDetails.Contains(detailId))
                {
                    plan.Add(Line(HasReason, "มีเหตุผลอยู่แล้ว", detail: detailId));
                    continue;
                }

                var (nos, text) = Parse(it.Reason);
                if (nos.Count == 0)
                {
                    plan.Add(Line(Skip, "อ่านรหัสเหตุผลจากข้อความไม่ได้", detail: detailId));
                    continue;
                }

                // ถ้ามีรหัสที่ไม่รู้จัก ให้ข้ามทั้งรายการ ไม่เขียนแค่บางรหัส
                var unknown = nos.Where(n => !codeByNo.ContainsKey(n)).ToList();
                if (unknown.Count > 0)
                {
                    plan.Add(Line(Skip, $"ไม่มีรหัส {string.Join(", ", unknown)} ใน ReasonsForDenial", detail: detailId));
                    continue;
                }

                var remarkNo = nos.Contains(OtherReasonNo) ? OtherReasonNo : nos[0];   // ข้อความมีชุดเดียว ใส่แถวเดียว
                for (var k = 0; k < nos.Count; k++)
                    plan.Add(Line(nameProblem != "" ? Check : Insert, nameProblem,
                                  codeByNo[nos[k]].ReasonsId, nos[k] == remarkNo ? text : "", k + 1, detailId));
            }
            return plan;
        }

        // ผลบนเว็บ → StatusList: อนุมัติ = อนุญาต / ไม่ตอบรับ = ว่าง / นอกนั้น = ไม่อนุญาต
        public static string TargetStatus(string result) =>
            result.StartsWith("อนุมัติ") || result.StartsWith("อนุญาต") ? "อนุญาต"
            : result == ReviewTracking.Declined ? ""
            : "ไม่อนุญาต";

        public static List<StatusPlanRow> BuildStatus(IReadOnlyList<ReviewedItem> items, IReadOnlyList<LicenceItem> licences)
        {
            var plan = new List<StatusPlanRow>();
            foreach (var (it, found, problem) in Match(items, licences))
            {
                var result = it.Result.Trim();
                if (result == "") continue;   // ยังไม่มีผล

                var target = TargetStatus(result);
                StatusPlanRow Line(string old, string note) => new(it.RequestNumber, it.ItemNo, it.WasteName, found?.DetailId ?? "", old, target, note);

                if (found == null)
                {
                    // ไม่ตอบรับและไม่มีใน กอ.1 เป็นเรื่องปกติ ไม่ต้องแจ้ง
                    if (result != ReviewTracking.Declined) plan.Add(Line("", problem));
                    continue;
                }

                var current = found.StatusList.Trim();
                if (current == target) continue;
                plan.Add(Line(current, current != "" && current != Pending ? $"StatusList เป็น \"{current}\" แต่ผลบนเว็บคือ \"{result}\""
                                       : NameProblem(it, found)));
            }
            return plan;
        }

        // จับคู่กับ กอ.1 แบบ 1 ต่อ 1 เท่านั้น ถ้าไม่แน่ชัดคืน null พร้อมสาเหตุ
        private static IEnumerable<(ReviewedItem Item, LicenceItem? Found, string Problem)> Match(IReadOnlyList<ReviewedItem> items, IReadOnlyList<LicenceItem> licences)
        {
            var byRequest = licences.ToLookup(x => x.RequestNumber.Trim());
            var matched = items.Select(it => (Item: it, Found: FindMatches(it, byRequest[it.RequestNumber.Trim()].ToList()))).ToList();
            var claims = matched.Where(x => x.Found.Count == 1).GroupBy(x => x.Found[0].DetailId).ToDictionary(g => g.Key, g => g.Count());

            foreach (var (it, found) in matched)
            {
                if (found.Count == 1 && claims[found[0].DetailId] == 1) yield return (it, found[0], "");
                else yield return (it, null, !byRequest[it.RequestNumber.Trim()].Any() ? "ไม่พบเลขที่คำขอนี้ใน vw_ElicenceDT"
                    : found.Count == 0 ? "พบคำขอ แต่ไม่มีรายการที่รหัสของเสีย ชื่อ ปริมาณ และผู้รับดำเนินการตรงกัน"
                    : "มีรายการที่เหมือนกันมากกว่า 1 รายการ แยกไม่ได้ว่าเป็นรายการไหน");
            }
        }

        // เทียบชื่อกับ DIWWasteName ก่อน ถ้าว่างให้ดูจาก WasteName
        // ถ้า DIWWasteName ว่างและ WasteName ก็ไม่ตรง ยังคืนรายการที่รหัสของเสีย ปริมาณ และผู้รับดำเนินการตรงกัน ให้คนตรวจ (NameProblem)
        private static List<LicenceItem> FindMatches(ReviewedItem it, List<LicenceItem> request)
        {
            var same = request.Where(l => it.WasteCode.Trim() == l.EUCode.Trim()
                                       && it.Quantity == l.Quantity
                                       && (it.OperatorRegNo.Trim() == "" || it.OperatorRegNo.Trim() == l.TsdfRegNo14.Trim())).ToList();
            var named = same.Where(l => Normalize(it.WasteName) == Normalize(l.DiwWasteName)).ToList();
            if (named.Count > 0) return named;

            var noDiwName = same.Where(l => l.DiwWasteName.Trim() == "").ToList();
            var byWasteName = noDiwName.Where(l => Normalize(it.WasteName) == Normalize(l.WasteName)).ToList();
            return byWasteName.Count > 0 ? byWasteName : noDiwName;
        }

        private static string NameProblem(ReviewedItem it, LicenceItem found) =>
            found.DiwWasteName.Trim() != "" || Normalize(it.WasteName) == Normalize(found.WasteName) ? ""
            : found.WasteName.Trim() == "" ? "DIWWasteName และ WasteName ว่าง เทียบชื่อไม่ได้"
            : $"DIWWasteName ว่าง และ WasteName \"{LogView.OneLine(found.WasteName)}\" ไม่ตรงกับชื่อบนเว็บ \"{LogView.OneLine(it.WasteName)}\"";

        private static string Normalize(string s) => Regex.Replace(s, @"\s+", " ").Trim().ToUpperInvariant();
    }
}
