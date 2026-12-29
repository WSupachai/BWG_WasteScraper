using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;

namespace BWG_WasteScraper
{
    internal class AcceptanceDb
    {
        public const int ReviewReasonMax = 1000;   // ตรงกับ Acceptance_DT.ReviewReason NVARCHAR(1000)

        private readonly string? _connString = AppSettings.ConnectionString;

        private SqlConnection CreateConnection()
        {
            if (string.IsNullOrWhiteSpace(_connString))
                throw new InvalidOperationException("ไม่พบ ConnectionString ใน AppSettings กรุณาตรวจสอบการตั้งค่า");

            return new SqlConnection(_connString);
        }

        // สร้างตารางถ้ายังไม่มี
        public async Task EnsureSchemaAsync()
        {
            var schemaPath = Path.Combine(AppContext.BaseDirectory, "schema.sql");
            var sql = await File.ReadAllTextAsync(schemaPath);

            await using var conn = CreateConnection();
            await conn.OpenAsync();
            await using var cmd = new SqlCommand(sql, conn);
            await cmd.ExecuteNonQueryAsync();
        }

        // บันทึก HD + DT ในทรานแซกชันเดียว ถ้ามีอยู่แล้วจะอัปเดต (รันซ้ำไม่เกิดข้อมูลซ้ำ)
        public async Task SaveAsync(AcceptanceRow row, AcceptanceDetail d, string operatorRegNo, string operatorName)
        {
            await using var conn = CreateConnection();
            await conn.OpenAsync();
            await using var tx = (SqlTransaction)await conn.BeginTransactionAsync();

            try
            {
                var acceptanceId = int.Parse(row.Id);

                // ---------- HD ----------
                const string hdSql = @"
UPDATE dbo.Acceptance_HD SET
    RequestNumber=@RequestNumber, FactoryName=@FactoryName, FactoryRegNo=@FactoryRegNo,
    OperatorFactoryRegNo=@OperatorFactoryRegNo, OperatorFactoryName=@OperatorFactoryName,
    RequestType=@RequestType, Status=@Status,
    SubmittedAt=@SubmittedAt, SubmittedAtText=@SubmittedAtText,
    DeadlineAt=@DeadlineAt, DeadlineAtText=@DeadlineAtText,
    DeadlineChip=@DeadlineChip, DeadlineInfo=@DeadlineInfo,
    RequestYear=@RequestYear, ItemCount=@ItemCount, UpdatedAt=SYSDATETIME()
WHERE AcceptanceId=@AcceptanceId;
IF @@ROWCOUNT = 0
INSERT INTO dbo.Acceptance_HD
    (AcceptanceId, RequestNumber, FactoryName, FactoryRegNo, OperatorFactoryRegNo, OperatorFactoryName,
     RequestType, Status, SubmittedAt, SubmittedAtText, DeadlineAt, DeadlineAtText, DeadlineChip, DeadlineInfo,
     RequestYear, ItemCount)
VALUES
    (@AcceptanceId, @RequestNumber, @FactoryName, @FactoryRegNo, @OperatorFactoryRegNo, @OperatorFactoryName,
     @RequestType, @Status, @SubmittedAt, @SubmittedAtText, @DeadlineAt, @DeadlineAtText, @DeadlineChip, @DeadlineInfo,
     @RequestYear, @ItemCount);";

                await using (var cmd = new SqlCommand(hdSql, conn, tx))
                {
                    cmd.Parameters.AddWithValue("@AcceptanceId", acceptanceId);
                    cmd.Parameters.AddWithValue("@RequestNumber", row.RequestNumber);
                    cmd.Parameters.AddWithValue("@FactoryName", row.FactoryName);
                    cmd.Parameters.AddWithValue("@FactoryRegNo", row.FactoryRegNo);
                    cmd.Parameters.AddWithValue("@OperatorFactoryRegNo", operatorRegNo);
                    cmd.Parameters.AddWithValue("@OperatorFactoryName", operatorName);
                    cmd.Parameters.AddWithValue("@RequestType", d.RequestType);
                    cmd.Parameters.AddWithValue("@Status", d.Status);
                    cmd.Parameters.AddWithValue("@SubmittedAt", Db(ParseThaiDate(row.SubmittedAt)));
                    cmd.Parameters.AddWithValue("@SubmittedAtText", row.SubmittedAt);
                    cmd.Parameters.AddWithValue("@DeadlineAt", Db(ParseThaiDate(d.DeadlineAt)));
                    cmd.Parameters.AddWithValue("@DeadlineAtText", d.DeadlineAt);
                    cmd.Parameters.AddWithValue("@DeadlineChip", d.DeadlineChip);
                    cmd.Parameters.AddWithValue("@DeadlineInfo", d.DeadlineInfo);
                    cmd.Parameters.AddWithValue("@RequestYear", Db(ParseInt(d.Year)));
                    cmd.Parameters.AddWithValue("@ItemCount", Db(ParseInt(d.ItemCount)));
                    await cmd.ExecuteNonQueryAsync();
                }

                // ---------- DT ----------
                var mCols = string.Join(", ", Enumerable.Range(1, 12).Select(i => $"M{i:00}"));
                var mVals = string.Join(", ", Enumerable.Range(1, 12).Select(i => $"@M{i:00}"));
                var mSet = string.Join(", ", Enumerable.Range(1, 12).Select(i => $"M{i:00}=@M{i:00}"));

                var dtSql = $@"
UPDATE dbo.Acceptance_DT SET
    AcceptanceId=@AcceptanceId, ItemNo=@ItemNo, ItemStatus=@ItemStatus,
    WasteCode=@WasteCode, WasteCodeText=@WasteCodeText, WasteName=@WasteName,
    QuantityTon=@QuantityTon, WasteDescription=@WasteDescription, Hazard=@Hazard,
    ManagementCode=@ManagementCode, ManagementCodeText=@ManagementCodeText,
    ResponseResult=@ResponseResult, {mSet},
    -- อ่านไม่พบผล: คงผลเดิมไว้ทั้งชุด / พบผล: แทนที่ทั้งชุด ไม่ให้เหตุผลเก่าค้างกับผลใหม่
    ReviewReason=CASE WHEN @ReviewResult IS NULL THEN ReviewReason ELSE @ReviewReason END,
    -- ไม่ตอบรับ มาจากสถานะรายการ ถ้าสถานะเปลี่ยนแล้วต้องไม่ค้าง
    ReviewedAt=CASE WHEN @ReviewResult IS NULL AND ReviewResult<>N'ไม่ตอบรับ' THEN ReviewedAt ELSE @ReviewedAt END,
    ReviewResult=CASE WHEN @ReviewResult IS NULL AND ReviewResult<>N'ไม่ตอบรับ' THEN ReviewResult ELSE @ReviewResult END,
    LastCheckedAt=SYSDATETIME(), UpdatedAt=SYSDATETIME()
WHERE AcceptanceItemId=@AcceptanceItemId;
IF @@ROWCOUNT = 0
INSERT INTO dbo.Acceptance_DT
    (AcceptanceItemId, AcceptanceId, ItemNo, ItemStatus, WasteCode, WasteCodeText, WasteName,
     QuantityTon, WasteDescription, Hazard, ManagementCode, ManagementCodeText, ResponseResult, {mCols},
     ReviewResult, ReviewReason, ReviewedAt, LastCheckedAt)
VALUES
    (@AcceptanceItemId, @AcceptanceId, @ItemNo, @ItemStatus, @WasteCode, @WasteCodeText, @WasteName,
     @QuantityTon, @WasteDescription, @Hazard, @ManagementCode, @ManagementCodeText, @ResponseResult, {mVals},
     @ReviewResult, @ReviewReason, @ReviewedAt, SYSDATETIME());";

                // วันที่ไม่ตอบรับมีเฉพาะในตาราง และเป็นวันที่ของทั้งคำขอ จึงใช้ได้เมื่อไม่ตอบรับทั้งคำขอเท่านั้น
                var declinedAt = ReviewTracking.IsDeclinedRow(row.Status) ? row.Status : "";

                foreach (var it in d.Items)
                {
                    var spaceAt = it.WasteCode.IndexOf(' ');
                    var code = spaceAt > 0 ? it.WasteCode[..spaceAt] : it.WasteCode;
                    var months = it.Monthly.Values.ToArray();   // เรียง ม.ค. → ธ.ค.

                    await using var cmd = new SqlCommand(dtSql, conn, tx);
                    cmd.Parameters.AddWithValue("@AcceptanceItemId", int.Parse(it.ItemId));
                    cmd.Parameters.AddWithValue("@AcceptanceId", acceptanceId);
                    cmd.Parameters.AddWithValue("@ItemNo", Db(ParseInt(it.ItemTitle)));
                    cmd.Parameters.AddWithValue("@ItemStatus", it.Status);
                    cmd.Parameters.AddWithValue("@WasteCode", code);
                    cmd.Parameters.AddWithValue("@WasteCodeText", it.WasteCode);
                    cmd.Parameters.AddWithValue("@WasteName", it.WasteName);
                    cmd.Parameters.AddWithValue("@QuantityTon", Db(ParseDecimal(it.Quantity)));
                    cmd.Parameters.AddWithValue("@WasteDescription", it.Description);
                    cmd.Parameters.AddWithValue("@Hazard", it.Hazard);
                    var mgmtCode = it.ManagementCodeText.Split('-', 2)[0].Trim();
                    cmd.Parameters.AddWithValue("@ManagementCode", mgmtCode);
                    cmd.Parameters.AddWithValue("@ManagementCodeText", it.ManagementCodeText);
                    cmd.Parameters.AddWithValue("@ResponseResult", it.Response);
                    cmd.Parameters.Add("@ReviewResult", SqlDbType.NVarChar, 50).Value = Db(NullIfBlank(it.ReviewResult));
                    cmd.Parameters.Add("@ReviewReason", SqlDbType.NVarChar, ReviewReasonMax).Value = Db(NullIfBlank(it.ReviewReason));
                    cmd.Parameters.Add("@ReviewedAt", SqlDbType.DateTime2).Value = Db(ParseThaiDate(it.ReviewResult == ReviewTracking.Declined ? declinedAt : it.ReviewedAt));
                    for (var m = 0; m < 12; m++)
                        cmd.Parameters.AddWithValue($"@M{m + 1:00}", Db(ParseDecimal(months.ElementAtOrDefault(m) ?? "")));
                    await cmd.ExecuteNonQueryAsync();
                }

                await tx.CommitAsync();
            }
            catch
            {
                await tx.RollbackAsync();
                throw;
            }
        }

        // คำขอที่ไม่ตอบรับทั้งใบ: อัปเดตจากช่องสถานะในตารางโดยไม่ต้องเปิดคำขอ (มีผลเฉพาะคำขอที่มีในฐานแล้ว)
        public async Task SaveDeclinedAsync(string acceptanceId, string statusCell)
        {
            const string sql = @"
UPDATE dbo.Acceptance_HD SET Status=@Declined, UpdatedAt=SYSDATETIME()
WHERE AcceptanceId=@Id AND ISNULL(Status, N'')<>@Declined;
UPDATE dbo.Acceptance_DT SET ReviewResult=@Declined, ReviewedAt=@At, LastCheckedAt=SYSDATETIME(), UpdatedAt=SYSDATETIME()
WHERE AcceptanceId=@Id AND (ReviewResult IS NULL OR (ReviewResult=@Declined AND ReviewedAt IS NULL));";

            await using var conn = CreateConnection();
            await conn.OpenAsync();
            await using var cmd = new SqlCommand(sql, conn);
            cmd.Parameters.Add("@Id", SqlDbType.Int).Value = int.Parse(acceptanceId);
            cmd.Parameters.Add("@Declined", SqlDbType.NVarChar, 50).Value = ReviewTracking.Declined;
            cmd.Parameters.Add("@At", SqlDbType.DateTime2).Value = Db(ParseThaiDate(statusCell));
            await cmd.ExecuteNonQueryAsync();
        }

        // คำขอทั้งหมดในฐาน พร้อมบอกว่าผลจบแล้วหรือยัง (จบเมื่อทุกรายการของเสียจบ)
        public async Task<List<TrackedRequest>> LoadTrackedAsync()
        {
            const string sql = @"
SELECT h.AcceptanceId, h.RequestNumber, h.OperatorFactoryName, h.SubmittedAt, h.Status,
       d.AcceptanceItemId, d.ItemStatus, d.ResponseResult, d.ReviewResult
FROM dbo.Acceptance_HD h
LEFT JOIN dbo.Acceptance_DT d ON d.AcceptanceId = h.AcceptanceId;";

            var rows = new List<(int Id, string No, string Operator, DateTime? At, bool Settled)>();
            await using var conn = CreateConnection();
            await conn.OpenAsync();
            await using var cmd = new SqlCommand(sql, conn);
            await using var r = await cmd.ExecuteReaderAsync();
            string? Str(int i) => r.IsDBNull(i) ? null : r.GetString(i);
            while (await r.ReadAsync())
                rows.Add((r.GetInt32(0), Str(1) ?? "", (Str(2) ?? "").Trim(), r.IsDBNull(3) ? null : r.GetDateTime(3),
                          !r.IsDBNull(5) && ReviewTracking.IsSettled(Str(4), Str(6), Str(7), Str(8))));

            return rows.GroupBy(x => x.Id)
                       .Select(g => new TrackedRequest(g.Key, g.First().No, g.First().Operator, g.First().At, g.All(x => x.Settled)))
                       .ToList();
        }

        // ---------- helpers ----------
        private static object Db(object? v) => v ?? DBNull.Value;

        private static string? NullIfBlank(string? s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();

        private static int? ParseInt(string? s)
        {
            var m = Regex.Match(s ?? "", @"\d+");
            return m.Success ? int.Parse(m.Value) : null;
        }

        private static decimal? ParseDecimal(string? s) =>
            decimal.TryParse((s ?? "").Replace(",", "").Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var v) ? v : null;

        private static readonly Dictionary<string, int> ThaiMonths = new()
        {
            ["ม.ค."] = 1,
            ["ก.พ."] = 2,
            ["มี.ค."] = 3,
            ["เม.ย."] = 4,
            ["พ.ค."] = 5,
            ["มิ.ย."] = 6,
            ["ก.ค."] = 7,
            ["ส.ค."] = 8,
            ["ก.ย."] = 9,
            ["ต.ค."] = 10,
            ["พ.ย."] = 11,
            ["ธ.ค."] = 12
        };

        // "3 ต.ค. 2569 15:16 น." หรือ "22/12/2569 15:30 น." → ค.ศ. (ลบ 543 จาก พ.ศ.)
        private static DateTime? ParseThaiDate(string? s)
        {
            var n = Regex.Match(s ?? "", @"(\d{1,2})/(\d{1,2})/(\d{4})\s+(\d{1,2}):(\d{2})");
            if (n.Success)
                return new DateTime(int.Parse(n.Groups[3].Value) - 543, int.Parse(n.Groups[2].Value), int.Parse(n.Groups[1].Value),
                                    int.Parse(n.Groups[4].Value), int.Parse(n.Groups[5].Value), 0);

            var m = Regex.Match(s ?? "", @"(\d{1,2})\s+(\S+)\s+(\d{4})\s+(\d{1,2}):(\d{2})");
            if (!m.Success || !ThaiMonths.TryGetValue(m.Groups[2].Value, out var month)) return null;
            return new DateTime(int.Parse(m.Groups[3].Value) - 543, month, int.Parse(m.Groups[1].Value),
                                int.Parse(m.Groups[4].Value), int.Parse(m.Groups[5].Value), 0);
        }
    }
}
