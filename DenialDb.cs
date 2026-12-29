using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Data.SqlClient;

namespace BWG_WasteScraper
{
    // เทียบและส่งเหตุผลไปโปรแกรม กอ.1 (เหตุผล: เพิ่มแถวใหม่อย่างเดียว / StatusList: แก้เฉพาะที่ว่างหรืออยู่ระหว่างพิจารณา / วันหมดอายุ: ใส่เฉพาะที่ว่าง)
    internal class DenialDb
    {
        // คำขอที่มีผลแล้วอย่างน้อย 1 รายการ (อ่านทุกรายการในคำขอ เพื่อรู้ว่ามีรายการที่ซ้ำกันจนจับคู่ไม่ได้หรือไม่)
        private const string Requests = @"SELECT h.AcceptanceId, h.RequestNumber, h.OperatorFactoryRegNo, h.FactoryName FROM dbo.Acceptance_HD h
WHERE EXISTS (SELECT 1 FROM dbo.Acceptance_DT r WHERE r.AcceptanceId = h.AcceptanceId AND r.ReviewResult <> N'')";

        public async Task<(string Database, List<DenialPlanRow> Reasons, List<StatusPlanRow> Statuses, List<ExpiryPlanRow> Expiries, List<CheckRow> Checks)> BuildPlanAsync()
        {
            await using var conn = new SqlConnection(AppSettings.ConnectionString);
            await conn.OpenAsync();

            var items = await ReadAsync(conn, $@"
SELECT h.RequestNumber, d.ItemNo, h.OperatorFactoryRegNo, d.WasteCode, d.WasteName, d.QuantityTon, d.ReviewResult, d.ReviewReason, h.FactoryName
FROM ({Requests}) h JOIN dbo.Acceptance_DT d ON d.AcceptanceId = h.AcceptanceId
ORDER BY h.RequestNumber, d.ItemNo;",
                r => new ReviewedItem(Str(r, 0), r.IsDBNull(1) ? null : r.GetInt32(1), Str(r, 2), Str(r, 3), Str(r, 4), Dec(r, 5), Str(r, 6), Str(r, 7), Str(r, 8)));

            // DISTINCT กัน view คืนแถวซ้ำ ซึ่งจะทำให้เข้าใจผิดว่าจับคู่ได้หลายรายการ
            var licences = await ReadAsync(conn, $@"
SELECT DISTINCT v.CusWasteIDDetail, v.ELicenceID, v.EUCode, v.DIWWasteName, w.WasteName, v.qty, v.TSDFRegisNo14, w.StatusList,
       w.Agree, w.EndDate, v.YearReport, c.WasteDataID, c.isNotlicense, c.LicenseExpDate
FROM dbo.vw_ElicenceDT v JOIN dbo.tbCusWasteDetail w ON w.CusWasteIDDetail = v.CusWasteIDDetail
LEFT JOIN dbo.tbWasteDataCR c ON c.WasteDataID = w.WasteID
WHERE v.ELicenceID IN (SELECT CONVERT(varchar(50), x.RequestNumber) FROM ({Requests}) x);",
                r => new LicenceItem(Str(r, 0), Str(r, 1), Str(r, 2), Str(r, 3), Str(r, 4), Dec(r, 5), Str(r, 6), Str(r, 7),
                                     Str(r, 8), Str(r, 9), Str(r, 10), Str(r, 11), Str(r, 12), Str(r, 13)));

            var codes = await ReadAsync(conn, "SELECT ReasonsId, ReasonNo FROM dbo.ReasonsForDenial WHERE ReasonNo IS NOT NULL;",
                r => new ReasonCode(Str(r, 0).Trim(), r.GetInt32(1)));

            var existing = await ReadAsync(conn, $@"
SELECT CusWasteIDDetail
FROM dbo.CustWasteDetail_ReasonsForDenial
WHERE IsDelete <> 'Y' AND CusWasteIDDetail IN (
    SELECT CusWasteIDDetail FROM dbo.vw_ElicenceDT
    WHERE ELicenceID IN (SELECT CONVERT(varchar(50), x.RequestNumber) FROM ({Requests}) x));",
                r => Str(r, 0));

            var reasons = DenialPlan.Build(items, licences, codes, existing.ToHashSet());
            var statuses = DenialPlan.BuildStatus(items, licences);
            var expiries = DenialPlan.BuildExpiry(items, licences);
            return ($"{conn.Database} ({conn.DataSource})", reasons, statuses, expiries, DenialPlan.BuildChecks(items, reasons, statuses, expiries));
        }

        // บันทึกเฉพาะแถว "เพิ่ม" ทีละรายการของเสีย และตรวจซ้ำก่อนเขียนว่ายังไม่มีใครใส่เหตุผล
        public async Task<int> InsertAsync(IEnumerable<DenialPlanRow> plan, List<(int Id, DenialPlanRow Row)> saved)
        {
            var skipped = 0;
            await using var conn = new SqlConnection(AppSettings.ConnectionString);
            await conn.OpenAsync();

            foreach (var item in plan.Where(x => x.Action == DenialPlan.Insert).GroupBy(x => x.DetailId))
            {
                await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(IsolationLevel.Serializable);
                await using var check = new SqlCommand(
                    "SELECT COUNT(*) FROM dbo.CustWasteDetail_ReasonsForDenial WITH (UPDLOCK, HOLDLOCK) WHERE CusWasteIDDetail = @Detail AND IsDelete <> 'Y';", conn, tx);
                check.Parameters.Add("@Detail", SqlDbType.VarChar, 32).Value = item.Key;
                if ((int)(await check.ExecuteScalarAsync())! > 0) { skipped++; continue; }   // tx ถูกยกเลิกเมื่อออกจาก scope

                var ids = new List<(int Id, DenialPlanRow Row)>();
                foreach (var row in item)
                {
                    await using var cmd = new SqlCommand(@"
INSERT INTO dbo.CustWasteDetail_ReasonsForDenial (CusWasteIDDetail, ReasonsId, RemarkReasons, [Row], IsDelete)
VALUES (@Detail, @ReasonsId, @Remark, @Row, 'N');
SELECT CAST(SCOPE_IDENTITY() AS int);", conn, tx);
                    cmd.Parameters.Add("@Detail", SqlDbType.VarChar, 32).Value = row.DetailId;
                    cmd.Parameters.Add("@ReasonsId", SqlDbType.VarChar, 32).Value = row.ReasonsId;
                    cmd.Parameters.Add("@Remark", SqlDbType.NVarChar, -1).Value = row.Remark.ReplaceLineEndings("\r\n");
                    cmd.Parameters.Add("@Row", SqlDbType.Int).Value = row.Row;
                    ids.Add(((int)(await cmd.ExecuteScalarAsync())!, row));
                }
                await tx.CommitAsync();
                saved.AddRange(ids);   // เติมหลัง commit เท่านั้น ถ้ารายการถัดไปผิดพลาดยังรู้ว่าอันไหนสำเร็จ
                WriteHistory($"{conn.Database} ({conn.DataSource})", ids);
            }
            return skipped;
        }

        // แก้เฉพาะเมื่อค่าใน table ยังเหมือนตอนที่อ่านมา ถ้ามีคนแก้ไปก่อนจะไม่ทับ
        public async Task UpdateStatusAsync(IEnumerable<StatusPlanRow> plan, List<StatusPlanRow> saved)
        {
            await using var conn = new SqlConnection(AppSettings.ConnectionString);
            await conn.OpenAsync();
            foreach (var row in plan.Where(x => x.Note == ""))
            {
                await using var cmd = new SqlCommand(@"
UPDATE dbo.tbCusWasteDetail SET StatusList = @New
WHERE CusWasteIDDetail = @Detail AND LTRIM(RTRIM(ISNULL(StatusList, ''))) = @Old;", conn);
                cmd.Parameters.Add("@Detail", SqlDbType.VarChar, 50).Value = row.DetailId;
                cmd.Parameters.Add("@New", SqlDbType.NVarChar, 32).Value = row.New;
                cmd.Parameters.Add("@Old", SqlDbType.NVarChar, 32).Value = row.Old;
                if (await cmd.ExecuteNonQueryAsync() == 0) continue;
                saved.Add(row);
                AppendHistory(StatusHistoryPath, "Time,Database,CusWasteIDDetail,OldStatusList,NewStatusList,RequestNumber",
                              new[] { $"{HistoryTime()},{conn.Database} ({conn.DataSource}),{row.DetailId},{row.Old},{row.New},{row.RequestNumber}" });
            }
        }

        // ใส่ EndDate ของรายการ และ LicenseStartDate/LicenseExpDate ของ Waste ทั้งตัวปัจจุบันและ Waste เดิม พร้อมกัน ถ้าพลาดอันหนึ่งยกเลิกทั้งหมด
        // ไม่แตะ ApproveDate ฟอร์ม กอ.1 จึงอาจล้างวันเริ่มเมื่อมีคนกดบันทึก
        // ตรวจซ้ำก่อนเขียน เผื่อมีคนแก้ไปก่อน หรือ StatusList ยังไม่ได้เป็นอนุญาต
        public async Task UpdateExpiryAsync(IEnumerable<ExpiryPlanRow> plan, List<ExpiryPlanRow> saved)
        {
            await using var conn = new SqlConnection(AppSettings.ConnectionString);
            await conn.OpenAsync();
            foreach (var row in plan.Where(x => x.Note == ""))
            {
                var oldIds = await FindOldWastesAsync(conn, row);   // ค้นนอก transaction เพราะใช้เวลาราว 1 วินาที

                await using var tx = (SqlTransaction)await conn.BeginTransactionAsync();
                await using var detail = new SqlCommand(@"
UPDATE dbo.tbCusWasteDetail SET EndDate = @End
WHERE CusWasteIDDetail = @Detail AND WasteID = @Waste AND ISNULL(EndDate, '') = '' AND StatusList = @Allowed AND Agree = N'ยินยอม';", conn, tx);
                detail.Parameters.Add("@Detail", SqlDbType.VarChar, 50).Value = row.DetailId;
                detail.Parameters.Add("@Waste", SqlDbType.VarChar, 50).Value = row.WasteId;
                detail.Parameters.Add("@End", SqlDbType.VarChar, 10).Value = row.EndDate;
                detail.Parameters.Add("@Allowed", SqlDbType.NVarChar, 32).Value = DenialPlan.Allowed;
                if (await detail.ExecuteNonQueryAsync() != 1) continue;

                if (await RenewWasteAsync(conn, tx, row.WasteId, row) is not { } main) continue;
                var others = new List<WasteDates>();
                foreach (var id in oldIds)
                    if (await RenewWasteAsync(conn, tx, id, row) is { Changed: true } other) others.Add(other);
                await tx.CommitAsync();

                saved.Add(row with { OldWastes = others.Count });
                var database = $"{conn.Database} ({conn.DataSource})";
                AppendHistory(ExpiryHistoryPath, "Time,Database,CusWasteIDDetail,NewEndDate,WasteDataID,OldLicenseExpDate,NewLicenseExpDate,RequestNumber",
                              new[] { $"{HistoryTime()},{database},{row.DetailId},{row.EndDate},{row.WasteId},{main.OldExp},{main.NewExp},{row.RequestNumber}" });
                // วันเดิมของ Waste ทุกตัวที่ถูกแก้ ทั้งตัวปัจจุบัน (Current) และ Waste เดิม (Old)
                AppendHistory(WasteHistoryPath, "Time,Database,Kind,WasteDataID,OldLicenseStartDate,NewLicenseStartDate,OldLicenseExpDate,NewLicenseExpDate,CusWasteIDDetail,RequestNumber",
                              others.Prepend(main).Where(x => x.Changed).Select(x =>
                                  $"{HistoryTime()},{database},{(x == main ? "Current" : "Old")},{x.WasteId},{x.OldStart},{x.NewStart},{x.OldExp},{x.NewExp},{row.DetailId},{row.RequestNumber}"));
            }
        }

        private record WasteDates(string WasteId, string OldStart, string NewStart, string OldExp, string NewExp)
        {
            public bool Changed => OldStart != NewStart || OldExp != NewExp;
        }

        // Waste เดิมของโรงงานเดียวกันที่ชื่อ EUCode วิธีกำจัด และผู้รับดำเนินการตรงกัน ปีไม่เกิน YearReport
        // เงื่อนไขเดียวกับ checkBoxYearReport ในฟอร์ม กอ.1 (ไม่ดูลูกค้า) แต่ข้ามถ้าไม่มีเลขทะเบียนโรงงาน เพราะจะไปโดนโรงงานอื่น
        private static async Task<List<string>> FindOldWastesAsync(SqlConnection conn, ExpiryPlanRow row)
        {
            await using var cmd = new SqlCommand(@"
DECLARE @Reg varchar(50);
SELECT @Reg = LTRIM(RTRIM(RegisterNo14)) FROM dbo.vw_WasteDataCRSearch WHERE WasteDataID = @Waste;
SELECT DISTINCT o.WasteDataID
FROM dbo.tbCusWasteDetail w JOIN dbo.vw_WasteDataCRSearch o
  ON o.WasteName = w.WasteName AND ISNULL(o.EUCode1, '') + ISNULL(o.EUCode2, '') + ISNULL(o.EUCode3, '') = w.EUCode
 AND o.TreatmentID = w.treatmentID AND o.TSDFID = w.TSDFID
WHERE w.CusWasteIDDetail = @Detail AND @Reg <> '' AND o.RegisterNo14 = @Reg AND o.WasteYears <= @Year AND o.WasteDataID <> @Waste
OPTION (RECOMPILE);", conn) { CommandTimeout = 120 };
            cmd.Parameters.Add("@Detail", SqlDbType.VarChar, 50).Value = row.DetailId;
            cmd.Parameters.Add("@Waste", SqlDbType.VarChar, 50).Value = row.WasteId;
            cmd.Parameters.Add("@Year", SqlDbType.VarChar, 4).Value = row.EndDate[..4];
            var ids = new List<string>();
            await using var r = await cmd.ExecuteReaderAsync();
            while (await r.ReadAsync()) ids.Add(r.GetString(0));
            return ids;
        }

        // ใส่วันเริ่มและวันหมดอายุเฉพาะ Waste ที่ว่างหรือหมดอายุก่อน ถ้าวันหมดอายุตรงกันอยู่แล้ว เติมเฉพาะวันเริ่มที่ว่าง
        // คืน null ถ้าใช้ Waste นี้ไม่ได้ (ไม่พบ ติด isNotlicense หรือวันหมดอายุเดิมผิดรูปแบบ)
        private static async Task<WasteDates?> RenewWasteAsync(SqlConnection conn, SqlTransaction tx, string wasteId, ExpiryPlanRow row)
        {
            string exp, start;
            await using (var read = new SqlCommand(@"
SELECT ISNULL(LicenseExpDate, ''), ISNULL(LicenseStartDate, '') FROM dbo.tbWasteDataCR WITH (UPDLOCK)
WHERE WasteDataID = @Waste AND ISNULL(isNotlicense, '') <> 'Y';", conn, tx))
            {
                read.Parameters.Add("@Waste", SqlDbType.VarChar, 50).Value = wasteId;
                await using var r = await read.ExecuteReaderAsync();
                if (!await r.ReadAsync()) return null;
                (exp, start) = (r.GetString(0).Trim(), r.GetString(1).Trim());
            }
            if (exp != "" && !DenialPlan.IsThaiDate(exp)) return null;

            var order = string.CompareOrdinal(exp, row.EndDate);
            if (order > 0 || (order == 0 && start != "")) return new(wasteId, start, start, exp, exp);

            await using var update = new SqlCommand("UPDATE dbo.tbWasteDataCR SET LicenseStartDate = @Start, LicenseExpDate = @End WHERE WasteDataID = @Waste;", conn, tx);
            update.Parameters.Add("@Waste", SqlDbType.VarChar, 50).Value = wasteId;
            update.Parameters.Add("@Start", SqlDbType.VarChar, 10).Value = row.StartDate;
            update.Parameters.Add("@End", SqlDbType.VarChar, 10).Value = row.EndDate;
            await update.ExecuteNonQueryAsync();
            return new(wasteId, start, row.StartDate, exp, row.EndDate);
        }

        // table ปลายทางไม่มีคอลัมน์บอกว่าใครเพิ่ม จึงเก็บ ID ที่โปรแกรมเพิ่มไว้ เผื่อต้องย้อนกลับ
        private static readonly string OutputDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "BWG", "BWG_WasteScraper", "output");
        public static readonly string HistoryPath = Path.Combine(OutputDir, "denial-history.csv");
        public static readonly string StatusHistoryPath = Path.Combine(OutputDir, "status-history.csv");
        public static readonly string ExpiryHistoryPath = Path.Combine(OutputDir, "expiry-history.csv");
        public static readonly string WasteHistoryPath = Path.Combine(OutputDir, "waste-history.csv");

        private static string HistoryTime() => DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture);

        private static void WriteHistory(string database, List<(int Id, DenialPlanRow Row)> rows) =>
            AppendHistory(HistoryPath, "Time,Database,ID,CusWasteIDDetail,ReasonsId,Row,RequestNumber",
                          rows.Select(x => $"{HistoryTime()},{database},{x.Id},{x.Row.DetailId},{x.Row.ReasonsId},{x.Row.Row},{x.Row.RequestNumber}"));

        private static void AppendHistory(string path, string header, IEnumerable<string> lines)
        {
            try
            {
                Directory.CreateDirectory(OutputDir);
                if (!File.Exists(path)) File.WriteAllText(path, header + "\n", new UTF8Encoding(true));
                File.AppendAllLines(path, lines);
            }
            catch { }   // เขียนประวัติไม่ได้ ไม่ทำให้การบันทึกที่สำเร็จแล้วกลายเป็นผิดพลาด
        }

        private static async Task<List<T>> ReadAsync<T>(SqlConnection conn, string sql, Func<SqlDataReader, T> map)
        {
            var list = new List<T>();
            await using var cmd = new SqlCommand(sql, conn) { CommandTimeout = 120 };
            await using var r = await cmd.ExecuteReaderAsync();
            while (await r.ReadAsync()) list.Add(map(r));
            return list;
        }

        private static string Str(SqlDataReader r, int i) => r.IsDBNull(i) ? "" : r.GetString(i);
        private static decimal? Dec(SqlDataReader r, int i) => r.IsDBNull(i) ? null : r.GetDecimal(i);
    }
}
