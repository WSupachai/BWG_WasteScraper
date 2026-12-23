using System.Data;
using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Windows;
using Microsoft.Data.SqlClient;

namespace BWG_WasteScraper
{
    /// <summary>
    /// ถามว่ามีชุดอัปเดตค้างไหมก่อน login ถ้ามีจะเปิด AppUpdater ให้ติดตั้งแล้วเปิดโปรแกรมกลับมาเอง
    /// ตรวจไม่ได้ไม่ว่าเพราะอะไร ให้ login ต่อตามปกติ: version ยังถูกตรวจโดย sp_CheckUserAccess เหมือนเดิม
    /// </summary>
    public static class UpdateChecker
    {
        public const int AppId = 26;
        private const string Title = "อัปเดตโปรแกรม";

        private sealed record Pending(string Token, bool IsMandatory);

        /// <returns>true = เปิด AppUpdater แล้ว ผู้เรียกต้องปิดโปรแกรมทันที</returns>
        public static async Task<bool> TryStartAsync(string? connString, string userName, string password)
        {
            // รันจาก Visual Studio: ห้ามให้ AppUpdater เขียนทับโฟลเดอร์ที่ build
            if (Debugger.IsAttached) return false;

            var exe = Environment.ProcessPath;
            var appDir = Path.GetDirectoryName(exe);
            if (exe is null || appDir is null) return false;

            Pending? pending;
            try
            {
                pending = await CheckAsync(connString, userName, password, CurrentReleaseNo(appDir));
            }
            catch (Exception ex)
            {
                // รวมกรณีฐานข้อมูลยังไม่มี sp_AppUpdate_Check
                Debug.WriteLine("ตรวจอัปเดตไม่ได้: " + ex.Message);
                return false;
            }
            if (pending is null) return false;

            var updater = UpdaterPath();
            if (!File.Exists(updater))
            {
                MessageBox.Show("มีชุดอัปเดตใหม่ แต่เครื่องนี้ยังไม่ได้ติดตั้งตัวอัปเดต\nกรุณาแจ้งเจ้าหน้าที่ IT", Title,
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }

            if (pending.IsMandatory)
                MessageBox.Show("มีชุดอัปเดตที่ต้องติดตั้งก่อนใช้งาน\nโปรแกรมจะปิดและเปิดกลับมาให้เองเมื่ออัปเดตเสร็จ", Title,
                    MessageBoxButton.OK, MessageBoxImage.Information);
            else if (MessageBox.Show("มีชุดอัปเดตใหม่ ต้องการติดตั้งตอนนี้หรือไม่?", Title,
                    MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return false;

            try
            {
                var start = new ProcessStartInfo(updater) { UseShellExecute = false };
                foreach (var arg in new[]
                {
                    "--app-id", AppId.ToString(),
                    "--dir", appDir,
                    "--exe", Path.GetFileName(exe),
                    "--token", pending.Token,
                    "--pid", Environment.ProcessId.ToString(),
                }) start.ArgumentList.Add(arg);
                using var process = Process.Start(start);
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("เปิดตัวอัปเดตไม่ได้ กรุณาแจ้งเจ้าหน้าที่ IT\n" + ex.Message, Title,
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return false;
            }
        }

        private static async Task<Pending?> CheckAsync(string? connString, string userName, string password, int currentReleaseNo)
        {
            using var conn = new SqlConnection(connString);
            await conn.OpenAsync();
            using var cmd = new SqlCommand("dbo.sp_AppUpdate_Check", conn) { CommandType = CommandType.StoredProcedure };
            cmd.Parameters.AddWithValue("@UserName", userName);
            cmd.Parameters.AddWithValue("@Password", password);
            cmd.Parameters.AddWithValue("@AppID", AppId);
            cmd.Parameters.AddWithValue("@CurrentReleaseNo", currentReleaseNo);
            cmd.Parameters.AddWithValue("@MachineName", Environment.MachineName);

            using var reader = await cmd.ExecuteReaderAsync();
            if (!await reader.ReadAsync() || reader["Result"] as string != "UPDATE") return null;
            return new Pending((string)reader["UpdateToken"], (bool)reader["IsMandatory"]);
        }

        /// <summary>AppUpdater เขียน release.json ไว้ข้าง exe ไม่มีไฟล์หรืออ่านไม่ได้ = ยังไม่เคยอัปเดต</summary>
        private static int CurrentReleaseNo(string appDir)
        {
            try
            {
                using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(appDir, "release.json")));
                return json.RootElement.GetProperty("releaseNo").GetInt32();
            }
            catch
            {
                return 0;
            }
        }

        /// <summary>ปกติอยู่ใน Program Files ใช้ร่วมกันทุกโปรแกรม ระบุที่อื่นได้ด้วย AppUpdaterPath ใน config.json</summary>
        private static string UpdaterPath()
        {
            var custom = AppSettings.GetValue("AppUpdaterPath");
            return !string.IsNullOrWhiteSpace(custom)
                ? custom
                : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "BWG", "AppUpdater", "AppUpdater.exe");
        }
    }
}
