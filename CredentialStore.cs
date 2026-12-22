using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace BWG_WasteScraper
{
    // ข้อมูลที่ "จดจำ" ไว้ของผู้ใช้ Windows คนปัจจุบัน
    public class SavedLogin
    {
        public string? AppUsername { get; set; }   // ชื่อผู้ใช้แอป (ไม่เก็บรหัสผ่านแอป)
        public string? WebUsername { get; set; }   // บัญชีเว็บกรมโรงงาน (DIW)
        public string? WebPassword { get; set; }
    }

    // เก็บข้อมูล login แบบเข้ารหัสด้วย Windows DPAPI (scope = CurrentUser)
    // ไฟล์ถอดรหัสได้เฉพาะบัญชี Windows เดิมบนเครื่องเดิมเท่านั้น
    public static class CredentialStore
    {
        private static readonly string FilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "BWG", "BWG_WasteScraper", "user.dat");

        // entropy เฉพาะแอปนี้ กันโปรแกรมอื่นของ user คนเดียวกันถอดไฟล์นี้ได้
        private static readonly byte[] Entropy = Encoding.UTF8.GetBytes("BWG_WasteScraper.SavedLogin.v1");

        public static SavedLogin Load()
        {
            try
            {
                if (!File.Exists(FilePath)) return new SavedLogin();
                var plain = ProtectedData.Unprotect(File.ReadAllBytes(FilePath), Entropy, DataProtectionScope.CurrentUser);
                return JsonSerializer.Deserialize<SavedLogin>(plain) ?? new SavedLogin();
            }
            catch
            {
                // ไฟล์เสีย / ก๊อปมาจากเครื่องอื่น / admin รีเซ็ตรหัส Windows → เริ่มใหม่ ไม่ให้แอปพัง
                return new SavedLogin();
            }
        }

        public static void Save(SavedLogin data)
        {
            try
            {
                if (string.IsNullOrEmpty(data.AppUsername) && string.IsNullOrEmpty(data.WebUsername))
                {
                    Clear();   // ไม่มีอะไรให้จำแล้ว ลบไฟล์ทิ้ง
                    return;
                }
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
                var plain = JsonSerializer.SerializeToUtf8Bytes(data);
                File.WriteAllBytes(FilePath, ProtectedData.Protect(plain, Entropy, DataProtectionScope.CurrentUser));
            }
            catch
            {
                // บันทึกไม่ได้ก็ไม่เป็นไร ครั้งหน้าแค่ต้องกรอกใหม่
            }
        }

        // แก้เฉพาะบางฟิลด์ โดยไม่ทำให้ข้อมูลส่วนอื่นที่จำไว้หาย
        public static void Update(Action<SavedLogin> change)
        {
            var data = Load();
            change(data);
            Save(data);
        }

        public static void Clear()
        {
            try { if (File.Exists(FilePath)) File.Delete(FilePath); } catch { }
        }
    }
}
