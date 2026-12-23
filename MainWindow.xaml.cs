using System.Windows;
using Microsoft.Data.SqlClient; // มั่นใจได้ว่าใช้ไดรเวอร์ตัวล่าสุดของ .NET

namespace BWG_WasteScraper
{
    public partial class MainWindow : Window
    {
        string? connString = AppSettings.ConnectionString;

        public MainWindow()
        {
            InitializeComponent();
            LoadRememberedUser();
        }

        // 🔐 โหลดชื่อผู้ใช้ที่จดจำไว้ (ไม่จำรหัสผ่านแอป เพราะเป็นบัญชีรายบุคคล)
        private void LoadRememberedUser()
        {
            var saved = CredentialStore.Load();
            if (string.IsNullOrEmpty(saved.AppUsername)) return;

            TxtUsername.Text = saved.AppUsername;
            ChkRemember.IsChecked = true;
            Loaded += (_, _) => TxtPassword.Focus();   // ให้เคอร์เซอร์รอที่ช่องรหัสผ่านเลย
        }

        // 🎯 ฟังก์ชันดักจังหวะการกดปุ่ม "🔓 ตรวจสอบสิทธิ์เข้าใช้งาน"
        private void BtnLoginSubmit_Click(object sender, RoutedEventArgs e)
        {
            //DevMode();
            Login();
        }

        private async Task<string> CheckUserAccessAsync(string userName, string password)
        {
            string result = "";
            string appId = "";

            // จำลองลอจิก Select Case จากโค้ดเดิมของพี่
            appId = "26";
 
            string version = "1.1.2"; 

            // ใช้ระบบจัดการ Context ด้วยการเปิดท่อเชื่อม SQL Connection 
            using (SqlConnection conn = new SqlConnection(connString))
            {
                try
                {
                    // เปิดท่อแบบอซิงโครนัสเพื่อไม่ให้หน้าจอ UI นิ่งค้าง
                    await conn.OpenAsync();

                    // 🎯 3. สั่งรันชุดคำสั่ง Stored Procedure (sp_CheckUserAccess) ตรงรุ่นของแท้
                    using (SqlCommand cmd = new SqlCommand("sp_CheckUserAccess", conn))
                    {
                        cmd.CommandType = System.Data.CommandType.StoredProcedure;

                        // ส่งพารามิเตอร์ 5 ตัวตรงสเปคเดิมของระบบพี่เป๊ะๆ
                        cmd.Parameters.AddWithValue("@UserName", userName);
                        cmd.Parameters.AddWithValue("@Password", password);
                        cmd.Parameters.AddWithValue("@VersionApp", version);
                        cmd.Parameters.AddWithValue("@AppID", appId);
                        cmd.Parameters.AddWithValue("@IPAddress", "");

                        // แอบเปิดอ่านข้อมูลส่งกลับแบบ Async จาก SQL Server
                        using (SqlDataReader reader = await cmd.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                result = reader["Status"]?.ToString() ?? "No response from server";
                            }
                            else
                            {
                                result = "No response from server";
                            }
                        }

                        // ตรวจสอบค่า String ผลลัพธ์ตามกฎขององค์กรพี่
                        switch (result)
                        {
                            case "เข้าสู่ระบบสำเร็จ":
                                result = "True";
                                //MessageBox.Show("เข้าสู่ระบบสำเร็จ", "ตรวจสอบ", MessageBoxButton.OK, MessageBoxImage.Information);
                                break;
                            default:
                                // แสดง Pop-up เตือนคำสั่ง warning ตามที่ Stored Procedure ส่งกลับมาตรงๆ (เช่น รหัสผิด หรือเวอร์ชันไม่อัปเดต)
                                MessageBox.Show(result, "ตรวจสอบ", MessageBoxButton.OK, MessageBoxImage.Warning);
                                result = "False";
                                break;
                        }
                    }
                }
                catch (Exception ex)
                {
                    // ระบบดักจับการ Error เชื่อมต่อพัง พ่นรายละเอียดขึ้นเตือนทันที
                    MessageBox.Show($"Database Error: {ex.Message}", "ตรวจสอบ", MessageBoxButton.OK, MessageBoxImage.Error);
                    result = "False";
                }
            }

            return result;
        }

        private void DevMode()
        {
            Window nextWindow;

            if (RbOldSystem.IsChecked == true)
            {
                nextWindow = new MainScraperWindow("DEV MODE");
            }
            else
            {
                nextWindow = new WastePermit("DEV MODE");
            }

            nextWindow.Show();
            this.Close();
        }

        private async void Login() 
        {
            string user = TxtUsername.Text.Trim();
            string pass = TxtPassword.Password.Trim(); // ดึงความลับอย่างปลอดภัยจาก PasswordBox

            // ดักฟิลด์ว่างพื้นฐาน
            if (string.IsNullOrWhiteSpace(user) || string.IsNullOrWhiteSpace(pass))
            {
                MessageBox.Show("กรุณากรอก Username และ Password ให้ครบถ้วนก่อนเข้าสู่ระบบ", "ระบบความปลอดภัย", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // ล็อกปุ่มกดชั่วคราว ป้องกันการรัวปุ่มซ้ำขณะคิวรีฐานข้อมูลหมุนอยู่
            BtnLoginSubmit.IsEnabled = false;

            // มีชุดอัปเดตค้าง → ปิดโปรแกรมให้ AppUpdater ติดตั้ง แล้วเปิดกลับมาเอง
            if (await UpdateChecker.TryStartAsync(connString, user, pass))
            {
                Application.Current.Shutdown();
                return;
            }

            // รันการเช็กสิทธิ์ผ่านระบบมัลติเธรด (Async/Await) หน้าจอ Login จะได้ไม่กระตุกค้าง
            string loginResult = await CheckUserAccessAsync(user, pass);

            if (loginResult == "True")
            {
                // จดจำ / ลืม ชื่อผู้ใช้ ตามที่ติ๊กไว้ (บันทึกเฉพาะตอน login สำเร็จ)
                bool remember = ChkRemember.IsChecked == true;
                CredentialStore.Update(s => s.AppUsername = remember ? user : null);

                Window nextWindow;

                if (RbOldSystem.IsChecked == true)
                {
                    nextWindow = new MainScraperWindow(user);
                }
                else
                {
                    nextWindow = new WastePermit(user);
                }

                nextWindow.Show();
                this.Close();
            }
            else
            {
                // ถ้าผลลัพธ์เป็นอย่างอื่น (หรือ False) คืนชีพปุ่มให้Userลองกรอกใหม่
                BtnLoginSubmit.IsEnabled = true;
            }
        }

    }
}