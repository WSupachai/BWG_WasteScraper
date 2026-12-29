# BWG Waste Scraper

โปรแกรม Desktop (WPF / .NET 9) สำหรับ **ดึงข้อมูลคำขอรับดำเนินการสิ่งปฏิกูลหรือวัสดุที่ไม่ใช้แล้ว (กอ.1)** จากเว็บไซต์กรมโรงงานอุตสาหกรรมแบบอัตโนมัติด้วย Playwright แล้วบันทึกลงฐานข้อมูล SQL Server ของ BWG พร้อมหน้าจอออกรายงาน Excel

- เวอร์ชันปัจจุบัน: **1.1.2** (AppID ระบบสิทธิ์ = `26`)
- ภาษา/เฟรมเวิร์ก: C# · WPF · .NET 9 (`net9.0-windows`)
- ผลลัพธ์การ build: ไฟล์ `.exe` ไฟล์เดียว (self-contained, win-x64)

---

## ภาพรวมการทำงาน

```
┌──────────────┐   sp_CheckUserAccess   ┌───────────────┐
│ MainWindow   │ ─────────────────────▶ │  SQL Server   │
│ (Login)      │                        │  (BWG DB)     │
└──────┬───────┘                        └───────▲───────┘
       │ เลือกระบบ                               │ บันทึก / ดึงรายงาน
       ├──────────── 🗂️ ระบบเก่า ─────────────┐   │
       │                                     ▼   │
       │                     ┌──────────────────────────┐   e-waste.diw.go.th
       │                     │ MainScraperWindow        │ ◀──────────────────
       │                     │  → tbWasteScraperHD/DT   │
       │                     │  → Reportwindown (รายงาน) │
       │                     └──────────────────────────┘
       └──────────── ✨ ระบบใหม่ ─────────────┐
                                             ▼
                             ┌──────────────────────────┐   waste-permit.diw.go.th
                             │ WastePermit              │ ◀──────────────────────
                             │  → Acceptance_HD/DT      │
                             │  → ReportWastePermit     │
                             └──────────────────────────┘
```

| ระบบ | เว็บปลายทาง | หน้าจอดึงข้อมูล | ตารางปลายทาง | หน้าจอรายงาน |
|---|---|---|---|---|
| 🗂️ ระบบเก่า | `https://e-waste.diw.go.th/waste/authen/login.html` | `MainScraperWindow` | `tbWasteScraperHD`, `tbWasteScraperDT` | `Reportwindown` |
| ✨ ระบบใหม่ | `https://waste-permit.diw.go.th/login` | `WastePermit` | `Acceptance_HD`, `Acceptance_DT` | `ReportWastePermit` |

รายละเอียดขั้นตอนการทำงานของแต่ละระบบดูที่ [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) และโครงสร้างฐานข้อมูลดูที่ [docs/DATABASE.md](docs/DATABASE.md)

---

## ความต้องการของระบบ

- Windows 10/11 (x64)
- .NET 9 SDK (เฉพาะเครื่องที่ใช้พัฒนา/build) — เครื่องผู้ใช้ไม่ต้องติดตั้ง เพราะ publish แบบ self-contained
- เข้าถึง SQL Server ของ BWG ได้ (ต้องมี `sp_CheckUserAccess`, `v_TSDFCompany_Formatted` และตารางตาม [docs/DATABASE.md](docs/DATABASE.md))
- อินเทอร์เน็ต — ครั้งแรกที่กดเริ่มดึงข้อมูล โปรแกรมจะดาวน์โหลด Chromium ของ Playwright ให้อัตโนมัติ
- บัญชีผู้ใช้ของเว็บกรมโรงงาน (กรอกในหน้าจอทุกครั้ง โปรแกรมไม่บันทึกรหัสผ่าน)

## แพ็กเกจที่ใช้

| แพ็กเกจ | เวอร์ชัน | ใช้ทำอะไร |
|---|---|---|
| Microsoft.Playwright | 1.60.0 | ควบคุม Chromium เพื่อล็อกอินและดึงข้อมูลจากเว็บ |
| Microsoft.Data.SqlClient | 7.0.1 | เชื่อมต่อ SQL Server |
| Microsoft.Extensions.Configuration(.Json) | 10.0.8 | อ่าน `config.json` |
| ClosedXML | 0.105.0 | สร้างไฟล์รายงาน `.xlsx` |
| EPPlus | 8.5.4 | อ้างอิงไว้ในโปรเจกต์ (โค้ดปัจจุบันใช้ ClosedXML เป็นหลัก) |

---

## การติดตั้งสำหรับนักพัฒนา

1. Clone โปรเจกต์ แล้วเปิด `BWG_WasteScraper.sln` ด้วย Visual Studio 2022 (17.12+) หรือใช้ `dotnet` CLI
2. สร้างไฟล์ `config.json` จากไฟล์ตัวอย่าง (ไฟล์นี้ถูก ignore ไม่ขึ้น Git)

   ```powershell
   Copy-Item config.example.json config.json
   ```

3. แก้ connection string ใน `config.json` และวันเริ่มติดตามผล `FollowUpFrom` (ปี ค.ศ. `yyyy-MM-dd` ปุ่ม "ติดตามผล" จะดูเฉพาะคำขอที่ดำเนินการเสร็จสิ้นแล้วและยื่นตั้งแต่วันนั้น ถ้าไม่ใส่ใช้ 2026-12-28)

   ```json
   {
     "ConnectionStrings": {
       "DefaultConnection": "Server=<IP>;Database=<DB>;User Id=<user>;Password=<password>;TrustServerCertificate=True;"
     }
   }
   ```

   > `config.json` ถูก copy ไปไว้ข้างไฟล์ `.exe` ทุกครั้งที่ build โปรแกรมอ่านจาก **โฟลเดอร์ปัจจุบัน (Current Directory)** — ให้เปิดโปรแกรมจากโฟลเดอร์ที่มี `config.json` อยู่ด้วย

4. Build และรัน

   ```powershell
   dotnet run --project BWG_WasteScraper.csproj
   ```

## การ Publish (ส่งให้ผู้ใช้)

ใช้ publish profile `Properties/PublishProfiles/FolderProfile.pubxml` (Release · win-x64 · self-contained · ReadyToRun · single file)

```powershell
dotnet publish BWG_WasteScraper.csproj -p:PublishProfile=FolderProfile
```

ไฟล์ผลลัพธ์อยู่ที่ `bin\Release\net9.0-windows\publish\WasteScraper\` — ส่งให้ผู้ใช้พร้อม `config.json` ที่ตั้งค่าแล้ว

### ขั้นตอนเมื่อออกเวอร์ชันใหม่

ระบบสิทธิ์ (`sp_CheckUserAccess`) ตรวจเวอร์ชันโปรแกรมด้วย ต้องแก้ให้ตรงกันทุกจุด:

1. `MainWindow.xaml.cs` → ตัวแปร `version` ใน `CheckUserAccessAsync`
2. `Title` ของหน้าต่างใน `MainWindow.xaml`, `MainScraperWindow.xaml`, `WastePermit.xaml`
3. อัปเดตเวอร์ชันที่อนุญาตของ AppID `26` ในฐานข้อมูล
4. แก้เวอร์ชันบนสุดของ README นี้

---

## วิธีใช้งาน

### 1. เข้าสู่ระบบ
1. เปิดโปรแกรม กรอก Username / Password ของระบบ BWG
2. เลือกระบบที่จะใช้ **🗂️ ระบบเก่า** หรือ **✨ ระบบใหม่**
3. กด **🔓 ตรวจสอบสิทธิ์เข้าใช้งาน** — ถ้า stored procedure ตอบ `เข้าสู่ระบบสำเร็จ` จะเปิดหน้าจอของระบบที่เลือก ถ้าไม่ผ่านจะแสดงข้อความที่ฐานข้อมูลส่งกลับมา (เช่น รหัสผิด หรือเวอร์ชันไม่ตรง)

### 2. ระบบเก่า (e-waste)
1. กรอก Web Username / Web Password ของเว็บ e-waste
2. เลือก **บริษัทเป้าหมาย** (รายการมาจาก view `v_TSDFCompany_Formatted`)
3. (ไม่บังคับ) เลือกช่วง **วันที่ยื่น** — บอทจะข้ามคำขอที่อยู่นอกช่วง
4. กด **🚀 เริ่มกวาดข้อมูลคำขอ** — จะเปิดหน้าต่าง Chromium ขึ้นมา **ห้ามปิดหรือคลิกในหน้าต่างนั้นระหว่างทำงาน**
5. เมื่อเสร็จ ข้อมูลจะถูกบันทึกลงฐานข้อมูล และส่งออก Excel `WasteReport_<รหัสบริษัท>_<เวลา>.xlsx` ไปที่ Desktop อัตโนมัติ
6. กด **📊 รายงาน** เพื่อค้นหา/กรองข้อมูลย้อนหลังและส่งออก Excel

### 3. ระบบใหม่ (waste-permit)
1. กรอก Web Username / Web Password ของเว็บ waste-permit
2. (ไม่บังคับ) เลือกช่วงวันที่ยื่นคำขอ — วันเริ่มต้องไม่มากกว่าวันสิ้นสุด และต้องห่างจากเดือนปัจจุบันไม่เกิน 36 เดือน
3. กด **🚀 เริ่มกวาดข้อมูลคำขอ** — บอทจะวนทุกโรงงานใน dropdown ของเว็บ และทุกแท็บ (รอตอบรับ / อยู่ระหว่างพิจารณา / ดำเนินการเสร็จสิ้น) แล้วบันทึกทีละคำขอ
4. ถ้าโรงงานใดผิดพลาด บอทจะข้ามไปโรงงานถัดไปและสรุปรายการที่ล้มเหลวท้าย log
5. กด **📊 รายงาน** → เลือกตัวกรอง → **🔍 ค้นหา** → **📊 ส่งออกรายงานเป็น Excel** ไฟล์ `BWG_WastePermitReport_<เวลา>.xlsx` จะอยู่ที่ Desktop

> 💡 ระบบใหม่บันทึกแบบ upsert (มีแล้วอัปเดต ไม่มีก็เพิ่ม) จึงรันซ้ำช่วงวันที่เดิมได้โดยไม่เกิดข้อมูลซ้ำ

---

## โครงสร้างไฟล์

| ไฟล์ | หน้าที่ |
|---|---|
| `App.xaml(.cs)` | จุดเริ่มโปรแกรม เปิด `MainWindow` |
| `AppSettings.cs` | อ่าน `config.json` และให้ `ConnectionString` |
| `UpdateChecker.cs` | ตรวจชุดอัปเดตก่อน login แล้วเปิด AppUpdater (ปกติอยู่ที่ `C:\Program Files\BWG\AppUpdater\` ระบุที่อื่นได้ด้วย `AppUpdaterPath` ใน `config.json`) |
| `MainWindow.xaml(.cs)` | หน้า Login + เลือกระบบเก่า/ใหม่ |
| `MainScraperWindow.xaml(.cs)` | บอทระบบเก่า (e-waste) + export Excel อัตโนมัติ |
| `Reportwindown.xaml.cs` / `ReportWindown.xaml` | หน้ารายงานระบบเก่า |
| `WastePermit.xaml(.cs)` | บอทระบบใหม่ (waste-permit) |
| `DetailScraper.cs` | ดึงข้อมูลหน้ารายละเอียดคำขอของระบบใหม่ (`AcceptanceDetail`, `WasteItem`) |
| `AcceptanceRow.cs` | record ข้อมูลแถวในตารางรายการของระบบใหม่ |
| `AcceptanceDb.cs` | บันทึก `Acceptance_HD`/`Acceptance_DT` ใน transaction เดียว + แปลงวันที่ไทย |
| `ReportWastePermit.xaml(.cs)` | หน้ารายงานระบบใหม่ |
| `config.example.json` | ตัวอย่างไฟล์ตั้งค่า |
| `appsettings.json` | ตั้งค่า license EPPlus (NonCommercial) |

## เอกสารเพิ่มเติม

- [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) — ขั้นตอนการทำงานของบอทแต่ละระบบ และข้อควรรู้
- [docs/DATABASE.md](docs/DATABASE.md) — ตาราง, view, stored procedure ที่โปรแกรมใช้
- [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) — ปัญหาที่พบบ่อยและวิธีแก้
