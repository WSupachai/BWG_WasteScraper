# สถาปัตยกรรมและขั้นตอนการทำงาน

เอกสารนี้อธิบายการทำงานภายในของ BWG Waste Scraper สำหรับนักพัฒนาที่ต้องดูแลหรือแก้ไขโค้ด

## 1. Login (`MainWindow.xaml.cs`)

1. ผู้ใช้กรอก Username / Password แล้วกดปุ่ม → `Login()`
2. `CheckUserAccessAsync()` เรียก stored procedure `sp_CheckUserAccess` ด้วยพารามิเตอร์
   `@UserName`, `@Password`, `@VersionApp = "1.1.2"`, `@AppID = "26"`, `@IPAddress = ""`
3. อ่านคอลัมน์ `Status` จากแถวแรก
   - `เข้าสู่ระบบสำเร็จ` → เปิด `MainScraperWindow(user)` (ระบบเก่า) หรือ `WastePermit(user)` (ระบบใหม่) ตาม radio button `RbOldSystem`
   - ข้อความอื่น → แสดงข้อความนั้นเป็น warning และเปิดปุ่มให้ลองใหม่
4. มีเมธอด `DevMode()` สำหรับข้าม login ตอนพัฒนา (เปิดใช้โดย uncomment ใน `BtnLoginSubmit_Click`) — **ห้าม publish โดยเปิด DevMode ไว้**

## 2. ระบบเก่า — `MainScraperWindow` (e-waste.diw.go.th)

ทำงานใน `Task.Run` เพื่อไม่ให้ UI ค้าง และอัปเดตหน้าจอผ่าน `Dispatcher.Invoke` (`UpdateLog`, `UpdateStatus`)

```
ติดตั้ง Chromium (Playwright install)
  → เปิดหน้า login, กรอก #username / #password
  → ลบ popup #HelpModal และ .modal-backdrop ด้วย JavaScript
  → กด #bttLogin แล้วรอปุ่ม "Log Out" (60 วิ)
  → หาแถวบริษัทที่มีเลขทะเบียน = บริษัทที่เลือก → กด "ดำเนินการ"
  → เมนู "1. ยืนยันความยินยอมรับดำเนินการ สิ่งปฏิกูลหรือวัสดุที่ไม่ใช้แล้ว"
  → ตั้งตาราง #waste_pro_table1 ให้แสดง 100 แถว/หน้า
  → วนทุกหน้า (ปุ่ม Next จนกว่า aria-disabled = true)
       วนทุกแถวหลัก (HD)
         - อ่าน เลขที่คำขอ / ประเภทคำขอ / วันที่ยื่น / สถานะ
         - กรองตามช่วงวันที่ (รูปแบบเว็บ dd/MM/yyyy ตัดเหลือ 10 ตัวแรก)
         - สร้าง SQL: ถ้ายังไม่มี → INSERT tbWasteScraperHD (IsCheck='N')
                      ถ้ามีแล้ว  → UPDATE IsCheck='Y', Status
         - คลิกเปิด modal รายการย่อย (table[id^='items_data_'])
             วนแต่ละผู้รับดำเนินการ/รายการ → กดปุ่ม #btt_rd{n} เปิด modal รายละเอียด
             อ่าน label/input ทั้งหมด (ปี, เลขทะเบียนโรงงาน, ชื่อ, ที่อยู่, รหัสของเสีย ฯลฯ)
             สร้าง SQL: IF NOT EXISTS → INSERT tbWasteScraperDT
  → จบทุกหน้า: รัน SQL ที่สะสมทั้งหมดใน "คำสั่งเดียว" (CommandTimeout 180 วิ)
  → ExportExcel(): ดึง HD ที่ IsCheck <> 'Y' ของบริษัทนั้น → .xlsx ที่ Desktop
```

ข้อควรรู้
- SQL ทั้งหมดถูก **สะสมใน `StringBuilder` แล้วยิงครั้งเดียวตอนจบ** — ถ้าโปรแกรมพังกลางทาง ข้อมูลรอบนั้นจะไม่ถูกบันทึกเลย
- `IsCheck = 'N'` หมายถึงคำขอที่พบครั้งแรกในรอบนี้, `'Y'` หมายถึงเคยพบแล้ว → Excel อัตโนมัติจึงมีเฉพาะ "คำขอใหม่"
- มี `RandomDelay` (1.5–3 วิ) ระหว่างคลิก เพื่อลดภาระเว็บปลายทาง

## 3. ระบบใหม่ — `WastePermit` (waste-permit.diw.go.th)

เว็บใหม่เป็น React + MUI และมี `data-testid` ครบ โค้ดจึงอ้างอิงด้วย `GetByTestId` เป็นหลัก

```
ติดตั้ง Chromium → เปิด /login
  → กรอก login-username-input / login-password-input → login-submit-btn
  → รอ select-factory-card → เปิด accordion แรก → กด btn-proceed- ของโรงงานแรก
  → กด btn-confirm
  → อ่านรายการโรงงานทั้งหมดใน dropdown หัวเว็บ (content-header-factory-select-input)
  → วนทุกโรงงาน (i = 1..N)
       - เลือกโรงงาน, รอ 10 วิ + NetworkIdle + เมนู sidebar-nav-ko2
       - เลขทะเบียนผู้รับดำเนินการ = เลข 14 หลักจากข้อความ option
       - ProcessFactoryAsync():
           เมนู ผู้รับดำเนินการ > sidebar-nav-acceptance-list → URL **/ko1/acceptance
           เลือกวันที่ใน date picker (PickDateAsync) → acceptance-search-btn
           อ่านจำนวนในแต่ละแท็บ: pending / pending-review / completed
           วนแต่ละแท็บที่มีรายการ (ScrapeTabAsync)
             วนแต่ละแถวใน acceptance-list-table (data-id)
               - ReadRowAsync() → AcceptanceRow
               - คลิกปุ่มในคอลัมน์ actions → หน้า detail
               - DetailScraper.ScrapeAsync() → AcceptanceDetail + WasteItem[]
               - AcceptanceDb.SaveAsync() → upsert HD + DT (transaction เดียว)
               - GoBack → RestoreListAsync() (เลือกวันที่/แท็บ/หน้าเดิมกลับมา)
             ไปหน้าถัดไปด้วย pagination-page-{n}
       - ถ้าผิดพลาด: log + screenshot output/error-factory-XX.png แล้วไปโรงงานถัดไป
  → สรุปจำนวนโรงงานที่สำเร็จ/ล้มเหลว
```

### `DetailScraper`
อ่านหน้า `acceptance-detail-page`:
- ส่วนหัว: เลขที่คำขอ (จาก `h5`), โรงงานผู้ก่อกำเนิด, ประเภทคำขอ, วันที่ยื่น, สถานะ, กำหนดตอบรับ, ปีที่ขออนุญาต, จำนวนรายการ
- แต่ละการ์ด `acceptance-item-card-{itemId}`: รหัสของเสีย, ชื่อ, ปริมาณ (ตัน), รายละเอียด, ความเป็นอันตราย, รหัสการจัดการ, ปริมาณรายเดือน ม.ค.–ธ.ค. (`acceptance-monthly-cell-{itemId}-{m}`) และผลการตอบรับ (อ่านสถานะ radio เท่านั้น **ไม่คลิก**)

### `AcceptanceDb`
- `SaveAsync()` ใช้ `UPDATE ... IF @@ROWCOUNT = 0 INSERT` ทั้ง HD (key = `AcceptanceId` = `data-id` ของเว็บ) และ DT (key = `AcceptanceItemId`) ภายใน transaction เดียว — ผิดพลาดจะ rollback ทั้งคำขอ
- ใช้ parameterized query ทั้งหมด
- `ParseThaiDate()` แปลง `"3 ต.ค. 2569 15:16 น."` → `2026-10-03 15:16` (ลบ 543)
- `WasteCode` = ข้อความก่อนช่องว่างแรก, `ManagementCode` = ข้อความก่อน `-` แรก
- `EnsureSchemaAsync()` อ่านไฟล์ `schema.sql` ข้าง `.exe` — **ปัจจุบันไม่มีไฟล์นี้ใน repo และไม่มีจุดเรียกใช้** ต้องสร้างตารางเองล่วงหน้า

## 4. หน้ารายงาน

| | `Reportwindown` (ระบบเก่า) | `ReportWastePermit` (ระบบใหม่) |
|---|---|---|
| ตาราง | `tbWasteScraperHD` LEFT JOIN `tbWasteScraperDT` (RequestNumber + CompanyCode = OperatorCode) | `Acceptance_HD` LEFT JOIN `Acceptance_DT` (AcceptanceId) |
| ตัวกรอง | บริษัท, เลขที่คำขอ (บางส่วน), ประเภทคำขอ, ช่วงวันที่ยื่น | บริษัท (`OperatorFactoryRegNo`), เลขที่คำขอ, สถานะ, ช่วงวันที่ยื่น |
| ไฟล์ส่งออก | `BWG_WastePermitReport_<yyyyMMdd_HHmmss>.xlsx` ที่ Desktop | เหมือนกัน |

- รายการบริษัทในหน้ารายงาน **ฮาร์ดโค้ดไว้ใน XAML** (BWG 3 ทะเบียน + BWC 1 ทะเบียน) — เพิ่มบริษัทใหม่ต้องแก้ XAML
- DatePicker ที่ได้ปี พ.ศ. (≥ 2500) จะถูกลบ 543 ก่อนสร้างเงื่อนไข SQL

## 5. ข้อควรระวัง / หนี้ทางเทคนิค

| เรื่อง | รายละเอียด | ข้อเสนอแนะ |
|---|---|---|
| SQL Injection | ระบบเก่าและหน้ารายงานทั้งสองต่อ string SQL เอง (escape แค่ `'`) | เปลี่ยนเป็น `SqlParameter` แบบใน `AcceptanceDb` |
| โฟลเดอร์ `output/` | ระบบใหม่เขียน screenshot/HTML ลง `output/` แต่ไม่ได้สร้างโฟลเดอร์ ถ้าไม่มีจะ error ซ้อนใน catch | เรียก `Directory.CreateDirectory("output")` ก่อนเริ่ม |
| `schema.sql` | ถูกอ้างใน `EnsureSchemaAsync` แต่ไม่มีไฟล์ | เพิ่มไฟล์ DDL ใน repo หรือเอาเมธอดออก |
| ผูกกับหน้าเว็บ | selector อ้าง id/data-testid ของเว็บกรมโรงงาน ถ้าเว็บเปลี่ยนบอทจะหยุด | ดู log + screenshot แล้วแก้ selector |
| เวอร์ชันหลายจุด | เลขเวอร์ชันอยู่ทั้งในโค้ดและ Title หลายหน้าต่าง | รวมเป็นค่าคงที่เดียว / อ่านจาก assembly |
| ชื่อไฟล์ | `Reportwindown.xaml.cs` กับ `ReportWindown.xaml` ตัวพิมพ์ไม่ตรงกัน | ทำงานได้บน Windows แต่ควรตั้งชื่อให้ตรง |
| EPPlus | อ้างอิงแต่โค้ดหลักใช้ ClosedXML | ถ้าไม่ใช้แล้วให้ถอด package ออก |
