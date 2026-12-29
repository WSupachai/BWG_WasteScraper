# ฐานข้อมูล

โปรแกรมเชื่อมต่อ SQL Server ผ่าน `ConnectionStrings:DefaultConnection` ใน `config.json`

> โครงสร้างด้านล่างสรุปจาก **คอลัมน์ที่โค้ดอ้างถึง** ชนิดข้อมูลเป็นค่าที่ประเมินจากการใช้งาน ให้ยึดตามฐานข้อมูลจริงเป็นหลัก

## Object ที่ต้องมี

| Object | ชนิด | ใช้ที่ |
|---|---|---|
| `sp_CheckUserAccess` | Stored Procedure | Login (`MainWindow`) |
| `v_TSDFCompany_Formatted` | View | dropdown บริษัทในระบบเก่า (`Company`, `TSDFRegisNo14`) |
| `tbWasteScraperHD` | Table | ระบบเก่า — หัวคำขอ |
| `tbWasteScraperDT` | Table | ระบบเก่า — รายละเอียดคำขอ |
| `dbo.Acceptance_HD` | Table | ระบบใหม่ — หัวคำขอ |
| `dbo.Acceptance_DT` | Table | ระบบใหม่ — รายการของเสีย |

---

## `sp_CheckUserAccess`

| พารามิเตอร์ | ค่าที่ส่ง |
|---|---|
| `@UserName` | ชื่อผู้ใช้ที่กรอก |
| `@Password` | รหัสผ่านที่กรอก |
| `@VersionApp` | `1.1.2` |
| `@AppID` | `26` |
| `@IPAddress` | ค่าว่าง |

ผลลัพธ์: แถวแรกต้องมีคอลัมน์ `Status` — ค่า `เข้าสู่ระบบสำเร็จ` = ผ่าน, ค่าอื่นจะถูกแสดงให้ผู้ใช้เห็นตรง ๆ

---

## ระบบเก่า

### `tbWasteScraperHD`
คีย์ทางธุรกิจ: `RequestNumber` + `CompanyCode`

| คอลัมน์ | ความหมาย |
|---|---|
| `StartPage` | ลำดับแถวในหน้าที่พบ |
| `RequestNumber` | เลขที่คำขอ |
| `RequestType` | ประเภทคำขอ (NVARCHAR) |
| `SubmissionDate` | วันที่ยื่น (DATETIME, ถ้าแปลงไม่ได้ใช้ `GETDATE()`) |
| `Status` | สถานะคำขอ |
| `IsCheck` | `'N'` = พบครั้งแรก, `'Y'` = เคยพบแล้ว (อัปเดตทุกครั้งที่เจอซ้ำ) |
| `InsertDate` | เวลาบันทึก |
| `CompanyCode` | เลขทะเบียน 14 หลักของบริษัทผู้รับดำเนินการที่เลือก |

### `tbWasteScraperDT`
คีย์ทางธุรกิจ: `RequestNumber` + `SequenceNumber` + `OperatorCode` (insert เฉพาะเมื่อยังไม่มี ไม่อัปเดต)

| กลุ่ม | คอลัมน์ |
|---|---|
| คำขอ | `RequestNumber`, `SequenceNumber`, `OperatorCode`, `OperatorName`, `Type`, `QuantityMetricTons`, `ManagementCode`, `AcknowledgementDeadline`, `Status`, `Year` |
| โรงงานผู้ก่อกำเนิด | `FactoryRegistrationNumber`, `FactoryName`, `BusinessOperation`, `Address`, `LicenseeName`, `TaxID`, `Phone`, `Fax` |
| ของเสีย | `ItemNumber`, `WasteTypeCode`, `HazStatus`, `Properties`, `WasteName`, `WasteGenerationProcess`, `EvaluationReason` |

---

## ระบบใหม่

### `dbo.Acceptance_HD`
PK: `AcceptanceId` (INT = `data-id` ของแถวบนเว็บ)

| คอลัมน์ | ชนิด (ประเมิน) | ความหมาย |
|---|---|---|
| `AcceptanceId` | INT | รหัสคำขอจากเว็บ |
| `RequestNumber` | NVARCHAR | เลขที่คำขอ เช่น `102569-16` |
| `FactoryName`, `FactoryRegNo` | NVARCHAR | โรงงานผู้ก่อกำเนิด |
| `OperatorFactoryRegNo`, `OperatorFactoryName` | NVARCHAR | โรงงานผู้รับดำเนินการ (โรงงานที่เลือกใน dropdown) |
| `RequestType`, `Status` | NVARCHAR | ประเภท / สถานะคำขอ |
| `SubmittedAt` / `SubmittedAtText` | DATETIME / NVARCHAR | วันที่ยื่น (ค.ศ.) / ข้อความต้นฉบับ |
| `DeadlineAt` / `DeadlineAtText` | DATETIME / NVARCHAR | กำหนดตอบรับ / ข้อความต้นฉบับ |
| `DeadlineChip`, `DeadlineInfo` | NVARCHAR | ข้อความแสดงสถานะกำหนดตอบรับ |
| `RequestYear` | INT NULL | ปีที่ขออนุญาต (พ.ศ.) |
| `ItemCount` | INT NULL | จำนวนรายการของเสีย |
| `UpdatedAt` | DATETIME2 | ตั้งเป็น `SYSDATETIME()` ทุกครั้งที่อัปเดต |

### `dbo.Acceptance_DT`
PK: `AcceptanceItemId` (INT จาก `acceptance-item-card-{id}`), FK: `AcceptanceId` → `Acceptance_HD`

| คอลัมน์ | ชนิด (ประเมิน) | ความหมาย |
|---|---|---|
| `AcceptanceItemId` | INT | รหัสรายการจากเว็บ |
| `AcceptanceId` | INT | อ้างอิงหัวคำขอ |
| `ItemNo` | INT NULL | ลำดับรายการ |
| `ItemStatus` | NVARCHAR | สถานะรายการ |
| `WasteCode` / `WasteCodeText` | NVARCHAR | รหัสของเสีย / ข้อความเต็ม |
| `WasteName`, `WasteDescription`, `Hazard` | NVARCHAR | ชื่อ / รายละเอียด / ความเป็นอันตราย |
| `QuantityTon` | DECIMAL NULL | ปริมาณรับจัดการ (ตัน) |
| `ManagementCode` / `ManagementCodeText` | NVARCHAR | รหัสการจัดการ / ข้อความเต็ม |
| `ResponseResult` | NVARCHAR | `ตอบรับ` / `ไม่ตอบรับ` / `ยังไม่เลือก` |
| `ReviewResult` | NVARCHAR(50) NULL | ผลพิจารณาของกรมโรงงาน ตามข้อความบนเว็บ เช่น `เอกสารไม่ครบ` หรือ `ไม่ตอบรับ` ถ้าผู้รับดำเนินการไม่ตอบรับรายการนั้น (NULL = ยังไม่มีผล) |
| `ReviewReason` | NVARCHAR(1000) NULL | เหตุผลการพิจารณา |
| `ReviewedAt` | DATETIME2(0) NULL | วันที่พิจารณา (ค.ศ.) (ถ้าไม่ตอบรับทั้งคำขอ = วันที่ไม่ตอบรับ) |
| `LastCheckedAt` | DATETIME2(0) NULL | เวลาที่โปรแกรมอ่านรายการนี้จากเว็บล่าสุด |
| `M01` … `M12` | DECIMAL NULL | ปริมาณรายเดือน ม.ค.–ธ.ค. |
| `UpdatedAt` | DATETIME2 | เวลาอัปเดตล่าสุด |
