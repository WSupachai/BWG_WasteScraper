using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;

namespace BWG_WasteScraper
{
    // ไฟล์ Excel ของรายการที่โปรแกรมไม่ได้ส่งไป กอ.1 ให้คนตรวจและแก้เอง
    internal static class CheckReport
    {
        private static readonly (string Title, double Width)[] Columns =
        {
            ("เลขที่คำขอ", 14), ("รายการที่", 9), ("โรงงาน", 38), ("รหัสของเสีย", 12), ("ชื่อของเสีย (เว็บ)", 34), ("ปริมาณ (ตัน)", 12),
            ("ผู้รับดำเนินการ", 18), ("ผลบนเว็บ", 12), ("เรื่องที่ต้องตรวจ", 70), ("CusWasteIDDetail", 24),
        };

        public static void Save(string path, string database, IReadOnlyList<CheckRow> rows)
        {
            using var book = new XLWorkbook();
            var sheet = book.Worksheets.Add("ต้องตรวจเอง");
            sheet.Cell(1, 1).Value = $"รายการที่ต้องตรวจเอง {rows.Count:N0} รายการ จาก {database}";
            sheet.Cell(1, 1).Style.Font.Bold = true;

            for (var c = 0; c < Columns.Length; c++)
            {
                sheet.Cell(2, c + 1).Value = Columns[c].Title;
                sheet.Column(c + 1).Width = Columns[c].Width;
            }
            var header = sheet.Range(2, 1, 2, Columns.Length);
            header.Style.Font.Bold = true;
            header.Style.Font.FontColor = XLColor.White;
            header.Style.Fill.BackgroundColor = XLColor.FromHtml("#007ACC");

            for (var i = 0; i < rows.Count; i++)
            {
                var (x, r) = (rows[i], i + 3);
                // เลขยาวต้องเป็นข้อความ ไม่อย่างนั้น Excel จะปัดหลักท้าย
                sheet.Cell(r, 1).Value = x.Item.RequestNumber;
                if (x.Item.ItemNo is int no) sheet.Cell(r, 2).Value = no;
                sheet.Cell(r, 3).Value = x.Item.FactoryName;
                sheet.Cell(r, 4).Value = x.Item.WasteCode;
                sheet.Cell(r, 5).Value = x.Item.WasteName;
                if (x.Item.Quantity is decimal q) sheet.Cell(r, 6).Value = q;
                sheet.Cell(r, 7).Value = x.Item.OperatorRegNo;
                sheet.Cell(r, 8).Value = x.Item.Result;
                sheet.Cell(r, 9).Value = string.Join("\n", x.Notes);
                sheet.Cell(r, 10).Value = x.DetailId;
            }

            var all = sheet.Range(2, 1, rows.Count + 2, Columns.Length);
            all.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            all.Style.Alignment.WrapText = true;
            all.SetAutoFilter();
            sheet.SheetView.FreezeRows(2);
            book.SaveAs(path);
        }
    }
}
