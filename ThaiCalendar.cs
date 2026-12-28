using System;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Microsoft.Playwright;

namespace BWG_WasteScraper
{
    // เลือกวันที่ในปฏิทินของ waste-permit.diw.go.th (หัวปฏิทินเป็น พ.ศ. เช่น "ธันวาคม 2569")
    internal static class ThaiCalendar
    {
        private const int MaxMonths = 36;

        private static readonly string[] MonthNames =
            { "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
              "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม" };

        public static async Task PickAsync(IPage page, string inputTestId, DateTime target)
        {
            var input = page.GetByTestId(inputTestId);
            var header = page.GetByTestId($"{inputTestId}-header");

            await input.ClickAsync();
            try { await header.WaitForAsync(new() { Timeout = 5000 }); }
            catch (TimeoutException)
            {
                await input.Locator("xpath=following-sibling::div//*[name()='svg']").ClickAsync();
                await header.WaitForAsync(new() { Timeout = 5000 });
            }

            // อ่านเดือน/ปีจากหัวปฏิทินจริง ไม่เดาว่าเปิดมาที่เดือนปัจจุบัน
            var text = (await header.InnerTextAsync()).Trim();
            var diff = MonthIndex(target) - ParseHeader(text);
            if (Math.Abs(diff) > MaxMonths)
                throw new Exception($"วันที่ {ThaiDate(target)} ห่างจากปฏิทินที่เปิดอยู่ ({text}) เกิน {MaxMonths} เดือน");

            // ใช้ testid ของปุ่ม "เดือน" โดยตรง เพราะปฏิทินมีปุ่ม "ปีก่อนหน้า/ปีถัดไป" ที่ข้อความคล้ายกัน
            var nav = page.GetByTestId($"{inputTestId}-{(diff > 0 ? "next" : "prev")}-month");
            for (var m = 0; m < Math.Abs(diff); m++)
            {
                await nav.ClickAsync();
                await Assertions.Expect(header).Not.ToHaveTextAsync(text);
                text = (await header.InnerTextAsync()).Trim();
            }

            // ต้องเป็นวัน เดือน ปี ที่ต้องการเท่านั้นจึงคลิก ถ้าไม่ตรงให้หยุด ไม่ค้นหาผิดช่วง
            var day = page.GetByTestId($"{inputTestId}-day-{target.Day}");
            await Assertions.Expect(day).ToHaveAttributeAsync("aria-label", ThaiDate(target));
            await day.ClickAsync();
            await Assertions.Expect(input).ToHaveValueAsync(new Regex(".+"));
        }

        public static string ThaiDate(DateTime d) => $"{d.Day} {MonthNames[d.Month - 1]} {d.Year + 543}";

        private static int MonthIndex(DateTime d) => d.Year * 12 + d.Month - 1;

        private static int ParseHeader(string text)
        {
            var m = Regex.Match(text, @"^(\S+)\s+(\d{4})$");
            var month = m.Success ? Array.IndexOf(MonthNames, m.Groups[1].Value) : -1;
            if (month < 0) throw new Exception($"อ่านเดือน/ปีบนปฏิทินไม่ได้: \"{text}\"");
            return (int.Parse(m.Groups[2].Value) - 543) * 12 + month;
        }
    }
}
