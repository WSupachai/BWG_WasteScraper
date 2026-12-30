using ClosedXML.Excel;
using DocumentFormat.OpenXml.VariantTypes;
using Microsoft.Data.SqlClient;
using Microsoft.Playwright;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using static System.Runtime.InteropServices.JavaScript.JSType;

namespace BWG_WasteScraper
{
    public partial class WastePermit : Window
    {
        private List<string> exportData = new List<string>();
        private readonly string _targetUrl = "https://waste-permit.diw.go.th/login";
        string? _connString = AppSettings.ConnectionString;
        private readonly AcceptanceDb _db = new AcceptanceDb();
        private readonly LogView _log;

        // โฟลเดอร์เก็บไฟล์ debug (screenshot/html) — ต้องเขียนได้โดยไม่ต้องเป็น admin
        // ห้ามใช้ path relative เพราะเมื่อติดตั้งใน Program Files จะเขียนไม่ได้ (Access denied)
        private static readonly string OutputDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "BWG", "BWG_WasteScraper", "output");

        private static string OutPath(string fileName)
        {
            Directory.CreateDirectory(OutputDir);
            return Path.Combine(OutputDir, fileName);
        }

        // เขียนไฟล์ debug แบบไม่ทำให้งานหลักล้ม ถ้าเขียนไม่ได้แค่ข้ามไป
        private static async Task TryWriteDebugAsync(string fileName, Func<Task<string>> content)
        {
            try { await File.WriteAllTextAsync(OutPath(fileName), await content()); }
            catch { }
        }

        public WastePermit(string appUsername)
        {
            InitializeComponent();
            _log = new LogView(TxtLogs);
            TxtWelcome.Text = $"ผู้ใช้งานแอป: {appUsername}";
            LoadRememberedWebLogin();
        }

        // 🔐 โหลดบัญชีเว็บกรมโรงงานที่จดจำไว้ (เข้ารหัสด้วย DPAPI ใน %LOCALAPPDATA%)
        private void LoadRememberedWebLogin()
        {
            var saved = CredentialStore.Load();
            if (string.IsNullOrEmpty(saved.WebUsername)) return;

            TxtWebUsername.Text = saved.WebUsername;
            TxtWebPassword.Password = saved.WebPassword ?? "";
            ChkRememberWeb.IsChecked = true;
        }

        private void BtnForgetWeb_Click(object sender, RoutedEventArgs e)
        {
            CredentialStore.Update(s => { s.WebUsername = null; s.WebPassword = null; });
            TxtWebUsername.Clear();
            TxtWebPassword.Clear();
            ChkRememberWeb.IsChecked = false;
            MessageBox.Show("ล้างบัญชีเว็บที่จดจำไว้เรียบร้อยแล้ว", "จดจำบัญชี",
                MessageBoxButton.OK, MessageBoxImage.Information);
        }

        // รายละเอียด error ฉบับเต็มเก็บลงไฟล์ บนจอแสดงแค่บรรทัดแรกให้อ่านง่าย
        private static void WriteErrorDetail(string where, Exception ex)
        {
            try { File.AppendAllText(OutPath("error-log.txt"), $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {where}\n{ex}\n\n"); }
            catch { }
        }

        private void UpdateStatus(string statusText, string hexColor = "#00FF99")
        {
            Dispatcher.Invoke(() =>
            {
                TxtStatus.Text = statusText;
                TxtStatus.Foreground = (System.Windows.Media.Brush?)new System.Windows.Media.BrushConverter().ConvertFromString(hexColor)
                                       ?? System.Windows.Media.Brushes.Black;
            });
        }

        private async void BtnStart_Click(object sender, RoutedEventArgs e)
        {
            var dateFrom = DpFrom.SelectedDate;
            var dateTo = DpTo.SelectedDate;
            if (dateFrom.HasValue && dateTo.HasValue && dateFrom.Value > dateTo.Value)
            {
                MessageBox.Show("วันที่เริ่มต้นต้องไม่มากกว่าวันที่สิ้นสุด", "ตรวจสอบวันที่",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            await RunAsync(dateFrom, dateTo, followUp: false);
        }

        // ติดตามผล: หาคำขอที่ยังไม่มีผลสุดท้ายจากฐานข้อมูลเอง ไม่ใช้ช่วงวันที่บนหน้าจอ
        // ถ้าใส่เลขที่คำขอไว้ จะเก็บและส่งไป กอ.1 เฉพาะเลขนั้น
        private async void BtnFollowUp_Click(object sender, RoutedEventArgs e)
        {
            var (numbers, invalid) = ReviewTracking.ParseRequestNumbers(TxtRequestNumbers.Text);
            if (invalid.Count > 0)
            {
                MessageBox.Show($"เลขที่คำขอไม่ถูกต้อง: {string.Join(", ", invalid)}\nต้องเป็นรูปแบบเดือน+ปี พ.ศ. ตามด้วยเลข เช่น 112569-3156",
                    "ตรวจสอบเลขที่คำขอ", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            await RunAsync(null, null, followUp: true, numbers);
        }

        private async Task RunAsync(DateTime? searchFrom, DateTime? searchTo, bool followUp, IReadOnlyList<string>? onlyNumbers = null)
        {
            string webUser = TxtWebUsername.Text.Trim();
            string webPass = TxtWebPassword.Password.Trim();
            bool rememberWeb = ChkRememberWeb.IsChecked == true;   // อ่านค่าจาก UI ก่อนเข้า Task.Run

            BtnStart.IsEnabled = BtnFollowUp.IsEnabled = false;
            _log.Clear();
            exportData.Clear();
            UpdateStatus("⏳ กำลังเริ่มทำงาน...", "#A86400");

            var startedAt = Stopwatch.StartNew();
            int savedCount = 0, reviewedCount = 0, warnCount = 0;

            await Task.Run(async () =>
            {
                try
                {
                    // 🎯 สะสมชุดคำสั่ง SQL ทั้งหมด (ทั้งตาราง HD และ DT)
                    StringBuilder sqlBuilder = new StringBuilder();

                    // ---------- โหมดติดตามผล: หาคำขอที่ยังรอผล ----------
                    var settledIds = new HashSet<string>();             // ผลจบแล้ว ไม่ต้องเปิดดูอีก
                    var openIds = new HashSet<string>();                // ยังไม่มีผลสุดท้าย (ใช้นับในสรุป)
                    int resolvedCount = 0, declinedCount = 0;
                    int reasonsSent = 0, statusesSent = 0, expiriesSent = 0;
                    var checkFile = "";
                    var only = onlyNumbers is { Count: > 0 } ? onlyNumbers.ToHashSet() : null;   // null = ทุกคำขอ
                    var remaining = only?.ToHashSet() ?? new HashSet<string>();                  // เลขที่ระบุแต่ยังไม่พบบนเว็บ
                    var knownOperators = new List<string>();                                     // โรงงานของเลขที่ระบุ ถ้ารู้ครบทุกเลข
                    if (only != null)
                    {
                        // ผู้ใช้ระบุเลขเอง จึงเปิดดูใหม่แม้ผลจบแล้ว และไม่ขึ้นกับ FollowUpFrom
                        var tracked = (await _db.LoadTrackedAsync()).Where(t => only.Contains(t.RequestNumber.Trim())).ToList();
                        (searchFrom, searchTo) = ReviewTracking.SearchRange(only, tracked);
                        foreach (var t in tracked.Where(t => !t.Settled)) openIds.Add(t.AcceptanceId.ToString());
                        if (only.All(n => tracked.Any(t => t.RequestNumber.Trim() == n && t.OperatorName != "")))
                            knownOperators = tracked.Select(t => t.OperatorName).Distinct().ToList();
                        _log.Info($"ติดตามเฉพาะ {string.Join(", ", only)}");
                    }
                    else if (followUp)
                    {
                        // ค้นทุกโรงงานเสมอ เพราะคำขอที่เสร็จสิ้นแล้วอาจยังไม่เคยเก็บเข้าฐาน
                        searchFrom = ReviewTracking.StartDate(AppSettings.GetValue("FollowUpFrom"));
                        searchTo = DateTime.Today;
                        _log.Info($"ติดตามคำขอที่ยื่นตั้งแต่ {ThaiCalendar.ThaiDate(searchFrom.Value)}");
                        foreach (var t in await _db.LoadTrackedAsync())
                        {
                            if (t.Settled) settledIds.Add(t.AcceptanceId.ToString());
                            else if (t.SubmittedAt >= searchFrom) openIds.Add(t.AcceptanceId.ToString());
                        }
                        _log.Done($"มีคำขอเดิมที่รอผลพิจารณา {openIds.Count:N0} คำขอ");
                    }

                    _log.Info("กำลังเตรียมเบราว์เซอร์");
                    Microsoft.Playwright.Program.Main(new[] { "install" });
                    const int FactorySwitchDelayMs = 10000;
                    using var playwright = await Playwright.CreateAsync();
                    await using var browser = await playwright.Chromium.LaunchAsync(new BrowserTypeLaunchOptions { Headless = true });
                    var page = await browser.NewPageAsync();
                    // ---------- 1) Login ----------
                    _log.Info("กำลังเข้าสู่ระบบเว็บกรมโรงงาน");
                    await page.GotoAsync(_targetUrl);
                    await page.GetByTestId("login-form").WaitForAsync(new() { Timeout = 15000 });
                    await page.GetByTestId("login-username-input").FillAsync(webUser);
                    await page.GetByTestId("login-password-input").FillAsync(webPass);

                    await page.GetByTestId("login-submit-btn").ClickAsync();
                    var factoryCard = page.GetByTestId("select-factory-card");
                    await factoryCard.WaitForAsync(new() { Timeout = 15000 });
                    _log.Done("เข้าสู่ระบบสำเร็จ");

                    // จดจำ / ลืม บัญชีเว็บ — บันทึกหลัง login เว็บสำเร็จเท่านั้น รหัสผิดจะไม่ถูกจำ
                    CredentialStore.Update(s =>
                    {
                        s.WebUsername = rememberWeb ? webUser : null;
                        s.WebPassword = rememberWeb ? webPass : null;
                    });

                    // ---------- 2) เปิด dropdown (accordion) รายการแรก ----------
                    var summary = page.Locator("[data-testid^='accordion-summary-']").First;
                    await summary.WaitForAsync();

                    if (await summary.GetAttributeAsync("aria-expanded") != "true")
                    {
                        await summary.ClickAsync();
                    }
                    var firstRow = page.Locator("[data-testid^='factory-row-']").First;
                    await firstRow.WaitForAsync();

                    var regNo = (await firstRow.Locator("[data-testid^='factory-reg-no-']").InnerTextAsync()).Trim();

                    // ---------- 3) กด "ดำเนินการ" ที่รายการแรก ----------
                    await firstRow.Locator("[data-testid^='btn-proceed-']").ClickAsync();

                    await factoryCard.WaitForAsync(new() { State = WaitForSelectorState.Detached, Timeout = 15000 });

                    // ---------- 4) กด "ยืนยันดำเนินการ" ----------
                    var confirmBtn = page.GetByTestId("btn-confirm");
                    await confirmBtn.WaitForAsync(new() { Timeout = 15000 });
                    await confirmBtn.ClickAsync();

                    // ---------- ฟังก์ชันจัดการ dropdown โรงงานที่หัวเว็บ ----------
                    var factoryInput = page.GetByTestId("content-header-factory-select-input");
                    var factoryRoot = page.Locator(".MuiAutocomplete-inputRoot").Filter(new() { Has = factoryInput });
                    var factoryOptions = page.GetByRole(AriaRole.Option);

                    async Task OpenFactoryListAsync()
                    {
                        await factoryRoot.Locator("button[aria-label='Open']").ClickAsync();
                        await factoryOptions.First.WaitForAsync(new() { Timeout = 10000 });
                    }

                    async Task<(List<string> Texts, int SelectedIndex)> ReadFactoryOptionsAsync()
                    {
                        await OpenFactoryListAsync();
                        var texts = new List<string>();
                        var selected = -1;
                        var n = await factoryOptions.CountAsync();
                        for (var i = 0; i < n; i++)
                        {
                            var opt = factoryOptions.Nth(i);
                            texts.Add((await opt.InnerTextAsync()).Trim());
                            if (await opt.GetAttributeAsync("aria-selected") == "true") selected = i;
                        }
                        await page.Keyboard.PressAsync("Escape");
                        return (texts, selected);
                    }

                    async Task SelectFactoryAsync(int index)
                    {
                        await OpenFactoryListAsync();
                        await factoryOptions.Nth(index).ClickAsync();

                        // รอให้เว็บเปลี่ยนหน้า/โหลดข้อมูลของโรงงานใหม่ ก่อนทำขั้นตอนต่อไป
                        await page.WaitForTimeoutAsync(FactorySwitchDelayMs);
                        await page.WaitForLoadStateAsync(LoadState.NetworkIdle);

                        // เมนูข้างต้องแสดงก่อน แปลว่าหน้าหลักโหลดเสร็จแล้ว
                        await page.GetByTestId("sidebar-nav-ko2").WaitForAsync(new() { Timeout = 30000 });
                    }

                    // ---------- วนทุกโรงงานใน dropdown ----------
                    var (optionTexts, currentIdx) = await ReadFactoryOptionsAsync();
                    _log.Done($"พบโรงงาน {optionTexts.Count} แห่ง");
                    var failed = new List<string>();
                    // รู้โรงงานจากฐานแล้วเปิดเฉพาะโรงงานนั้น ถ้าหาชื่อในเว็บไม่ครบให้ค้นทุกโรงงาน
                    var targets = Enumerable.Range(0, optionTexts.Count).ToList();
                    if (knownOperators.Count > 0 && knownOperators.All(o => optionTexts.Any(x => IsOperator(x, o))))
                        targets = targets.Where(i => knownOperators.Any(o => IsOperator(optionTexts[i], o))).ToList();
                    static bool IsOperator(string optionText, string name) =>
                        LogView.OneLine(optionText).Contains(LogView.OneLine(name), StringComparison.Ordinal);

                    foreach (var i in targets)
                    {
                        if (only != null && remaining.Count == 0) break;   // พบครบทุกเลขแล้ว
                        var factoryLabel = $"โรงงาน {i + 1}/{optionTexts.Count}";
                        _log.Section(i + 1, optionTexts.Count, LogView.OneLine(optionTexts[i]));
                        UpdateStatus($"⏳ {factoryLabel} · กำลังค้นหาคำขอ", "#A86400");
                        try
                        {
                            await RandomDelay(3000, 6000);
                            await SelectFactoryAsync(i);

                            var name = (await factoryInput.InputValueAsync()).Trim();

                            // เลขทะเบียน: ลองดึงเลข 14 หลักจากข้อความตัวเลือก
                            // ถ้าไม่มี และเป็นโรงงานที่เลือกไว้ตั้งแต่ขั้นตอน 2 ใช้ regNo เดิม มิฉะนั้นปล่อยว่าง
                            var m = Regex.Match(optionTexts[i], @"\d{14}");
                            var reg = m.Success ? m.Value : (i == currentIdx ? regNo : "");

                            await ProcessFactoryAsync(name, reg, factoryLabel, searchFrom, searchTo);
                        }
                        catch (Exception ex)
                        {
                            _log.Error($"ดึงข้อมูลโรงงานนี้ไม่สำเร็จ: {LogView.FirstLine(ex.Message)}");
                            WriteErrorDetail(LogView.OneLine(optionTexts[i]), ex);
                            failed.Add(LogView.OneLine(optionTexts[i]));
                            try { await page.ScreenshotAsync(new() { Path = OutPath($"error-factory-{i + 1:00}.png") }); }
                            catch (Exception shotEx) { WriteErrorDetail("screenshot", shotEx); }
                            // ไปโรงงานถัดไปต่อ ไม่หยุดทั้งโปรแกรม
                        }

                        // ส่งทันทีที่จบแต่ละโรงงาน ปิดโปรแกรมกลางคันก็ไม่ต้องรอรอบหน้า
                        if (followUp)
                        {
                            var sent = await SendToLicenceAsync(final: false, only);
                            reasonsSent += sent.Reasons;
                            statusesSent += sent.Statuses;
                            expiriesSent += sent.Expiries;
                        }
                    }
                    if (followUp)
                    {
                        // ส่งอีกครั้งเผื่อโรงงานไหนส่งไม่สำเร็จ แล้วค่อยแจ้งรายการที่ต้องใส่เองทีเดียวตอนจบ
                        var sent = await SendToLicenceAsync(final: true, only);
                        reasonsSent += sent.Reasons;
                        statusesSent += sent.Statuses;
                        expiriesSent += sent.Expiries;
                        checkFile = sent.CheckFile;
                        if (!sent.Ok) warnCount++;
                        else if (reasonsSent + statusesSent + expiriesSent == 0) _log.Info("ไม่มีผลใหม่ที่ต้องส่งไป กอ.1");
                    }

                    foreach (var n in remaining)
                    {
                        warnCount++;
                        _log.Warn($"{n}: ไม่พบในแท็บดำเนินการเสร็จสิ้น อาจยังรอผล หรือเลขที่ไม่ถูกต้อง");
                    }

                    var report = new List<(string, string)>
                    {
                        ("บันทึกแล้ว", $"{savedCount:N0} คำขอ"),
                        ("มีผลพิจารณา", $"{reviewedCount:N0} คำขอ"),
                        ("โรงงานที่สำเร็จ", $"{targets.Count - failed.Count}/{targets.Count}"),
                        ("ใช้เวลา", startedAt.Elapsed.ToString(@"hh\:mm\:ss")),
                    };
                    if (followUp)
                    {
                        report.Insert(0, ("ได้ผลสุดท้ายเพิ่ม", $"{resolvedCount:N0} คำขอ"));
                        report.Insert(1, ("ยังต้องติดตามต่อ", $"{openIds.Count:N0} คำขอ"));
                        if (declinedCount > 0) report.Insert(2, ("ข้ามที่ไม่ตอบรับ", $"{declinedCount:N0} คำขอ"));
                        report.Insert(2, ("ใส่วันหมดอายุ", $"{expiriesSent:N0} รายการ"));
                        report.Insert(2, ("อัปเดต StatusList", $"{statusesSent:N0} รายการ"));
                        report.Insert(2, ("ส่งเหตุผลไป กอ.1", $"{reasonsSent:N0} แถว"));
                    }
                    if (warnCount > 0) report.Add(("คำเตือนที่ควรตรวจ", $"{warnCount:N0} จุด"));
                    if (checkFile != "") report.Add(("รายการที่ต้องตรวจเอง", checkFile));
                    foreach (var f in failed) report.Add(("ไม่สำเร็จ", f));
                    if (failed.Count > 0) report.Add(("รายละเอียดข้อผิดพลาด", OutPath("error-log.txt")));

                    var allOk = failed.Count == 0 && warnCount == 0;
                    _log.Summary(failed.Count > 0 ? "ทำงานจบแล้ว แต่บางโรงงานไม่สำเร็จ" : allOk ? "ดึงข้อมูลเสร็จเรียบร้อย" : "ดึงข้อมูลเสร็จแล้ว มีจุดที่ควรตรวจ",
                                 allOk, report);

                    async Task ProcessFactoryAsync(string operatorName, string operatorRegNo, string factoryLabel, DateTime? dateFrom, DateTime? dateTo)
                    {
                        // ---------- 5) เมนูข้าง: ผู้รับดำเนินการ > รายการขออนุญาตฯ ----------
                        var menuParent = page.GetByTestId("sidebar-nav-ko2");
                        var acceptanceLink = page.GetByTestId("sidebar-nav-acceptance-list");

                        await menuParent.WaitForAsync(new() { Timeout = 15000 });

                        // คลิกเมนูหลักเฉพาะตอนที่เมนูย่อยยังไม่แสดง (กันกดแล้วเมนูพับปิด)
                        if (!await acceptanceLink.IsVisibleAsync())
                        {
                            await menuParent.ClickAsync();
                            await acceptanceLink.WaitForAsync();
                        }

                        await acceptanceLink.ClickAsync();
                        await page.WaitForURLAsync("**/ko1/acceptance", new() { Timeout = 15000 });
                        // รอให้หน้ารายการขออนุญาตฯ โหลดครบก่อนเลือกวันที่
                        await page.GetByTestId("acceptance-list-page").WaitForAsync(new() { Timeout = 20000 });
                        await page.GetByTestId("acceptance-search-date-from").WaitForAsync(new() { Timeout = 20000 });
                        await page.WaitForLoadStateAsync(LoadState.NetworkIdle);
                        await RandomDelay(500, 1000);
                        await page.WaitForTimeoutAsync(1000);   // กันเว็บ render ซ้ำหลังโหลดเสร็จ

                        // ---------- 6) เลือกวันที่ ----------
                        async Task PickDateAsync(string inputTestId, string name, DateTime target)
                        {
                            try
                            {
                                await ThaiCalendar.PickAsync(page, inputTestId, target);
                            }
                            catch
                            {
                                await TryWriteDebugAsync($"datepicker-{name}.html", () => page.ContentAsync());
                                throw;
                            }
                            await RandomDelay(500, 1000);
                        }

                        await SelectSearchDatesAsync(dateFrom, dateTo);

                        // ---------- กดปุ่มค้นหา ----------
                        var searchBtn = page.GetByTestId("acceptance-search-btn");
                        await searchBtn.WaitForAsync(new() { Timeout = 10000 });
                        await Assertions.Expect(searchBtn).ToBeEnabledAsync();

                        await RandomDelay(500, 1000);   // รอปฏิทินปิดสนิท ไม่ให้บังปุ่ม
                        await searchBtn.ClickAsync();

                        // รอผลการค้นหา
                        await RandomDelay(1500, 2500);                          // ให้เว็บเริ่มส่งคำขอค้นหา
                        await page.WaitForLoadStateAsync(LoadState.NetworkIdle);
                        await page.GetByTestId("acceptance-tabs").WaitForAsync(new() { Timeout = 15000 });
                        await RandomDelay(500, 1000);                           // ให้ตารางวาดเสร็จ

                        async Task SelectSearchDatesAsync(DateTime? dateFrom, DateTime? dateTo)
                        {
                            if (dateFrom.HasValue)
                                await PickDateAsync("acceptance-search-date-from", "วันที่เริ่มต้น", dateFrom.Value.Date);
                            if (dateTo.HasValue)
                                await PickDateAsync("acceptance-search-date-to", "วันที่สิ้นสุด", dateTo.Value.Date);
                        }

                        // แท็บที่ต้องวน (เรียงตามลำดับ)
                        var tabs = new[]
                        {
                            ("acceptance-tab-pending",        "รอตอบรับ"),
                            ("acceptance-tab-pending-review", "อยู่ระหว่างพิจารณา"),
                            ("acceptance-tab-completed",      "ดำเนินการเสร็จสิ้น"),
                        };
                        // ติดตามผลดูเฉพาะที่เสร็จสิ้นแล้ว คำขอที่ยังรออยู่ยังไม่มีผลให้เก็บ
                        if (followUp) tabs = tabs[^1..];

                        async Task SelectTabAsync(string tabTestId)
                        {
                            var tab = page.GetByTestId(tabTestId);
                            await tab.WaitForAsync();
                            if (await tab.GetAttributeAsync("aria-selected") != "true")
                            {
                                await tab.ClickAsync();
                                await Assertions.Expect(tab).ToHaveAttributeAsync("aria-selected", "true");
                                await RandomDelay(800, 1500);   // รอตารางเปลี่ยนเป็นของแท็บใหม่
                            }
                        }

                        async Task<int> ReadTabCountAsync(string tabTestId)
                        {
                            var m = Regex.Match(await page.GetByTestId(tabTestId).InnerTextAsync(), @"\((\d+)\)");
                            return m.Success ? int.Parse(m.Groups[1].Value) : 0;
                        }

                        async Task<AcceptanceRow> ReadRowAsync(ILocator row)
                        {
                            var id = await row.GetAttributeAsync("data-id") ?? "";
                            async Task<string> CellAsync(string field) =>
                                (await row.Locator($"[data-field='{field}']").InnerTextAsync()).Trim();

                            var factoryCell = row.Locator("[data-field='generatorFactory']");
                            var dot = row.GetByTestId($"acceptance-deadline-dot-{id}");   // แท็บที่เสร็จแล้วอาจไม่มีจุดกำหนดตอบรับ

                            return new AcceptanceRow(
                                Id: id,
                                Sequence: await CellAsync("sequence"),
                                RequestNumber: await CellAsync("requestNumber"),
                                FactoryName: (await factoryCell.Locator("p").InnerTextAsync()).Trim(),
                                FactoryRegNo: (await factoryCell.Locator("span").InnerTextAsync()).Trim(),
                                SubmittedAt: await CellAsync("submittedAt"),
                                Status: await CellAsync("acceptanceStatus"),
                                RequestType: await CellAsync("requestType"),
                                Deadline: await dot.CountAsync() > 0 ? (await dot.GetAttributeAsync("aria-label") ?? "") : "");
                        }

                        async Task ScrapeTabAsync(string tabTestId, string tabName, int total)
                        {
                            var grid = page.GetByTestId("acceptance-list-table");
                            var rows = grid.Locator("div[role='row'][data-id]");
                            var done = 0;
                            var headingShown = false;
                            var pageNo = 1;
                            var results = new List<AcceptanceRow>();
                            var details = new Dictionary<string, AcceptanceDetail>();

                            // ย้อนกลับแล้วเว็บอาจเด้งไปหน้า 1 ซึ่งแสดงปุ่มเฉพาะหน้าใกล้ ๆ
                            // ถ้ายังไม่มีปุ่มหน้าที่ต้องการ ให้กดหน้าที่ใกล้ที่สุดไปเรื่อย ๆ จนถึง
                            async Task GoToPageAsync(int target)
                            {
                                const string prefix = "pagination-page-";
                                var buttons = page.Locator($"[data-testid^='{prefix}']");
                                while (true)
                                {
                                    var cur = int.Parse(await page
                                        .Locator($"[data-testid^='{prefix}'][aria-current='page']").InnerTextAsync());
                                    if (cur == target) return;

                                    var ids = await buttons.EvaluateAllAsync<string[]>("els => els.map(e => e.dataset.testid)");
                                    var nearest = ids.Select(x => int.TryParse(x[prefix.Length..], out var n) ? n : cur)
                                                     .Append(cur).MinBy(n => Math.Abs(n - target));
                                    if (Math.Abs(nearest - target) >= Math.Abs(cur - target))
                                        throw new InvalidOperationException($"ไปหน้า {target} ของตารางไม่ได้ (อยู่หน้า {cur})");

                                    var button = page.GetByTestId($"{prefix}{nearest}");
                                    await button.ClickAsync();
                                    await Assertions.Expect(button).ToHaveAttributeAsync("aria-current", "page", new() { Timeout = 15000 });
                                    await RandomDelay(800, 1500);
                                }
                            }

                            async Task RestoreListAsync()
                            {
                                await page.GetByTestId("acceptance-list-page").WaitForAsync(new() { Timeout = 20000 });

                                // ถ้าตัวกรองวันที่ถูกรีเซ็ตหลังย้อนกลับ ให้กรองและค้นหาใหม่
                                if (dateFrom.HasValue &&
                                    string.IsNullOrEmpty(await page.GetByTestId("acceptance-search-date-from").InputValueAsync()))
                                {
                                    await SelectSearchDatesAsync(dateFrom, dateTo);
                                    await page.GetByTestId("acceptance-search-btn").ClickAsync();
                                    await RandomDelay(1500, 2500);
                                    await page.WaitForLoadStateAsync(LoadState.NetworkIdle);
                                }

                                await SelectTabAsync(tabTestId);

                                if (done >= total) return;   // แท็บนี้ครบแล้ว ไม่ต้องกลับไปหน้าเดิม
                                await GoToPageAsync(pageNo);
                                await rows.First.WaitForAsync();
                            }

                            while (done < total)
                            {
                                await rows.First.WaitForAsync();
                                var firstIdOnPage = await rows.First.GetAttributeAsync("data-id") ?? "";
                                var rowCount = await rows.CountAsync();

                                for (var i = 0; i < rowCount && done < total; i++)
                                {
                                    var row = rows.Nth(i);
                                    var rowId = await row.GetAttributeAsync("data-id") ?? "";
                                    if (only != null)
                                    {
                                        if (remaining.Count == 0) return;   // พบครบแล้ว ไม่ต้องดูแถวหรือหน้าที่เหลือ
                                        if (!remaining.Remove((await row.Locator("[data-field='requestNumber']").InnerTextAsync()).Trim()))
                                        {
                                            done++;
                                            continue;
                                        }
                                    }
                                    // ไม่ตอบรับ = ไม่มีผลพิจารณาตามมา เก็บสถานะและวันที่จากตารางก็พอ ไม่ต้องเปิด
                                    if (followUp)
                                    {
                                        var statusCell = await row.Locator("[data-field='acceptanceStatus']").InnerTextAsync();
                                        if (ReviewTracking.IsDeclinedRow(statusCell))
                                        {
                                            await _db.SaveDeclinedAsync(rowId, statusCell);
                                            done++;
                                            declinedCount++;
                                            openIds.Remove(rowId);
                                            continue;
                                        }
                                    }
                                    if (settledIds.Contains(rowId))   // มีเฉพาะโหมดติดตามผล
                                    {
                                        done++;
                                        continue;
                                    }
                                    if (!headingShown)
                                    {
                                        _log.Tab(tabName, total);
                                        headingShown = true;
                                    }
                                    var data = await ReadRowAsync(row);
                                    results.Add(data);

                                    // คลิกปุ่มในคอลัมน์สุดท้าย (ไม่ผูกกับ testid เผื่อชื่อปุ่มต่างกันในแต่ละแท็บ)
                                    var listUrl = page.Url;
                                    await row.Locator("[data-field='actions'] button").First.ClickAsync();
                                    await page.WaitForURLAsync(u => u != listUrl, new() { Timeout = 15000 });
                                    await RandomDelay(1000, 2000);

                                    var detail = await DetailScraper.ScrapeAsync(page);
                                    details[data.Id] = detail;
                                    var reviewOnPage = await page.Locator("[data-testid^='processor-final-result-']").CountAsync();
                                    await _db.SaveAsync(data, detail, operatorRegNo, operatorName);
                                    done++;
                                    savedCount++;
                                    _log.Request(done, total, detail.RequestNumber, detail.Status, detail.Items.Select(x => x.ReviewResult).ToList());
                                    UpdateStatus($"⏳ {factoryLabel} · {tabName} {done}/{total}", "#A86400");

                                    var reviewed = detail.Items.Count(x => x.ReviewResult != "" && x.ReviewResult != ReviewTracking.Declined);   // นับเฉพาะผลจากกรมฯ
                                    if (reviewed > 0) reviewedCount++;
                                    if (ReviewTracking.IsSettled(detail))
                                    {
                                        resolvedCount++;
                                        openIds.Remove(rowId);
                                    }
                                    else openIds.Add(rowId);
                                    if (reviewOnPage != reviewed)
                                    {
                                        warnCount++;
                                        _log.Warn($"{detail.RequestNumber}: เว็บมีผลพิจารณา {reviewOnPage} จุด แต่อ่านได้ {reviewed} จุด กรุณาตรวจ");
                                    }
                                    foreach (var x in detail.Items.Where(x => x.ReviewReason.Length > AcceptanceDb.ReviewReasonMax))
                                    {
                                        warnCount++;
                                        _log.Warn($"{detail.RequestNumber} {x.ItemTitle}: เหตุผลยาวเกิน {AcceptanceDb.ReviewReasonMax:N0} ตัวอักษร ถูกตัดท้าย");
                                    }

                                    if (only != null && remaining.Count == 0) return;
                                    await page.GoBackAsync();
                                    await RestoreListAsync();
                                    await RandomDelay(1500, 3000);
                                }

                                // หน้าถัดไป (ถ้ายังไม่ครบ)
                                var next = page.GetByTestId($"pagination-page-{pageNo + 1}");
                                if (done >= total || await next.CountAsync() == 0) break;

                                await next.ClickAsync();
                                pageNo++;
                                await Assertions.Expect(rows.First).Not.ToHaveAttributeAsync("data-id", firstIdOnPage);
                            }
                        }

                        // อ่านจำนวนของทุกแท็บก่อน (ตัวเลขในชื่อแท็บมองเห็นพร้อมกัน)
                        var counts = new Dictionary<string, int>();
                        foreach (var (tabId, tabName) in tabs)
                        {
                            counts[tabId] = await ReadTabCountAsync(tabId);
                        }

                        if (counts.Values.Sum() == 0) _log.Info(followUp ? "ยังไม่มีคำขอที่ดำเนินการเสร็จสิ้น" : "ไม่พบคำขอในช่วงที่ค้นหา");

                        foreach (var (tabId, tabName) in tabs)
                        {
                            if (counts[tabId] == 0) continue;
                            await SelectTabAsync(tabId);
                            await ScrapeTabAsync(tabId, tabName, counts[tabId]);
                        }
                    }

                    if (failed.Count == 0) UpdateStatus("✅ ดึงและบันทึกข้อมูลเรียบร้อย", "#2E8B63");
                    else UpdateStatus($"⚠️ เสร็จแล้ว แต่ไม่สำเร็จ {failed.Count} โรงงาน", "#A86400");

                }
                catch (Exception ex)
                {
                    _log.Error($"หยุดทำงาน: {LogView.FirstLine(ex.Message)}");
                    WriteErrorDetail("หยุดทำงาน", ex);
                    _log.Info($"รายละเอียดข้อผิดพลาด: {OutPath("error-log.txt")}");
                    UpdateStatus("❌ โปรแกรมทำงานขัดข้อง", "#C62F3B");
                }
                finally
                {
                    Dispatcher.Invoke(() => BtnStart.IsEnabled = BtnFollowUp.IsEnabled = true);
                }

            });
        }

        // ส่งผลไป กอ.1: เพิ่มเหตุผลที่ยังไม่มี (CustWasteDetail_ReasonsForDenial) อัปเดต StatusList (tbCusWasteDetail)
        // และใส่วันหมดอายุของรายการที่อนุมัติ (tbCusWasteDetail.EndDate, tbWasteDataCR.LicenseStartDate/LicenseExpDate ทั้งตัวปัจจุบันและ Waste เดิม)
        // ผิดพลาดตรงนี้ไม่กระทบผลที่บันทึกไปแล้ว ครั้งถัดไปจะส่งส่วนที่เหลือให้เอง
        // only = ส่งเฉพาะเลขที่คำขอเหล่านี้ (null = ทุกคำขอที่มีผลในฐาน)
        // final = ครั้งสุดท้ายของรอบ จึงแจ้งรายการที่ส่งไม่ได้ (ไม่แจ้งซ้ำทุกโรงงาน)
        private async Task<(int Reasons, int Statuses, int Expiries, bool Ok, string CheckFile)> SendToLicenceAsync(bool final, IReadOnlySet<string>? only)
        {
            var reasons = new List<(int Id, DenialPlanRow Row)>();
            var statuses = new List<StatusPlanRow>();
            var expiries = new List<ExpiryPlanRow>();
            var checkFile = "";
            var ok = true;

            // แยกกัน เพื่อให้ส่วนหนึ่งผิดพลาดแล้วอีกส่วนยังทำต่อ
            async Task TryAsync(string what, Func<Task> work)
            {
                try { await work(); }
                catch (Exception ex)
                {
                    ok = false;
                    _log.Error($"{what}ไม่สำเร็จ: {LogView.FirstLine(ex.Message)}");
                    WriteErrorDetail(what, ex);
                }
            }

            await TryAsync("ส่งผลไป กอ.1 ", async () =>
            {
                var db = new DenialDb();
                var (database, reasonPlan, statusPlan, expiryPlan, checks) = await db.BuildPlanAsync();
                if (only != null)
                {
                    reasonPlan = reasonPlan.Where(x => only.Contains(x.RequestNumber.Trim())).ToList();
                    statusPlan = statusPlan.Where(x => only.Contains(x.RequestNumber.Trim())).ToList();
                    expiryPlan = expiryPlan.Where(x => only.Contains(x.RequestNumber.Trim())).ToList();
                    checks = checks.Where(x => only.Contains(x.Item.RequestNumber.Trim())).ToList();
                }

                await TryAsync("ส่งเหตุผลไป กอ.1 ", () => db.InsertAsync(reasonPlan, reasons));
                if (reasons.Count > 0) _log.Done($"ส่งเหตุผลไป กอ.1 แล้ว {reasons.Count:N0} แถว ({database})");
                foreach (var x in reasons.Take(20))
                    _log.Info($"{x.Row.RequestNumber} รายการที่ {x.Row.ItemNo} {LogView.OneLine(x.Row.WasteName)} → ID {x.Id}, ReasonsId {x.Row.ReasonsId}");
                if (reasons.Count > 20) _log.Info($"... และอีก {reasons.Count - 20:N0} แถว ดูได้ที่ {DenialDb.HistoryPath}");

                await TryAsync("อัปเดต StatusList ", () => db.UpdateStatusAsync(statusPlan, statuses));
                if (statuses.Count > 0) _log.Done($"อัปเดต StatusList แล้ว {statuses.Count:N0} รายการ ({database})");
                foreach (var x in statuses.Take(20))
                    _log.Info($"{x.RequestNumber} รายการที่ {x.ItemNo} {LogView.OneLine(x.WasteName)} → {(x.New == "" ? "(ว่าง)" : x.New)}");
                if (statuses.Count > 20) _log.Info($"... และอีก {statuses.Count - 20:N0} รายการ ดูได้ที่ {DenialDb.StatusHistoryPath}");

                // ต้องทำหลัง StatusList เพราะใส่วันให้เฉพาะรายการที่เป็นอนุญาตแล้ว
                await TryAsync("ใส่วันหมดอายุ ", () => db.UpdateExpiryAsync(expiryPlan, expiries));
                if (expiries.Count > 0) _log.Done($"ใส่วันหมดอายุแล้ว {expiries.Count:N0} รายการ และ Waste เดิม {expiries.Sum(x => x.OldWastes):N0} ตัว ({database})");
                foreach (var x in expiries.Take(20))
                    _log.Info($"{x.RequestNumber} รายการที่ {x.ItemNo} {LogView.OneLine(x.WasteName)} → {x.EndDate}{(x.OldWastes > 0 ? $" (Waste เดิม {x.OldWastes:N0} ตัว)" : "")}");
                if (expiries.Count > 20) _log.Info($"... และอีก {expiries.Count - 20:N0} รายการ ดูได้ที่ {DenialDb.ExpiryHistoryPath}");

                if (!final) return;

                // จับคู่ไม่ได้ ไม่แน่ใจ หรือค่าขัดกัน: ไม่เขียน แต่ต้องบอกให้คนไปตรวจเอง
                if (checks.Count > 0)
                {
                    ok = false;
                    _log.Warn($"มี {checks.Count:N0} รายการที่ไม่ได้ส่งไป กอ.1 ครบ กรุณาตรวจเอง");
                    foreach (var x in checks.Take(20)) _log.Warn($"{x.Item.RequestNumber} รายการที่ {x.Item.ItemNo}: {string.Join(" / ", x.Notes)}");
                    if (checks.Count > 20) _log.Warn($"... และอีก {checks.Count - 20:N0} รายการ ดูได้ในไฟล์ Excel");
                    await TryAsync("ส่งออกรายการที่ต้องตรวจเอง ", () =>
                    {
                        // ไฟล์ให้คนเปิดดู จึงไว้บน Desktop เหมือนรายงานอื่น
                        checkFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                                                 $"need-check-{DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture)}.xlsx");
                        try { CheckReport.Save(checkFile, database, checks); }
                        catch { checkFile = ""; throw; }
                        return Task.CompletedTask;
                    });
                }
            });
            return (reasons.Count, statuses.Count, expiries.Count, ok, checkFile);
        }

        public async Task RandomDelay(int minDelay, int maxDelay)
        {
            Random random = new Random();
            int delay = random.Next(minDelay, maxDelay);
            await Task.Delay(delay);
        }

        private void BtnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            ReportWastePermit report = new ReportWastePermit();
            report.WindowState = WindowState.Maximized;
            report.Show();
        }

    }
}

