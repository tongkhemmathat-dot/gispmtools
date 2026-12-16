// PMtools GUI - a thin WinForms front end for the PMtools PowerShell engine.
//
// Built with the C# compiler that ships inside Windows (.NET Framework 4,
// csc.exe), so it is C# 5: no string interpolation, no ?. operator. The
// engine (Lib\, Checks\, Config\) is embedded as a zip resource, unpacked
// once under %LOCALAPPDATA%\PMtools and driven through powershell.exe. No
// check logic lives in this file.
//
// Compile with /codepage:65001 - this file contains Thai text.

using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace PMtools
{
    // ------------------------------------------------------------------
    // Text. Index 0 = Thai, 1 = English.
    // ------------------------------------------------------------------
    static class Tx
    {
        public static int Lang = 0;

        static readonly Dictionary<string, string[]> D = new Dictionary<string, string[]>
        {
            { "title",        new[] { "PMtools - ตรวจสอบเพื่อบำรุงรักษาเชิงป้องกัน", "PMtools - Preventive Maintenance" } },
            { "language",     new[] { "ภาษา", "Language" } },
            { "what", new[] { "1. เลือกชุดการตรวจ", "1. Choose what to check" } },
            { "preset.server", new[] { "ตรวจสุขภาพเครื่อง Server (ประจำเดือน)", "Server health check (routine)" } },
            { "preset.arcgis", new[] { "ArcGIS Server - ตรวจภาพรวมทั้งหมด", "ArcGIS Server - full overview" } },
            { "preset.dataconn", new[] { "ArcGIS Server - บริการแผนที่และฐานข้อมูล", "ArcGIS Server - map services and databases" } },
            { "preset.requests", new[] { "ArcGIS Server - สถิติการใช้งาน (เลือกความถี่/ช่วงเวลาได้)", "ArcGIS Server - usage statistics (choose interval/range)" } },
            { "preset.custom", new[] { "เลือกเอง (ติ๊กหัวข้อที่ต้องการทางขวา)", "Custom (tick the items on the right)" } },
            { "checks", new[] { "2. หัวข้อที่จะตรวจ", "2. Items to be checked" } },
            { "outFolder", new[] { "3. บันทึกรายงานไว้ที่:", "3. Save the report to:" } },
            { "statsFolder", new[] { "โฟลเดอร์ไฟล์สถิติการใช้งาน (.dat-u):", "Usage statistics folder (.dat-u files):" } },
            { "statsHint", new[] { "ปล่อยว่างไว้ โปรแกรมจะหาโฟลเดอร์ให้เอง", "Leave blank and the tool will find it for you" } },
            { "statsInterval", new[] { "รวมยอดทุก:", "Sum per:" } },
            { "statsFrom", new[] { "ตั้งแต่:", "From:" } },
            { "statsTo", new[] { "ถึงก่อน:", "Up to:" } },
            { "statsRangeHint", new[] { "ไม่ติ๊ก = ทั้งหมด", "Unticked = all" } },
            { "iv.30min", new[] { "30 นาที", "30 minutes" } },
            { "iv.Hour", new[] { "ชั่วโมง", "Hour" } },
            { "iv.Day", new[] { "วัน", "Day" } },
            { "iv.Week", new[] { "สัปดาห์ (จันทร์-อาทิตย์)", "Week (Mon-Sun)" } },
            { "iv.Month", new[] { "เดือน", "Month" } },
            { "statsBadRange", new[] { "เวลา \"ถึงก่อน\" ต้องอยู่หลังเวลา \"ตั้งแต่\"", "\"Up to\" must be later than \"From\"." } },
            { "sample", new[] { "เฝ้าดู CPU/หน่วยความจำก่อนตรวจ (นาที, 0 = ข้าม):", "Monitor CPU/memory first (minutes, 0 = skip):" } },
            { "browse",       new[] { "เลือก...", "Browse..." } },
            { "connection", new[] { "ArcGIS Server ที่ใช้ตรวจ", "ArcGIS Server in use" } },
            { "connUser", new[] { "·  ผู้ใช้: ", "·  user: " } },
            { "connNone", new[] { "✖ ยังไม่ได้ตั้งค่าการเชื่อมต่อ", "✖ Not connected yet" } },
            { "connSet", new[] { "ตั้งค่าการเชื่อมต่อ ArcGIS Server...", "Connect to ArcGIS Server..." } },
            { "run", new[] { "▶ เริ่มตรวจ", "▶ Start check" } },
            { "cancel",       new[] { "ยกเลิก", "Cancel" } },
            { "openReport", new[] { "ดูรายงาน", "View report" } },
            { "openFolder", new[] { "เปิดโฟลเดอร์ที่เก็บรายงาน", "Open report folder" } },
            { "openCsv", new[] { "เปิดข้อมูล CSV (Excel)", "Open CSV (Excel)" } },
            { "openConfig", new[] { "ตั้งค่าขั้นสูง", "Advanced settings" } },
            { "firstOut", new[] { "ใช้งานครั้งแรก: กรุณาเลือกโฟลเดอร์ที่จะเก็บรายงานทั้งหมด\n(แนะนำไดรฟ์ D: หรือไดรฟ์ข้อมูล ไม่ใช่ไดรฟ์ C:)\n\nเปลี่ยนภายหลังได้ที่ช่อง \"บันทึกรายงานไว้ที่\" ปุ่ม เลือก...", "First run: please choose the folder where all reports will be saved.\n(A data drive such as D: is better than C:.)\n\nYou can change it later with the Browse... button." } },
            { "pickOutFirst", new[] { "ยังไม่ได้เลือกโฟลเดอร์เก็บรายงาน - กดปุ่ม เลือก... ก่อนเริ่มตรวจ", "No report folder chosen yet - click Browse... before starting." } },
            { "savePdf", new[] { "บันทึกเป็น PDF (แบบราชการ)", "Save as PDF (official format)" } },
            { "saveDocx", new[] { "บันทึกเป็น Word (แก้ไขต่อได้)", "Save as Word (editable)" } },
            { "exporting", new[] { "กำลังสร้างไฟล์ กรุณารอสักครู่...", "Creating the file, please wait..." } },
            { "exported", new[] { "บันทึกแล้ว: ", "Saved: " } },
            { "exportFail", new[] { "สร้างไฟล์ไม่สำเร็จ (Word ต้องมี Microsoft Word ในเครื่อง) ดูรายละเอียดในช่องความคืบหน้า", "Could not create the file (Word needs Microsoft Word installed). See the Progress box." } },
            { "log", new[] { "ความคืบหน้า", "Progress" } },
            { "loading",      new[] { "กำลังโหลดรายการตรวจ...", "Loading the list of checks..." } },
            { "loadFailed",   new[] { "โหลดรายการตรวจไม่สำเร็จ: ", "Could not load the list of checks: " } },
            { "noneSelected", new[] { "ยังไม่ได้เลือกหัวข้อที่จะตรวจ", "Select at least one check." } },
            { "mixed", new[] { "ตรวจ Server และ ArcGIS พร้อมกันไม่ได้ กรุณาเลือกทีละกลุ่ม", "Server and ArcGIS checks can't run in the same round. Please pick one group." } },
            { "needConn", new[] { "หัวข้อ ArcGIS ต้องใช้ชื่อผู้ใช้และรหัสผ่านของ ArcGIS Server ตั้งค่าตอนนี้เลยไหม", "The ArcGIS checks need an ArcGIS Server username and password. Set it up now?" } },
            { "running",      new[] { "กำลังตรวจ...", "Running..." } },
            { "finished",     new[] { "เสร็จสิ้น", "Finished" } },
            { "cancelled",    new[] { "ยกเลิกแล้ว", "Cancelled" } },
            { "failedStart",  new[] { "เริ่มโปรแกรมตรวจไม่สำเร็จ: ", "Could not start the engine: " } },
            { "notAdmin", new[] { "⚠ ยังไม่ได้เปิดโปรแกรมแบบ \"Run as administrator\" บางหัวข้ออาจแสดงข้อมูลไม่ครบ - คลิกขวาที่ไฟล์ .exe แล้วเลือก Run as administrator", "⚠ Not started with \"Run as administrator\" - some items may be incomplete. Right-click the .exe and choose Run as administrator." } },
            { "resultOk", new[] { "ผล: ปกติดี ไม่พบสิ่งที่ต้องแก้ไข", "Result: all good, nothing to fix." } },
            { "resultWarn", new[] { "ผล: มีบางเรื่องที่ควรติดตาม - เปิดรายงานเพื่อดูรายละเอียด", "Result: some items need attention - open the report." } },
            { "resultCrit", new[] { "ผล: พบปัญหาร้ายแรง ควรแก้ไขโดยเร็ว - เปิดรายงาน", "Result: serious problems found, fix soon - open the report." } },
            { "resultFail", new[] { "ผล: ตรวจไม่สำเร็จ ดูข้อความในช่องความคืบหน้า", "Result: the check did not finish. See the Progress box." } },
            // connection dialog
            { "c.title", new[] { "ตั้งค่าการเชื่อมต่อ ArcGIS Server", "Connect to ArcGIS Server" } },
            { "c.url", new[] { "ที่อยู่ไซต์ ArcGIS Server:", "ArcGIS Server site address:" } },
            { "c.auth", new[] { "วิธีเข้าสู่ระบบ:", "How do you sign in?" } },
            { "c.authServer", new[] { "บัญชีของ ArcGIS Server โดยตรง", "A direct ArcGIS Server account" } },
            { "c.authPortal", new[] { "ผ่าน Portal for ArcGIS (กรณีเชื่อมกับ Portal)", "Through Portal for ArcGIS (if linked to a Portal)" } },
            { "c.portal", new[] { "ที่อยู่ Portal (เช่น https://gis.example.go.th/portal):", "Portal address (e.g. https://gis.example.org/portal):" } },
            { "c.user", new[] { "ชื่อผู้ใช้:", "Username:" } },
            { "c.pass", new[] { "รหัสผ่าน:", "Password:" } },
            { "c.test",       new[] { "ทดสอบ", "Test" } },
            { "c.save",       new[] { "บันทึก", "Save" } },
            { "c.remove", new[] { "ลบที่บันทึกไว้", "Remove saved" } },
            { "c.close",      new[] { "ปิด", "Close" } },
            { "c.needAll",    new[] { "กรอกที่อยู่ไซต์ ชื่อผู้ใช้ และรหัสผ่านให้ครบ", "Fill in the URL, username and password." } },
            { "c.needPortal", new[] { "กรอกที่อยู่ Portal", "Fill in the Portal URL." } },
            { "c.testing", new[] { "กำลังทดสอบการเชื่อมต่อ กรุณารอสักครู่...", "Testing the connection, please wait..." } },
            { "c.saved", new[] { "บันทึกแล้ว (เข้ารหัสไว้ ใช้ได้เฉพาะบัญชี Windows นี้)", "Saved (encrypted; works only for this Windows account)." } },
            { "c.removed",    new[] { "ลบแล้ว", "Removed." } },
            { "c.ok", new[] { "เชื่อมต่อสำเร็จ", "Connection works" } },
            { "preset.desc.server", new[] { "ตรวจดิสก์ CPU/RAM บริการ อัปเดต ไวรัส ฯลฯ ของเครื่องนี้", "Checks this machine: disks, CPU/RAM, services, updates, antivirus and more." } },
            { "preset.desc.arcgis", new[] { "ตรวจ ArcGIS Server ครบทุกด้าน ยกเว้นสถิติรายเดือน", "Checks ArcGIS Server end to end, except the monthly statistics." } },
            { "preset.desc.dataconn", new[] { "ดูว่าบริการแผนที่ทำงานอยู่ และต่อฐานข้อมูลได้", "Shows whether map services are running and can reach their databases." } },
            { "preset.desc.requests", new[] { "จำนวนครั้งที่แต่ละบริการถูกเรียกใช้ จากไฟล์สถิติ .dat-u บนเครื่อง ArcGIS Server เลือกความถี่และช่วงวันเวลาได้ด้านล่าง", "How often each service was called, from the .dat-u files on the ArcGIS Server machine. Choose the interval and time range below." } },
            { "preset.desc.custom", new[] { "ติ๊กหัวข้อเองได้ทางขวา (Server กับ ArcGIS ปนกันไม่ได้)", "Tick the items you want on the right (Server and ArcGIS cannot be mixed)." } },
            { "connEdit", new[] { "แก้ไขการเชื่อมต่อ...", "Change connection..." } },
            { "connOk", new[] { "✔ เชื่อมต่อไว้แล้ว: ", "✔ Connected: " } },
            { "c.intro", new[] { "กรอกที่อยู่ไซต์และบัญชีที่ใช้เข้า ArcGIS Server (บัญชีที่อ่านข้อมูลได้อย่างเดียวก็พอ) รหัสผ่านจะถูกเข้ารหัสเก็บไว้ในเครื่องนี้เท่านั้น", "Enter the site address and an account that can sign in to ArcGIS Server (a read-only account is enough). The password is stored encrypted on this machine only." } },
            { "c.urlHint", new[] { "ตัวอย่าง: https://gis.example.go.th:6443/arcgis  (ที่อยู่เดียวกับที่ใช้เปิดหน้า ArcGIS Server Manager)", "Example: https://gis.example.org:6443/arcgis  (the same address you use for ArcGIS Server Manager)" } },
            { "c.showPass", new[] { "แสดงรหัสผ่าน", "Show password" } },
            { "c.portalCheck", new[] { "ไซต์นี้เชื่อมกับ Portal for ArcGIS (ถ้าไม่แน่ใจ ไม่ต้องติ๊ก)", "This site is linked to Portal for ArcGIS (leave unticked if unsure)" } },
            { "c.testSave", new[] { "ทดสอบและบันทึก", "Test and save" } },
            { "c.testOnly", new[] { "ทดสอบอย่างเดียว", "Test only" } },
            { "c.fail", new[] { "ไม่สำเร็จ: ", "Failed: " } },
        };

        public static string T(string key)
        {
            string[] v;
            if (!D.TryGetValue(key, out v)) return "[" + key + "]";
            return v[Lang];
        }
    }

    // ------------------------------------------------------------------
    // Engine: unpack the embedded payload and run PowerShell against it.
    // ------------------------------------------------------------------
    class EngineInfo
    {
        public string EngineDir;
        public string ConfigDir;
        public string BaseDir;
    }

    static class Engine
    {
        public static EngineInfo Prepare()
        {
            string local = Environment.GetEnvironmentVariable("LOCALAPPDATA");
            if (string.IsNullOrEmpty(local)) local = Environment.GetEnvironmentVariable("APPDATA");
            if (string.IsNullOrEmpty(local)) local = Path.GetTempPath();
            string baseDir = Path.Combine(local, "PMtools");
            Directory.CreateDirectory(baseDir);

            Assembly asm = Assembly.GetExecutingAssembly();
            byte[] zip;
            using (Stream s = asm.GetManifestResourceStream("payload.zip"))
            using (MemoryStream ms = new MemoryStream())
            {
                s.CopyTo(ms);
                zip = ms.ToArray();
            }

            string hash;
            using (MD5 md5 = MD5.Create())
            {
                hash = BitConverter.ToString(md5.ComputeHash(zip)).Replace("-", "").Substring(0, 10).ToLowerInvariant();
            }

            string engineDir = Path.Combine(baseDir, "engine-" + hash);
            if (!File.Exists(Path.Combine(engineDir, "Start-PMCheck.ps1")))
            {
                string tmp = engineDir + ".tmp";
                if (Directory.Exists(tmp)) Directory.Delete(tmp, true);
                Directory.CreateDirectory(tmp);
                string zipPath = Path.Combine(baseDir, "_payload-" + hash + ".zip");
                File.WriteAllBytes(zipPath, zip);
                ZipFile.ExtractToDirectory(zipPath, tmp);
                File.Delete(zipPath);
                if (Directory.Exists(engineDir)) Directory.Delete(engineDir, true);
                Directory.Move(tmp, engineDir);

                // Older unpacked engines are no longer needed.
                foreach (string d in Directory.GetDirectories(baseDir, "engine-*"))
                {
                    if (!string.Equals(d, engineDir, StringComparison.OrdinalIgnoreCase))
                    {
                        try { Directory.Delete(d, true); } catch { }
                    }
                }
            }

            // Settings live outside the engine folder so edits survive. When the
            // bundled version changes the old settings.json is kept as a backup
            // and the new defaults are written (new check ids, new options).
            string cfg = Path.Combine(baseDir, "Config");
            Directory.CreateDirectory(cfg);
            string marker = Path.Combine(cfg, "engine.hash");
            string seen = File.Exists(marker) ? File.ReadAllText(marker).Trim() : "";
            if (seen != hash || !File.Exists(Path.Combine(cfg, "settings.json")))
            {
                string settings = Path.Combine(cfg, "settings.json");
                if (File.Exists(settings))
                {
                    File.Copy(settings, settings + ".bak-" + DateTime.Now.ToString("yyyyMMdd-HHmmss"), true);
                }
                foreach (string f in Directory.GetFiles(Path.Combine(engineDir, "Config"), "*.json"))
                {
                    File.Copy(f, Path.Combine(cfg, Path.GetFileName(f)), true);
                }
                File.WriteAllText(marker, hash);
            }

            EngineInfo e = new EngineInfo();
            e.EngineDir = engineDir;
            e.ConfigDir = cfg;
            e.BaseDir = baseDir;
            return e;
        }

        public static string PowerShellExe()
        {
            string sys = Environment.GetFolderPath(Environment.SpecialFolder.System);
            string p = Path.Combine(sys, @"WindowsPowerShell\v1.0\powershell.exe");
            return File.Exists(p) ? p : "powershell.exe";
        }

        public static string Quote(string s)
        {
            return "\"" + s.Replace("\"", "\\\"") + "\"";
        }

        // Runs Gui-Helper.ps1 and returns the parsed JSON object (or an object
        // carrying Success=false). Keeps the window alive while it waits.
        public static Dictionary<string, object> RunHelper(EngineInfo e, string action, string extraArgs, Dictionary<string, string> env)
        {
            string outFile = Path.Combine(Path.GetTempPath(), "pmgui-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".json");
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = PowerShellExe();
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File " + Quote(Path.Combine(e.EngineDir, "Gui-Helper.ps1"))
                + " -Action " + action + " -Out " + Quote(outFile) + " -ConfigDir " + Quote(e.ConfigDir) + " " + extraArgs;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardInput = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            if (env != null)
            {
                foreach (KeyValuePair<string, string> kv in env) psi.EnvironmentVariables[kv.Key] = kv.Value;
            }

            Dictionary<string, object> result = new Dictionary<string, object>();
            try
            {
                using (Process p = Process.Start(psi))
                {
                    p.StandardInput.Close();
                    p.OutputDataReceived += delegate { };
                    p.ErrorDataReceived += delegate { };
                    p.BeginOutputReadLine();
                    p.BeginErrorReadLine();
                    DateTime stop = DateTime.Now.AddSeconds(180);
                    while (!p.HasExited && DateTime.Now < stop)
                    {
                        Application.DoEvents();
                        System.Threading.Thread.Sleep(30);
                    }
                    if (!p.HasExited) { try { p.Kill(); } catch { } }
                }
                if (File.Exists(outFile))
                {
                    string json = File.ReadAllText(outFile, new UTF8Encoding(false));
                    JavaScriptSerializer ser = new JavaScriptSerializer();
                    ser.MaxJsonLength = int.MaxValue;
                    result = (Dictionary<string, object>)ser.DeserializeObject(json);
                }
                else
                {
                    result["Success"] = false;
                    result["Message"] = "The helper produced no result.";
                }
            }
            catch (Exception ex)
            {
                result["Success"] = false;
                result["Message"] = ex.Message;
            }
            finally
            {
                try { if (File.Exists(outFile)) File.Delete(outFile); } catch { }
            }
            return result;
        }
    }

    static class Prefs
    {
        static string PathFile(EngineInfo e) { return Path.Combine(e.BaseDir, "gui.ini"); }

        public static Dictionary<string, string> Load(EngineInfo e)
        {
            Dictionary<string, string> d = new Dictionary<string, string>();
            try
            {
                if (File.Exists(PathFile(e)))
                {
                    foreach (string line in File.ReadAllLines(PathFile(e), Encoding.UTF8))
                    {
                        int i = line.IndexOf('=');
                        if (i > 0) d[line.Substring(0, i)] = line.Substring(i + 1);
                    }
                }
            }
            catch { }
            return d;
        }

        public static void Save(EngineInfo e, Dictionary<string, string> d)
        {
            try
            {
                List<string> lines = new List<string>();
                foreach (KeyValuePair<string, string> kv in d) lines.Add(kv.Key + "=" + kv.Value);
                File.WriteAllLines(PathFile(e), lines.ToArray(), Encoding.UTF8);
            }
            catch { }
        }
    }

    class CheckItem
    {
        public string Id;
        public string TitleTh;
        public string TitleEn;
        public string Group;
        public bool DefaultEnabled;
        public override string ToString()
        {
            string title = Tx.Lang == 0 ? TitleTh : TitleEn;
            if (title.IndexOf(Id, StringComparison.OrdinalIgnoreCase) >= 0) return title;
            return title + "   (" + Id + ")";
        }
    }

    // ------------------------------------------------------------------
    // ArcGIS connection dialog
    // ------------------------------------------------------------------
    class ConnForm : Form
    {
        EngineInfo eng;
        TextBox url, portal, user, pass;
        CheckBox chkPortal, chkShow;
        Label status, lIntro, lUrl, lUrlHint, lUser, lPass, lPortal;
        Button bSaveTest, bTest, bRemove, bClose;

        public ConnForm(EngineInfo e, Dictionary<string, object> existing)
        {
            eng = e;
            Font = new Font("Segoe UI", 9f);
            ClientSize = new Size(600, 440);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;

            lIntro = new Label(); lIntro.Left = 16; lIntro.Top = 12; lIntro.Width = 568; lIntro.Height = 44; lIntro.ForeColor = Color.DimGray;

            lUrl = Lbl(16, 64); url = Box(16, 84, 568);
            lUrlHint = new Label(); lUrlHint.Left = 16; lUrlHint.Top = 110; lUrlHint.Width = 568; lUrlHint.Height = 18; lUrlHint.ForeColor = Color.Gray;
            lUser = Lbl(16, 138); user = Box(16, 158, 568);
            lPass = Lbl(16, 192); pass = Box(16, 212, 440); pass.UseSystemPasswordChar = true;
            chkShow = new CheckBox(); chkShow.Left = 468; chkShow.Top = 212; chkShow.Width = 120; chkShow.Height = 24;
            chkShow.CheckedChanged += delegate { pass.UseSystemPasswordChar = !chkShow.Checked; };

            chkPortal = new CheckBox(); chkPortal.Left = 16; chkPortal.Top = 248; chkPortal.Width = 568; chkPortal.Height = 24;
            lPortal = Lbl(16, 276); portal = Box(16, 296, 568);
            chkPortal.CheckedChanged += delegate { LayoutRows(); };

            bSaveTest = new Button(); bSaveTest.Width = 190; bSaveTest.Height = 36;
            bSaveTest.BackColor = Color.SeaGreen; bSaveTest.ForeColor = Color.White; bSaveTest.FlatStyle = FlatStyle.Flat;
            bSaveTest.FlatAppearance.BorderSize = 0; bSaveTest.Font = new Font("Segoe UI", 10f, FontStyle.Bold);
            bTest = new Button(); bTest.Width = 130; bTest.Height = 36;
            bRemove = new Button(); bRemove.Width = 120; bRemove.Height = 36;
            bClose = new Button(); bClose.Width = 80; bClose.Height = 36;
            status = new Label(); status.Left = 16; status.Width = 568; status.Height = 64;
            status.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);

            Controls.AddRange(new Control[] { lIntro, lUrl, url, lUrlHint, lUser, user, lPass, pass, chkShow, chkPortal, lPortal, portal, bSaveTest, bTest, bRemove, bClose, status });

            if (existing != null)
            {
                url.Text = Str(existing, "Url");
                user.Text = Str(existing, "Username");
                portal.Text = Str(existing, "PortalUrl");
                chkPortal.Checked = Str(existing, "AuthMode") == "Portal";
            }

            ApplyText();
            LayoutRows();

            bSaveTest.Click += delegate { Do(true); };
            bTest.Click += delegate { Do(false); };
            bRemove.Click += delegate { Remove(); };
            bClose.Click += delegate { Close(); };
            AcceptButton = bSaveTest;
        }

        static Label Lbl(int x, int y) { Label l = new Label(); l.Left = x; l.Top = y; l.Width = 568; l.Height = 20; return l; }
        static TextBox Box(int x, int y, int w) { TextBox t = new TextBox(); t.Left = x; t.Top = y; t.Width = w; return t; }

        static string Str(Dictionary<string, object> d, string k)
        {
            object o;
            if (d != null && d.TryGetValue(k, out o) && o != null) return o.ToString();
            return "";
        }

        void ApplyText()
        {
            Text = Tx.T("c.title");
            lIntro.Text = Tx.T("c.intro");
            lUrl.Text = Tx.T("c.url"); lUrlHint.Text = Tx.T("c.urlHint");
            lUser.Text = Tx.T("c.user"); lPass.Text = Tx.T("c.pass"); chkShow.Text = Tx.T("c.showPass");
            chkPortal.Text = Tx.T("c.portalCheck"); lPortal.Text = Tx.T("c.portal");
            bSaveTest.Text = Tx.T("c.testSave"); bTest.Text = Tx.T("c.testOnly");
            bRemove.Text = Tx.T("c.remove"); bClose.Text = Tx.T("c.close");
        }

        // The Portal address only matters for federated sites, so it is shown
        // (and the form grows) only when the box is ticked.
        void LayoutRows()
        {
            bool p = chkPortal.Checked;
            lPortal.Visible = portal.Visible = p;
            int y = p ? 336 : 284;
            bSaveTest.SetBounds(16, y, 190, 36);
            bTest.SetBounds(212, y, 130, 36);
            bRemove.SetBounds(348, y, 150, 36);
            bClose.SetBounds(504, y, 80, 36);
            status.Top = y + 48;
            ClientSize = new Size(600, y + 48 + 70);
        }

        void Do(bool saveToo)
        {
            bool portalMode = chkPortal.Checked;
            if (url.Text.Trim().Length == 0 || user.Text.Trim().Length == 0 || pass.Text.Length == 0)
            { Show(Color.Firebrick, "✖ " + Tx.T("c.needAll")); return; }
            if (portalMode && portal.Text.Trim().Length == 0)
            { Show(Color.Firebrick, "✖ " + Tx.T("c.needPortal")); return; }

            Show(Color.DimGray, Tx.T("c.testing"));
            Cursor = Cursors.WaitCursor;
            SetButtons(false);

            string args = "-Url " + Engine.Quote(url.Text.Trim()) + " -Username " + Engine.Quote(user.Text.Trim())
                + " -AuthMode " + (portalMode ? "Portal" : "Server")
                + (portalMode ? " -PortalUrl " + Engine.Quote(portal.Text.Trim()) : "");
            Dictionary<string, string> env = new Dictionary<string, string>();
            env["PM_GUI_PASS"] = pass.Text;

            Dictionary<string, object> r = Engine.RunHelper(eng, "Test", args, env);
            bool ok = r.ContainsKey("Success") && r["Success"] is bool && (bool)r["Success"];
            string extra = "";
            if (ok && Str(r, "Version").Length > 0) extra = " (ArcGIS Server " + Str(r, "Version") + ")";

            if (!ok)
            {
                Cursor = Cursors.Default; SetButtons(true);
                Show(Color.Firebrick, "✖ " + Tx.T("c.fail") + Str(r, "Message"));
                return;
            }
            if (!saveToo)
            {
                Cursor = Cursors.Default; SetButtons(true);
                Show(Color.SeaGreen, "✔ " + Tx.T("c.ok") + extra);
                return;
            }

            Dictionary<string, object> s = Engine.RunHelper(eng, "Save", args, env);
            Cursor = Cursors.Default; SetButtons(true);
            bool saved = s.ContainsKey("Success") && s["Success"] is bool && (bool)s["Success"];
            if (saved) Show(Color.SeaGreen, "✔ " + Tx.T("c.ok") + extra + "\n" + Tx.T("c.saved"));
            else Show(Color.Firebrick, "✖ " + Tx.T("c.fail") + Str(s, "Message"));
        }

        void Show(Color c, string text) { status.ForeColor = c; status.Text = text; }

        void Remove()
        {
            Cursor = Cursors.WaitCursor;
            Engine.RunHelper(eng, "Clear", "", null);
            Cursor = Cursors.Default;
            Show(Color.DimGray, Tx.T("c.removed"));
        }

        void SetButtons(bool on) { bSaveTest.Enabled = bTest.Enabled = bRemove.Enabled = bClose.Enabled = on; }
    }

    // ------------------------------------------------------------------
    // Main window
    // ------------------------------------------------------------------
    class MainForm : Form
    {
        EngineInfo eng;
        Dictionary<string, string> prefs;
        List<CheckItem> checks = new List<CheckItem>();
        Dictionary<string, object> connection;
        string version = "";
        bool isAdmin = false;
        bool suppress = false;

        ComboBox cbLang;
        Label lPresetDesc, lAdmin;
        Panel pBanner;
        const int BannerOff = 80;
        Label lTitle, lLang, lWhat, lChecks, lOut, lStats, lStatsHint, lSample, lConn, lConnVal, lLog, lState;
        RadioButton rbServer, rbArcgis, rbData, rbReq, rbCustom;
        CheckedListBox clb;
        TextBox tbOut, tbStats;
        // AGSREQ interval / time range (sent to the engine as PM_STATS_*)
        static readonly string[] Intervals = { "30min", "Hour", "Day", "Week", "Month" };
        Label lIv, lFrom, lTo, lRangeHint;
        ComboBox cbIv;
        DateTimePicker dtFrom, dtTo;
        NumericUpDown nudSample;
        Button bOutBrowse, bStatsBrowse, bConn, bRun, bCancel, bReport, bFolder, bCsv, bConfig, bPdf, bDocx;
        ProgressBar progress;
        TextBox log;

        // Test hooks (command line): --shot <png> --autorun <server|req> --stats <dir> --out <dir>
        //   --interval <30min|Hour|Day|Week|Month> --from "yyyy-MM-dd HH:mm" --to "yyyy-MM-dd HH:mm"
        public string ShotPath, AutoRun, AutoStats, AutoOut, PresetArg, LangArg, DialogArg, AutoInterval, AutoFrom, AutoTo;

        Process proc;
        bool cancelled;
        int total, done;
        string reportPath, runOut;
        DateTime runStarted;

        public MainForm(EngineInfo e)
        {
            eng = e;
            prefs = Prefs.Load(e);
            string lang;
            if (prefs.TryGetValue("lang", out lang) && lang == "en") Tx.Lang = 1; else Tx.Lang = 0;

            Font = new Font("Segoe UI", 9f);
            Width = 980; Height = 840; MinimumSize = new Size(900, 780);
            StartPosition = FormStartPosition.CenterScreen;
            BuildUi();
            ApplyText();
            Shown += delegate { LoadChecks(); };
            FormClosing += delegate { SavePrefs(); KillRunning(); };
        }

        void BuildUi()
        {
            lTitle = new Label(); lTitle.Left = 16; lTitle.Top = 12; lTitle.Width = 640; lTitle.Height = 26;
            lTitle.Font = new Font("Segoe UI", 13f, FontStyle.Bold);
            lLang = new Label(); lLang.Left = 760; lLang.Top = 16; lLang.Width = 60; lLang.TextAlign = ContentAlignment.MiddleRight;
            cbLang = new ComboBox(); cbLang.Left = 826; cbLang.Top = 13; cbLang.Width = 120; cbLang.DropDownStyle = ComboBoxStyle.DropDownList;
            cbLang.Items.Add("ไทย"); cbLang.Items.Add("English");
            cbLang.SelectedIndex = Tx.Lang;
            cbLang.SelectedIndexChanged += delegate { Tx.Lang = cbLang.SelectedIndex; ApplyText(); RefreshChecksList(); RefreshConnLabel(); };
            Controls.Add(lTitle); Controls.Add(lLang); Controls.Add(cbLang);

            lWhat = new Label(); lWhat.Left = 16; lWhat.Top = 50; lWhat.Width = 400; lWhat.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            rbServer = Radio(16, 74); rbArcgis = Radio(16, 100); rbData = Radio(16, 126); rbReq = Radio(16, 152); rbCustom = Radio(16, 178);
            rbServer.Checked = true;
            rbServer.CheckedChanged += OnPreset; rbArcgis.CheckedChanged += OnPreset; rbData.CheckedChanged += OnPreset;
            rbReq.CheckedChanged += OnPreset; rbCustom.CheckedChanged += OnPreset;

            lChecks = new Label(); lChecks.Left = 430; lChecks.Top = 50; lChecks.Width = 300; lChecks.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            clb = new CheckedListBox(); clb.Left = 430; clb.Top = 72; clb.Width = 516; clb.Height = 174; clb.CheckOnClick = true;
            clb.Font = new Font("Segoe UI", 9f);
            clb.ItemCheck += OnItemCheck;
            Controls.AddRange(new Control[] { lWhat, rbServer, rbArcgis, rbData, rbReq, rbCustom, lChecks, clb });

            lOut = new Label(); lOut.Left = 16; lOut.Top = 252; lOut.Width = 320;
            tbOut = new TextBox(); tbOut.Left = 16; tbOut.Top = 272; tbOut.Width = 840;
            bOutBrowse = new Button(); bOutBrowse.Left = 862; bOutBrowse.Top = 271; bOutBrowse.Width = 84;
            bOutBrowse.Click += delegate { string p = PickFolder(tbOut.Text); if (p != null) tbOut.Text = p; };

            lStats = new Label(); lStats.Left = 16; lStats.Top = 304; lStats.Width = 420;
            lStatsHint = new Label(); lStatsHint.Left = 440; lStatsHint.Top = 304; lStatsHint.Width = 506; lStatsHint.ForeColor = Color.DimGray;
            tbStats = new TextBox(); tbStats.Left = 16; tbStats.Top = 324; tbStats.Width = 840;
            bStatsBrowse = new Button(); bStatsBrowse.Left = 862; bStatsBrowse.Top = 323; bStatsBrowse.Width = 84;
            bStatsBrowse.Click += delegate { string p = PickFolder(tbStats.Text); if (p != null) tbStats.Text = p; };

            lIv = new Label(); lIv.Left = 16; lIv.Width = 84; lIv.Height = 22; lIv.TextAlign = ContentAlignment.MiddleLeft;
            cbIv = new ComboBox(); cbIv.Left = 102; cbIv.Width = 170; cbIv.DropDownStyle = ComboBoxStyle.DropDownList;
            lFrom = new Label(); lFrom.Left = 288; lFrom.Width = 60; lFrom.Height = 22; lFrom.TextAlign = ContentAlignment.MiddleRight;
            dtFrom = RangePicker(352);
            lTo = new Label(); lTo.Left = 532; lTo.Width = 62; lTo.Height = 22; lTo.TextAlign = ContentAlignment.MiddleRight;
            dtTo = RangePicker(598);
            lRangeHint = new Label(); lRangeHint.Left = 780; lRangeHint.Width = 166; lRangeHint.Height = 22; lRangeHint.ForeColor = Color.DimGray;
            lRangeHint.TextAlign = ContentAlignment.MiddleLeft;
            Controls.AddRange(new Control[] { lIv, cbIv, lFrom, dtFrom, lTo, dtTo, lRangeHint });

            lSample = new Label(); lSample.Left = 16; lSample.Top = 360; lSample.Width = 420; lSample.Height = 22; lSample.TextAlign = ContentAlignment.MiddleLeft;
            nudSample = new NumericUpDown(); nudSample.Left = 440; nudSample.Top = 358; nudSample.Width = 70; nudSample.Minimum = 0; nudSample.Maximum = 1440;

            pBanner = new Panel(); pBanner.Left = 16; pBanner.Top = 46; pBanner.Width = 930; pBanner.Height = 70; pBanner.BorderStyle = BorderStyle.FixedSingle;
            lConn = new Label(); lConn.Left = 12; lConn.Top = 6; lConn.Width = 690; lConn.Height = 20; lConn.TextAlign = ContentAlignment.MiddleLeft;
            lConn.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold); lConn.ForeColor = Color.DimGray;
            lConnVal = new Label(); lConnVal.Left = 12; lConnVal.Top = 28; lConnVal.Width = 690; lConnVal.Height = 34; lConnVal.TextAlign = ContentAlignment.MiddleLeft;
            lConnVal.Font = new Font("Segoe UI", 15f, FontStyle.Bold);
            bConn = new Button(); bConn.Left = 712; bConn.Top = 15; bConn.Width = 206; bConn.Height = 40; bConn.FlatStyle = FlatStyle.Flat; bConn.FlatAppearance.BorderColor = Color.Gray;
            bConn.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            pBanner.Controls.AddRange(new Control[] { lConn, lConnVal, bConn });
            pBanner.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            bConn.Click += delegate { OpenConnection(); };

            Controls.AddRange(new Control[] { lOut, tbOut, bOutBrowse, lStats, lStatsHint, tbStats, bStatsBrowse, lSample, nudSample, pBanner });

            bRun = new Button(); bRun.Left = 16; bRun.Top = 428; bRun.Width = 120; bRun.Height = 32;
            bRun.Font = new Font("Segoe UI", 10f, FontStyle.Bold);
            bRun.Click += delegate { StartRun(); };
            bCancel = new Button(); bCancel.Left = 142; bCancel.Top = 428; bCancel.Width = 90; bCancel.Height = 32; bCancel.Enabled = false;
            bCancel.Click += delegate { cancelled = true; KillRunning(); };
            bReport = new Button(); bReport.Left = 250; bReport.Top = 428; bReport.Width = 120; bReport.Height = 32; bReport.Enabled = false;
            bReport.Click += delegate { OpenPath(reportPath); };
            bFolder = new Button(); bFolder.Left = 376; bFolder.Top = 428; bFolder.Width = 150; bFolder.Height = 32;
            bFolder.Click += delegate { string d = tbOut.Text; if (Directory.Exists(d)) OpenPath(d); };
            bCsv = new Button(); bCsv.Left = 532; bCsv.Top = 428; bCsv.Width = 120; bCsv.Height = 32; bCsv.Enabled = false;
            bCsv.Click += delegate { string c = FindCsv(); if (c != null) OpenPath(c); };
            bConfig = new Button(); bConfig.Left = 758; bConfig.Top = 428; bConfig.Width = 188; bConfig.Height = 32;
            bConfig.Click += delegate { OpenPath(eng.ConfigDir); };
            bPdf = new Button(); bPdf.Enabled = false; bPdf.Click += delegate { Export("Pdf"); };
            bDocx = new Button(); bDocx.Enabled = false; bDocx.Click += delegate { Export("Docx"); };

            progress = new ProgressBar(); progress.Left = 16; progress.Top = 470; progress.Width = 930; progress.Height = 16;
            lState = new Label(); lState.Left = 16; lState.Top = 490; lState.Width = 930; lState.Height = 20;
            lLog = new Label(); lLog.Left = 16; lLog.Top = 512; lLog.Width = 300; lLog.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            log = new TextBox(); log.Left = 16; log.Top = 532; log.Width = 930; log.Height = 150;
            log.Multiline = true; log.ReadOnly = true; log.ScrollBars = ScrollBars.Both; log.WordWrap = false;
            log.Font = new Font("Consolas", 9f); log.BackColor = Color.White;
            log.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            Controls.AddRange(new Control[] { bRun, bCancel, bReport, bFolder, bCsv, bConfig, bPdf, bDocx, progress, lState, lLog, log });

            lPresetDesc = new Label(); lPresetDesc.Left = 36; lPresetDesc.Top = 204; lPresetDesc.Width = 380; lPresetDesc.Height = 40;
            lPresetDesc.ForeColor = Color.DimGray;
            lOut.AutoSize = false; lOut.Height = 20; lStats.AutoSize = false; lStats.Height = 20; lStatsHint.AutoSize = false; lStatsHint.Height = 20;
            lAdmin = new Label(); lAdmin.Left = 16; lAdmin.Width = 930; lAdmin.Height = 36; lAdmin.ForeColor = Color.DarkOrange;
            lAdmin.Font = new Font("Segoe UI", 9f, FontStyle.Bold); lAdmin.Visible = false;
            Controls.Add(lPresetDesc); Controls.Add(lAdmin);
            lAdmin.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            bRun.BackColor = Color.SeaGreen; bRun.ForeColor = Color.White;
            bRun.FlatStyle = FlatStyle.Flat; bRun.FlatAppearance.BorderSize = 0;
            lState.Font = new Font("Segoe UI", 10f, FontStyle.Bold);
            foreach (Control c in Controls)
                if (c != lTitle && c != lLang && c != cbLang && c != pBanner) c.Top += BannerOff;
            Relayout();

            // keep right-hand controls attached to the right edge when resized
            foreach (Control c in new Control[] { clb, tbOut, tbStats, progress, lState })
                c.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            foreach (Control c in new Control[] { lLang, cbLang, bOutBrowse, bStatsBrowse, bConfig })
                c.Anchor = AnchorStyles.Top | AnchorStyles.Right;
        }

        // Date and time, with a tick box: unticked = no bound on that side.
        // The value is sent in yyyy-MM-dd HH:mm with the invariant culture, so a
        // Thai Windows that shows Buddhist Era years still sends the right date.
        DateTimePicker RangePicker(int x)
        {
            DateTimePicker d = new DateTimePicker();
            d.Left = x; d.Width = 176;
            d.Format = DateTimePickerFormat.Custom; d.CustomFormat = "yyyy-MM-dd HH:mm";
            d.ShowCheckBox = true; d.Checked = false;
            d.Value = DateTime.Today;
            return d;
        }

        static string RangeText(DateTimePicker d)
        {
            if (!d.Checked) return "";
            return d.Value.ToString("yyyy-MM-dd HH:mm", System.Globalization.CultureInfo.InvariantCulture);
        }

        void FillIntervals()
        {
            int keep = cbIv.SelectedIndex < 0 ? Array.IndexOf(Intervals, "Month") : cbIv.SelectedIndex;
            cbIv.Items.Clear();
            foreach (string iv in Intervals) cbIv.Items.Add(Tx.T("iv." + iv));
            cbIv.SelectedIndex = keep;
        }

        RadioButton Radio(int x, int y)
        {
            RadioButton r = new RadioButton(); r.Left = x; r.Top = y; r.Width = 400; r.Height = 22;
            return r;
        }

        void ApplyText()
        {
            Text = Tx.T("title") + (version.Length > 0 ? "  v" + version : "");
            lTitle.Text = "PMtools" + (version.Length > 0 ? "  " + version : "");
            lLang.Text = Tx.T("language");
            lWhat.Text = Tx.T("what");
            rbServer.Text = Tx.T("preset.server"); rbArcgis.Text = Tx.T("preset.arcgis"); rbData.Text = Tx.T("preset.dataconn");
            rbReq.Text = Tx.T("preset.requests"); rbCustom.Text = Tx.T("preset.custom");
            lChecks.Text = Tx.T("checks");
            lOut.Text = Tx.T("outFolder"); lStats.Text = Tx.T("statsFolder"); lStatsHint.Text = Tx.T("statsHint");
            lIv.Text = Tx.T("statsInterval"); lFrom.Text = Tx.T("statsFrom"); lTo.Text = Tx.T("statsTo"); lRangeHint.Text = Tx.T("statsRangeHint");
            FillIntervals();
            lSample.Text = Tx.T("sample");
            bOutBrowse.Text = Tx.T("browse"); bStatsBrowse.Text = Tx.T("browse"); RefreshConnLabel();
            bRun.Text = Tx.T("run"); bCancel.Text = Tx.T("cancel"); bReport.Text = Tx.T("openReport");
            bFolder.Text = Tx.T("openFolder"); bCsv.Text = Tx.T("openCsv"); bConfig.Text = Tx.T("openConfig");
            bPdf.Text = Tx.T("savePdf"); bDocx.Text = Tx.T("saveDocx");
            lLog.Text = Tx.T("log");
            lAdmin.Text = Tx.T("notAdmin");
            UpdatePresetDesc();
        }

        void UpdatePresetDesc()
        {
            string key = "preset.desc.custom";
            if (rbServer.Checked) key = "preset.desc.server";
            else if (rbArcgis.Checked) key = "preset.desc.arcgis";
            else if (rbData.Checked) key = "preset.desc.dataconn";
            else if (rbReq.Checked) key = "preset.desc.requests";
            lPresetDesc.Text = "ℹ  " + Tx.T(key);
        }

        // Rows that only matter for some choices are hidden (not greyed out) and
        // everything below them moves up, so the form only shows what applies.
        void Relayout()
        {
            List<string> ids = TickedIds();
            bool req = ids.Contains("AGSREQ"), trend = ids.Contains("TREND"), conn = false;
            foreach (string id in ids) if (id.StartsWith("AGS") && id != "AGSREQ") conn = true;

            int y = 252 + BannerOff;
            lAdmin.Visible = !isAdmin && checks.Count > 0;
            if (lAdmin.Visible) { lAdmin.Top = y; y += lAdmin.Height + 4; }

            lOut.Top = y; tbOut.Top = y + 22; bOutBrowse.Top = y + 21; y += 58;

            lStats.Visible = lStatsHint.Visible = tbStats.Visible = bStatsBrowse.Visible = req;
            if (req) { lStats.Top = y; lStatsHint.Top = y; tbStats.Top = y + 22; bStatsBrowse.Top = y + 21; y += 58; }
            foreach (Control c in new Control[] { lIv, cbIv, lFrom, dtFrom, lTo, dtTo, lRangeHint }) c.Visible = req;
            if (req)
            {
                lIv.Top = y; cbIv.Top = y; lFrom.Top = y; dtFrom.Top = y; lTo.Top = y; dtTo.Top = y; lRangeHint.Top = y;
                y += 34;
            }

            lSample.Visible = nudSample.Visible = trend;
            if (trend) { lSample.Top = y; nudSample.Top = y - 1; y += 32; }


            y += 6;
            bRun.SetBounds(16, y, 150, 40);
            bCancel.SetBounds(172, y, 90, 40);
            bReport.SetBounds(290, y, 130, 40);
            bFolder.SetBounds(426, y, 190, 40);
            bCsv.SetBounds(622, y, 150, 40);
            bConfig.SetBounds(786, y + 5, 160, 30);
            y += 46;
            bPdf.SetBounds(290, y, 200, 34);
            bDocx.SetBounds(496, y, 200, 34);
            y += 42;

            progress.Top = y; y += 22;
            lState.Top = y; lState.Height = 24; y += 28;
            lLog.Top = y; y += 20;
            log.Top = y; log.Height = Math.Max(60, ClientSize.Height - y - 12);
        }

        // ---- start-up -------------------------------------------------
        void LoadChecks()
        {
            lState.Text = Tx.T("loading");
            Cursor = Cursors.WaitCursor;
            bRun.Enabled = false;
            Dictionary<string, object> r = Engine.RunHelper(eng, "List", "", null);
            Cursor = Cursors.Default;

            IList list = r.ContainsKey("Checks") ? r["Checks"] as IList : null;
            if (list == null || list.Count == 0)
            {
                string m = r.ContainsKey("Message") && r["Message"] != null ? r["Message"].ToString() : "";
                lState.Text = Tx.T("loadFailed") + m;
                return;
            }
            foreach (object o in list)
            {
                Dictionary<string, object> d = (Dictionary<string, object>)o;
                CheckItem c = new CheckItem();
                c.Id = d["Id"].ToString();
                c.TitleTh = d["TitleTh"].ToString();
                c.TitleEn = d["TitleEn"].ToString();
                c.Group = d["Group"].ToString();
                c.DefaultEnabled = d["DefaultEnabled"] is bool && (bool)d["DefaultEnabled"];
                checks.Add(c);
            }
            if (r.ContainsKey("Version") && r["Version"] != null) version = r["Version"].ToString();
            isAdmin = r.ContainsKey("IsAdmin") && r["IsAdmin"] is bool && (bool)r["IsAdmin"];
            connection = r.ContainsKey("Connection") ? r["Connection"] as Dictionary<string, object> : null;

            string saved;
            bool firstRun = !(prefs.TryGetValue("out", out saved) && saved.Length > 0);
            tbOut.Text = firstRun ? "" : saved;
            if (prefs.TryGetValue("stats", out saved)) tbStats.Text = saved;
            if (prefs.TryGetValue("interval", out saved) && Array.IndexOf(Intervals, saved) >= 0) cbIv.SelectedIndex = Array.IndexOf(Intervals, saved);
            LoadRange(dtFrom, "from"); LoadRange(dtTo, "to");

            ApplyText();
            RefreshChecksList();
            RefreshConnLabel();
            ApplyPreset();
            bRun.Enabled = true;
            lState.Text = "";
            lState.ForeColor = Color.Black;

            if (!string.IsNullOrEmpty(AutoRun))
            {
                if (!string.IsNullOrEmpty(AutoOut)) tbOut.Text = AutoOut;
                if (!string.IsNullOrEmpty(AutoStats)) tbStats.Text = AutoStats;
                if (!string.IsNullOrEmpty(AutoInterval) && Array.IndexOf(Intervals, AutoInterval) >= 0) cbIv.SelectedIndex = Array.IndexOf(Intervals, AutoInterval);
                SetRange(dtFrom, AutoFrom); SetRange(dtTo, AutoTo);
                if (AutoRun == "req") rbReq.Checked = true; else rbServer.Checked = true;
                ApplyPreset();
                StartRun();
            }
            else if (firstRun && string.IsNullOrEmpty(ShotPath))
            {
                BeginInvoke((MethodInvoker)delegate { AskOutFolder(); });
            }
            else if (!string.IsNullOrEmpty(ShotPath))
            {
                if (PresetArg == "arcgis") rbArcgis.Checked = true;
                else if (PresetArg == "req") rbReq.Checked = true;
                else if (PresetArg == "data") rbData.Checked = true;
                if (LangArg == "en") cbLang.SelectedIndex = 1;
                Application.DoEvents();
                Refresh(); Application.DoEvents();
                if (DialogArg == "conn")
                {
                    Dictionary<string, object> sample = DialogArg == "conn" && Environment.GetEnvironmentVariable("PM_SHOT_EMPTY") == "1" ? null : connection;
                    using (ConnForm f = new ConnForm(eng, sample))
                    {
                        f.Show(this); f.Refresh(); Application.DoEvents();
                        using (Bitmap bmp = new Bitmap(f.Width, f.Height))
                        {
                            f.DrawToBitmap(bmp, new Rectangle(0, 0, f.Width, f.Height));
                            bmp.Save(ShotPath);
                        }
                    }
                    Close();
                    return;
                }
                Snapshot(); Close();
            }
        }

        // First run (no folder saved yet): the user must pick where reports go,
        // so they know where to find them later. The suggested start is the
        // usual default (<D:>\GISPMTOOLREPORT); the choice is saved at once.
        bool AskOutFolder()
        {
            MessageBox.Show(this, Tx.T("firstOut"), Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            string suggested = DefaultOutFolder();
            try { Directory.CreateDirectory(suggested); } catch { }
            string p = PickFolder(suggested);
            if (p == null) { lState.ForeColor = Color.DarkOrange; lState.Text = Tx.T("pickOutFirst"); return false; }
            tbOut.Text = p;
            lState.Text = "";
            SavePrefs();
            return true;
        }

        void Snapshot()
        {
            using (Bitmap bmp = new Bitmap(Width, Height))
            {
                DrawToBitmap(bmp, new Rectangle(0, 0, Width, Height));
                bmp.Save(ShotPath);
            }
        }

        // Reports go to <D:>\GISPMTOOLREPORT. If there is no D: fixed disk, the
        // last fixed disk letter is used instead (usually the big data drive on
        // a server). The folder is created on demand. Only when no fixed disk
        // can be written is it Documents\GISPMTOOLREPORT.
        public const string ReportFolderName = "GISPMTOOLREPORT";

        static string DefaultOutFolder()
        {
            List<string> roots = new List<string>();
            try
            {
                foreach (DriveInfo d in DriveInfo.GetDrives())
                {
                    if (d.DriveType == DriveType.Fixed && d.IsReady) roots.Add(d.Name);
                }
            }
            catch { }
            roots.Sort(StringComparer.OrdinalIgnoreCase);

            List<string> candidates = new List<string>();
            foreach (string r in roots) if (r.StartsWith("D", StringComparison.OrdinalIgnoreCase)) candidates.Add(r);
            if (roots.Count > 0 && candidates.Count == 0) candidates.Add(roots[roots.Count - 1]);
            // if D: exists but cannot be written, fall back to the last disk too
            if (roots.Count > 0 && !candidates.Contains(roots[roots.Count - 1])) candidates.Add(roots[roots.Count - 1]);

            foreach (string root in candidates)
            {
                string dir = Path.Combine(root, ReportFolderName);
                if (CanWrite(dir)) return dir;
            }
            string docs = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), ReportFolderName);
            CanWrite(docs);
            return docs;
        }

        static bool CanWrite(string dir)
        {
            try
            {
                Directory.CreateDirectory(dir);
                string probe = Path.Combine(dir, "pmwrite-" + Guid.NewGuid().ToString("N").Substring(0, 6) + ".tmp");
                File.WriteAllText(probe, "x");
                File.Delete(probe);
                return true;
            }
            catch { return false; }
        }
        // ---- check list / presets -------------------------------------
        void RefreshChecksList()
        {
            List<string> ticked = TickedIds();
            suppress = true;
            clb.Items.Clear();
            foreach (CheckItem c in checks) clb.Items.Add(c, ticked.Contains(c.Id));
            suppress = false;
        }

        List<string> TickedIds()
        {
            List<string> ids = new List<string>();
            for (int i = 0; i < clb.Items.Count; i++)
                if (clb.GetItemChecked(i)) ids.Add(((CheckItem)clb.Items[i]).Id);
            return ids;
        }

        void OnPreset(object s, EventArgs e)
        {
            RadioButton rb = s as RadioButton;
            if (rb != null && !rb.Checked) return;
            if (!suppress) ApplyPreset();
        }

        void ApplyPreset()
        {
            UpdatePresetDesc();
            if (rbCustom.Checked) { UpdateOptionState(); return; }
            suppress = true;
            for (int i = 0; i < clb.Items.Count; i++)
            {
                CheckItem c = (CheckItem)clb.Items[i];
                bool on = false;
                if (rbServer.Checked) on = c.Group == "Server" && c.DefaultEnabled;
                else if (rbArcgis.Checked) on = c.Group == "ArcGIS" && c.Id != "AGSREQ";
                else if (rbData.Checked) on = c.Id == "AGSSVC" || c.Id == "AGSDATA" || c.Id == "AGSWORKSPACE";
                else if (rbReq.Checked) on = c.Id == "AGSREQ";
                clb.SetItemChecked(i, on);
            }
            suppress = false;
            UpdateOptionState();
        }

        void OnItemCheck(object s, ItemCheckEventArgs e)
        {
            if (suppress) return;
            // A manual tick means the operator has left the presets.
            BeginInvoke((MethodInvoker)delegate
            {
                suppress = true; rbCustom.Checked = true; suppress = false;
                UpdatePresetDesc();
                UpdateOptionState();
            });
        }

        void UpdateOptionState()
        {
            List<string> ids = TickedIds();
            bool anyArcgis = false, req = false;
            foreach (string id in ids)
            {
                if (id.StartsWith("AGS")) anyArcgis = true;
                if (id == "AGSREQ") req = true;
            }
            tbStats.Enabled = bStatsBrowse.Enabled = lStats.Enabled = lStatsHint.Enabled = req;
            cbIv.Enabled = dtFrom.Enabled = dtTo.Enabled = req;
            nudSample.Enabled = lSample.Enabled = !anyArcgis;
            Relayout();
        }

        // ---- connection ------------------------------------------------
        void RefreshConnLabel()
        {
            if (connection == null)
            {
                lConn.Text = Tx.T("connection");
                lConnVal.Text = Tx.T("connNone"); lConnVal.ForeColor = Color.Firebrick;
                pBanner.BackColor = Color.FromArgb(255, 238, 215);
                bConn.Text = Tx.T("connSet");
                bConn.BackColor = Color.DarkOrange; bConn.ForeColor = Color.White;
                return;
            }
            object u, n;
            connection.TryGetValue("Url", out u);
            connection.TryGetValue("Username", out n);
            lConn.Text = Tx.T("connection") + "   " + Tx.T("connUser") + (n == null ? "" : n.ToString());
            lConnVal.Text = "✔ " + (u == null ? "" : u.ToString());
            lConnVal.ForeColor = Color.DarkGreen;
            pBanner.BackColor = Color.FromArgb(225, 242, 229);
            bConn.Text = Tx.T("connEdit");
            bConn.BackColor = SystemColors.Control; bConn.ForeColor = SystemColors.ControlText;
        }
        void OpenConnection()
        {
            using (ConnForm f = new ConnForm(eng, connection))
            {
                f.ShowDialog(this);
            }
            Dictionary<string, object> r = Engine.RunHelper(eng, "List", "", null);
            connection = r.ContainsKey("Connection") ? r["Connection"] as Dictionary<string, object> : null;
            RefreshConnLabel();
        }

        // ---- running ---------------------------------------------------
        void StartRun()
        {
            List<string> ids = TickedIds();
            if (ids.Count == 0) { MessageBox.Show(this, Tx.T("noneSelected"), Text, MessageBoxButtons.OK, MessageBoxIcon.Information); return; }

            bool anyArcgis = false, anyServer = false, needsConn = false;
            foreach (string id in ids)
            {
                if (id.StartsWith("AGS")) anyArcgis = true; else anyServer = true;
                if (id.StartsWith("AGS") && id != "AGSREQ") needsConn = true;
            }
            if (anyArcgis && anyServer) { MessageBox.Show(this, Tx.T("mixed"), Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            if (ids.Contains("AGSREQ") && dtFrom.Checked && dtTo.Checked && dtTo.Value <= dtFrom.Value)
            { MessageBox.Show(this, Tx.T("statsBadRange"), Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            if (needsConn && connection == null)
            {
                if (MessageBox.Show(this, Tx.T("needConn"), Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes) OpenConnection();
                if (connection == null) return;
            }

            string outDir = tbOut.Text.Trim();
            if (outDir.Length == 0)
            {
                if (!string.IsNullOrEmpty(AutoRun)) { outDir = DefaultOutFolder(); tbOut.Text = outDir; }
                else if (!AskOutFolder()) return;
                else outDir = tbOut.Text.Trim();
            }
            try { Directory.CreateDirectory(outDir); }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error); return; }

            StringBuilder args = new StringBuilder();
            args.Append("-NoProfile -ExecutionPolicy Bypass -File ").Append(Engine.Quote(Path.Combine(eng.EngineDir, "Start-PMCheck.ps1")));
            args.Append(" -Only ").Append(string.Join(",", ids.ToArray()));
            args.Append(" -OutputRoot ").Append(Engine.Quote(outDir.TrimEnd('\\')));
            args.Append(" -ConfigDir ").Append(Engine.Quote(eng.ConfigDir));
            if (!anyArcgis && nudSample.Value > 0) args.Append(" -MonitorMinutes ").Append(((int)nudSample.Value).ToString());

            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = Engine.PowerShellExe();
            psi.Arguments = args.ToString();
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardInput = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            if (ids.Contains("AGSREQ") && tbStats.Text.Trim().Length > 0)
                psi.EnvironmentVariables["PM_STATISTICS_PATH"] = tbStats.Text.Trim().Trim('"');
            if (ids.Contains("AGSREQ"))
            {
                // Always set, even when blank, so a value left in the parent
                // environment cannot leak into this run.
                psi.EnvironmentVariables["PM_STATS_INTERVAL"] = Intervals[Math.Max(0, cbIv.SelectedIndex)];
                psi.EnvironmentVariables["PM_STATS_FROM"] = RangeText(dtFrom);
                psi.EnvironmentVariables["PM_STATS_TO"] = RangeText(dtTo);
            }

            total = ids.Count; done = 0; reportPath = null; cancelled = false; runOut = outDir; runStarted = DateTime.Now;
            progress.Maximum = Math.Max(1, total); progress.Value = 0;
            log.Clear();
            bReport.Enabled = false; bCsv.Enabled = false; bPdf.Enabled = false; bDocx.Enabled = false;
            SetRunning(true);
            lState.ForeColor = Color.Black;
            lState.Text = Tx.T("running");
            SavePrefs();

            try
            {
                proc = Process.Start(psi);
                proc.StandardInput.Close();
                proc.OutputDataReceived += OnLine;
                proc.ErrorDataReceived += OnLine;
                proc.EnableRaisingEvents = true;
                proc.Exited += delegate { try { BeginInvoke((MethodInvoker)OnExited); } catch { } };
                proc.BeginOutputReadLine();
                proc.BeginErrorReadLine();
            }
            catch (Exception ex)
            {
                SetRunning(false);
                lState.Text = Tx.T("failedStart") + ex.Message;
                lState.ForeColor = Color.Firebrick;
            }
        }

        static readonly Regex RxResult = new Regex(@"^\s+\[(OK|WARN|CRIT|INFO|ERROR)\s*\]", RegexOptions.IgnoreCase);
        static readonly Regex RxReport = new Regex(@"^Report\s*:\s*(.+)$");

        void OnLine(object s, DataReceivedEventArgs e)
        {
            if (e.Data == null) return;
            string line = e.Data;
            try
            {
                BeginInvoke((MethodInvoker)delegate
                {
                    log.AppendText(line + Environment.NewLine);
                    if (RxResult.IsMatch(line) && done < total) { done++; progress.Value = Math.Min(progress.Maximum, done); }
                    Match m = RxReport.Match(line);
                    if (m.Success) reportPath = m.Groups[1].Value.Trim();
                });
            }
            catch { }
        }

        void OnExited()
        {
            int code = -1;
            try { proc.WaitForExit(); code = proc.ExitCode; } catch { }
            SetRunning(false);
            progress.Value = progress.Maximum;
            if (cancelled) { lState.Text = Tx.T("cancelled"); lState.ForeColor = Color.DimGray; return; }

            string msg; Color col;
            if (code == 0) { msg = Tx.T("resultOk"); col = Color.SeaGreen; }
            else if (code == 1) { msg = Tx.T("resultWarn"); col = Color.DarkOrange; }
            else if (code == 2) { msg = Tx.T("resultCrit"); col = Color.Firebrick; }
            else { msg = Tx.T("resultFail"); col = Color.Firebrick; }
            lState.Text = Tx.T("finished") + " - " + msg;
            lState.ForeColor = col;

            bReport.Enabled = reportPath != null && File.Exists(reportPath);
            bCsv.Enabled = FindCsv() != null;
            bPdf.Enabled = bDocx.Enabled = ReportJson() != null;

            if (!string.IsNullOrEmpty(AutoRun))
            {
                if (!string.IsNullOrEmpty(ShotPath))
                {
                    Snapshot();
                    File.WriteAllText(ShotPath + ".txt", "exit=" + code + "\r\nreport=" + reportPath + "\r\ncsv=" + FindCsv() + "\r\n\r\n" + log.Text);
                }
                Close();
            }
        }

        string ReportJson()
        {
            if (reportPath == null) return null;
            string j = Path.ChangeExtension(reportPath, ".json");
            return File.Exists(j) ? j : null;
        }

        // PDF / Word in the government format via Export-PMDocxReport.ps1.
        // Runs async (Word COM can take a while); its "Report :" lines go to
        // the log only, so they do not overwrite reportPath the way OnLine would.
        void Export(string fmt)
        {
            string json = ReportJson();
            if (json == null) return;
            string outp = Path.ChangeExtension(json, fmt == "Pdf" ? ".pdf" : ".docx");
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = Engine.PowerShellExe();
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File " + Engine.Quote(Path.Combine(eng.EngineDir, "Export-PMDocxReport.ps1"))
                + " -DataPath " + Engine.Quote(json) + " -ConfigDir " + Engine.Quote(eng.ConfigDir) + " -Format " + fmt;
            psi.UseShellExecute = false; psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true; psi.RedirectStandardError = true;

            bPdf.Enabled = bDocx.Enabled = false; bRun.Enabled = false;
            lState.ForeColor = Color.Black; lState.Text = Tx.T("exporting");
            Cursor = Cursors.AppStarting;
            DateTime started = DateTime.Now;
            try
            {
                Process p = Process.Start(psi);
                DataReceivedEventHandler toLog = delegate(object s, DataReceivedEventArgs e)
                {
                    if (e.Data == null) return;
                    string line = e.Data;
                    try { BeginInvoke((MethodInvoker)delegate { log.AppendText(line + Environment.NewLine); }); } catch { }
                };
                p.OutputDataReceived += toLog; p.ErrorDataReceived += toLog;
                p.EnableRaisingEvents = true;
                p.Exited += delegate
                {
                    p.WaitForExit();
                    bool ok = p.ExitCode == 0 && File.Exists(outp) && File.GetLastWriteTime(outp) >= started.AddSeconds(-2);
                    try
                    {
                        BeginInvoke((MethodInvoker)delegate
                        {
                            Cursor = Cursors.Default;
                            bPdf.Enabled = bDocx.Enabled = true; bRun.Enabled = true;
                            if (ok) { lState.ForeColor = Color.SeaGreen; lState.Text = Tx.T("exported") + outp; OpenPath(outp); }
                            else { lState.ForeColor = Color.Firebrick; lState.Text = Tx.T("exportFail"); }
                        });
                    }
                    catch { }
                };
                p.BeginOutputReadLine(); p.BeginErrorReadLine();
            }
            catch (Exception ex)
            {
                Cursor = Cursors.Default;
                bPdf.Enabled = bDocx.Enabled = true; bRun.Enabled = true;
                lState.ForeColor = Color.Firebrick; lState.Text = Tx.T("exportFail") + " " + ex.Message;
            }
        }

        string FindCsv()
        {
            try
            {
                string newest = null; DateTime best = runStarted.AddSeconds(-2);
                foreach (string f in Directory.GetFiles(runOut, "Summary_ArcGIS_Total_Requests_*.csv"))
                {
                    DateTime t = File.GetLastWriteTime(f);
                    if (t >= best) { best = t; newest = f; }
                }
                return newest;
            }
            catch { return null; }
        }

        void SetRunning(bool on)
        {
            bRun.Enabled = !on; bCancel.Enabled = on;
            clb.Enabled = !on; tbOut.Enabled = !on;
            rbServer.Enabled = rbArcgis.Enabled = rbData.Enabled = rbReq.Enabled = rbCustom.Enabled = !on;
            bConn.Enabled = !on; bOutBrowse.Enabled = !on;
            if (!on) UpdateOptionState();
            else { nudSample.Enabled = false; tbStats.Enabled = false; bStatsBrowse.Enabled = false; cbIv.Enabled = dtFrom.Enabled = dtTo.Enabled = false; }
        }

        void KillRunning()
        {
            try
            {
                if (proc != null && !proc.HasExited)
                {
                    // taskkill /T so the engine's child processes go with it
                    ProcessStartInfo k = new ProcessStartInfo("taskkill", "/PID " + proc.Id + " /T /F");
                    k.CreateNoWindow = true; k.UseShellExecute = false;
                    Process kp = Process.Start(k);
                    kp.WaitForExit(3000);
                }
            }
            catch { }
        }

        // ---- misc -------------------------------------------------------
        string PickFolder(string start)
        {
            using (FolderBrowserDialog d = new FolderBrowserDialog())
            {
                if (!string.IsNullOrEmpty(start) && Directory.Exists(start)) d.SelectedPath = start;
                d.ShowNewFolderButton = true;
                if (d.ShowDialog(this) == DialogResult.OK) return d.SelectedPath;
            }
            return null;
        }

        void OpenPath(string p)
        {
            if (string.IsNullOrEmpty(p)) return;
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(p);
                psi.UseShellExecute = true;
                Process.Start(psi);
            }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, Text); }
        }

        void LoadRange(DateTimePicker d, string key)
        {
            string v;
            if (prefs.TryGetValue(key, out v)) SetRange(d, v);
        }

        static void SetRange(DateTimePicker d, string v)
        {
            DateTime t;
            if (!string.IsNullOrEmpty(v) && DateTime.TryParseExact(v, "yyyy-MM-dd HH:mm", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out t))
            { d.Value = t; d.Checked = true; }
            else d.Checked = false;
        }

        void SavePrefs()
        {
            prefs["lang"] = Tx.Lang == 1 ? "en" : "th";
            if (tbOut.Text.Trim().Length > 0) prefs["out"] = tbOut.Text.Trim();
            prefs["stats"] = tbStats.Text.Trim();
            prefs["interval"] = Intervals[Math.Max(0, cbIv.SelectedIndex)];
            prefs["from"] = RangeText(dtFrom);
            prefs["to"] = RangeText(dtTo);
            Prefs.Save(eng, prefs);
        }
    }

    static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            EngineInfo e;
            try { e = Engine.Prepare(); }
            catch (Exception ex)
            {
                MessageBox.Show("Could not unpack the PMtools engine:\n" + ex.Message, "PMtools", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            MainForm f = new MainForm(e);
            string[] a = Environment.GetCommandLineArgs();
            for (int i = 1; i + 1 < a.Length; i += 2)
            {
                if (a[i] == "--shot") f.ShotPath = a[i + 1];
                else if (a[i] == "--autorun") f.AutoRun = a[i + 1];
                else if (a[i] == "--stats") f.AutoStats = a[i + 1];
                else if (a[i] == "--interval") f.AutoInterval = a[i + 1];
                else if (a[i] == "--from") f.AutoFrom = a[i + 1];
                else if (a[i] == "--to") f.AutoTo = a[i + 1];
                else if (a[i] == "--out") f.AutoOut = a[i + 1];
                else if (a[i] == "--preset") f.PresetArg = a[i + 1];
                else if (a[i] == "--lang") f.LangArg = a[i + 1];
                else if (a[i] == "--dialog") f.DialogArg = a[i + 1];
            }
            Application.Run(f);
        }
    }
}
