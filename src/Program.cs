// Office 一键安装（专业增强版）—— 极简外壳
// 内核：微软 ODT setup.exe + 固定 config（只装 Word/Excel/PowerPoint/Access）+ MAS TSforge 永久激活
// 编译：.NET Framework 4.8 csc.exe（C# 5 语法，不要用新语法糖）
// 隐藏参数：/auto <2019|2021|2024> [日志路径]  无界面自动安装（供自动化测试）
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OfficeSetup
{
    internal static class Program
    {
        internal const string WorkDir = @"C:\ProgramData\OfficeSetup";

        [STAThread]
        private static int Main(string[] args)
        {
            if (args != null && args.Length > 0 && string.Equals(args[0], "/selftest", StringComparison.OrdinalIgnoreCase))
            {
                string log = args.Length > 1 ? args[1] : Path.Combine(Path.GetTempPath(), "office-selftest.log");
                return SelfTest(log);
            }
            if (args != null && args.Length > 1 && string.Equals(args[0], "/auto", StringComparison.OrdinalIgnoreCase))
            {
                string log = args.Length > 2 ? args[2] : Path.Combine(Path.GetTempPath(), "office-auto.log");
                return AutoRun(args[1], log);
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            return 0;
        }

        private static int AutoRun(string ver, string logPath)
        {
            using (StreamWriter w = new StreamWriter(logPath, false, Encoding.UTF8))
            {
                w.AutoFlush = true;
                Action<string> log = delegate(string s) { w.WriteLine(DateTime.Now.ToString("HH:mm:ss") + "  " + s); };
                try
                {
                    log("AUTO START ver=" + ver + " os=" + Environment.OSVersion.VersionString + " x64=" + Environment.Is64BitOperatingSystem);
                    bool ok = DoInstall(ver, log, null);
                    log("OSPP 状态：\r\n" + OsppStatus());
                    log(ok ? "AUTO PASS" : "AUTO FAIL");
                    return ok ? 0 : 1;
                }
                catch (Exception ex)
                {
                    log("EXCEPTION " + ex);
                    return 1;
                }
            }
        }

        // 安装 + 激活的完整流程；返回是否成功（Word 装上了就算成功）
        internal static bool DoInstall(string ver, Action<string> log, Action<string> status)
        {
            Directory.CreateDirectory(WorkDir);
            Program.Extract("setup.exe", Path.Combine(WorkDir, "setup.exe"));
            Program.Extract("mas.cmd", Path.Combine(WorkDir, "mas.cmd"));

            bool x64 = Environment.Is64BitOperatingSystem;
            string cfgName = "cfg" + ver + (x64 ? "_64.xml" : "_32.xml");
            Program.Extract(cfgName, Path.Combine(WorkDir, cfgName));
            log("已解出 setup.exe / mas.cmd / " + cfgName + " 到 " + WorkDir);

            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = Path.Combine(WorkDir, "setup.exe");
            psi.Arguments = "/configure \"" + cfgName + "\"";
            psi.WorkingDirectory = WorkDir;
            psi.UseShellExecute = false;
            log("启动 ODT 安装：" + psi.FileName + " " + psi.Arguments);
            DateTime t0 = DateTime.Now;
            int code;
            using (Process p = Process.Start(psi))
            {
                p.WaitForExit();
                code = p.ExitCode;
            }
            log("ODT 退出码=" + code + " 用时=" + (int)(DateTime.Now - t0).TotalSeconds + "s");
            bool word = WordInstalled();
            log("Word 是否已安装=" + word);
            if (code != 0 && !word) return false;

            log("启动 MAS TSforge 激活：act.cmd " + ver);
            if (status != null) status("正在激活 Office " + ver + " …\r\n会弹出一个黑窗口，跑完按任意键关掉它。");
            Program.Extract("act.cmd", Path.Combine(WorkDir, "act.cmd"));
            ProcessStartInfo m = new ProcessStartInfo();
            m.FileName = "cmd.exe";
            m.Arguments = "/c \"\"" + Path.Combine(WorkDir, "act.cmd") + "\" " + ver + (status == null ? " /nopause" : "") + "\"";
            m.WorkingDirectory = WorkDir;
            m.UseShellExecute = true;
            DateTime t1 = DateTime.Now;
            int mcode;
            using (Process mp = Process.Start(m))
            {
                mp.WaitForExit();
                mcode = mp.ExitCode;
            }
            log("MAS 退出码=" + mcode + " 用时=" + (int)(DateTime.Now - t1).TotalSeconds + "s");
            log("OSPP 状态：\r\n" + OsppStatus());
            CloseOfficeDoneWindow(log);
            return WordInstalled();
        }

        // Office 装完会弹「一切已就绪！…关闭」窗口（Office 后台进程弹的，不关就一直压在安装器上面）。
        // 用 EnumWindows 找标题含关键字的顶层窗口，礼貌发 WM_CLOSE（不是强杀），最多等 45 秒。
        internal delegate bool EnumWinProc(IntPtr hWnd, IntPtr lParam);
        [DllImport("user32.dll")] static extern bool EnumWindows(EnumWinProc lpEnumFunc, IntPtr lParam);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowTextW(IntPtr hWnd, StringBuilder sb, int max);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")] static extern bool PostMessageW(IntPtr hWnd, uint msg, IntPtr w, IntPtr l);

        internal static void CloseOfficeDoneWindow(Action<string> log)
        {
            string[] keys = new string[] { "一切已就绪", "已就绪", "All set", "All done", "準備就緒", "准备就绪" };
            DateTime deadline = DateTime.Now.AddSeconds(45);
            bool closedAny = false;
            while (DateTime.Now < deadline)
            {
                bool hit = false;
                EnumWindows(delegate(IntPtr h, IntPtr l)
                {
                    if (!IsWindowVisible(h)) return true;
                    StringBuilder sb = new StringBuilder(512);
                    GetWindowTextW(h, sb, 512);
                    string t = sb.ToString();
                    if (t.Length == 0) return true;
                    foreach (string k in keys)
                    {
                        if (t.IndexOf(k, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            log("关闭 Office 完成窗口：「" + t + "」");
                            PostMessageW(h, 0x0010, IntPtr.Zero, IntPtr.Zero); // WM_CLOSE
                            hit = true;
                            break;
                        }
                    }
                    return true;
                }, IntPtr.Zero);
                if (hit) { closedAny = true; break; }
                System.Threading.Thread.Sleep(2000);
            }
            if (closedAny) System.Threading.Thread.Sleep(2000);
        }

        internal static string OsppStatus()
        {
            string[] roots = new string[]
            {
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)
            };
            foreach (string r in roots)
            {
                if (string.IsNullOrEmpty(r)) continue;
                string vbs = Path.Combine(r, @"Microsoft Office\Office16\OSPP.VBS");
                if (!File.Exists(vbs)) continue;
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = "cscript.exe";
                    psi.Arguments = "//nologo \"" + vbs + "\" /dstatus";
                    psi.UseShellExecute = false;
                    psi.RedirectStandardOutput = true;
                    psi.CreateNoWindow = true;
                    using (Process p = Process.Start(psi))
                    {
                        string o = p.StandardOutput.ReadToEnd();
                        p.WaitForExit();
                        return o;
                    }
                }
                catch (Exception ex) { return "(ospp 读取失败 " + ex.Message + ")"; }
            }
            return "(没有找到 OSPP.VBS)";
        }

        private static int SelfTest(string logPath)
        {
            using (StreamWriter w = new StreamWriter(logPath, false))
            {
                try
                {
                    string dir = Path.Combine(Path.GetTempPath(), "office-selftest");
                    Directory.CreateDirectory(dir);
                    string[] res = new string[]
                    {
                        "setup.exe", "mas.cmd", "act.cmd",
                        "cfg2019_32.xml", "cfg2019_64.xml",
                        "cfg2021_32.xml", "cfg2021_64.xml",
                        "cfg2024_32.xml", "cfg2024_64.xml"
                    };
                    foreach (string r in res)
                    {
                        string p = Path.Combine(dir, r);
                        Extract(r, p);
                        FileInfo fi = new FileInfo(p);
                        if (fi.Length < 100) { w.WriteLine("FAIL small " + r + " " + fi.Length); return 2; }
                        w.WriteLine("OK " + r + " " + fi.Length);
                    }

                    string cfg = File.ReadAllText(Path.Combine(dir, "cfg2024_64.xml"));
                    if (cfg.IndexOf("ProPlus2024Volume", StringComparison.Ordinal) < 0) { w.WriteLine("FAIL cfg product"); return 3; }
                    if (cfg.IndexOf("Outlook", StringComparison.Ordinal) < 0) { w.WriteLine("FAIL cfg exclude"); return 5; }
                    if (cfg.IndexOf("Access", StringComparison.Ordinal) >= 0) { w.WriteLine("FAIL cfg should keep Access"); return 6; }
                    if (cfg.IndexOf("OfficeClientEdition=\"64\"", StringComparison.Ordinal) < 0) { w.WriteLine("FAIL cfg edition64"); return 7; }

                    string cfg32 = File.ReadAllText(Path.Combine(dir, "cfg2024_32.xml"));
                    if (cfg32.IndexOf("OfficeClientEdition=\"32\"", StringComparison.Ordinal) < 0) { w.WriteLine("FAIL cfg edition32"); return 8; }

                    string mas = File.ReadAllText(Path.Combine(dir, "mas.cmd"), System.Text.Encoding.Default);
                    if (mas.IndexOf("/Z-Office", StringComparison.Ordinal) < 0) { w.WriteLine("FAIL mas arg"); return 9; }

                    string act = File.ReadAllText(Path.Combine(dir, "act.cmd"), System.Text.Encoding.Default);
                    if (act.IndexOf("/Z-Office", StringComparison.Ordinal) < 0) { w.WriteLine("FAIL act arg"); return 11; }
                    if (act.IndexOf("pause", StringComparison.OrdinalIgnoreCase) < 0) { w.WriteLine("FAIL act pause"); return 12; }

                    Application.EnableVisualStyles();
                    using (MainForm f = new MainForm())
                    {
                        f.Show();
                        Application.DoEvents();
                        bool hasIcon = f.Icon != null;
                        w.WriteLine("UI OK " + f.Width + "x" + f.Height + " buttons=" + f.VersionButtonCount + " icon=" + hasIcon);
                        f.Close();
                        if (!hasIcon) { w.WriteLine("FAIL no form icon"); return 10; }
                    }

                    w.WriteLine("SELFTEST PASS");
                    return 0;
                }
                catch (Exception ex)
                {
                    w.WriteLine("FAIL " + ex);
                    return 1;
                }
            }
        }

        internal static void Extract(string name, string path)
        {
            using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
            {
                if (s == null) throw new Exception("缺少内嵌资源：" + name);
                using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    byte[] buf = new byte[81920];
                    int n;
                    while ((n = s.Read(buf, 0, buf.Length)) > 0) fs.Write(buf, 0, n);
                }
            }
        }

        internal static string GetInstalledOffice()
        {
            string[] keys = new string[]
            {
                @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                @"SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration"
            };
            foreach (string k in keys)
            {
                try
                {
                    using (RegistryKey rk = Registry.LocalMachine.OpenSubKey(k))
                    {
                        if (rk != null)
                        {
                            object o = rk.GetValue("ProductReleaseIds");
                            if (o != null && o.ToString().Length > 0) return o.ToString();
                        }
                    }
                }
                catch { }
            }
            return null;
        }

        internal static bool WordInstalled()
        {
            string[] dirs = new string[]
            {
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)
            };
            foreach (string d in dirs)
            {
                if (string.IsNullOrEmpty(d)) continue;
                try
                {
                    if (File.Exists(Path.Combine(d, @"Microsoft Office\root\Office16\WINWORD.EXE"))) return true;
                }
                catch { }
            }
            return false;
        }
    }

    internal sealed class MainForm : Form
    {
        private readonly Button[] _btns;
        private readonly Label _status;
        private bool _busy;

        public int VersionButtonCount { get { return _btns.Length; } }

        public MainForm()
        {
            Text = "Office 一键安装";
            ClientSize = new Size(600, 470);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = true;
            Font = new Font("Microsoft YaHei", 9.5f);
            BackColor = Color.White;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            Label title = new Label();
            title.Text = "Office 一键安装";
            title.Font = new Font("Microsoft YaHei", 21f, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(30, 41, 59);
            title.AutoSize = true;
            title.Location = new Point(34, 24);
            Controls.Add(title);

            Label sub = new Label();
            sub.Text = "点下面任意一个版本，就会自动下载安装；\r\n只装 Word、Excel、PowerPoint、Access 四个程序，装完自动激活。";
            sub.Font = new Font("Microsoft YaHei", 10f);
            sub.ForeColor = Color.FromArgb(71, 85, 105);
            sub.AutoSize = true;
            sub.Location = new Point(37, 74);
            Controls.Add(sub);

            string[,] vers = new string[,] {
                { "2024", "Office 2024 专业增强版　　推荐" },
                { "2021", "Office 2021 专业增强版" },
                { "2019", "Office 2019 专业增强版" }
            };

            _btns = new Button[vers.GetLength(0)];
            int y = 130;
            for (int i = 0; i < vers.GetLength(0); i++)
            {
                Button b = new Button();
                b.Text = vers[i, 1];
                b.Tag = vers[i, 0];
                b.Font = new Font("Microsoft YaHei", 12f, i == 0 ? FontStyle.Bold : FontStyle.Regular);
                b.Size = new Size(526, 56);
                b.Location = new Point(34, y);
                b.FlatStyle = FlatStyle.Flat;
                b.FlatAppearance.BorderSize = 1;
                b.BackColor = i == 0 ? Color.FromArgb(37, 99, 235) : Color.FromArgb(248, 250, 252);
                b.ForeColor = i == 0 ? Color.White : Color.FromArgb(30, 41, 59);
                b.FlatAppearance.BorderColor = i == 0 ? Color.FromArgb(37, 99, 235) : Color.FromArgb(203, 213, 225);
                b.Cursor = Cursors.Hand;
                b.Click += new EventHandler(OnVersionClick);
                Controls.Add(b);
                _btns[i] = b;
                y += 66;
            }

            _status = new Label();
            _status.Text = "选好版本后点一下就开始装。安装前会先确认一次。";
            _status.Font = new Font("Microsoft YaHei", 9.5f);
            _status.ForeColor = Color.FromArgb(51, 65, 85);
            _status.AutoSize = false;
            _status.Size = new Size(526, 64);
            _status.Location = new Point(34, 340);
            Controls.Add(_status);

            Label hint = new Label();
            hint.Text = "需要联网，一般 5~20 分钟（看网速）。安装过程中请不要关机。";
            hint.Font = new Font("Microsoft YaHei", 8.5f);
            hint.ForeColor = Color.FromArgb(148, 163, 184);
            hint.AutoSize = true;
            hint.Location = new Point(34, 428);
            Controls.Add(hint);
        }

        private void OnVersionClick(object sender, EventArgs e)
        {
            if (_busy) return;
            string ver = (string)((Button)sender).Tag;

            string exist = Program.GetInstalledOffice();
            if (!string.IsNullOrEmpty(exist))
            {
                DialogResult r = MessageBox.Show(this,
                    "检测到这台电脑已经装了 Office（" + exist + "）。\r\n\r\n再装一遍可能失败，或者两个版本打架。\r\n建议先卸载旧版（首页有「卸载旧Office教程」）。\r\n\r\n仍要继续安装 Office " + ver + " 吗？",
                    "已经装过 Office", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (r != DialogResult.Yes) return;
            }
            else
            {
                DialogResult r = MessageBox.Show(this,
                    "开始安装 Office " + ver + " 专业增强版？\r\n\r\n只装 Word、Excel、PowerPoint、Access 四个程序，装完自动激活。\r\n需要联网，大约 5~20 分钟。",
                    "确认安装", MessageBoxButtons.OKCancel, MessageBoxIcon.Information);
                if (r != DialogResult.OK) return;
            }

            StartInstall(ver);
        }

        private void SetBusy(bool busy)
        {
            _busy = busy;
            foreach (Button b in _btns) b.Enabled = !busy;
            Cursor = busy ? Cursors.AppStarting : Cursors.Default;
        }

        private void SetStatus(string text)
        {
            _status.BackColor = Color.Transparent;
            _status.ForeColor = Color.FromArgb(51, 65, 85);
            _status.Text = text;
            Application.DoEvents();
        }

        private void SetSuccess(string text)
        {
            _status.BackColor = Color.FromArgb(220, 252, 231);
            _status.ForeColor = Color.FromArgb(22, 101, 52);
            _status.Font = new Font("Microsoft YaHei", 10.5f, FontStyle.Bold);
            _status.Text = text;
            Application.DoEvents();
        }

        private void StartInstall(string ver)
        {
            SetBusy(true);
            try
            {
                SetStatus("正在下载并安装 Office " + ver + " …\r\n一般 5~20 分钟，请不要关闭这个窗口。");
                bool ok = Program.DoInstall(ver, delegate(string s) { }, delegate(string s) { SetStatus(s); });
                if (!ok)
                {
                    SetBusy(false);
                    SetStatus("安装没有成功。");
                    MessageBox.Show(this,
                        "安装没有成功。\r\n\r\n常见原因：\r\n· 网络中断或下载失败 → 换个网络重试；\r\n· 电脑上已有别的 Office 版本 → 先卸载旧版；\r\n· 之前装过 32 位 / 64 位混着装 → 先清理再装。",
                        "安装失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                Program.CloseOfficeDoneWindow(delegate(string s) { });
                SetSuccess("激活成功：Office " + ver + " 已经装好并激活。");
                SetBusy(false);
                MessageBox.Show(this,
                    "Office " + ver + " 专业增强版已经装好，并且已经激活。\r\n\r\n建议重启一次电脑，然后打开 Word 看看。",
                    "安装完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                Close();
            }
            catch (Exception ex)
            {
                SetBusy(false);
                SetStatus("出错了：" + ex.Message);
                MessageBox.Show(this, "出错了：\r\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
