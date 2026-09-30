// ============================================================
//  自动校时 (全新重写版) v1.4
//  ------------------------------------------------------------
//  功能：
//    - 从 HTTP 时间服务器读取 Date 响应头，校准本机系统时间
//      (兼容既有的 HYzdjs.ini 配置格式)
//    - 时间服务器为列表：当前服务器连接失败自动切换下一个
//      (内置 授时中心/阿里云/百度 等, INI 键 fuwuqi_list 可自定义, | 分隔)
//    - 带 auto 参数启动 = 开机自启(配合 Startup 快捷方式)
//    - "启动时隐藏界面"勾上后, 不论开机自启还是双击打开都直接隐藏进托盘
//    - 单实例：重复启动会把已运行实例的窗口唤到前台
//    - 托盘图标：双击打开窗口，右键菜单仅"退出"
//    - "本机时间 / 标准时间"上下对照显示(每 0.5 秒走秒)
//    - "获取时间" = 只测网络标准时间不改动系统;
//      "立即校准" = 测标准时间并按容许误差校准系统时间;
//      校准遇权限不足时自动弹出管理员授权(UAC), 由提权实例完成
//    - 底栏实时显示"时间误差"(校准前测得的网络时间差)
//    - 可选定时校准 / 校准后自动退出
//  v1.2 变更：
//    - 服务器列表 + 连接失败自动切换(INI 新增可选键 fuwuqi_list)
//    - 界面文字"校时"统一改为"校准"
//    - "auto 启动时隐藏"改为"启动时隐藏界面"(语义对齐原版: 双击也隐藏)
//    - 手动校准权限不足 → 自动弹出 UAC, 提权实例校准完自动退出
//  v1.3 变更：
//    - "保存设置"按钮取消: 选项勾选/修改即自动保存(状态栏提示, 不弹窗)
//    - 首次运行默认显示窗口: "启动时隐藏界面""校准后自动退出"默认不勾
//    - "间隔(分钟)"输入框移到"定时校准"正下方, 归属一目了然
//  v1.3.1 变更：
//    - 补上程序图标(exe 文件/标题栏/托盘统一), 底部说明文字拆两行不被状态栏挡住
//  v1.3.2 变更：
//    - 修自动校准权限不足时的"静默失败": 开机/定时自动场景改不了时间也气泡提醒
//  v1.3.3 变更：
//    - 手动校准提权(UAC)不再阻塞界面, 状态栏每阶段更新
//      (原先 UAC 确认后永远停留在"正在弹出授权(UAC)...")
//    - 提权实例校准完成后通知主实例, 自动重新测量刷新时间显示
//    - SetLocalTime 后读回验证是否真生效(防其他软件回滚导致"假成功")
//  v1.3.4 变更(Win7 老运行时兼容):
//    - 弃用 .NET 4.6+ 才有的 string.Format(IFormatProvider,String,Object) 重载,
//      误差格式统一走 Cfg.FmtErr(字符串拼接 + ToString, .NET 2.0 即可用)
//  v1.4 变更：
//    - 新增"开机自动启动"勾选(选项区第一项): 勾选即写 HKCU Run 键,
//      取消即删除, 无需管理员; exe 挪位置后启动自动修正注册路径(独立性)
//    - 四项全开(开机自启+自动校准+自动退出+隐藏) = 开机后台校准气泡提示后自退
//    - 日志: 每次启动追加分割线; 有效期 7 天, 启动时清掉过期内容
//  编译：build.bat (使用 Windows 自带 .NET Framework 编译器，无需安装)
//  语法级别：C# 5 (兼容系统自带 csc.exe)
// ============================================================
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace AutoTime
{
    // ---------------- Win32 API ----------------
    internal static class Native
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        public static extern uint GetPrivateProfileString(string section, string key, string def, StringBuilder ret, uint size, string file);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        public static extern bool WritePrivateProfileString(string section, string key, string val, string file);

        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool SetLocalTime(ref SYSTEMTIME st);

        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("kernel32.dll")]
        private static extern IntPtr GetCurrentProcess();

        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool OpenProcessToken(IntPtr proc, uint access, out IntPtr token);

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool LookupPrivilegeValue(string system, string name, out LUID luid);

        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool AdjustTokenPrivileges(IntPtr token, bool disableAll, ref TOKEN_PRIVILEGES newState, uint len, IntPtr prev, IntPtr retLen);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr h);

        [StructLayout(LayoutKind.Sequential)]
        public struct SYSTEMTIME
        {
            public ushort wYear;
            public ushort wMonth;
            public ushort wDayOfWeek;
            public ushort wDay;
            public ushort wHour;
            public ushort wMinute;
            public ushort wSecond;
            public ushort wMilliseconds;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct LUID { public uint LowPart; public int HighPart; }

        [StructLayout(LayoutKind.Sequential)]
        public struct TOKEN_PRIVILEGES { public uint Count; public LUID Luid; public uint Attr; }

        // 修改系统时间需要启用 SeSystemtimePrivilege
        public static bool EnableSystemTimePrivilege()
        {
            IntPtr token;
            if (!OpenProcessToken(GetCurrentProcess(), 0x28, out token)) return false; // TOKEN_ADJUST_PRIVILEGES|TOKEN_QUERY
            try
            {
                LUID luid;
                if (!LookupPrivilegeValue(null, "SeSystemtimePrivilege", out luid)) return false;
                TOKEN_PRIVILEGES tp = new TOKEN_PRIVILEGES();
                tp.Count = 1;
                tp.Luid = luid;
                tp.Attr = 0x2; // SE_PRIVILEGE_ENABLED
                // 注意: 即使账户没有该特权, AdjustTokenPrivileges 也可能返回 true,
                // 此时 GetLastError=1300(ERROR_NOT_ALL_ASSIGNED), 必须再判错误码
                bool ok = AdjustTokenPrivileges(token, false, ref tp, 0, IntPtr.Zero, IntPtr.Zero);
                return ok && Marshal.GetLastWin32Error() == 0; // ERROR_SUCCESS
            }
            finally { CloseHandle(token); }   // 句柄必须关: 此前每校时一次漏一个
        }
    }

    // ---------------- 配置 / 日志 ----------------
    internal static class Cfg
    {
        public static string Server = "http://www.ntsc.ac.cn";
        public static List<string> ServerList = new List<string>(new string[] {
            "http://www.ntsc.ac.cn", "http://www.aliyun.com", "http://www.baidu.com", "http://www.qq.com" });
        public static bool AutoSync = true;        // 自动校时
        public static bool AutoExit = false;       // 自动退出(v1.3 起默认关: 首次运行显示窗口不退出)
        public static bool HideOnStart = false;    // 启动时隐藏界面(v1.3 起默认关)
        public static bool IntervalSync = false;   // 是否间隔
        public static int IntervalMinutes = 60;    // 间隔分钟(可选键,默认60)
        public static double ToleranceSec = 2.0;   // 容许误差秒(可选键,默认2)
        public static bool RunOnStartup = false;   // 开机自动启动(v1.4, 写 HKCU Run 键)

        public static readonly string IniPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "HYzdjs.ini");
        public static readonly string LogPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "HYzdjs.log");

        public static bool IsOn(string v)
        {
            v = (v == null ? "" : v.Trim()).ToLower();
            return v == "是" || v == "1" || v == "开" || v == "true" || v == "yes" || v == "on";
        }

        static string Get(string key, string def)
        {
            StringBuilder sb = new StringBuilder(2048);
            Native.GetPrivateProfileString("自动校时", key, def, sb, 2048, IniPath);
            return sb.ToString();
        }

        public static void Load()
        {
            if (!File.Exists(IniPath)) CreateDefault();
            Server = Get("fuwuqi", Server).Trim();
            // 服务器列表(可选键 fuwuqi_list, | 分隔); 没写就用内置默认
            List<string> lst = new List<string>();
            foreach (string s in Get("fuwuqi_list", "").Split('|'))
            {
                string sv = s.Trim();
                if (sv.Length > 0) lst.Add(sv);
            }
            if (lst.Count > 0) ServerList = lst;
            if (Server.Length > 0 && !ServerList.Contains(Server)) ServerList.Insert(0, Server);
            AutoSync = IsOn(Get("自动校时", "是"));
            AutoExit = IsOn(Get("自动退出", "否"));
            HideOnStart = IsOn(Get("隐藏", "否"));
            IntervalSync = IsOn(Get("是否间隔", "否"));
            RunOnStartup = IsOn(Get("开机自启", "否"));
            int m;
            if (int.TryParse(Get("间隔分钟", "60"), out m) && m >= 1 && m <= 10080) IntervalMinutes = m;
            double tol;
            if (double.TryParse(Get("容许误差秒", "2"), NumberStyles.Float, CultureInfo.InvariantCulture, out tol) && tol > 0 && tol <= 3600) ToleranceSec = tol;
            Log("配置: fuwuqi=" + Server
                + " 服务器列表=" + ServerList.Count + "个"
                + " 自动校时=" + AutoSync
                + " 自动退出=" + AutoExit
                + " 隐藏=" + HideOnStart
                + " 是否间隔=" + IntervalSync
                + " 间隔分钟=" + IntervalMinutes
                + " 容许误差秒=" + ToleranceSec.ToString(CultureInfo.InvariantCulture));
        }

        public static void Save()
        {
            Native.WritePrivateProfileString("自动校时", "自动校时", AutoSync ? "是" : "否", IniPath);
            Native.WritePrivateProfileString("自动校时", "自动退出", AutoExit ? "是" : "否", IniPath);
            Native.WritePrivateProfileString("自动校时", "隐藏", HideOnStart ? "是" : "否", IniPath);
            Native.WritePrivateProfileString("自动校时", "是否间隔", IntervalSync ? "是" : "否", IniPath);
            Native.WritePrivateProfileString("自动校时", "开机自启", RunOnStartup ? "是" : "否", IniPath);
            Native.WritePrivateProfileString("自动校时", "间隔分钟", IntervalMinutes.ToString(CultureInfo.InvariantCulture), IniPath);
            Native.WritePrivateProfileString("自动校时", "容许误差秒", ToleranceSec.ToString(CultureInfo.InvariantCulture), IniPath);
            Native.WritePrivateProfileString("自动校时", "fuwuqi", Server, IniPath);
            Native.WritePrivateProfileString("自动校时", "fuwuqi_list", string.Join("|", ServerList.ToArray()), IniPath);
        }

        public static void CreateDefault()
        {
            try
            {
                File.WriteAllText(IniPath,
                    "[自动校时]\r\n自动校时=是\r\n自动退出=否\r\n隐藏=否\r\n是否间隔=否\r\n开机自启=否\r\nfuwuqi=http://www.ntsc.ac.cn\r\n",
                    Encoding.GetEncoding(936));
                Log("未找到 INI, 已创建默认配置");
            }
            catch (Exception ex) { Log("创建默认 INI 失败: " + ex.Message); }
        }

        public static void Log(string msg)
        {
            try
            {
                if (File.Exists(LogPath) && new FileInfo(LogPath).Length > 2 * 1024 * 1024) TrimLogFile();
                File.AppendAllText(LogPath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + msg + "\r\n", Encoding.UTF8);
            }
            catch { }
        }

        // 每次启动: 追加开机分割线(本身以日期前缀开头, 便于过期清理统一解析)
        public static void LogDivider()
        {
            try
            {
                File.AppendAllText(LogPath,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  ========== 程序启动(开机/运行) ==========\r\n",
                    Encoding.UTF8);
            }
            catch { }
        }

        // 日志有效期 7 天: 启动时清掉 7 天前的旧内容(前面过期删除, 后面保留补上)
        public static void Maintain()
        {
            try
            {
                if (!File.Exists(LogPath)) return;
                string[] lines = File.ReadAllLines(LogPath, Encoding.UTF8);
                DateTime cutoff = DateTime.Now.AddDays(-7);
                int firstKeep = lines.Length;   // 默认全部过期
                DateTime cur = DateTime.MinValue;
                for (int i = 0; i < lines.Length; i++)
                {
                    string s = lines[i].TrimStart();
                    DateTime d;
                    // 记录行/分割线行都以 "yyyy-MM-dd HH:mm:ss" 开头; 堆栈等续行跟随上一条日期
                    if (s.Length >= 19 && DateTime.TryParseExact(s.Substring(0, 19),
                        "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out d))
                        cur = d;
                    if (cur >= cutoff) { firstKeep = i; break; }
                }
                if (firstKeep > 0)
                {
                    string[] keep = new string[lines.Length - firstKeep];
                    Array.Copy(lines, firstKeep, keep, 0, keep.Length);
                    File.WriteAllLines(LogPath, keep, Encoding.UTF8);
                }
            }
            catch { }
        }

        // 超大日志兜底: 删掉前一半行(7 天清理后一般到不了这里)
        static void TrimLogFile()
        {
            try
            {
                string[] lines = File.ReadAllLines(LogPath, Encoding.UTF8);
                if (lines.Length < 4) { File.Delete(LogPath); return; }
                string[] keep = new string[lines.Length / 2];
                Array.Copy(lines, lines.Length / 2, keep, 0, keep.Length);
                File.WriteAllLines(LogPath, keep, Encoding.UTF8);
            }
            catch { }
        }

        // ---------- 开机自启(HKCU Run 键, 无需管理员; 以 INI 为准, exe 挪位置后启动即自动修正) ----------
        public static string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
        public static string RunValueName = "自动校时";

        public static string ExpectedRunValue()
        {
            return "\"" + Application.ExecutablePath + "\" /auto";
        }

        public static void ApplyRunOnStartup()
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(RunKeyPath, true))
                {
                    if (k == null) return;
                    if (RunOnStartup)
                    {
                        object v = k.GetValue(RunValueName);
                        if (v == null || v.ToString() != ExpectedRunValue())
                        {
                            k.SetValue(RunValueName, ExpectedRunValue());
                            Log("开机自启: 已注册(路径=" + Application.ExecutablePath + ")");
                        }
                    }
                    else
                    {
                        if (k.GetValue(RunValueName) != null)
                        {
                            k.DeleteValue(RunValueName, false);
                            Log("开机自启: 已取消注册");
                        }
                    }
                }
            }
            catch (Exception ex) { Log("开机自启注册表操作失败: " + ex.Message); }
        }

        // 误差格式化助手(+0.123 / -0.456):
        // v1.3.4: 不再用 string.Format(InvariantCulture, 格式, 单参数) —— 该重载是
        // .NET 4.6+ 才有的, 4.8 编译器会优先绑定它, 导致 Win7+4.5.2 运行时抛
        // MethodNotFound, 界面永远卡在"正在校准..."。改为纯字符串拼接(2.0 兼容)
        public static string FmtErr(double e)
        {
            return (e >= 0 ? "+" : "-") + Math.Abs(e).ToString("0.000", CultureInfo.InvariantCulture);
        }
    }

    // ---------------- 校准核心(独立静态类, 提权实例也复用) ----------------
    internal static class SyncEngine
    {
        public class SyncResult
        {
            public bool HttpOk;
            public double ErrSec;
            public bool Adjusted;
            public bool PrivFail;    // 尝试校准但因权限失败(触发手动提权流程)
            public string Fail;
            public DateTime NetUtc;
            public DateTime CapUtc;
        }

        // 服务器顺序: 当前选中的在前, 列表其余跟随; 某家连不上自动换下一家
        public static SyncResult DoSync(bool allowAdjust)
        {
            List<string> order = new List<string>();
            string cur = Cfg.Server == null ? "" : Cfg.Server.Trim();
            if (cur.Length > 0) order.Add(cur);
            foreach (string s in Cfg.ServerList)
            {
                string t = s == null ? "" : s.Trim();
                if (t.Length > 0 && !order.Contains(t)) order.Add(t);
            }

            SyncResult last = null;
            string errs = "";
            for (int i = 0; i < order.Count; i++)
            {
                SyncResult r = TryServer(order[i], allowAdjust);
                if (r.HttpOk) return r;
                if (errs.Length > 0) errs += "; ";
                errs += order[i] + ": " + r.Fail;
                last = r;
                if (i < order.Count - 1) Cfg.Log("服务器 " + order[i] + " 失败(" + r.Fail + "), 自动切换下一个");
            }
            if (last == null) last = new SyncResult();
            last.Fail = "全部服务器失败(" + errs + ")";
            Cfg.Log("校准失败: " + last.Fail);
            return last;
        }

        static SyncResult TryServer(string url, bool allowAdjust)
        {
            SyncResult r = new SyncResult();
            try
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "GET";
                req.Timeout = 10000;
                req.ReadWriteTimeout = 10000;
                Stopwatch sw = Stopwatch.StartNew();
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                {
                    sw.Stop();
                    string ds = resp.Headers["Date"];
                    if (string.IsNullOrEmpty(ds)) { r.Fail = "服务器未返回 Date 头"; return r; }
                    DateTime srvUtc;
                    if (!DateTime.TryParseExact(ds, "r", CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out srvUtc)
                        && !DateTime.TryParse(ds, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out srvUtc))
                    {
                        r.Fail = "Date 头解析失败: " + ds;
                        return r;
                    }
                    // 半程延迟补偿: 服务器时间 ≈ Date 头 + 往返耗时/2
                    DateTime netUtc = srvUtc + TimeSpan.FromTicks(sw.Elapsed.Ticks / 2);
                    DateTime nowUtc = DateTime.UtcNow;
                    r.ErrSec = (nowUtc - netUtc).TotalSeconds;  // 正=本机快, 负=本机慢
                    r.NetUtc = netUtc;
                    r.CapUtc = DateTime.UtcNow;
                    r.HttpOk = true;
                    Cfg.Log(string.Format(CultureInfo.InvariantCulture,
                        "校准: 服务器={0} 往返={1}ms 网络时间={2} 误差={3:+0.000;-0.000}秒",
                        resp.ResponseUri, sw.ElapsedMilliseconds,
                        netUtc.ToLocalTime().ToString("yyyy-MM-dd HH:mm:ss"), r.ErrSec));

                    if (allowAdjust && Math.Abs(r.ErrSec) > Cfg.ToleranceSec)
                    {
                        DateTime local = netUtc.ToLocalTime();
                        Native.SYSTEMTIME st = new Native.SYSTEMTIME();
                        st.wYear = (ushort)local.Year;
                        st.wMonth = (ushort)local.Month;
                        st.wDay = (ushort)local.Day;
                        st.wDayOfWeek = (ushort)local.DayOfWeek;
                        st.wHour = (ushort)local.Hour;
                        st.wMinute = (ushort)local.Minute;
                        st.wSecond = (ushort)local.Second;
                        st.wMilliseconds = (ushort)local.Millisecond;
                        Native.EnableSystemTimePrivilege();
                        bool ok = Native.SetLocalTime(ref st);
                        if (!ok) { Native.SetLocalTime(ref st); ok = Native.SetLocalTime(ref st); } // MSDN 建议连调两次
                        // v1.3.3: 验证设置真的生效——实测出现过 SetLocalTime 返回"成功"
                        // 但系统钟根本没变的情况(被其他软件立即改回/设置无效),
                        // 写完后立即读回, 正常残余误差<1秒, 仍差>30秒即判定未生效
                        if (ok)
                        {
                            double resid = Math.Abs((DateTime.UtcNow - netUtc).TotalSeconds);
                            if (resid > 30)
                            {
                                Cfg.Log("警告: SetLocalTime 返回成功, 但系统时间仍差 " + resid.ToString("0.0", CultureInfo.InvariantCulture) + " 秒, 再试一次");
                                ok = Native.SetLocalTime(ref st);
                                resid = Math.Abs((DateTime.UtcNow - netUtc).TotalSeconds);
                                if (resid > 30)
                                {
                                    ok = false;
                                    r.Fail = "时间设置未生效: 系统钟校准后又偏离 " + resid.ToString("0.0", CultureInfo.InvariantCulture) + " 秒, 可能同时运行了其他校时/同步软件在改回时间";
                                    Cfg.Log("SetLocalTime 两次写入均未生效, 判定校准失败: " + r.Fail);
                                }
                            }
                        }
                        r.Adjusted = ok;
                        r.PrivFail = !ok;
                        Cfg.Log(ok ? "已校准系统时间" : "校准失败: " + (r.Fail ?? "无权限修改系统时间(需管理员)"));
                        if (!ok && r.Fail == null) r.Fail = "测得误差 " + r.ErrSec.ToString("+0.000;-0.000", CultureInfo.InvariantCulture) + " 秒, 但修改时间需要管理员权限";
                    }
                }
            }
            catch (Exception ex)
            {
                r.Fail = ex.Message;
            }
            return r;
        }
    }

    // ---------------- 主窗体 ----------------
    internal class MainForm : Form
    {
        public const string MutexName = @"Local\HyZdjsV2_AutoTime_Mutex";
        public const string ShowEventName = @"Local\HyZdjsV2_AutoTime_ShowEvent";
        public const string SyncedEventName = @"Local\HyZdjsV2_AutoTime_Synced"; // 提权实例校准完成通知

        bool hiddenMode;
        bool quiting;
        bool uiReady;            // Init 完成后为 true; 之前勾选状态变化不触发自动保存
        NotifyIcon tray;
        ComboBox cbServer;
        TextBox tbLocal, tbNet;
        Button btnSync, btnGet;
        CheckBox cbAuto, cbExit, cbHide, cbInterval, cbRun;
        TextBox tbMin;
        Label lblErr;
        System.Windows.Forms.Timer intervalTimer;
        System.Windows.Forms.Timer clockTimer;
        DateTime netBaseUtc;     // 最近一次测得的服务器标准时间(UTC)
        DateTime netBaseCapUtc;  // 该次测量的本机 UTC 时刻(之后按它推算标准时间走动)
        bool hasNetTime;

        public MainForm(bool hidden)
        {
            hiddenMode = hidden;

            Text = "自动校时";
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(450, 382);
            Font = new Font("微软雅黑", 9F);
            // 优先用 exe 内嵌图标(win32icon), 保证文件/标题栏/托盘一致; 取不到再用运行时绘制兜底
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); }
            catch { Icon = MakeIcon(); }

            // -- 双时间显示(对照旧版 v3.6 的上下两行) --
            Label l0 = new Label();
            l0.Text = "本机时间:";
            l0.Location = new Point(18, 20);
            l0.AutoSize = true;

            tbLocal = new TextBox();
            tbLocal.Location = new Point(100, 16);
            tbLocal.Width = 320;
            tbLocal.ReadOnly = true;

            Label l0b = new Label();
            l0b.Text = "标准时间:";
            l0b.Location = new Point(18, 50);
            l0b.AutoSize = true;

            tbNet = new TextBox();
            tbNet.Location = new Point(100, 46);
            tbNet.Width = 320;
            tbNet.ReadOnly = true;

            // -- 操作按钮行(保存设置已取消: 勾选即自动保存) --
            btnSync = new Button();
            btnSync.Text = "立即校准";
            btnSync.Location = new Point(100, 80);
            btnSync.Size = new Size(144, 30);
            btnSync.Click += OnManualSync;

            btnGet = new Button();
            btnGet.Text = "获取时间";
            btnGet.Location = new Point(256, 80);
            btnGet.Size = new Size(144, 30);
            btnGet.Click += OnGetTime;

            // -- 时间服务器(下拉列表, 可手输) --
            Label lS = new Label();
            lS.Text = "时间服务器:";
            lS.Location = new Point(18, 126);
            lS.AutoSize = true;

            cbServer = new ComboBox();
            cbServer.Location = new Point(100, 121);
            cbServer.Width = 320;
            cbServer.DropDownStyle = ComboBoxStyle.DropDown;
            foreach (string s in Cfg.ServerList) cbServer.Items.Add(s);
            cbServer.Text = Cfg.Server;

            // -- 选项区(三行) --
            GroupBox gb = new GroupBox();
            gb.Text = "选项";
            gb.Location = new Point(18, 158);
            gb.Size = new Size(414, 140);

            // v1.4: "开机自动启动"放第一, 其余顺延(3 行 2 列)
            cbRun = new CheckBox();
            cbRun.Text = "开机自动启动";
            cbRun.Location = new Point(16, 24);
            cbRun.AutoSize = true;

            cbAuto = new CheckBox();
            cbAuto.Text = "启动后自动校准";
            cbAuto.Location = new Point(200, 24);
            cbAuto.AutoSize = true;

            cbExit = new CheckBox();
            cbExit.Text = "校准后自动退出";
            cbExit.Location = new Point(16, 52);
            cbExit.AutoSize = true;

            cbHide = new CheckBox();
            cbHide.Text = "启动时隐藏界面";
            cbHide.Location = new Point(200, 52);
            cbHide.AutoSize = true;

            cbInterval = new CheckBox();
            cbInterval.Text = "定时校准";
            cbInterval.Location = new Point(16, 80);
            cbInterval.AutoSize = true;

            // 间隔输入框放在"定时校准"正下方, 归属清晰
            Label l2 = new Label();
            l2.Text = "间隔(分钟):";
            l2.Location = new Point(30, 108);
            l2.AutoSize = true;

            tbMin = new TextBox();
            tbMin.Location = new Point(114, 104);
            tbMin.Width = 44;

            gb.Controls.Add(cbRun);
            gb.Controls.Add(cbAuto);
            gb.Controls.Add(cbExit);
            gb.Controls.Add(cbHide);
            gb.Controls.Add(cbInterval);
            gb.Controls.Add(l2);
            gb.Controls.Add(tbMin);

            // 勾选/修改即自动保存(不弹窗)
            cbRun.CheckedChanged += delegate { AutoSave(); };
            cbAuto.CheckedChanged += delegate { AutoSave(); };
            cbExit.CheckedChanged += delegate { AutoSave(); };
            cbHide.CheckedChanged += delegate { AutoSave(); };
            cbInterval.CheckedChanged += delegate { AutoSave(); };
            tbMin.LostFocus += delegate { AutoSave(); };
            cbServer.LostFocus += delegate { AutoSave(); };

            Label l3 = new Label();
            l3.Text = "说明: 选项改动即自动保存; 服务器连不上自动换下一个;";
            l3.Location = new Point(20, 304);
            l3.AutoSize = true;
            l3.ForeColor = Color.Gray;

            Label l4 = new Label();
            l4.Text = "手动校准需要管理员时会弹出授权(UAC)";
            l4.Location = new Point(20, 324);
            l4.AutoSize = true;
            l4.ForeColor = Color.Gray;

            lblErr = new Label();
            lblErr.Dock = DockStyle.Bottom;
            lblErr.Height = 30;
            lblErr.TextAlign = ContentAlignment.MiddleCenter;
            lblErr.BackColor = Color.FromArgb(245, 246, 248);
            lblErr.Text = "就绪";

            Controls.Add(l0);
            Controls.Add(tbLocal);
            Controls.Add(l0b);
            Controls.Add(tbNet);
            Controls.Add(btnSync);
            Controls.Add(btnGet);
            Controls.Add(lS);
            Controls.Add(cbServer);
            Controls.Add(gb);
            Controls.Add(l3);
            Controls.Add(l4);
            Controls.Add(lblErr);
            AcceptButton = btnSync;

            // 托盘图标: 双击打开窗口, 右键菜单仅"退出"
            ContextMenuStrip menu = new ContextMenuStrip();
            menu.Items.Add("退出", null, delegate { ExitApp(); });
            tray = new NotifyIcon();
            tray.Icon = Icon;
            tray.Text = "自动校时";
            tray.ContextMenuStrip = menu;
            tray.Visible = true;
            tray.DoubleClick += delegate { ShowWindow(); };

            FormClosing += OnFormClosing;
        }

        // 初始化(不依赖窗口显示, 隐藏模式也执行)
        public void Init()
        {
            object h = Handle; // 强制创建窗口句柄(隐藏模式不 Show 但托盘/线程回发需要)

            cbServer.Text = Cfg.Server;
            cbRun.Checked = Cfg.RunOnStartup;
            cbAuto.Checked = Cfg.AutoSync;
            cbExit.Checked = Cfg.AutoExit;
            cbHide.Checked = Cfg.HideOnStart;
            cbInterval.Checked = Cfg.IntervalSync;
            tbMin.Text = Cfg.IntervalMinutes.ToString(CultureInfo.InvariantCulture);

            // 0.5 秒走秒时钟: 本机时间始终刷新, 标准时间按最近测量基点推算
            clockTimer = new System.Windows.Forms.Timer();
            clockTimer.Interval = 500;
            clockTimer.Tick += delegate { UpdateClocks(); };
            clockTimer.Start();
            UpdateClocks();

            if (hiddenMode)
            {
                Opacity = 0;
                ShowInTaskbar = false;
            }
            Cfg.Log("启动: 模式=" + (hiddenMode ? "隐藏界面(进托盘)" : "显示窗口"));
            lblErr.Text = hiddenMode ? "已在托盘后台运行, 双击托盘图标可打开窗口" : "就绪";
            if (hiddenMode) Balloon("自动校时已在托盘运行: 双击图标打开窗口, 右键图标退出", ToolTipIcon.Info, 2000);

            if (Cfg.AutoSync)
            {
                Thread th = new Thread(FirstSyncLoop);
                th.IsBackground = true;
                th.Start();
            }
            if (Cfg.IntervalSync) StartIntervalTimer();

            // 监听"唤出"事件(单实例: 第二实例 Set 此事件把本窗口唤到前台)
            Thread ev = new Thread(ListenShowEvent);
            ev.IsBackground = true;
            ev.Start();

            // 监听"提权实例校准完成"事件(UAC 确认后自动刷新本窗口显示)
            Thread ev2 = new Thread(ListenSyncedEvent);
            ev2.IsBackground = true;
            ev2.Start();

            uiReady = true; // 初始化完成, 之后界面改动才触发自动保存
        }

        // 每 0.5 秒刷新两行时间
        void UpdateClocks()
        {
            tbLocal.Text = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            if (hasNetTime)
            {
                DateTime net = netBaseUtc + (DateTime.UtcNow - netBaseCapUtc);
                tbNet.Text = net.ToLocalTime().ToString("yyyy-MM-dd HH:mm:ss");
                tbNet.ForeColor = Color.Black;
            }
            else
            {
                tbNet.Text = "点击[获取时间]或[立即校准]后显示";
                tbNet.ForeColor = Color.Gray;
            }
        }

        Icon MakeIcon()
        {
            Bitmap b = new Bitmap(32, 32);
            Graphics g = Graphics.FromImage(b);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (SolidBrush face = new SolidBrush(Color.FromArgb(28, 84, 158)))
                g.FillEllipse(face, 1, 1, 30, 30);
            using (Pen edge = new Pen(Color.White, 2f))
                g.DrawEllipse(edge, 2, 2, 28, 28);
            using (Pen tick = new Pen(Color.White, 2f))
            {
                g.DrawLine(tick, 16, 4, 16, 8);
                g.DrawLine(tick, 16, 24, 16, 28);
                g.DrawLine(tick, 4, 16, 8, 16);
                g.DrawLine(tick, 24, 16, 28, 16);
            }
            using (Pen minute = new Pen(Color.White, 2.5f))
                g.DrawLine(minute, 16, 16, 16, 9);   // 分针指12
            using (Pen hour = new Pen(Color.Orange, 2f))
                g.DrawLine(hour, 16, 16, 22, 16);    // 时针指3
            g.Dispose();
            // 取内嵌图标失败时的运行时兜底; GetHicon 已复制出独立 HICON
            return Icon.FromHandle(b.GetHicon());
        }

        void StartIntervalTimer()
        {
            if (intervalTimer != null)
            {
                intervalTimer.Stop();
                intervalTimer.Dispose();
            }
            intervalTimer = new System.Windows.Forms.Timer();
            intervalTimer.Interval = Math.Max(1, Cfg.IntervalMinutes) * 60000;
            intervalTimer.Tick += delegate
            {
                Thread th = new Thread(delegate() { SyncAndReport(false); });
                th.IsBackground = true;
                th.Start();
            };
            intervalTimer.Start();
            Cfg.Log("定时校准已启动: 每 " + Cfg.IntervalMinutes + " 分钟");
        }

        void ListenShowEvent()
        {
            try
            {
                EventWaitHandle ev = EventWaitHandle.OpenExisting(ShowEventName);
                while (ev.WaitOne())
                {
                    BeginInvoke((Action)delegate { ShowWindow(); });
                }
            }
            catch (Exception ex) { Cfg.Log("唤出监听异常: " + ex.Message); }
        }

        // 提权实例校准完成后 Set 命名事件, 本实例收到即重新测量并刷新显示
        // (UAC 确认后主窗口不再纹丝不动: 本机时间随系统钟跳对, 标准时间/误差同步刷新)
        void ListenSyncedEvent()
        {
            try
            {
                EventWaitHandle ev = EventWaitHandle.OpenExisting(SyncedEventName);
                while (ev.WaitOne())
                {
                    BeginInvoke((Action)delegate { RefreshAfterElevated(); });
                }
            }
            catch (Exception ex) { Cfg.Log("校准完成监听异常: " + ex.Message); }
        }

        void RefreshAfterElevated()
        {
            SetErr("管理员实例已完成校准, 正在刷新时间显示...", Color.Black);
            Thread th = new Thread(delegate()
            {
                SyncEngine.SyncResult r = SyncEngine.DoSync(false);
                BeginInvoke((Action)delegate
                {
                    if (r.HttpOk)
                    {
                        ApplyNetTime(r);
                        SetErr("管理员实例已校准, 当前误差 " + Cfg.FmtErr(r.ErrSec) + " 秒", Color.Green);
                    }
                    else
                        SetErr("管理员实例已校准, 刷新测量失败: " + r.Fail, Color.OrangeRed);
                });
            });
            th.IsBackground = true;
            th.Start();
        }

        void ShowWindow()
        {
            if (!Visible)
            {
                ShowInTaskbar = true;
                Opacity = 1;
                Show();
                WindowState = FormWindowState.Normal;
            }
            Activate();
            Native.SetForegroundWindow(Handle);
        }

        void OnFormClosing(object sender, FormClosingEventArgs e)
        {
            // 点 X = 最小化到托盘(退出请走托盘右键菜单)
            // 注意: 气泡通知必须 try/catch —— 托盘不可用时抛异常会逃出本处理器,
            // 导致 e.Cancel 失效、窗体真关闭、整个进程退出
            // (外部程序发 WM_CLOSE 会被 WinForms 分类为 TaskManagerClosing, 走真关闭, 属预期)
            if (e.CloseReason == CloseReason.UserClosing && !quiting)
            {
                Cfg.Log("点X关闭: 已最小化到托盘(" + e.CloseReason + ")");
                e.Cancel = true;
                Hide();
                Balloon("已最小化到托盘: 双击图标打开窗口, 右键图标退出", ToolTipIcon.Info, 2000);
            }
        }

        // 托盘气泡通知(托盘不可用/会话异常时静默降级, 绝不让异常外逃)
        void Balloon(string text, ToolTipIcon icon, int ms)
        {
            try { tray.ShowBalloonTip(ms, "自动校时", text, icon); }
            catch (Exception ex) { Cfg.Log("气泡通知失败: " + ex.Message); }
        }

        void ExitApp()
        {
            quiting = true;
            Cfg.Log("用户退出");
            tray.Visible = false;
            Application.Exit();
        }

        // 勾选/修改即保存(不弹窗, 状态栏提示); Init 期间的程序化赋值不触发
        void AutoSave()
        {
            if (!uiReady || quiting) return;
            try
            {
                string sv = cbServer.Text.Trim();
                if (sv.Length == 0) { SetErr("服务器地址不能为空(未保存)", Color.Red); return; }
                Cfg.Server = sv;
                List<string> nl = new List<string>();
                nl.Add(sv);
                foreach (object it in cbServer.Items)
                {
                    string t = it.ToString().Trim();
                    if (t.Length > 0 && !nl.Contains(t)) nl.Add(t);
                }
                Cfg.ServerList = nl;
                Cfg.RunOnStartup = cbRun.Checked;
                Cfg.AutoSync = cbAuto.Checked;
                Cfg.AutoExit = cbExit.Checked;
                Cfg.HideOnStart = cbHide.Checked;
                Cfg.IntervalSync = cbInterval.Checked;
                int m;
                if (int.TryParse(tbMin.Text.Trim(), out m) && m >= 1 && m <= 10080) Cfg.IntervalMinutes = m;
                else tbMin.Text = Cfg.IntervalMinutes.ToString(CultureInfo.InvariantCulture);
                Cfg.Save();
                Cfg.ApplyRunOnStartup(); // 勾选即注册/取消开机自启(HKCU, 无需管理员)
                if (Cfg.IntervalSync) StartIntervalTimer();
                else if (intervalTimer != null) { intervalTimer.Stop(); intervalTimer.Dispose(); intervalTimer = null; }
                Cfg.Log("已自动保存: 服务器列表=" + nl.Count + "个 开机自启=" + Cfg.RunOnStartup
                    + " 自动校准=" + Cfg.AutoSync
                    + " 自动退出=" + Cfg.AutoExit + " 启动隐藏=" + Cfg.HideOnStart
                    + " 定时校准=" + Cfg.IntervalSync + "(" + Cfg.IntervalMinutes + "分)");
                SetErr("已保存", Color.Green);
            }
            catch (Exception ex)
            {
                Cfg.Log("自动保存失败: " + ex.Message);
                SetErr("自动保存失败: " + ex.Message, Color.Red);
            }
        }

        // 误差格式化统一走 Cfg.FmtErr(.NET 2.0 兼容, 见 Cfg.FmtErr 注释)
        void OnManualSync(object sender, EventArgs e)
        {
            btnSync.Enabled = false;
            SetErr("正在校准...", Color.Black);
            Thread th = new Thread(delegate() { SyncAndReport(true); });
            th.IsBackground = true;
            th.Start();
        }

        // 获取时间: 只测网络标准时间, 不改动系统时间
        void OnGetTime(object sender, EventArgs e)
        {
            btnGet.Enabled = false;
            SetErr("正在获取标准时间...", Color.Black);
            Thread th = new Thread(delegate()
            {
                SyncEngine.SyncResult r = SyncEngine.DoSync(false);
                BeginInvoke((Action)delegate { OnGetDone(r); });
            });
            th.IsBackground = true;
            th.Start();
        }

        void OnGetDone(SyncEngine.SyncResult r)
        {
            btnGet.Enabled = true;
            if (!r.HttpOk) { SetErr("获取失败: " + r.Fail, Color.Red); return; }
            ApplyNetTime(r);
            SetErr("标准时间已获取 (误差 " + Cfg.FmtErr(r.ErrSec) + " 秒), 未改动系统时间", Color.Green);
        }

        void SyncAndReport(bool manual)
        {
            SyncEngine.SyncResult r = SyncEngine.DoSync(true);
            BeginInvoke((Action)delegate { OnSyncDone(r, manual); });
        }

        // 开机首次校准: 网络未就绪时最多重试 3 次(间隔10秒)
        void FirstSyncLoop()
        {
            SyncEngine.SyncResult r = null;
            for (int i = 1; i <= 3; i++)
            {
                if (i > 1) Thread.Sleep(10000);
                r = SyncEngine.DoSync(true);
                if (r.HttpOk) break; // HTTP 成功(含无权限/无需校准)不再重试
            }
            BeginInvoke((Action)delegate { OnFirstSyncDone(r); });
        }

        // 把测量结果交给走秒时钟做基点
        void ApplyNetTime(SyncEngine.SyncResult r)
        {
            netBaseUtc = r.NetUtc;
            netBaseCapUtc = r.CapUtc;
            hasNetTime = true;
            UpdateClocks();
        }

        void OnSyncDone(SyncEngine.SyncResult r, bool manual)
        {
            btnSync.Enabled = true;
            if (!r.HttpOk)
            {
                SetErr("校准失败: " + r.Fail, Color.Red);
                if (manual) Balloon("校准失败: " + r.Fail, ToolTipIcon.Error, 3000);
                return;
            }
            ApplyNetTime(r);
            ShowResult(r);
            if (r.Adjusted && manual)
                Balloon("已校准系统时间 (校准前误差 " + Cfg.FmtErr(r.ErrSec) + " 秒)", ToolTipIcon.Info, 3000);

            // 自动场景(开机/定时)权限不足: 不弹UAC(避免开机时被打断),
            // 但绝不能静默——气泡提醒, 否则窗口隐藏时用户完全不知道时间没修成
            if (!manual && r.PrivFail)
            {
                Balloon("自动校准未执行: 修改系统时间需要管理员权限 (误差 "
                    + r.ErrSec.ToString("+0.000;-0.000", CultureInfo.InvariantCulture) + " 秒)。"
                    + "双击托盘图标打开窗口, 点[立即校准]按提示授权即可。",
                    ToolTipIcon.Warning, 6000);
                Cfg.Log("自动校准权限不足: 已气泡提醒(不弹UAC)");
            }

            // 手动校准遇权限不足 → 弹出管理员授权(UAC), 由提权实例完成校准
            // v1.3.3: RelaunchElevated(ShellExecute runas) 会阻塞到 UAC 被响应,
            // 必须放后台线程, 否则等待期间整个窗口无响应;
            // 且每个阶段都更新状态栏——原先 UAC 确认后状态栏永远停在"正在弹出授权"
            if (manual && r.PrivFail)
            {
                SetErr("需要管理员权限, 正在弹出授权(UAC)... 请在弹窗中点[是]", Color.OrangeRed);
                Cfg.Log("手动校准权限不足, 请求提权(UAC)");
                btnSync.Enabled = false;
                Thread th = new Thread(delegate()
                {
                    bool launched = Program.RelaunchElevated("/elevate-sync");
                    BeginInvoke((Action)delegate
                    {
                        btnSync.Enabled = true;
                        if (launched)
                        {
                            SetErr("授权窗口已确认, 管理员实例校准完成后本窗口自动刷新", Color.OrangeRed);
                            Cfg.Log("已弹出管理员授权, 由提权实例完成校准(完成后自动刷新本窗口)");
                        }
                        else
                        {
                            SetErr("管理员授权被取消或弹出失败, 未校准", Color.Red);
                            Cfg.Log("提权失败/被取消");
                        }
                    });
                });
                th.IsBackground = true;
                th.Start();
            }
        }

        void OnFirstSyncDone(SyncEngine.SyncResult r)
        {
            if (!r.HttpOk)
            {
                SetErr("校准失败: " + r.Fail, Color.Red);
                Balloon("自动校准失败: " + r.Fail, ToolTipIcon.Error, 4000);
                if (hiddenMode && Cfg.AutoExit) DelayExit(60000); // 开机网络未就绪: 60秒缓冲后退出
                return;
            }
            ApplyNetTime(r);
            ShowResult(r);

            // 开机首校权限不足: 不弹UAC, 但气泡提醒——
            // 原先这里会掉进下面的"时间准确"文案, 误差上万秒也说"时间准确", 且静默退出
            if (r.PrivFail)
            {
                Balloon("自动校准未执行: 修改系统时间需要管理员权限 (误差 "
                    + r.ErrSec.ToString("+0.000;-0.000", CultureInfo.InvariantCulture) + " 秒)。"
                    + "双击托盘图标打开窗口, 点[立即校准]按提示授权即可。",
                    ToolTipIcon.Warning, 8000);
                Cfg.Log("自动校准权限不足: 已气泡提醒(不弹UAC)");
                if (hiddenMode && Cfg.AutoExit) DelayExit(15000); // 多留时间看提示再退出
                return;
            }

            if (hiddenMode && Cfg.AutoExit)
            {
                Balloon(r.Adjusted
                        ? "校准完成, 已校准(原误差 " + Cfg.FmtErr(r.ErrSec) + " 秒), 10 秒后自动退出"
                        : "时间准确(误差 " + Cfg.FmtErr(r.ErrSec) + " 秒), 10 秒后自动退出",
                    ToolTipIcon.Info, 3000);
                DelayExit(10000);
            }
        }

        void ShowResult(SyncEngine.SyncResult r)
        {
            double a = Math.Abs(r.ErrSec);
            if (r.Adjusted)
                SetErr("已校准系统时间 (校准前误差 " + Cfg.FmtErr(r.ErrSec) + " 秒)", Color.OrangeRed);
            else if (a <= Cfg.ToleranceSec)
                SetErr("时间准确: 误差 " + Cfg.FmtErr(r.ErrSec) + " 秒 (" + (r.ErrSec >= 0 ? "本机快" : "本机慢") + "), 无需校准", Color.Green);
            else
                SetErr("误差 " + Cfg.FmtErr(r.ErrSec) + " 秒, 校准失败(需管理员)", Color.Red);
        }

        void DelayExit(int ms)
        {
            System.Windows.Forms.Timer t = new System.Windows.Forms.Timer();
            t.Interval = ms;
            t.Tick += delegate
            {
                t.Stop();
                quiting = true;
                tray.Visible = false;
                Cfg.Log("自动退出");
                Application.Exit();
            };
            t.Start();
        }

        void SetErr(string text, Color c)
        {
            lblErr.Text = text;
            lblErr.ForeColor = c;
        }
    }

    // ---------------- 入口 ----------------
    internal static class Program
    {
        static EventWaitHandle showEvent; // 保活(命名内核对象句柄被 GC 会关闭)
        static EventWaitHandle syncedEvent; // 提权实例校准完成通知(保活)
        static Mutex singleMutex;         // 保活: 局部 Mutex 在 Application.Run 期间可能被 GC
                                          // 终结器关闭句柄, 命名互斥体消失 → 单实例失效(v1.1 修复)

        [STAThread]
        static void Main(string[] args)
        {
            // 必须先于任何网络请求: ntsc.ac.cn 等 http 源会 301 跳转到 https,
            // 老运行时默认协议集不含 TLS1.2, 不开启会报"未能创建 SSL/TLS 安全通道"
            try { ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12; } catch { }

            // 提权校准模式(手动校准权限不足时弹出 UAC, 由本提权实例完成并退出)
            foreach (string a in args)
                if (a.Trim('-', '/').ToLower() == "elevate-sync") { RunElevatedSync(); return; }

            // auto 参数 = 开机自启(配合 Startup 快捷方式)
            bool auto = false;
            foreach (string a in args)
                if (a.Trim('-', '/').ToLower() == "auto") { auto = true; break; }

            // 单实例: 已运行 → 唤出其窗口后自己退出
            bool created;
            try { singleMutex = new Mutex(true, MainForm.MutexName, out created); }
            catch (UnauthorizedAccessException) { created = false; } // 已有更高权限实例
            if (!created)
            {
                try { EventWaitHandle.OpenExisting(MainForm.ShowEventName).Set(); }
                catch { }
                return;
            }

            try
            {
                showEvent = new EventWaitHandle(false, EventResetMode.AutoReset, MainForm.ShowEventName);
                syncedEvent = new EventWaitHandle(false, EventResetMode.AutoReset, MainForm.SyncedEventName);
                Cfg.Maintain();          // 清理 7 天前的旧日志
                Cfg.LogDivider();        // 每次启动追加开机分割线(在本次启动所有日志之前)
                Cfg.Load();
                Cfg.ApplyRunOnStartup(); // 开机自启注册表对齐(勾选状态为准, 挪位置自动修正)
                bool hidden = Cfg.HideOnStart; // v1.2: 勾了"启动时隐藏界面"就隐藏, 不论自启还是双击(对齐原版)
                if (auto) Cfg.Log("以 auto 参数启动(开机自启)");

                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);

                // 全局异常兜底: 托盘程序异常静默死掉最难查, 一律进日志
                Application.ThreadException += delegate(object s, ThreadExceptionEventArgs ev)
                {
                    Cfg.Log("UI线程异常: " + ev.Exception.Message + "\r\n" + ev.Exception.StackTrace);
                };
                Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
                AppDomain.CurrentDomain.UnhandledException += delegate(object s, UnhandledExceptionEventArgs ev)
                {
                    Cfg.Log("未处理异常: " + ev.ExceptionObject);
                };

                MainForm f = new MainForm(hidden);
                f.Init();
                if (!hidden) { f.Show(); f.Activate(); }
                f.FormClosed += delegate { Cfg.Log("窗体已关闭, 退出"); Application.ExitThread(); };
                Application.Run(new ApplicationContext());
            }
            finally
            {
                if (singleMutex != null)
                {
                    try { singleMutex.ReleaseMutex(); } catch { }
                    singleMutex.Dispose();
                }
            }
        }

        // 以管理员身份重启自身(执行 /elevate-sync); 需要用户在 UAC 弹窗确认
        public static bool RelaunchElevated(string arguments)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = Application.ExecutablePath;
                psi.Arguments = arguments;
                psi.UseShellExecute = true;
                psi.Verb = "runas";
                Process p = Process.Start(psi);
                return p != null;
            }
            catch { return false; } // 用户取消 UAC 或启动失败
        }

        // 提权实例: 无界面, 完成一次"可校准"的校准后弹结果框并退出
        static void RunElevatedSync()
        {
            Cfg.Load();
            Cfg.Log("提权实例启动(管理员), 执行校准");
            SyncEngine.SyncResult r = SyncEngine.DoSync(true);
            string msg;
            MessageBoxIcon ico;
            if (!r.HttpOk) { msg = "校准失败: " + r.Fail; ico = MessageBoxIcon.Warning; }
            else if (r.Adjusted)
            {
                msg = "已校准系统时间 (校准前误差 " + Cfg.FmtErr(r.ErrSec) + " 秒)";
                ico = MessageBoxIcon.Information;
            }
            else
            {
                msg = "时间准确: 误差 " + Cfg.FmtErr(r.ErrSec) + " 秒, 无需校准";
                ico = MessageBoxIcon.Information;
            }
            Cfg.Log("提权校准结果: " + msg);
            // 通知主实例校准已完成(其监听线程收到后自动重新测量刷新显示)
            try { EventWaitHandle.OpenExisting(MainForm.SyncedEventName).Set(); } catch { }
            try { MessageBox.Show(msg, "自动校时", MessageBoxButtons.OK, ico); } catch { }
        }
    }
}
