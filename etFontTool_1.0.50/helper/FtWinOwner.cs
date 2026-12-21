/* ============================================================
 *  FtWinOwner —— 查找替换窗口“归属助手” v1.0.28
 *  （C# 3.0 语法，兼容 .NET 3.5 / 4.x 自带 csc.exe；源码为 UTF-8 带 BOM）
 *  ------------------------------------------------------------
 *  背景：
 *    整合模式下，加载项弹出的【查找替换】窗口属于 et.exe，而文档窗口属于
 *    wps.exe（不同进程）。Windows 销毁“活动窗口”时并不把激活交给跨进程的
 *    Owner，而是激活 Z 序中的下一个窗口（别的文档窗口 / 资源管理器）。
 *    事后再拉回必然闪一下；WinEvent 钩子的回调也比 100ms 轮询更慢；
 *    对话框网页里改 document.title 也不会同步到原生窗口标题。
 *
 *  本版策略：在对话框销毁【之前】就把前台交给目标文档窗口。
 *    1. 关闭信标：助手在 127.0.0.1 监听一个小端口；对话框点【关闭】/ESC 时
 *       先发一个图片请求 http://127.0.0.1:端口/ftclose（不依赖标题、localStorage）。
 *       助手收到 → 立即把目标文档窗口带到前台 → 对话框失去焦点 → JS 再
 *       window.close()。销毁的不是活动窗口，系统就不会去激活别的窗口。
 *    2. 快速盯梢：有对话框被跟踪时，助手每 ~2ms 检查该窗口是否仍在，一消失
 *       立即交还前台（覆盖点原生 × 的路径），并按 5/15/40/90ms 重试复核。
 *    3. 拦截原生 ×：全局低级鼠标钩子（WH_MOUSE_LL，运行在本进程，不注入 WPS）
 *       发现左键按在对话框右上角关闭按钮区域时吞掉该点击，改为执行与 ESC
 *       相同的序列：先把目标文档窗口带到前台 → 等对话框失去前台 → 发 WM_CLOSE。
 *       对话框销毁时已不是活动窗口，系统不会再去激活别的窗口，零闪动。
 *    4. 仍然设置 Owner：保证对话框始终显示在目标文档窗口之上。
 *
 *  目标窗口的确定：对话框刚出现时 Z 序中紧挨其下的 WPS 窗口（= 用户刚点击
 *  功能区的那个文档窗口）→ 最近前台 WPS 窗口 → 面积最大的 WPS 窗口。
 *
 *  ------------------------------------------------------------
 *  v1.0.43 新增：全局快捷键（WPS 不允许给加载项按钮加快捷键，由助手代劳）
 *    1. RegisterHotKey 注册系统热键（默认 Ctrl+Alt+F，可在【设置】中修改）；
 *       只有前台窗口属于 WPS（wps/et/wpp）时才触发，其它程序在前台时忽略；
 *    2. 触发后通过本机回环 HTTP 长轮询通知加载项主页面（index.html）：
 *       加载项发 GET /poll?cb=回调名&cap=窗口标题（JSONP），助手最多挂起 12 秒，
 *       热键一到立即返回 cb({"fire":1})，加载项随即弹出【查找替换】窗口。
 *       多个 WPS 实例同时轮询时，优先投递给窗口标题与前台窗口匹配的那个；
 *    3. 快捷键保存在 %LOCALAPPDATA%\etFontTool\hotkey.cfg；【设置】对话框经
 *       GET /sethk?k=... 修改（HTTP 线程只投请求，由主线程重新注册并回执），
 *       GET /gethk 查询当前状态。/ftclose 关闭信标保持不变。
 *
 *  日志：%LOCALAPPDATA%\etFontTool\owner.log
 *  命令行：/quiet 后台运行（默认）   /once 只扫描一轮后退出
 *  退出码：0 正常  2 已有实例在运行
 * ============================================================ */

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

static class FtWinOwner
{
    const string DialogTitle = "查找替换";
    const string MutexName = "Local\\etFontTool_WinOwner";
    const string Version = "1.0.46";
    const int GWL_HWNDPARENT = -8;
    const int GWL_EXSTYLE = -20;
    const uint GW_OWNER = 4;
    const uint GW_HWNDNEXT = 2;
    const int WS_EX_TOOLWINDOW = 0x00000080;
    static readonly int[] BeaconPorts = { 47321, 47322, 47323 };   /* 与 execute.html 保持一致 */
    const int QuickSleepMs = 2;        /* 有对话框被跟踪时的盯梢间隔 */
    const int IdleSleepMs = 100;       /* 无对话框时的轮询间隔 */
    const int WH_MOUSE_LL = 14;
    const int WM_LBUTTONDOWN = 0x0201;
    const int WM_LBUTTONUP = 0x0202;
    const int WM_CLOSE = 0x0010;
    const int WM_NCHITTEST = 0x0084;
    const int HTCLOSE = 20;
    const uint GA_ROOT = 2;
    const uint SMTO_ABORTIFHUNG = 0x0002;
    /* ---- 全局快捷键 ---- */
    const int WM_HOTKEY = 0x0312;
    const int HOTKEY_ID = 0x4654;                      /* 'FT' */
    const uint MOD_ALT = 0x0001, MOD_CONTROL = 0x0002, MOD_SHIFT = 0x0004, MOD_WIN = 0x0008;
    const uint MOD_NOREPEAT = 0x4000;                  /* 按住不放不重复触发（Win7+） */
    const uint QS_ALLINPUT = 0x04FF;
    const uint PM_REMOVE = 1;
    const int HkPollWaitMs = 12000;                    /* /poll 长轮询最长挂起时间 */
    const int HkPendingLifeMs = 3000;                  /* 热键事件无人领取的保留时间 */
    const int HkMatchGraceMs = 400;                    /* 等待“标题匹配”的轮询者多久后退回第一个 */
    static readonly string HotkeyDefault = "Ctrl+Alt+F";

    delegate bool EnumProc(IntPtr h, IntPtr l);
    delegate IntPtr LowLevelMouseProc(int nCode, IntPtr wParam, IntPtr lParam);

    [StructLayout(LayoutKind.Sequential)]
    struct POINT { public int X, Y; }
    [StructLayout(LayoutKind.Sequential)]
    struct MSLLHOOKSTRUCT { public POINT pt; public uint mouseData; public uint flags; public uint time; public IntPtr dwExtraInfo; }

    [DllImport("user32.dll", SetLastError = true)] static extern IntPtr SetWindowsHookEx(int idHook, LowLevelMouseProc lpfn, IntPtr hMod, uint dwThreadId);
    [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr hhk);
    [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] static extern IntPtr WindowFromPoint(POINT pt);
    [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr h, uint flags);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessageTimeout(IntPtr h, int msg, IntPtr wParam, IntPtr lParam, uint flags, uint timeout, out IntPtr result);
    [DllImport("user32.dll")] static extern int GetSystemMetrics(int nIndex);
    [DllImport("user32.dll")] static extern int GetMessageW(out MSG msg, IntPtr hwnd, uint min, uint max);
    [DllImport("user32.dll")] static extern bool TranslateMessage(ref MSG msg);
    [DllImport("user32.dll")] static extern IntPtr DispatchMessageW(ref MSG msg);
    [StructLayout(LayoutKind.Sequential)]
    struct MSG { public IntPtr hwnd; public uint message; public IntPtr wParam, lParam; public uint time; public int x, y; }

    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowTextW(IntPtr h, StringBuilder sb, int max);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassNameW(IntPtr h, StringBuilder sb, int max);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr h, uint cmd);
    [DllImport("user32.dll")] static extern int GetWindowLongW(IntPtr h, int idx);
    [DllImport("user32.dll", SetLastError = true)] static extern int SetWindowLongW(IntPtr h, int idx, int v);
    [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW", SetLastError = true)]
    static extern IntPtr SetWindowLongPtrW(IntPtr h, int idx, IntPtr v);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
    [DllImport("user32.dll")] static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern IntPtr GetModuleHandle(string lpModuleName);
    [DllImport("winmm.dll")] static extern uint timeBeginPeriod(uint ms);
    [DllImport("winmm.dll")] static extern uint timeEndPeriod(uint ms);
    [DllImport("user32.dll", SetLastError = true)] static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);
    [DllImport("user32.dll")] static extern bool UnregisterHotKey(IntPtr hWnd, int id);
    [DllImport("user32.dll")] static extern bool PeekMessageW(out MSG msg, IntPtr hwnd, uint min, uint max, uint remove);
    [DllImport("user32.dll")] static extern uint MsgWaitForMultipleObjects(uint nCount, IntPtr pHandles, bool fWaitAll, uint dwMilliseconds, uint dwWakeMask);

    [StructLayout(LayoutKind.Sequential)]
    struct RECT { public int L, T, R, B; }

    static string LogPath;
    static readonly object LogLock = new object();
    static Dictionary<uint, string> ProcCache = new Dictionary<uint, string>();
    static IntPtr LastWpsForeground = IntPtr.Zero;

    /* 对话框 → 目标文档窗口；多个线程都会访问，统一用 Sync 保护 */
    static readonly object Sync = new object();
    static Dictionary<IntPtr, IntPtr> Tracked = new Dictionary<IntPtr, IntPtr>();
    static Dictionary<IntPtr, long> PreActivatedAt = new Dictionary<IntPtr, long>();

    /* 鼠标钩子（拦截原生 ×） */
    static LowLevelMouseProc MouseProc;      /* 保持委托引用，防止被 GC 回收 */
    static IntPtr MouseHook = IntPtr.Zero;
    static int SwallowNextUp = 0;            /* 吞掉 DOWN 后，紧接着的 UP 也吞掉 */

    /* ---------- 全局快捷键（状态统一由 HkSync 保护） ---------- */
    class PollWaiter
    {
        public ManualResetEvent Ev = new ManualResetEvent(false);
        public string Cap = "";              /* 轮询者所在文档窗口标题（用于多实例匹配） */
        public bool Fire;
    }
    static readonly object HkSync = new object();
    static List<PollWaiter> Waiters = new List<PollWaiter>();
    static bool HkPending;                   /* 有热键事件等待投递 */
    static long HkAt;
    static string HkTitle = "";              /* 热键按下时的前台窗口标题 */
    static string HkWant = HotkeyDefault;    /* 配置中的快捷键（规范写法） */
    static bool HkRegistered;                /* 当前是否注册成功 */
    static bool HkOff;                       /* 是否停用 */
    static string HkMsg = "";                /* 最近一次注册结果说明 */
    static volatile bool HkChangePending;    /* HTTP 线程 → 主线程：请重新注册 */
    static string HkChangeText;
    static int HkChangeSeq, HkChangeDoneSeq;
    static string HotkeyFile;

    /* ---------- 日志 ---------- */
    static void Log(string msg)
    {
        try
        {
            lock (LogLock)
            {
                if (LogPath == null) return;
                FileInfo fi = new FileInfo(LogPath);
                if (fi.Exists && fi.Length > 200 * 1024)
                {
                    try { File.WriteAllText(LogPath, ""); } catch { }
                }
                File.AppendAllText(LogPath,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff ") + msg + "\r\n",
                    Encoding.UTF8);
            }
        }
        catch { }
    }

    /* ---------- Win32 小工具 ---------- */
    static string Title(IntPtr h)
    {
        try
        {
            StringBuilder sb = new StringBuilder(512);
            int n = GetWindowTextW(h, sb, sb.Capacity);
            return sb.ToString(0, n);
        }
        catch { return ""; }
    }

    static string ClassOf(IntPtr h)
    {
        try
        {
            StringBuilder sb = new StringBuilder(256);
            int n = GetClassNameW(h, sb, sb.Capacity);
            return sb.ToString(0, n);
        }
        catch { return ""; }
    }

    static uint PidOf(IntPtr h)
    {
        uint pid;
        GetWindowThreadProcessId(h, out pid);
        return pid;
    }

    static string ProcName(uint pid)
    {
        if (pid == 0) return "";
        string n;
        lock (ProcCache) { if (ProcCache.TryGetValue(pid, out n)) return n; }
        n = "";
        try
        {
            Process p = Process.GetProcessById((int)pid);
            n = p.ProcessName.ToLowerInvariant();
            p.Close();
        }
        catch { n = ""; }
        if (n != "")
        {
            lock (ProcCache)
            {
                if (ProcCache.Count > 4000) ProcCache.Clear();
                ProcCache[pid] = n;
            }
        }
        return n;
    }

    /* WPS 相关进程：wps / et / wpp / wpspdf / wpsoffice / wpscloudsvr … */
    static bool IsWpsProc(uint pid)
    {
        string n = ProcName(pid);
        return n == "et" || n == "wpp" || n.StartsWith("wps");
    }

    static bool IsToolWindow(IntPtr h)
    {
        return (GetWindowLongW(h, GWL_EXSTYLE) & WS_EX_TOOLWINDOW) != 0;
    }

    static long Area(IntPtr h)
    {
        RECT r;
        if (!GetWindowRect(h, out r)) return 0;
        int w = r.R - r.L, hh = r.B - r.T;
        if (w <= 0 || hh <= 0) return 0;
        return (long)w * (long)hh;
    }

    /* 可作为目标/Owner 的 WPS 顶层窗口：可见、有标题、非工具窗口、非对话框 */
    static bool IsMainCandidate(IntPtr h)
    {
        if (h == IntPtr.Zero || !IsWindow(h) || !IsWindowVisible(h)) return false;
        if (!IsWpsProc(PidOf(h))) return false;
        if (IsToolWindow(h)) return false;
        string t = Title(h);
        return t != null && t.Length > 0 && t != DialogTitle;
    }

    /* 把窗口描述成一行，便于日志排查 */
    static string Describe(IntPtr h)
    {
        if (h == IntPtr.Zero) return "(无)";
        return "0x" + h.ToInt64().ToString("X") + " pid=" + PidOf(h)
            + " proc=" + ProcName(PidOf(h)) + " class=" + ClassOf(h)
            + " title=\"" + Title(h) + "\"";
    }

    /* 跨进程修改 Owner：64 位用 SetWindowLongPtrW，32 位用 SetWindowLongW */
    static bool TrySetOwner(IntPtr dlg, IntPtr owner)
    {
        if (IntPtr.Size == 8) SetWindowLongPtrW(dlg, GWL_HWNDPARENT, owner);
        else SetWindowLongW(dlg, GWL_HWNDPARENT, owner.ToInt32());
        return GetWindow(dlg, GW_OWNER) == owner;   /* 读回校验 */
    }

    /* 把目标窗口带到前台（AttachThreadInput 绕过前台锁定） */
    static bool ForceForeground(IntPtr h)
    {
        if (!IsMainCandidate(h)) return false;
        IntPtr fg = GetForegroundWindow();
        if (fg == h) return true;
        uint pid;
        uint fgTid = (fg != IntPtr.Zero) ? GetWindowThreadProcessId(fg, out pid) : 0;
        uint targetTid = GetWindowThreadProcessId(h, out pid);
        uint me = GetCurrentThreadId();
        bool attachedFg = false, attachedTarget = false;
        try
        {
            if (fgTid != 0 && fgTid != me) attachedFg = AttachThreadInput(me, fgTid, true);
            if (targetTid != 0 && targetTid != me) attachedTarget = AttachThreadInput(me, targetTid, true);
            BringWindowToTop(h);
            SetForegroundWindow(h);
        }
        finally
        {
            try { if (attachedTarget) AttachThreadInput(me, targetTid, false); } catch { }
            try { if (attachedFg) AttachThreadInput(me, fgTid, false); } catch { }
        }
        return GetForegroundWindow() == h;
    }

    /* ---------- Tracked 的线程安全访问 ---------- */
    static bool TryGetTracked(IntPtr dlg, out IntPtr target)
    {
        lock (Sync) { return Tracked.TryGetValue(dlg, out target); }
    }

    static void SetTracked(IntPtr dlg, IntPtr target)
    {
        lock (Sync) { Tracked[dlg] = target; }
    }

    static void RemoveTracked(IntPtr dlg)
    {
        lock (Sync) { Tracked.Remove(dlg); PreActivatedAt.Remove(dlg); }
    }

    static int TrackedCount()
    {
        lock (Sync) { return Tracked.Count; }
    }

    /* ---------- 核心：对话框销毁前把前台交给目标窗口 ---------- */
    static void PreActivate(IntPtr dlg, IntPtr target, string reason)
    {
        if (!IsMainCandidate(target))
        {
            Log(reason + "：目标主窗口已不存在，不处理 " + Describe(target));
            return;
        }
        /* 同一对话框 500ms 内只做一次，避免信标 + 轮询重复触发 */
        lock (Sync)
        {
            long last; long now = DateTime.Now.Ticks;
            if (PreActivatedAt.TryGetValue(dlg, out last) && now - last < 5000000) return;
            PreActivatedAt[dlg] = now;
        }
        bool ok = ForceForeground(target);
        Log(reason + "：预先把目标主窗口带到前台" + (ok ? "成功 " : "失败 ") + Describe(target)
            + "  当前前台=" + Describe(GetForegroundWindow()));
    }

    /* 对话框已销毁：确保前台是目标窗口；系统可能还在改派激活，分几次重试 */
    static void EnsureForeground(IntPtr target, string reason)
    {
        if (!IsMainCandidate(target))
        {
            Log(reason + "：目标主窗口已不存在 " + Describe(target));
            return;
        }
        int[] waits = { 0, 5, 15, 40, 90, 150, 250, 400 };
        string first = null;
        for (int i = 0; i < waits.Length; i++)
        {
            if (waits[i] > 0) Thread.Sleep(waits[i]);
            IntPtr fg = GetForegroundWindow();
            if (fg == target)
            {
                Log(reason + "：前台已在目标主窗口 " + Describe(target) + (i == 0 ? "" : "（第 " + (i + 1) + " 次检查）"));
                return;
            }
            if (first == null) first = Describe(fg);
            ForceForeground(target);
        }
        Log(reason + "：前台落在 " + first + "，多次尝试后" + (GetForegroundWindow() == target ? "已交还 " : "仍未能交还 ") + Describe(target));
    }

    /* ---------- 本机回环 HTTP 服务（关闭信标 + 快捷键通道） ----------
     * v1.0.43：每个连接交给线程池独立处理——/poll 会挂起最多 12 秒，
     * 不能像旧版那样串行处理，否则一次长轮询会把 /ftclose 信标堵住。 */
    static void BeaconLoop()
    {
        TcpListener listener = null;
        int port = 0;
        for (int i = 0; i < BeaconPorts.Length; i++)
        {
            try
            {
                listener = new TcpListener(IPAddress.Loopback, BeaconPorts[i]);
                listener.Start();
                port = BeaconPorts[i];
                break;
            }
            catch { try { if (listener != null) listener.Stop(); } catch { } listener = null; }
        }
        if (listener == null) { Log("回环端口监听失败（47321-47323 均被占用？），关闭信标与快捷键均不可用"); return; }
        Log("回环服务已监听 http://127.0.0.1:" + port + "（/ftclose /poll /gethk /sethk）");
        while (true)
        {
            TcpClient c = null;
            try { c = listener.AcceptTcpClient(); }
            catch { break; }
            TcpClient client = c;
            try
            {
                ThreadPool.QueueUserWorkItem(delegate(object state)
                {
                    try { using (client) { HandleClient(client); } }
                    catch (Exception ex) { Log("HTTP 处理异常：" + ex.Message); }
                });
            }
            catch (Exception exq) { Log("HTTP 线程池投递失败：" + exq.Message); try { client.Close(); } catch { } }
        }
    }

    /* 极简 HTTP/1.1 GET：只解析请求行；响应 JSONP（回调名 + JSON 文本）或空 GIF */
    static void HandleClient(TcpClient c)
    {
        c.ReceiveTimeout = 1000;
        c.SendTimeout = 3000;
        NetworkStream ns = c.GetStream();
        string req = ReadRequest(ns);
        if (!req.StartsWith("GET ")) { Respond(ns, "text/plain", Encoding.ASCII.GetBytes("bad request")); return; }
        int sp1 = req.IndexOf(' ');
        int sp2 = req.IndexOf(' ', sp1 + 1);
        string url = sp2 < 0 ? req.Substring(sp1 + 1) : req.Substring(sp1 + 1, sp2 - sp1 - 1);
        string path = url, query = "";
        int qm = url.IndexOf('?');
        if (qm >= 0) { path = url.Substring(0, qm); query = url.Substring(qm + 1); }

        if (path == "/ftclose")
        {
            OnBeacon();
            Respond(ns, "image/gif", new byte[0]);
            return;
        }

        if (path == "/poll")
        {
            string cb = SafeCallback(QueryValue(query, "cb"));
            PollWaiter w = new PollWaiter();
            w.Cap = QueryValue(query, "cap");
            lock (HkSync)
            {
                Waiters.Add(w);
                /* 过期未领取的热键事件作废（避免 WPS 稍后才加载时突然弹出窗口） */
                if (HkPending && ElapsedMs(HkAt) >= HkPendingLifeMs) HkPending = false;
            }
            DeliverHotkey();
            bool fired = w.Ev.WaitOne(HkPollWaitMs, false);
            lock (HkSync)
            {
                Waiters.Remove(w);
                if (!fired && w.Fire) fired = true;
            }
            try { w.Ev.Close(); } catch { }
            string body = fired ? "{\"fire\":1,\"hk\":" + JsonStr(HkTitle) + "}" : "{\"fire\":0}";
            Respond(ns, "application/javascript; charset=utf-8", Encoding.UTF8.GetBytes(cb + "(" + body + ");"));
            return;
        }

        if (path == "/gethk")
        {
            string cb2 = SafeCallback(QueryValue(query, "cb"));
            Respond(ns, "application/javascript; charset=utf-8", Encoding.UTF8.GetBytes(cb2 + "(" + HkStatusJson() + ");"));
            return;
        }

        if (path == "/sethk")
        {
            string cb3 = SafeCallback(QueryValue(query, "cb"));
            string k = QueryValue(query, "k");
            int mySeq;
            lock (HkSync)
            {
                HkChangeText = k;
                HkChangePending = true;
                mySeq = ++HkChangeSeq;
            }
            /* 等主线程完成注册（主循环空闲时 100ms 内响应，最多等 3 秒） */
            for (int i = 0; i < 60; i++)
            {
                Thread.Sleep(50);
                lock (HkSync) { if (HkChangeDoneSeq >= mySeq) break; }
            }
            Respond(ns, "application/javascript; charset=utf-8", Encoding.UTF8.GetBytes(cb3 + "(" + HkStatusJson() + ");"));
            return;
        }

        Respond(ns, "text/plain", Encoding.ASCII.GetBytes("not found"));
    }

    static long ElapsedMs(long ticks) { return (DateTime.Now.Ticks - ticks) / 10000; }

    /* 快捷键状态 JSON：ok = 已注册成功或已停用；off = 已停用 */
    static string HkStatusJson()
    {
        string want, msg; bool ok, off;
        lock (HkSync) { want = HkWant; msg = HkMsg; ok = HkRegistered || HkOff; off = HkOff; }
        return "{\"ok\":" + (ok ? "1" : "0") + ",\"off\":" + (off ? "1" : "0")
            + ",\"want\":" + JsonStr(want) + ",\"msg\":" + JsonStr(msg) + ",\"ver\":" + JsonStr(Version) + "}";
    }

    static void Respond(NetworkStream ns, string type, byte[] body)
    {
        string head = "HTTP/1.1 200 OK\r\nContent-Type: " + type + "\r\nContent-Length: " + body.Length
            + "\r\nCache-Control: no-store\r\nAccess-Control-Allow-Origin: *\r\nConnection: close\r\n\r\n";
        byte[] hb = Encoding.ASCII.GetBytes(head);
        try { ns.Write(hb, 0, hb.Length); ns.Write(body, 0, body.Length); ns.Flush(); } catch { }
    }

    /* 读到空行（请求头结束）或超时为止；GET 请求无正文 */
    static string ReadRequest(NetworkStream ns)
    {
        StringBuilder sb = new StringBuilder();
        byte[] buf = new byte[1024];
        int total = 0;
        while (total < 16384)
        {
            int n;
            try { n = ns.Read(buf, 0, buf.Length); } catch { break; }
            if (n <= 0) break;
            total += n;
            sb.Append(Encoding.UTF8.GetString(buf, 0, n));
            string s = sb.ToString();
            if (s.IndexOf("\r\n\r\n") >= 0 || s.IndexOf("\n\n") >= 0) break;
        }
        return sb.ToString();
    }

    static string QueryValue(string query, string name)
    {
        if (query == null) return "";
        string[] parts = query.Split('&');
        for (int i = 0; i < parts.Length; i++)
        {
            string p = parts[i];
            int eq = p.IndexOf('=');
            string k = eq < 0 ? p : p.Substring(0, eq);
            string v = eq < 0 ? "" : p.Substring(eq + 1);
            if (string.Equals(k, name, StringComparison.OrdinalIgnoreCase)) return UrlDecode(v);
        }
        return "";
    }

    static int HexVal(char c)
    {
        if (c >= '0' && c <= '9') return c - '0';
        if (c >= 'a' && c <= 'f') return c - 'a' + 10;
        if (c >= 'A' && c <= 'F') return c - 'A' + 10;
        return -1;
    }

    /* 百分号解码（encodeURIComponent 的逆；不依赖 System.Web / .NET 4 的 Uri.UnescapeDataString） */
    static string UrlDecode(string s)
    {
        if (s == null) return "";
        if (s.IndexOf('%') < 0) return s.Replace('+', ' ');
        byte[] bytes = new byte[s.Length * 4];
        int n = 0;
        for (int i = 0; i < s.Length; i++)
        {
            char ch = s[i];
            if (ch == '+') bytes[n++] = (byte)' ';
            else if (ch == '%' && i + 2 < s.Length && HexVal(s[i + 1]) >= 0 && HexVal(s[i + 2]) >= 0)
            {
                bytes[n++] = (byte)(HexVal(s[i + 1]) * 16 + HexVal(s[i + 2]));
                i += 2;
            }
            else
            {
                byte[] tb = Encoding.UTF8.GetBytes(ch.ToString());
                Array.Copy(tb, 0, bytes, n, tb.Length);
                n += tb.Length;
            }
        }
        return Encoding.UTF8.GetString(bytes, 0, n);
    }

    /* JSONP 回调名白名单：ASCII 字母/数字/下划线/$，防止把任意脚本拼进响应 */
    static string SafeCallback(string cb)
    {
        if (cb == null || cb.Length == 0 || cb.Length > 64) return "cb";
        for (int i = 0; i < cb.Length; i++)
        {
            char c = cb[i];
            bool ok = (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '_' || c == '$';
            if (!ok) return "cb";
        }
        return cb;
    }

    static string JsonStr(string s)
    {
        if (s == null) return "\"\"";
        StringBuilder sb = new StringBuilder();
        sb.Append('"');
        for (int i = 0; i < s.Length; i++)
        {
            char c = s[i];
            if (c == '"' || c == '\\') sb.Append('\\').Append(c);
            else if (c < 0x20) sb.Append("\\u").Append(((int)c).ToString("x4"));
            else sb.Append(c);
        }
        sb.Append('"');
        return sb.ToString();
    }

    static void OnBeacon()
    {
        List<KeyValuePair<IntPtr, IntPtr>> snapshot = new List<KeyValuePair<IntPtr, IntPtr>>();
        lock (Sync)
        {
            foreach (KeyValuePair<IntPtr, IntPtr> kv in Tracked) snapshot.Add(kv);
        }
        if (snapshot.Count == 0) { Log("收到关闭信标，但当前没有跟踪中的对话框，忽略"); return; }
        for (int i = 0; i < snapshot.Count; i++)
        {
            PreActivate(snapshot[i].Key, snapshot[i].Value, "收到关闭信标");
        }
    }

    /* ---------- 鼠标钩子：拦截对话框原生 × 的点击 ----------
     * 回调必须尽快返回（系统对低级钩子有超时限制），因此只做判断与吞点击，
     * 真正的“交还前台 + 关闭”放到线程池异步执行。 */
    static void MouseHookLoop()
    {
        try
        {
            MouseProc = new LowLevelMouseProc(MouseCallback);
            /* hMod 传本进程模块句柄：部分 Windows 版本对低级钩子传 NULL 会报 ERROR_HOOK_NEEDS_HMOD */
            MouseHook = SetWindowsHookEx(WH_MOUSE_LL, MouseProc, GetModuleHandle(null), 0);
            Log(MouseHook != IntPtr.Zero ? "鼠标钩子已安装（可拦截对话框 × 点击）" : "鼠标钩子安装失败，原生 × 将走快速盯梢路径");
            MSG msg;
            while (GetMessageW(out msg, IntPtr.Zero, 0, 0) > 0)
            {
                TranslateMessage(ref msg);
                DispatchMessageW(ref msg);
            }
        }
        catch (Exception ex) { Log("鼠标钩子线程异常：" + ex.Message); }
        finally { try { if (MouseHook != IntPtr.Zero) UnhookWindowsHookEx(MouseHook); } catch { } }
    }

    static IntPtr MouseCallback(int nCode, IntPtr wParam, IntPtr lParam)
    {
        try
        {
            if (nCode < 0) return CallNextHookEx(MouseHook, nCode, wParam, lParam);
            int msg = wParam.ToInt32();
            if (msg != WM_LBUTTONDOWN && msg != WM_LBUTTONUP) return CallNextHookEx(MouseHook, nCode, wParam, lParam);
            MSLLHOOKSTRUCT m = (MSLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(MSLLHOOKSTRUCT));
            if (msg == WM_LBUTTONUP)
            {
                if (Interlocked.CompareExchange(ref SwallowNextUp, 0, 1) == 1) return (IntPtr)1;
                return CallNextHookEx(MouseHook, nCode, wParam, lParam);
            }
            IntPtr dlg = TrackedDialogAtPoint(m.pt);
            if (dlg != IntPtr.Zero && IsCloseButtonHit(dlg, m.pt))
            {
                Interlocked.Exchange(ref SwallowNextUp, 1);
                IntPtr target;
                if (TryGetTracked(dlg, out target))
                {
                    ThreadPool.QueueUserWorkItem(delegate(object state) { InterceptClose(dlg, target); });
                }
                return (IntPtr)1;      /* 吞掉这次点击，由助手接管关闭 */
            }
        }
        catch { }
        return CallNextHookEx(MouseHook, nCode, wParam, lParam);
    }

    /* 鼠标点下的是否是某个被跟踪对话框（含其子窗口） */
    static IntPtr TrackedDialogAtPoint(POINT pt)
    {
        IntPtr under = WindowFromPoint(pt);
        if (under == IntPtr.Zero) return IntPtr.Zero;
        IntPtr root = GetAncestor(under, GA_ROOT);
        if (root == IntPtr.Zero) return IntPtr.Zero;
        lock (Sync) { if (Tracked.ContainsKey(root)) return root; }
        return IntPtr.Zero;
    }

    /* 是否点在对话框右上角关闭按钮区域：标题栏高度 × 右侧 ~50px（按 DPI 缩放）。
     * 对话框标题栏上通常只有这一个按钮；再用 WM_NCHITTEST 佐证（系统标题栏会返回 HTCLOSE）。 */
    static bool IsCloseButtonHit(IntPtr dlg, POINT pt)
    {
        RECT r;
        if (!GetWindowRect(dlg, out r)) return false;
        int caption = Math.Max(40, GetSystemMetrics(4) + GetSystemMetrics(33) + 8);   /* SM_CYCAPTION + SM_CYSIZEFRAME */
        bool inZone = pt.X >= r.R - 60 && pt.X <= r.R && pt.Y >= r.T && pt.Y <= r.T + caption;
        if (!inZone) return false;
        IntPtr hit;
        IntPtr lp = (IntPtr)(((pt.Y & 0xFFFF) << 16) | (pt.X & 0xFFFF));
        if (SendMessageTimeout(dlg, WM_NCHITTEST, IntPtr.Zero, lp, SMTO_ABORTIFHUNG, 50, out hit) != IntPtr.Zero
            && hit.ToInt32() == HTCLOSE) return true;
        return true;    /* WPS 自绘标题栏不响应 HTCLOSE，按区域判定 */
    }

    /* 接管 × 点击：与 ESC 路径相同——先把目标窗口带到前台，等对话框失去前台，再发 WM_CLOSE */
    static void InterceptClose(IntPtr dlg, IntPtr target)
    {
        try
        {
            Log("拦截到 × 点击 " + Describe(dlg));
            for (int i = 0; i < 6; i++)
            {
                PreActivate(dlg, target, "拦截 × 点击");
                if (GetForegroundWindow() != dlg) break;
                Thread.Sleep(10);
            }
            PostMessage(dlg, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
            Log("  已发送 WM_CLOSE；前台=" + Describe(GetForegroundWindow()));
        }
        catch (Exception ex) { Log("接管关闭异常：" + ex.Message); }
    }

    /* ---------- 快速盯梢：被跟踪的对话框一消失立即交还前台 ---------- */
    static void QuickCheck()
    {
        List<IntPtr> gone = null;
        lock (Sync)
        {
            foreach (KeyValuePair<IntPtr, IntPtr> kv in Tracked)
            {
                if (!IsWindow(kv.Key) || !IsWindowVisible(kv.Key))
                {
                    if (gone == null) gone = new List<IntPtr>();
                    gone.Add(kv.Key);
                }
            }
        }
        if (gone == null) return;
        for (int i = 0; i < gone.Count; i++)
        {
            IntPtr dlg = gone[i], target;
            if (!TryGetTracked(dlg, out target)) continue;
            RemoveTracked(dlg);
            Log("检测到对话框已消失 " + Describe(dlg));
            EnsureForeground(target, "对话框已关闭（快速响应）");
        }
    }

    /* ---------- 慢速扫描：发现新对话框、确定目标、设置 Owner ---------- */
    static void Scan()
    {
        IntPtr fg = GetForegroundWindow();
        if (fg != IntPtr.Zero && IsWpsProc(PidOf(fg)) && Title(fg) != DialogTitle)
        {
            LastWpsForeground = fg;
        }

        List<IntPtr> dialogs = new List<IntPtr>();
        List<IntPtr> mains = new List<IntPtr>();
        EnumWindows(delegate(IntPtr h, IntPtr l)
        {
            if (!IsWindowVisible(h)) return true;
            string t = Title(h);
            if (t == null || t.Length == 0) return true;
            if (!IsWpsProc(PidOf(h))) return true;
            if (IsToolWindow(h)) return true;
            if (t == DialogTitle) dialogs.Add(h); else mains.Add(h);
            return true;
        }, IntPtr.Zero);

        for (int i = 0; i < dialogs.Count; i++)
        {
            IntPtr dlg = dialogs[i], target;
            if (TryGetTracked(dlg, out target))
            {
                if (!IsMainCandidate(target)) { target = PickTarget(dlg, mains); SetTracked(dlg, target); }
                if (target != IntPtr.Zero && GetWindow(dlg, GW_OWNER) != target) ApplyOwner(dlg, target);
                continue;
            }
            target = PickTarget(dlg, mains);
            Log("发现对话框 " + Describe(dlg));
            if (target == IntPtr.Zero) { Log("  未找到可用的 WPS 主窗口作为归属目标"); continue; }
            SetTracked(dlg, target);
            ApplyOwner(dlg, target);
        }
    }

    /* 目标主窗口：a. Z 序中紧挨对话框之下的 WPS 窗口  b. 最近前台  c. 面积最大 */
    static IntPtr PickTarget(IntPtr dlg, List<IntPtr> mains)
    {
        IntPtr next = GetWindow(dlg, GW_HWNDNEXT);
        if (IsMainCandidate(next) && GetWindow(next, GW_OWNER) != dlg) return next;
        if (IsMainCandidate(LastWpsForeground) && LastWpsForeground != dlg) return LastWpsForeground;
        IntPtr best = IntPtr.Zero;
        long bestArea = 0;
        for (int i = 0; i < mains.Count; i++)
        {
            IntPtr m = mains[i];
            if (m == dlg) continue;
            long a = Area(m);
            if (a > bestArea) { bestArea = a; best = m; }
        }
        return best;
    }

    static void ApplyOwner(IntPtr dlg, IntPtr target)
    {
        if (TrySetOwner(dlg, target))
        {
            Log("  已设置归属 → " + Describe(target));
        }
        else
        {
            int err = Marshal.GetLastWin32Error();
            Log("  设置归属失败 err=" + err + (err == 5 ? "（WPS 可能以管理员身份运行，或被安全软件拦截）" : ""));
        }
    }

    /* ---------- 全局快捷键：解析 ---------- */
    static uint ParseKey(string key)
    {
        string k = key.ToLowerInvariant();
        if (k.Length == 1)
        {
            char c = k[0];
            if (c >= 'a' && c <= 'z') return (uint)(c - 'a' + 0x41);
            if (c >= '0' && c <= '9') return (uint)(c - '0' + 0x30);
        }
        if (k.Length >= 2 && k[0] == 'f')
        {
            int fn;
            if (int.TryParse(k.Substring(1), out fn) && fn >= 1 && fn <= 24) return (uint)(0x70 + fn - 1);
        }
        switch (k)
        {
            case "`": return 0xC0;   case ";": return 0xBA;   case "=": return 0xBB;
            case ",": return 0xBC;   case "-": return 0xBD;   case ".": return 0xBE;   case "/": return 0xBF;
            case "[": return 0xDB;   case "]": return 0xDD;   case "\\": return 0xDC;  case "'": return 0xDE;
            case "space": return 0x20;
            case "pgup": case "prior": return 0x21;
            case "pgdn": case "next": return 0x22;
            case "end": return 0x23;   case "home": return 0x24;
            case "left": return 0x25;  case "up": return 0x26;   case "right": return 0x27;  case "down": return 0x28;
            case "ins": case "insert": return 0x2D;
            case "del": case "delete": return 0x2E;
        }
        return 0;
    }

    static string KeyName(uint vk)
    {
        if (vk >= 0x41 && vk <= 0x5A) return ((char)vk).ToString();
        if (vk >= 0x30 && vk <= 0x39) return ((char)vk).ToString();
        if (vk >= 0x70 && vk <= 0x87) return "F" + (vk - 0x70 + 1);
        switch (vk)
        {
            case 0xC0: return "`";  case 0xBA: return ";";  case 0xBB: return "=";  case 0xBC: return ",";
            case 0xBD: return "-";  case 0xBE: return ".";  case 0xBF: return "/";  case 0xDB: return "[";
            case 0xDD: return "]";  case 0xDC: return "\\"; case 0xDE: return "'";
            case 0x20: return "Space";  case 0x21: return "PgUp";  case 0x22: return "PgDn";  case 0x23: return "End";
            case 0x24: return "Home";  case 0x25: return "Left";  case 0x26: return "Up";   case 0x27: return "Right";
            case 0x28: return "Down";  case 0x2D: return "Ins";   case 0x2E: return "Del";
        }
        return "0x" + vk.ToString("X");
    }

    /* 解析 "Ctrl+Alt+F"；空 / "无" / "none" / "off" = 停用（vk=0）。
     * 必须含 Ctrl / Alt / Win 之一（纯字母或 Shift+字母 会与正常输入冲突）。 */
    static bool ParseHotkey(string text, out uint mods, out uint vk, out string norm)
    {
        mods = 0; vk = 0; norm = "无";
        text = text == null ? "" : text.Trim();
        string lower = text.ToLowerInvariant();
        if (text.Length == 0 || text == "无" || lower == "none" || lower == "off") return true;
        bool ctrl = false, alt = false, shift = false, win = false, hasKey = false;
        uint key = 0;
        string[] parts = text.Replace('\t', ' ').Split(new char[] { '+', ' ' }, StringSplitOptions.RemoveEmptyEntries);
        for (int i = 0; i < parts.Length; i++)
        {
            string p = parts[i].ToLowerInvariant();
            if (p == "ctrl" || p == "control") ctrl = true;
            else if (p == "alt") alt = true;
            else if (p == "shift") shift = true;
            else if (p == "win" || p == "windows") win = true;
            else
            {
                if (hasKey) return false;
                key = ParseKey(p);
                if (key == 0) return false;
                hasKey = true;
            }
        }
        if (!hasKey || !(ctrl || alt || win)) return false;
        mods = (ctrl ? MOD_CONTROL : 0) | (alt ? MOD_ALT : 0) | (shift ? MOD_SHIFT : 0) | (win ? MOD_WIN : 0);
        vk = key;
        norm = (ctrl ? "Ctrl+" : "") + (alt ? "Alt+" : "") + (shift ? "Shift+" : "") + (win ? "Win+" : "") + KeyName(key);
        return true;
    }

    static string LoadHotkeyCfg()
    {
        try
        {
            if (HotkeyFile != null && File.Exists(HotkeyFile))
            {
                string s = File.ReadAllText(HotkeyFile, Encoding.UTF8).Trim();
                if (s.Length > 0) return s;
            }
        }
        catch { }
        return HotkeyDefault;
    }

    static void SaveHotkeyCfg(string s)
    {
        try
        {
            if (HotkeyFile == null) return;
            File.WriteAllText(HotkeyFile, s + "\r\n", new UTF8Encoding(false));
        }
        catch (Exception ex) { Log("写快捷键配置失败：" + ex.Message); }
    }

    /* ---------- 全局快捷键：注册（只能在主线程调用） ----------
     * RegisterHotKey(hWnd=NULL) 把 WM_HOTKEY 投递到调用线程的消息队列，
     * 由主循环的 WaitMs/PumpHotkeys 取出；HTTP 线程只投递“请重新注册”的请求。 */
    static void ApplyHotkey(string text)
    {
        uint mods, vk; string norm;
        PumpHotkeys();                                   /* 确保本线程已创建消息队列 */
        lock (HkSync)
        {
            if (HkRegistered) { try { UnregisterHotKey(IntPtr.Zero, HOTKEY_ID); } catch { } }
            HkRegistered = false;
            HkOff = false;
            HkWant = text == null ? "" : text.Trim();
            HkMsg = "";
        }
        if (!ParseHotkey(text, out mods, out vk, out norm))
        {
            lock (HkSync) { HkMsg = "格式无效：应形如 Ctrl+Alt+F（须含 Ctrl 或 Alt），留空或“无”表示停用"; }
            Log("快捷键格式无效：" + text);
            return;
        }
        if (vk == 0)
        {
            lock (HkSync) { HkWant = norm; HkOff = true; HkMsg = "已停用"; }
            SaveHotkeyCfg(norm);
            Log("快捷键已停用");
            return;
        }
        bool ok = RegisterHotKey(IntPtr.Zero, HOTKEY_ID, mods | MOD_NOREPEAT, vk);
        int err = ok ? 0 : Marshal.GetLastWin32Error();
        lock (HkSync)
        {
            HkWant = norm;
            HkRegistered = ok;
            HkMsg = ok ? "已生效" : (err == 1409 ? "注册失败：该组合已被其他程序占用" : "注册失败（错误码 " + err + "）");
        }
        SaveHotkeyCfg(norm);
        Log("快捷键 " + norm + (ok ? " 已注册（仅 WPS 窗口在前台时触发）" : " 注册失败 err=" + err));
    }

    static void OnHotkey()
    {
        IntPtr fg = GetForegroundWindow();
        if (!IsWpsProc(PidOf(fg)))
        {
            Log("快捷键按下，但前台不是 WPS 窗口（" + Describe(fg) + "），忽略");
            return;
        }
        lock (HkSync) { HkPending = true; HkAt = DateTime.Now.Ticks; HkTitle = Title(fg); }
        Log("快捷键触发，前台=" + Describe(fg));
        DeliverHotkey();
    }

    static bool CapMatch(string cap, string title)
    {
        return cap != null && cap.Length > 0 && title != null
            && title.IndexOf(cap, StringComparison.OrdinalIgnoreCase) >= 0;
    }

    /* 把待投递的热键事件交给一个正在等待的 /poll：优先窗口标题匹配者；
     * HkMatchGraceMs 内没有匹配的轮询者，就交给第一个（兼容取不到标题的版本）。 */
    static void DeliverHotkey()
    {
        lock (HkSync)
        {
            if (!HkPending || Waiters.Count == 0) return;
            if (ElapsedMs(HkAt) >= HkPendingLifeMs) { HkPending = false; return; }
            PollWaiter chosen = null;
            for (int i = 0; i < Waiters.Count; i++)
            {
                if (CapMatch(Waiters[i].Cap, HkTitle)) { chosen = Waiters[i]; break; }
            }
            if (chosen == null && ElapsedMs(HkAt) >= HkMatchGraceMs) chosen = Waiters[0];
            if (chosen == null) return;
            Waiters.Remove(chosen);
            chosen.Fire = true;
            chosen.Ev.Set();
            HkPending = false;
            Log("已把快捷键事件投递给加载项页面（文档标题=\"" + chosen.Cap + "\"）");
        }
    }

    static void PumpHotkeys()
    {
        MSG msg;
        while (PeekMessageW(out msg, IntPtr.Zero, WM_HOTKEY, WM_HOTKEY, PM_REMOVE))
        {
            if (msg.message == WM_HOTKEY && msg.wParam.ToInt32() == HOTKEY_ID) OnHotkey();
        }
    }

    /* 睡眠 ms，但 WM_HOTKEY 一到立即醒来 */
    static void WaitMs(int ms)
    {
        if (ms < 0) ms = 0;
        try { MsgWaitForMultipleObjects(0, IntPtr.Zero, false, (uint)ms, QS_ALLINPUT); }
        catch { Thread.Sleep(ms); }
        PumpHotkeys();
    }

    /* ---------- 入口 ---------- */
    static int Main(string[] args)
    {
        bool created;
        Mutex mx = new Mutex(true, MutexName, out created);
        if (!created) return 2;
        try
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "etFontTool");
            try { if (!Directory.Exists(dir)) Directory.CreateDirectory(dir); }
            catch { dir = Path.GetTempPath(); }
            LogPath = Path.Combine(dir, "owner.log");
            HotkeyFile = Path.Combine(dir, "hotkey.cfg");

            bool once = Array.IndexOf(args, "/once") >= 0;
            Log("启动 v" + Version + (IntPtr.Size == 8 ? " x64" : " x86") + (once ? " [单次扫描]" : ""));
            try { timeBeginPeriod(1); } catch { }

            Thread beacon = new Thread(BeaconLoop);
            beacon.IsBackground = true;
            beacon.Start();

            Thread mouseHook = new Thread(MouseHookLoop);
            mouseHook.IsBackground = true;
            mouseHook.Start();

            /* 全局快捷键：必须在有消息循环的主线程注册 */
            ApplyHotkey(LoadHotkeyCfg());

            int tick = 0;
            while (true)
            {
                bool quick = false;
                try
                {
                    quick = TrackedCount() > 0;
                    QuickCheck();
                    /* 有对话框被跟踪时每 ~100ms 全量扫描一次；空闲时每 100ms 扫描一次（及时发现新对话框） */
                    if (!quick || tick % 50 == 0) Scan();
                }
                catch (Exception ex) { Log("扫描异常：" + ex.Message); }
                /* 【设置】对话框请求修改快捷键：在主线程重新注册 */
                bool needChange = HkChangePending;
                if (needChange)
                {
                    string newText; int seq;
                    lock (HkSync)
                    {
                        newText = HkChangeText;
                        HkChangePending = false;
                        seq = HkChangeSeq;
                    }
                    try { ApplyHotkey(newText); }
                    catch (Exception exH) { Log("重新注册快捷键异常：" + exH.Message); }
                    lock (HkSync) { HkChangeDoneSeq = seq; }
                }
                if (once) break;
                tick++;
                WaitMs(quick ? QuickSleepMs : IdleSleepMs);
            }
        }
        finally
        {
            try { timeEndPeriod(1); } catch { }
            Log("退出");
            try { mx.ReleaseMutex(); } catch { }
        }
        return 0;
    }
}
