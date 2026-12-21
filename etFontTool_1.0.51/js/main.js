/*
 * ============================================================
 *  WPS表格工具插件 · WPS 表格加载项 main.js（外壳）
 *  ------------------------------------------------------------
 *  职责：
 *    1. 加载项运行环境适配（Application 等，惰性初始化）
 *    2. 功能区按钮回调（查找替换 / 调整行高 / 设置）
 *    3. 设置窗口（execute.html）弹出（非模态）
 *  核心查找/替换/格式引擎见 js/engine.js（按需加载）
 *  说明：功能区保留三个按钮，所有设置项都在设置窗口中完成
 *  （WPS 功能区输入框需回车才提交、下拉框部分版本无法展开，
 *  网页表单无此限制）。
 *  ------------------------------------------------------------
 *  v1.0.51 变更：
 *    · 发布前文本梳理：版本号统一为 1.0.51（压缩包、插件目录、安装脚本、宏清单、
 *      引擎与助手同步）；修正一键安装提示中的过时文件名。本文件逻辑无变化。
 *  v1.0.50 变更：
 *    · 行高参数记忆文件 rhcfg.json 外移到 %LOCALAPPDATA%\etFontTool\（不再写入
 *      插件安装目录——WPS 对该目录做完整性校验，目录变化会触发“加载项已被修改”
 *      弹窗；旧位置参数自动迁移）；
 *    · 安装脚本默认只注册 publish.xml（不再同时写 jsplugins.xml——同名双注册是
 *      每次开机弹“加载项已被修改”的根因）；本文件功能逻辑无变化。
 *  v1.0.46 变更：
 *    · 调整行高原高保护收窄到“纯合并区行”：混有普通单元格的行不再锁原高，
 *      参数调大调小都能生效（详见 js/rhcfg.js）；
 *    · 本文件逻辑无变化，仅随版本号同步。
 *  v1.0.45 变更：
 *    · 行高两套公式分开设置：普通单元格留白（nPad）与合并单元格的行高系数/留白
 *      （line/mPad）独立配置、独立记忆（见 js/rhcfg.js 与 settings.html）。
 *  v1.0.43 变更：
 *    · 新增全局快捷键（默认 Ctrl+Alt+F）：WPS 不允许给加载项按钮加快捷键，
 *      改由外挂助手 FtWinOwner.exe 用 RegisterHotKey 注册系统热键；本页通过
 *      js/hotkey.js 向助手发起长轮询，热键触发时等同于点击【查找替换】。
 *      快捷键在【设置】对话框中修改（助手写入 hotkey.cfg 并即时重新注册）。
 *  v1.0.42 变更：
 *    · 版本号统一为 1.0.42（压缩包、插件目录、安装脚本、宏清单同步）；
 *    · 【调整行高】修复：标准字号从 Workbook/Application 读取（Worksheet 没有
 *      StandardFontSize）；补全含合并单元格行的原高保护；纯合并区不再误报
 *      “WPS 不支持自动调整行高”；Ctrl 多选逐 area 手工求交；大选区按行块
 *      批量读 Value2 并跳过空单元格；rhcfg.json 写后回读校验。
 *  v1.0.37 变更：
 *    · 【调整行高】改为混合模式：普通单元格调用 WPS 的 AutoFit 按真实字体/字号/折行
 *      测量行高，再加固定留白（不再依赖估算，英文按词换行、加粗、比例字体等都不怕）；
 *      合并单元格因 AutoFit 会忽略合并区，仍按 行数 × 字号 × 行高系数 + 固定留白 估算。
 *      AutoFit 不可用的 WPS 版本自动退回估算，功能不中断。
 *    · 默认参数修正为 行高系数 1.3 / 留白 5 磅（旧默认系数 1 低于字体真实行距 1.3，
 *      行数越多被吃掉的留白越多，导致“内容多的格子更贴边、3 行以上截字”）；
 *      旧版保存的 v=2 参数不再读取，升级后按新默认值生效。
 *  v1.0.35 变更：
 *    · 【调整行高】公式改为 行数 × 字号 × 行高系数 + 固定留白（磅），默认 1.3 / 16。
 *      旧公式 (行数 + 1.4) × 字号 × 1.17 的补偿随行数缩水：内容多的单元格文字
 *      贴近上边线，内容少的单元格留白很大。新公式留白固定，上下留白与内容多少无关。
 *  v1.0.34 变更：
 *    · 【调整行高】每行可放字符数按 0.93 收紧（内边距/加粗），触顶 409.5 磅时提示用户
 *      有多少行内容无法完整显示、建议拆分到多行。
 *  v1.0.33 变更：
 *    · 【调整行高】支持合并单元格：按合并区整体宽度计算（旧版只取左上角一列，
 *      宽度被低估导致行高过高；合并区左上角不在所选列时还会被整段漏掉），
 *      跨行合并的高度平均分摊到每一行；支持 Ctrl 多选的多个区域。
 *    · 【设置】对话框修复：回车键不再抢走按钮焦点（【保存并调整行高】可用键盘
 *      触发）；保存失败时如实提示；防重复执行；window.close() 被拦截时给出提示；
 *      输入框严格数字校验。
 *  v1.0.32 变更：
 *    · 整合【调整行高】：选中单元格/整列后，按“行数 × 字号”自动设置行高
 *      （公式 height = (行数 + 补偿) * 字号 * 系数，默认补偿 1.4、系数 1.17）；
 *    · 新增功能区【设置】按钮：弹出模态对话框，可自定义上述公式的
 *      “行数补偿”与“行高系数”，保存后记忆（localStorage 优先，失败时写
 *      插件目录 rhcfg.json 兜底），下次打开 WPS 仍生效；
 *    · 设置对话框内含【立即调整行高】，可边调参数边试。
 *  v1.0.31 变更：
 *    · 移除【撤销上次修改】功能：功能区按钮、对话框内【撤销】按钮、执行时的恢复点
 *      快照与隐藏工作表 __FT_UNDO__ 全部删除；需要还原请用 Ctrl+Z 或关闭不保存。
 *  v1.0.30 变更：
 *    · 去掉窗口内【关闭】按钮（Esc / 原生 × 均为零闪动关闭）；【查找全部】【上一处】【下一处】
 *      与【撤销】【仅统计】【全部替换】分两行显示，窗口恢复 470 宽。
 *  v1.0.29 变更：
 *    · 新增【查找全部】【上一处】【下一处】：按当前查找条件（含通配符/大小写/全半角）
 *      收集范围内全部命中并定位（选中单元格 + 滚动到可见）；Enter=下一处、Shift+Enter=上一处；
 *      查找全部结果可点击定位。范围=选中区域时，首次导航会锁定用户原选区，执行前自动恢复。
 *  v1.0.28 变更：
 *    · 实测 ESC（信标路径）关闭已零闪动，原生 × 仍有 ~5ms 闪动且偶发失败——
 *      根因是 JS 拦不到 × 点击。本版由助手安装全局低级鼠标钩子（不注入 WPS）
 *      拦截对话框右上角 × 的点击并接管关闭（先交还前台再 WM_CLOSE），× 与 ESC
 *      行为完全一致；对话框内【关闭】按钮改为常显。
 *  v1.0.26 变更：
 *    · 修复 v1.0.25 关闭时的极短闪动：实测 document.title 不会同步到原生窗口
 *      标题（关闭标记通道失效），WinEvent 钩子回调反而比轮询慢；现改为对话框
 *      关闭前向助手发送 HTTP 关闭信标（127.0.0.1 回环），助手收到即把目标文档
 *      窗口带到前台，对话框失焦后再 close()；助手改以 ~2ms 盯梢对话框，点原生 ×
 *      时也能毫秒级响应并多次重试。
 *  v1.0.25 变更：
 *    · 修复关闭窗口时“闪到其他窗口又闪回”：根因是整合模式下对话框属于 et.exe、
 *      文档窗口属于 wps.exe，Windows 销毁活动窗口时不把激活交给跨进程 Owner，
 *      而是激活 Z 序下一个窗口；事后再拉回必然闪。现改为在销毁【之前】把前台
 *      交给目标文档窗口（对话框改标题为关闭标记 → 助手立即带目标窗口到前台 →
 *      对话框失焦 → close()），点原生 × 的路径由助手的 WinEvent 钩子毫秒级响应。
 *  v1.0.24 变更：
 *    · 修复整合模式下关闭窗口焦点跳到 Word 窗口：本页面与对话框在关闭时
 *      不再调用任何 Activate（整合模式下 Application.Activate() 激活的是
 *      “WPS 应用”而非 Excel 窗口，会覆盖系统刚交还给 Excel 的焦点）；
 *      焦点交还完全交给外挂助手（锁定用户点击的文档窗口 + 消失后复核）。
 *  v1.0.23 变更：
 *    · 关闭窗口的焦点问题改由外挂“窗口归属助手”（helper/FtWinOwner.cs，
 *      安装时编译为 FtWinOwner.exe 并随登录自启）从根上解决：它把本插件
 *      弹出的【查找替换】窗口设为 WPS 主窗口的 Owned 窗口，关闭时 Windows
 *      自动把焦点交还主窗口——与 WPS 自带对话框同机制；
 *    · 彻底移除“最小化→还原”的拉回动作，关闭不再有任何闪动；
 *      助手未运行（编译失败/被拦截）时退回轻量激活兜底。
 *  v1.0.22 变更：
 *    · 单实例：多次点击【查找替换】只保持一个窗口（持有 WebDialog 句柄
 *      判断是否已打开；旧版接口用心跳兜底）；
 *  v1.0.21 变更：
 *    · 恢复非模态窗口（可开着窗口点击表格调整选区）；
 *      关闭时的焦点回拉改用“窗口状态切换”技巧（最小化→还原，
 *      强制 WPS 主程序回到前台），配合对话框内的兜底激活，
 *      规避 WPS 非模态 Web 对话框关闭后焦点跳到其他程序的
 *      已知缺陷。
 *    · 新增功能区【撤销上次修改】：通过执行时自动建立的恢复点
 *      （隐藏工作表）一键回退最近一次批量修改，两段式确认。
 *  v1.0.20 变更：
 *    · FT_APP 惰性初始化：WPS 启动加载本页时零 COM 调用；
 *    · engine.js 不再随 index.html 启动加载（正常路径由设置窗口
 *      自带引擎执行），仅在需要时动态注入。
 * ============================================================
 */

/* ---------- 兼容加载项与宏两种运行环境（惰性初始化：首次使用才创建） ---------- */
var FT_APP = null;
function ftApp() {
    if (FT_APP) return FT_APP;
    if (typeof Application !== "undefined" && Application) {
        FT_APP = Application;
    } else if (typeof wps !== "undefined" && wps) {
        if (typeof wps.EtApplication === "function") FT_APP = wps.EtApplication();
        else if (typeof wps.Application === "function") FT_APP = wps.Application();
        else FT_APP = wps.Application;
    } else if (typeof window !== "undefined") {
        FT_APP = window.Application || null;
    }
    return FT_APP;
}

function ftAlert(msg) {
    try { alert(msg); } catch (e) {
        try { var a = ftApp(); if (a) a.alert(msg); } catch (e2) {}
    }
}

/* ---------- UI 状态（对话框每次打开均为默认设置，不做持久化） ---------- */
var FT_STATE = {
    find: "", repl: "",
    scope: 0,                 /* 0=当前工作表 1=选中区域 */
    matchCase: false, wildcard: false, widthSens: true,
    fontName: "",             /* ""=不修改 */
    fontSize: "",             /* ""=不修改 */
    color: 0,                 /* 0=不修改 1红 2黑 3蓝 4绿 -1=自定义 */
    colorCustom: "",          /* RRGGBB */
    bold: 0, italic: 0, strike: 0, under: 0, script: 0   /* 0=不变 1=是 2=否 */
};

/* ---------- 功能区事件 ---------- */
function OnFtAddinLoad(control) { /* 加载完成，无需额外初始化（引擎按需加载） */ }
/* 功能区图标：与“公文排版”插件同一风格（彩色圆角方块 + 白色汉字/齿轮，见 icons/）。
   WPS 的 getImage 回调按控件 id 区分，逐个按钮返回对应图标。 */
var FT_ICONS = {
    FtBtnRun:      "icons/ic_chazhao.png",   /* 查找替换：查 */
    FtBtnRowHeight: "icons/ic_hanggao.png",  /* 调整行高：高 */
    FtBtnSettings: "icons/ic_shezhi.png"     /* 设置：齿轮 */
};
function OnFtGetImage(control) {
    var id = null;
    try { id = control && (control.Id || control.id); } catch (e) {}
    return (id && FT_ICONS[id]) || "icons/ic_chazhao.png";
}

/* ---------- 执行按钮：弹出设置窗口（execute.html，非模态） ----------
 * Web 对话框是独立 webview：必须传绝对 URL（相对路径会被当成域名），
 * 且 window.opener 不可用——对话框内自行执行并显示结果。
 * 设置窗口打不开时回退为按当前状态直接执行（引擎此时才按需加载）。
 *
 * v1.0.24 焦点处理：
 *  · 完全交由外挂助手 FtWinOwner.exe：窗口一出现就把它设为用户刚点击的
 *    WPS 文档窗口的 Owned 窗口；关闭时系统自动把焦点交还该窗口（与 WPS
 *    自带对话框同机制）。助手在对话框消失后还会复核一次前台，必要时强制交还。
 *  · 本页面关闭窗口时不调用任何 Activate；对话框关闭前只调 ActiveWindow.Activate()
 *    （不调 Application.Activate()——整合模式下它激活的是“WPS 应用”，会跳到别的
 *    文档窗口）。
 *  · 单实例：优先用 Application.CreateWebDialog（官方 API，返回 WebDialog 句柄），
 *    持有句柄后：窗口还开着 → 再点按钮不再新开；
 *    旧版无 CreateWebDialog 时回退 wps.ShowDialog（无句柄），改用
 *    localStorage 心跳判断窗口是否仍在。 */
var FT_LAST_OPEN = 0;
var FT_DIALOG = null;            /* 持有的 WebDialog 句柄 */

function ftStopDialogWatch() {
    try { localStorage.setItem("ftPoll", "0"); } catch (e) {}
}

/* 窗口是否仍打开（句柄可见 或 心跳新鲜） */
function ftDialogAlive() {
    try {
        if (FT_DIALOG && FT_DIALOG.Visible) return true;
    } catch (eV) {}
    if (FT_DIALOG) FT_DIALOG = null;          /* 句柄失效：允许重新开窗 */
    try {
        var t = parseInt(localStorage.getItem("ftAlive"), 10) || 0;
        if (new Date().getTime() - t < 1500) return true;
    } catch (e) {}
    return false;
}

/* 窗口已开着时再点按钮：尽量把它提到前面（尽力而为，不开新窗） */
function ftRaiseDialog() {
    try { if (FT_DIALOG && typeof FT_DIALOG.Activate === "function") FT_DIALOG.Activate(); } catch (e1) {}
    try { localStorage.setItem("ftRaise", String(new Date().getTime())); } catch (e2) {}
}

function ftOpenDialog() {
    var now = new Date().getTime();
    if (now - FT_LAST_OPEN < 500) return true;   /* 双击防抖（兜底） */
    FT_LAST_OPEN = now;

    /* 已有窗口：保持一个，不新开 */
    if (ftDialogAlive()) { ftRaiseDialog(); return true; }
    ftStopDialogWatch();

    /* 基于当前页面地址构造同目录 execute.html 的绝对 URL */
    var url = "";
    try {
        var href = window.location.href;
        var i = href.lastIndexOf("/");
        if (i > 0) url = href.substring(0, i + 1) + "execute.html";
    } catch (e0) {}
    if (!url) return false;

    var title = "查找替换";
    var w = 470, h = 600, dpr = 1;      /* v1.0.30：按钮分两行，恢复 470 宽；高度容纳结果列表 */
    try { dpr = window.devicePixelRatio || 1; } catch (e2) {}

    /* 首选：CreateWebDialog —— 可持有句柄（宽高为逻辑像素；非模态） */
    try {
        if (typeof Application !== "undefined" && Application && typeof Application.CreateWebDialog === "function") {
            var dlg = Application.CreateWebDialog(url, title, w, h, false);
            if (dlg) {
                try { dlg.Visible = true; } catch (eV2) {}
                FT_DIALOG = dlg;
                return true;
            }
        }
    } catch (eC) {}

    /* 回退：旧版 wps.ShowDialog（物理像素；非模态；无句柄 → 心跳法） */
    var opened = false;
    try {
        if (typeof wps !== "undefined" && wps && typeof wps.ShowDialog === "function") {
            /* ShowDialog 未定义返回值，不能用它判断成败；调用未抛错即视为已打开 */
            wps.ShowDialog(url, title, Math.round(w * dpr), Math.round(h * dpr), false);
            opened = true;
        }
    } catch (e3) {}
    if (!opened) {
        try {
            if (typeof Application !== "undefined" && Application && typeof Application.ShowDialog === "function") {
                Application.ShowDialog(url, title, w, h, false);
                opened = true;
            }
        } catch (e4) {}
    }
    return opened;
}

/* ---------- 按需加载核心引擎 ----------
 * 正常路径：设置窗口（execute.html）内自带引擎，主页面无需加载；
 * 仅当对话框打不开（回退直接执行）时才注入。 */
var FT_ENGINE_LOADING = false;
function ftWithEngine(cb) {
    if (typeof ftMainRun === "function") { cb(); return; }
    if (FT_ENGINE_LOADING) return;
    FT_ENGINE_LOADING = true;
    var url = "";
    try {
        var href = window.location.href;
        var i = href.lastIndexOf("/");
        if (i > 0) url = href.substring(0, i + 1) + "js/engine.js";
    } catch (e0) {}
    if (!url) {
        FT_ENGINE_LOADING = false;
        ftAlert("无法定位核心引擎 js/engine.js，请重新安装插件。");
        return;
    }
    var sc = document.createElement("script");
    sc.src = url;
    sc.onload = function () { FT_ENGINE_LOADING = false; cb(); };
    sc.onerror = function () {
        FT_ENGINE_LOADING = false;
        ftAlert("核心引擎 js/engine.js 加载失败，请重新安装插件。");
    };
    (document.body || document.documentElement).appendChild(sc);
}

function OnFtRunClick(control) {
    if (ftOpenDialog()) return;
    /* 回退路径：对话框打不开，先按需加载引擎再直接执行 */
    ftWithEngine(function () {
        try { ftMainRun(false); } catch (e) { ftAlert("执行出错：" + (e && e.message ? e.message : e)); }
    });
}

/* v1.0.43：全局快捷键触发——等同于点击功能区【查找替换】。
 * 热键由外挂助手 FtWinOwner.exe 注册（仅 WPS 窗口在前台时触发），
 * js/hotkey.js 长轮询助手，收到事件即调用这里；窗口已开着时只是提到前面。 */
function OnFtHotkeyFire() {
    OnFtRunClick(null);
}

/* v1.0.43：连接外挂助手，接收全局快捷键事件（助手不在线时自动重试） */
(function () {
    try {
        if (typeof ftHkStartPolling === "function") ftHkStartPolling(OnFtHotkeyFire);
    } catch (e) {}
})();

/* 模态打开 settings.html：优先 CreateWebDialog(…, true)，回退 wps.ShowDialog(…, true) */
var FT_SETTINGS_DIALOG = null;
function ftOpenSettingsDialog() {
    var url = "";
    try {
        var href = window.location.href;
        var i = href.lastIndexOf("/");
        if (i > 0) url = href.substring(0, i + 1) + "settings.html";
    } catch (e0) {}
    if (!url) return false;

    var title = "设置", w = 470, h = 640, dpr = 1;   /* v1.0.43：增加快捷键设置区，标题改为“设置”，窗口加高 */
    try { dpr = window.devicePixelRatio || 1; } catch (e2) {}

    /* 模态窗口同一时刻只需一个 */
    try {
        if (FT_SETTINGS_DIALOG && FT_SETTINGS_DIALOG.Visible) {
            try { FT_SETTINGS_DIALOG.Activate(); } catch (eA) {}
            return true;
        }
    } catch (eV) { FT_SETTINGS_DIALOG = null; }

    try {
        if (typeof Application !== "undefined" && Application && typeof Application.CreateWebDialog === "function") {
            var dlg = Application.CreateWebDialog(url, title, w, h, true);   /* true = 模态 */
            if (dlg) {
                try { dlg.Visible = true; } catch (eV2) {}
                FT_SETTINGS_DIALOG = dlg;
                return true;
            }
        }
    } catch (eC) {}

    try {
        if (typeof wps !== "undefined" && wps && typeof wps.ShowDialog === "function") {
            wps.ShowDialog(url, title, Math.round(w * dpr), Math.round(h * dpr), true);
            return true;
        }
    } catch (e3) {}
    try {
        if (typeof Application !== "undefined" && Application && typeof Application.ShowDialog === "function") {
            Application.ShowDialog(url, title, w, h, true);
            return true;
        }
    } catch (e4) {}
    return false;
}
