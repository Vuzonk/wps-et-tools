/* ============================================================
 *  调整行高 + 行高公式参数（v1.0.50）
 *  ------------------------------------------------------------
 *  v1.0.50：配置文件外移——rhcfg.json 改写到本机记忆目录
 *    %LOCALAPPDATA%\etFontTool\（与助手 FtWinOwner.exe 的 hotkey.cfg 同目录），
 *    不再写入插件安装目录：WPS 对本地加载项目录做完整性校验，目录内容一变
 *    就会弹“加载项已被修改”，v1.0.49 及以前保存一次设置就多弹一次。
 *    旧版写在插件目录里的 rhcfg.json 仍会被读取迁移（只读不删，避免再动
 *    插件目录）；本文件其余逻辑无变化。
 *  v1.0.49：仅安装脚本加固（注册自检后才清旧目录、复制完整性校验），本文件无逻辑改动。
 *  由 index.html（功能区）与 settings.html（【设置】模态对话框）共用：
 *    · ftRhCfg()                  读取记忆的行高参数（非法则回退默认）
 *    · ftRhSave(nPad,line,mPad)   保存并记忆（localStorage + 本机记忆目录 rhcfg.json 双写）
 *    · ftApplyRowHeight(cfg)      按内容自动设置选中区域的行高
 *
 *  两套公式独立参数（v1.0.45）：
 *    · 普通单元格：WPS AutoFit 自动测量行高 + 普通单元格留白（nPad，磅）
 *    · 合并单元格：行数 × 字号 × 行高系数（line）+ 合并单元格留白（mPad，磅）
 *    两套参数在【设置】中分开填写、分开保存，互不影响。
 *
 *  差额补足制（v1.0.48）：
 *    · 行高优先满足普通格需求；每个合并区先看"各行底高之和"是否已够显示，
 *      不够的差额才平均补到本区可见行上——不再强迫每行 ≥ 平均分摊值，
 *      消除普通格需求不均时旧算法的整体虚高（v1.0.47 及以前）。
 *    · 合并区需求已被普通格覆盖时，行高系数/合并留白对它不生效，
 *      结果提示里会给出覆盖计数，不再让用户猜"为什么调了没反应"。
 *
 *  混合模式（v1.0.42）：
 *    · 普通单元格：调用 WPS 的 AutoFit（自动调整行高），由表格软件按真实字体、
 *      真实字号、真实折行结果量出高度，不受估算误差影响；再加固定留白。
 *    · 合并单元格：表格软件的 AutoFit 会忽略合并区，仍按公式估算：
 *          合并区总需求 = 内容估算（行数 × 字号 × 行高系数）+ 固定留白
 *      行数按内容折行估算（中文/全角 2 宽、半角 1 宽，含换行符按段累加）；
 *      宽度取合并区所有可见列宽之和（隐藏列不占显示宽度）；
 *      跨行合并时需求只补到可见行（隐藏行份额并入可见行，保证总高足够）。
 *    · 最终行高 = 普通格底高 + 合并区差额补足，上限 409.5 磅。
 *    · 当前 WPS 不支持 AutoFit 时，普通单元格自动退回公式估算，功能不中断。
 *    · 单元格未开“自动换行”时按单行估算（普通单元格兜底与合并区一致）。
 *    · 隐藏行（手动隐藏/被筛选隐藏）跳过，不会被重新显示。
 *    · 纯合并区行（该行除合并区外没有任何普通单元格内容）以改动前的原行高为
 *      下限（避免公式估算压矮导致截字）；选区外合并区同样受保护。
 *      混有普通单元格的行不再锁原高（v1.0.46）：普通内容由 AutoFit 真实测量，
 *      参数调大调小都能生效；公式幂等，反复点击不会膨胀。
 *    · 选区逐个 area 手工求交，不依赖 app.Intersect 对“多区域选区”的处理；
 *      app.Intersect 不可用时同样功能不中断。
 *    · “每行可放字符数”按工作簿标准字号换算：从 Workbook/Application 读取
 *      （Worksheet 没有 StandardFontSize 属性，旧写法会静默回退 11）。
 *    · 选区按行块批量读 Value2，跳过空单元格；只有块内确有合并单元格时才逐格检查
 *      MergeCells，避免整列大选区逐格 COM 调用卡顿。
 *
 *  默认参数：行高系数 1.3（合并单元格），普通/合并留白均为 12 磅。
 *    为什么是 1.3：字体真实行距 ≈ 1.3 × 字号（宋体/等线 9～22 磅实测约 1.27～1.33）。
 *      v1.0.36 的默认系数是 1，每行少给 0.3 × 字号，行数越多吃掉的留白越多——
 *      1 行看着宽松、3 行贴边、4 行以上截字，这正是“内容多的格子更贴边”的根因。
 *    为什么留白 12：AutoFit 给出的已是文字本身的高度，只需补单元格内边距与少量
 *      呼吸空间；旧默认 16 是为补偿估算不足而留的大留白，在 AutoFit 模式下不再需要。
 *  说明：旧版（v=2）保存的参数不再读取；v=3 的参数（系数/留白）升级时自动平移
 *    到 v=4 的对应项（旧留白同时作为普通/合并留白的初始值），无需重新设置。
 * ============================================================ */

var FT_RH_KEY = "ftRhCfg";
var FT_RH_CFG_VERSION = 4;
/* v4 参数：nPad=普通单元格留白（AutoFit 结果 + nPad），line=合并单元格行高系数，
 * mPad=合并单元格留白（行数 × 字号 × line + mPad）。两套参数互不影响。 */
var FT_RH_DEFAULT = { v: 4, nPad: 12, line: 1.3, mPad: 12 };
/* 每行可放字符数的收紧系数：ColumnWidth 以默认字体的“0”宽为单位，但实际可用宽度要扣掉
 * 单元格左右内边距，加粗字也略宽于常规字；实测宋体 11 号加粗、列宽 56.375 时每行只放得下
 * 约 54 个半角字符而不是 56 个，边界段落会被少算一行 → 文字被截断。0.93 为保守取值。
 * （仅用于合并单元格及 AutoFit 不可用时的估算。） */
var FT_RH_WIDTH_FACTOR = 0.93;
/* Excel / WPS 行高硬上限（磅）。超过它的内容无论行高怎么设都显示不全。 */
var FT_RH_MAX_HEIGHT = 409.5;

/* 运行环境（与 main.js 同款适配，独立 webview 下也能用） */
function ftRhApp() {
    if (typeof ftApp === "function") { var a0 = ftApp(); if (a0) return a0; }
    if (typeof Application !== "undefined" && Application) return Application;
    if (typeof wps !== "undefined" && wps) {
        if (typeof wps.EtApplication === "function") return wps.EtApplication();
        if (typeof wps.Application === "function") return wps.Application();
        return wps.Application;
    }
    if (typeof window !== "undefined") return window.Application || null;
    return null;
}

/* 工作簿标准字号：ColumnWidth 以标准字体“0”的宽度为单位，换算每行字符数要用它。
 * 注意：Worksheet 没有 StandardFontSize（只有 StandardHeight/StandardWidth），
 * 该属性在 Workbook/Application 上；逐个尝试，读不到时回退 11。
 * 按工作簿名缓存，避免设置窗口每次输入都发一次 COM 调用。 */
var FT_RH_STD_FONT = { key: null, size: 0 };
function ftRhStdFontSize() {
    var app = ftRhApp();
    var key = "";
    try { key = String(app && app.ActiveWorkbook && app.ActiveWorkbook.Name || ""); } catch (eK) {}
    if (FT_RH_STD_FONT.key === key && FT_RH_STD_FONT.size > 0) return FT_RH_STD_FONT.size;
    var fs = 0;
    try { fs = app && app.ActiveWorkbook && app.ActiveWorkbook.StandardFontSize; } catch (e1) {}
    if (!(fs > 0)) { try { fs = app && app.StandardFontSize; } catch (e2) {} }
    if (!(fs > 0)) fs = 11;
    FT_RH_STD_FONT = { key: key, size: fs };
    return fs;
}

/* 提示：功能区页面有 main.js 的 ftAlert；独立宏/设置页面没有时退回 alert */
function ftRhAlert(msg) {
    try { if (typeof ftAlert === "function") { ftAlert(msg); return; } } catch (e1) {}
    try { alert(msg); } catch (e2) {}
}

/* 严格数字解析（与 settings.html 的 parseStrict 一致，避免 prompt 兜底接受 1.3abc） */
function ftRhParseNum(v) {
    v = String(v === undefined || v === null ? "" : v).replace(/^\s+|\s+$/g, "");
    if (!/^[+-]?(\d+\.?\d*|\.\d+)$/.test(v)) return NaN;
    return parseFloat(v);
}
/* ---------- 配置文件（v1.0.50 起写入本机记忆目录，不再写插件安装目录） ----------
 * localStorage 不可用/被清空时的兜底记忆： %LOCALAPPDATA%\etFontTool\rhcfg.json。
 * WPS 会对本地加载项目录做完整性校验，插件目录里任何文件变化都会触发
 * “加载项已被修改，是否继续加载”弹窗，因此插件目录安装后保持零写入；
 * 记忆文件与助手 FtWinOwner.exe 的 hotkey.cfg 放在同一目录，卸载时一并清理。 */
function ftRhLocalDir() {
    try {
        var sh = new ActiveXObject("WScript.Shell");
        var d = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%\\etFontTool");
        if (d && d.charAt(0) !== "%") return d;      /* 环境变量没展开（被当字面量返回）→ 视为不可用 */
    } catch (eS) {}
    return "";
}
/* 尽力而为地把配置写入本机记忆目录（需要 ActiveX 可用的内核，如 Trident/IE 内核；
 * 纯 Chromium 内核拿不到 ActiveXObject，与旧版行为一致地退回 localStorage）。
 * 返回 true = 写入成功且回读内容一致。失败静默忽略，不影响使用。 */
function ftRhWriteFile(cfg) {
    var dir = ftRhLocalDir();
    if (!dir) return false;
    var text = JSON.stringify(cfg);
    try {
        var fso = new ActiveXObject("Scripting.FileSystemObject");
        if (!fso.FolderExists(dir)) fso.CreateFolder(dir);
        var path = dir + "\\rhcfg.json";
        var ts = fso.CreateTextFile(path, true);
        ts.Write(text);
        ts.Close();
        try {
            var tr = fso.OpenTextFile(path, 1);
            var back = tr.ReadAll();
            tr.Close();
            return (back === text);
        } catch (eV) { return true; }            /* 写入未抛错、回读受限：按成功处理 */
    } catch (eA) {}
    return false;
}
/* 读取本机记忆目录的 rhcfg.json */
function ftRhReadLocalFile() {
    var dir = ftRhLocalDir();
    if (!dir) return null;
    try {
        var fso = new ActiveXObject("Scripting.FileSystemObject");
        var path = dir + "\\rhcfg.json";
        if (fso.FileExists(path)) {
            var ts = fso.OpenTextFile(path, 1);
            var s = ts.ReadAll();
            ts.Close();
            return JSON.parse(s);
        }
    } catch (e1) {}
    return null;
}
/* 旧版配置文件 URL（页面所在目录 = 插件安装目录） */
function ftRhLegacyCfgUrl(name) {
    try {
        var href = window.location.href;
        var i = href.lastIndexOf("/");
        if (i > 0) return href.substring(0, i + 1) + name;
    } catch (e) {}
    return "";
}
/* 读取旧版（v1.0.49 及以前）写在插件安装目录里的 rhcfg.json —— 仅供迁移读取；
 * 绝不删除、不改写：插件目录内容保持安装时的原样，避免再次触发完整性校验弹窗。 */
function ftRhReadLegacyFile() {
    var url = ftRhLegacyCfgUrl("rhcfg.json");
    if (!url) return null;
    try {
        var xhr = new XMLHttpRequest();
        xhr.open("GET", url, false);
        xhr.send(null);
        if (xhr.status === 200 || xhr.status === 0) return JSON.parse(xhr.responseText);
    } catch (e1) {}
    try {
        var fso = new ActiveXObject("Scripting.FileSystemObject");
        var path = decodeURIComponent(url.replace(/^file:\/\/\//, "").replace(/\//g, "\\"));
        if (fso.FileExists(path)) {
            var ts = fso.OpenTextFile(path, 1);
            var s = ts.ReadAll();
            ts.Close();
            return JSON.parse(s);
        }
    } catch (e2) {}
    return null;
}

/* 读取行高参数：参数非法时回退默认值。
 * 只认 v=4（两套公式独立参数）的配置；v=3 配置自动迁移（旧系数/留白平移到
 * v4 对应项）；v=2 及更旧的配置忽略，用默认值（旧默认系数 1 会贴边，不再沿用）。 */
function ftRhCfg() {
    var cfg = null;
    try { cfg = JSON.parse(localStorage.getItem(FT_RH_KEY)); } catch (eL) {}
    if (!cfg || (cfg.v !== FT_RH_CFG_VERSION && cfg.v !== FT_RH_CFG_VERSION - 1)) {
        cfg = null;
        /* localStorage 里没有有效配置：先读本机记忆目录的 rhcfg.json；再读旧版
         * 写在插件目录里的 rhcfg.json（只读迁移：把参数带到新位置，不碰插件目录） */
        var f = ftRhReadLocalFile();
        if (f && (f.v === FT_RH_CFG_VERSION || f.v === FT_RH_CFG_VERSION - 1)) cfg = f;
        if (!cfg) {
            var fo = ftRhReadLegacyFile();
            if (fo && (fo.v === FT_RH_CFG_VERSION || fo.v === FT_RH_CFG_VERSION - 1)) {
                cfg = fo;
                try { if (cfg.v === FT_RH_CFG_VERSION) ftRhWriteFile(cfg); } catch (eM) {}   /* 迁移到新位置；失败不影响本次读取 */
            }
        }
    }
    /* v=3 → v=4 迁移：旧“固定留白”同时作为普通/合并留白的初始值，系数原样平移 */
    if (cfg && cfg.v === FT_RH_CFG_VERSION - 1) {
        cfg = { v: FT_RH_CFG_VERSION, nPad: cfg.pad, line: cfg.line, mPad: cfg.pad };
    }
    if (!cfg || cfg.v !== FT_RH_CFG_VERSION) cfg = null;
    var nPad = parseFloat(cfg && cfg.nPad), line = parseFloat(cfg && cfg.line), mPad = parseFloat(cfg && cfg.mPad);
    return {
        v:    FT_RH_CFG_VERSION,
        nPad: (isFinite(nPad) && nPad >= -50 && nPad <= 200) ? nPad : FT_RH_DEFAULT.nPad,
        line: (isFinite(line) && line >= 0.5 && line <= 5) ? line : FT_RH_DEFAULT.line,
        mPad: (isFinite(mPad) && mPad >= -50 && mPad <= 200) ? mPad : FT_RH_DEFAULT.mPad
    };
}
/* 保存行高参数：localStorage + 本机记忆目录 rhcfg.json 双写，保证“记忆”。
 * 返回 true = 至少一处写入成功；false = 两处都失败（参数本次仍生效）。 */
function ftRhSave(nPad, line, mPad) {
    var cfg = { v: FT_RH_CFG_VERSION, nPad: nPad, line: line, mPad: mPad };
    var ok = false;
    try { localStorage.setItem(FT_RH_KEY, JSON.stringify(cfg)); ok = true; } catch (eL) {}
    if (ftRhWriteFile(cfg)) ok = true;
    return ok;
}

/* 估算一段文本（无换行符）自动换行后的行数：中文/全角按 2，英文/数字/半角按 1 */
function ftEstimateWrapLines(text, charsPerLine) {
    if (text === "") return 1;
    var width = 0;
    for (var i = 0; i < text.length; i++) {
        width += (text.charCodeAt(i) > 255) ? 2 : 1;
    }
    return Math.max(1, Math.ceil(width / charsPerLine));
}

/* 执行调整行高；返回 {rows, cells, merges, clamped, autofit, autofitAttempted,
 *  autofitFailed, estimated, hidden, mergeCovered} 或抛错
 *  v1.0.48：
 *    · 差额补足制：行高优先满足普通格底高，合并区只补"总需求 - 各行底高之和"
 *      的差额（平均补到本区可见行）；不再强迫每行 ≥ 平均分摊值，消除普通格
 *      需求不均时旧算法的整体虚高。
 *    · 需求已被普通格覆盖的合并区计入 mergeCovered，结果提示明示
 *      "合并参数对它们不生效"，不再让用户猜调了没反应的原因。
 *  v1.0.46：
 *    · 原高保护收窄到“纯合并区行”（该行除合并区外没有普通单元格内容）；
 *      混有普通内容的行不再锁原高——此前这类行被旧高锁死，调整任何参数
 *      都看不到变化（跨行合并 + 普通内容混排的表格全表锁死的实测反馈）。
 *  v1.0.45：
 *    · 两套公式独立参数：普通单元格加“普通留白”（nPad），合并单元格按
 *      行数 × 字号 × 系数 + “合并留白”（mPad）；设置界面分开填写、分开记忆。
 *      v3 配置自动迁移（旧留白同时作为两套公式的初始留白），无需重新设置。
 *  v1.0.42：
 *    · 混合模式：普通单元格交给 AutoFit 真实测量（按连续行号分块调用），再加固定留白；
 *      合并单元格仍按 行数 × 字号 × 行高系数 + 固定留白 估算（AutoFit 忽略合并区）；
 *      两者在同一行取最大值。AutoFit 不可用时普通单元格退回估算（按单元格的自动换行
 *      状态折行），功能不中断。
 *    · 合并区宽度只算可见列；跨行合并只分摊到可见行，隐藏行份额并入可见行。
 *    · 所有含合并单元格的行都以改动前原行高为下限（含纯合并区行、AutoFit 不可用的
 *      兜底路径），不再叠加留白，重复点击不膨胀。
 *    · 选区逐个 area 手工求交，不依赖 app.Intersect 对“多区域选区”的处理。
 *    · 标准字号从 Workbook/Application 读取（Worksheet 没有 StandardFontSize）。
 *    · 按行块批量读 Value2，跳过空单元格；块内无合并时不逐格问 MergeCells。
 *    · 返回 autofitAttempted / autofitFailed，区分“没调用 AutoFit”和“调用失败”，
 *      避免纯合并区选区误报“WPS 不支持自动调整行高”。
 *    · 默认参数修正为 行高系数 1.3 / 留白 12 磅；旧版 v=2 配置不再读取。
 *  v1.0.34：
 *    · 每行可放字符数按 FT_RH_WIDTH_FACTOR 收紧（0.93），抵消单元格内边距与加粗字宽；
 *    · 计算高度超过 FT_RH_MAX_HEIGHT（409.5 磅，Excel/WPS 行高硬上限）时按上限写入，
 *      并统计“触顶行数”返回给调用方提示用户拆分内容。
 *  v1.0.33：
 *    · 支持合并单元格：文本/字号取合并区左上角；宽度取合并区所有列宽之和；
 *      合并区只要与选区相交就处理；跨行合并的高度平均分摊到合并区每一行；
 *    · 支持 Ctrl 多选的多个区域；列宽按工作表列号缓存，减少 COM 调用。 */
function ftApplyRowHeight(cfg) {
    var app = ftRhApp();
    if (!app) throw new Error("无法访问 WPS 表格接口。");
    var ws = app.ActiveSheet;
    var sel = app.Selection;

    if (!sel || !sel.Cells) throw new Error("请先选中单元格或整列！");
    if (!ws || !ws.UsedRange) throw new Error("当前没有活动工作表。");

    /* 选中整列/整行时收缩到实际使用范围，避免遍历百万行。
     * 始终逐个 area 手工求交，不依赖 app.Intersect 对“多区域选区”的处理：
     * WPS 文档只保证返回矩形区域，Ctrl 多选时可能只返回第一个 area；
     * 手工求交对单区域、多区域、整行整列都一致，且 app.Intersect 不可用也能工作。 */
    var used = ws.UsedRange;
    var ur1 = used.Row, uc1 = used.Column;
    var ur2 = ur1 + used.Rows.Count - 1, uc2 = uc1 + used.Columns.Count - 1;
    var areaSources = [];
    try {
        var ac = sel.Areas;
        for (var ai = 1; ai <= ac.Count; ai++) areaSources.push(ac.Item(ai));
    } catch (eAc) {}
    if (!areaSources.length) areaSources.push(sel);       /* 个别内核无 Areas：按单区域处理 */
    var areas = [];
    for (var aj = 0; aj < areaSources.length; aj++) {
        var ar = areaSources[aj];
        if (!ar) continue;
        var ar1, ac1, ar2, ac2;
        try {
            ar1 = ar.Row; ac1 = ar.Column;
            ar2 = ar1 + ar.Rows.Count - 1; ac2 = ac1 + ar.Columns.Count - 1;
        } catch (eAr) { continue; }
        var ir1 = Math.max(ar1, ur1), ic1 = Math.max(ac1, uc1);
        var ir2 = Math.min(ar2, ur2), ic2 = Math.min(ac2, uc2);
        if (ir1 <= ir2 && ic1 <= ic2) {
            try { areas.push(ws.Range(ws.Cells.Item(ir1, ic1), ws.Cells.Item(ir2, ic2))); } catch (eR) {}
        }
    }
    if (!areas.length) throw new Error("选中区域内没有数据，未执行调整。");

    /* 列宽缓存：按工作表列号缓存（列宽与行无关） */
    var widthCache = {};
    function colWidth(sheetCol) {
        var k = String(sheetCol);
        if (widthCache[k] !== undefined) return widthCache[k];
        var w = 0;
        try { w = ws.Columns.Item(sheetCol).ColumnWidth; } catch (eW) {}
        if (!w || w <= 0) w = 8.43;
        widthCache[k] = w;
        return w;
    }
    /* 列是否隐藏（缓存）：合并区宽度只算可见列，隐藏列不占显示宽度 */
    var colHiddenCache = {};
    function colHidden(sheetCol) {
        var k = String(sheetCol);
        if (colHiddenCache[k] !== undefined) return colHiddenCache[k];
        var hd = false;
        try { hd = ws.Columns.Item(sheetCol).Hidden === true; } catch (eHd2) {}
        colHiddenCache[k] = hd;
        return hd;
    }

    /* 两套公式独立参数（v1.0.45）：nPad 只加在普通单元格（AutoFit/兜底估算）上，
     * mPad 只加在合并单元格估算上；line 是合并单元格的行高系数。
     * 调用方传入非法/旧版参数时，回退到记忆值，避免算出 NaN 行高。 */
    var lineFactor = cfg.line, padNormal = cfg.nPad, padMerge = cfg.mPad;
    if (!(typeof lineFactor === "number" && isFinite(lineFactor)) ||
        !(typeof padNormal === "number" && isFinite(padNormal)) ||
        !(typeof padMerge === "number" && isFinite(padMerge))) {
        cfg = ftRhCfg();
        lineFactor = cfg.line; padNormal = cfg.nPad; padMerge = cfg.mPad;
    }

    /* 工作簿标准字号：ColumnWidth 以标准字体“0”的宽度为单位，换算每行字符数要用它。
     * 注意从 Workbook/Application 读取；Worksheet 没有 StandardFontSize。 */
    var stdFontSize = ftRhStdFontSize();

    /* 估算文本内容高度（不含留白）：行数 × 字号 × 行高系数。
     * wrap=false（单元格未开自动换行）时文字只显示一行，不按折行估算。 */
    function estimateTextHeight(text, fontSize, totalWidth, wrap) {
        var charsPerLine = Math.max(1, Math.floor(totalWidth * FT_RH_WIDTH_FACTOR * (stdFontSize / fontSize)));
        var segments = String(text).split("\n");
        var totalLines = 0;
        for (var s = 0; s < segments.length; s++) {
            totalLines += (wrap === false) ? 1 : ftEstimateWrapLines(segments[s], charsPerLine);
        }
        return Math.max(0, totalLines * fontSize * lineFactor);
    }
    /* 单元格是否开了自动换行；读不到时按已开启处理（与旧行为一致） */
    function readWrap(cell) {
        try { return cell.WrapText !== false; } catch (eWp) { return true; }
    }
    /* 读单元格显示文本（Text 优先，取不到时退回 Value2） */
    function readText(cell) {
        var text = null;
        try { text = cell.Text; } catch (eT) {}
        if (text === null || text === undefined || text === "") {
            try { text = cell.Value2; } catch (eV) {}
        }
        if (text === null || text === undefined) return null;
        text = String(text);
        if (text.replace(/\s/g, "") === "") return null;      /* 跳过空白单元格 */
        return text;
    }
    function readFontSize(cell) {
        var fontSize = 11;
        try { fontSize = cell.Font.Size || 11; } catch (eF) {}
        if (!fontSize || fontSize <= 0) fontSize = 11;
        return fontSize;
    }
    /* 读取某行当前行高；读不到/非法（如隐藏行返回 0）时返回 NaN */
    function readRowHeight(rowNum) {
        try {
            var h = ws.Rows.Item(rowNum).RowHeight;
            return (typeof h === "number" && isFinite(h) && h > 0) ? h : NaN;
        } catch (eH) { return NaN; }
    }
    /* 行是否隐藏（手动隐藏或被筛选隐藏）；读不到时视为未隐藏 */
    var hiddenCache = {};
    function rowHidden(rowNum) {
        var k = String(rowNum);
        if (hiddenCache[k] !== undefined) return hiddenCache[k];
        var hd = false;
        try { hd = ws.Rows.Item(rowNum).Hidden === true; } catch (eHd) {}
        hiddenCache[k] = hd;
        return hd;
    }
    /* 行内是否含合并单元格（MergeCells：全合并 true、全不合并 false、混合 null） */
    function rowHasMerge(rowNum) {
        try {
            var mc = ws.Rows.Item(rowNum).MergeCells;
            return mc === true || mc === null;
        } catch (eM2) { return false; }
    }

    var autoRows = {};       /* 行号 -> true：含普通单元格内容的行，交给 AutoFit 量高 */
    var estHeights = {};     /* 行号 -> 普通单元格估算高度（AutoFit 不可用时的兜底，不含留白） */
    var mergeRows = {};      /* 行号 -> true：合并区涉及的行（v1.0.48 只记涉及，不再记分摊值） */
    var mergeReqs = [];      /* 合并区需求清单：{mh, visList[]}，mh=内容估算+合并留白（差额在定稿阶段补足） */
    var processedMerge = {}; /* 合并区地址去重（选区会命中合并区的每个格子） */
    var mergeCandidateRows = {}; /* 含合并单元格的块内的行：定稿前再精确判断 rowHasMerge */
    var cellCount = 0, mergeCount = 0;

    /* 处理一个合并单元格：文本/字号取合并区左上角，宽度取合并区所有可见列宽之和。
     * 合并区可能只有一部分落在选区内：当前格在选区内，就说明一定有交集。 */
    function processMerged(cell, rowIdx) {
        var ma = null;
        try { ma = cell.MergeArea; } catch (eMA) {}
        if (!ma) return;
        var key = "";
        try { key = String(ma.Address); } catch (eAD) { key = ""; }
        if (key && processedMerge[key]) return;      /* 同一合并区只算一次 */
        if (key) processedMerge[key] = true;

        var anchor = null;
        try { anchor = ma.Cells.Item(1, 1); } catch (eAN) {}
        if (!anchor) return;
        var mText = readText(anchor);
        if (mText === null) return;                  /* 合并区为空：不调整 */
        var mFontSize = readFontSize(anchor);

        /* 宽度 = 合并区所有可见列宽之和（不能只取左上角那一列；隐藏列不占显示宽度） */
        var firstCol = 1, mCols = 1, mRows = 1, firstRow = rowIdx;
        try { firstCol = ma.Column; mCols = ma.Columns.Count; mRows = ma.Rows.Count; firstRow = ma.Row; } catch (eMC) {}
        var totalWidth = 0;
        for (var q = 0; q < mCols; q++) {
            if (colHidden(firstCol + q)) continue;
            totalWidth += colWidth(firstCol + q);
        }
        if (totalWidth <= 0) return;                 /* 合并区全在隐藏列：内容不可见，不调整 */

        /* 合并区总需求 = 估算内容高度 + 合并留白（mPad）。v1.0.48 起不再把需求平均
         * 分摊到每行（那会强迫每行 ≥ 平均值，普通格需求不均时整体虚高），改为记录
         * 总需求，定稿阶段先满足普通格、再按差额补足。跨行合并只补到可见行
         * （隐藏行不设行高，设了会使其重新显示），隐藏行的份额并入可见行需求。 */
        var mh = estimateTextHeight(mText, mFontSize, totalWidth, readWrap(anchor)) + padMerge;
        var visList = [];
        for (var t = 0; t < mRows; t++) {
            var tr = firstRow + t;
            if (!rowHidden(tr)) visList.push(tr);
        }
        if (visList.length <= 0) return;             /* 合并区整段在隐藏行里：不调整 */
        for (var t2 = 0; t2 < visList.length; t2++) mergeRows[visList[t2]] = true;
        mergeReqs.push({ mh: mh, visList: visList });
        mergeCount++;
        cellCount++;
    }

    /* 处理一个普通单元格：记下行号，稍后交给 AutoFit；同时留一份估算高度兜底。 */
    function processNormal(cell, rowIdx, sheetCol) {
        var text = readText(cell);
        if (text === null) return;
        cellCount++;
        autoRows[rowIdx] = true;
        var est = estimateTextHeight(text, readFontSize(cell), colWidth(sheetCol), readWrap(cell));
        if (estHeights[rowIdx] === undefined || estHeights[rowIdx] < est) estHeights[rowIdx] = est;
    }

    /* Value2 取值：单格返回标量，多格返回二维数组（WPS JSA 正常为 0 起始；
     * 兼容个别内核返回 1 起始数组或一维数组）。 */
    function valAt(vals, r, c, rows, cols) {
        if (vals === null || vals === undefined) return null;
        if (typeof vals !== "object" || !vals.length) return vals;   /* 单格标量 */
        /* 判断数组起始下标：第 0 行不存在而第 1 行存在 → 1 起始 */
        var base = 0;
        if (vals[0] === undefined && vals[1] !== undefined) base = 1;
        var row = vals[r + base];
        if (row && typeof row === "object" && row[c + base] !== undefined) return row[c + base];
        if (row && typeof row !== "object") {
            if (rows === 1) return vals[c + base];
            if (cols === 1) return vals[r + base];
        }
        return null;
    }

    var CHUNK_ROWS = 2000;          /* 无合并块：一次读 2000 行 */
    var MERGE_CHUNK_ROWS = 500;     /* 有合并块：逐格检查，块小一点 */
    for (var a = 0; a < areas.length; a++) {
        var area = areas[a];
        var r1 = area.Row, c1 = area.Column;
        var nr = area.Rows.Count, nc = area.Columns.Count;
        if (!(nr > 0 && nc > 0)) continue;

        /* 按列数自适应块高：每块最多约 20 万个单元格，避免“整行选择”时单块过大 */
        var chunkRows = Math.max(200, Math.min(CHUNK_ROWS, Math.floor(200000 / Math.max(1, nc))));
        for (var row0 = 0; row0 < nr; row0 += chunkRows) {
            var blockRows = Math.min(chunkRows, nr - row0);
            var br1 = r1 + row0, br2 = br1 + blockRows - 1;
            var blockRange;
            try { blockRange = ws.Range(ws.Cells.Item(br1, c1), ws.Cells.Item(br2, c1 + nc - 1)); } catch (eBR) { continue; }
            /* 整块没有合并单元格时，空格可以直接跳过，不必逐格问 MergeCells。
             * 另外看整行块（已用区域的所有列）是否有合并：选区外的合并区也要保护原行高。
             * 只检查到已用区域最后一列，避免对 16384 列做无谓扫描。 */
            var blockMerge = false, rowBlockMerge = false;
            try { blockMerge = blockRange.MergeCells; } catch (eBM) { blockMerge = true; }
            try { rowBlockMerge = ws.Range(ws.Cells.Item(br1, 1), ws.Cells.Item(br2, uc2)).MergeCells; } catch (eRBM) { rowBlockMerge = true; }
            var hasMerge = (blockMerge !== false);
            if (blockMerge !== false || rowBlockMerge !== false) {
                /* 记下“这个块里可能有合并”的行，定稿前只对这些行做精确的 rowHasMerge，
                 * 避免对整列普通数据逐行发 COM 请求 */
                for (var mr = br1; mr <= br2; mr++) mergeCandidateRows[mr] = true;
            }
            var step = hasMerge ? Math.min(MERGE_CHUNK_ROWS, blockRows) : blockRows;

            for (var sub = 0; sub < blockRows; sub += step) {
                var sr1 = br1 + sub, sr2 = Math.min(br2, sr1 + step - 1);
                var subRange;
                try { subRange = ws.Range(ws.Cells.Item(sr1, c1), ws.Cells.Item(sr2, c1 + nc - 1)); } catch (eSR) { continue; }
                var vals = null;
                try { vals = subRange.Value2; } catch (eV) {}
                var subRows = sr2 - sr1 + 1;
                for (var rr = 0; rr < subRows; rr++) {
                    var rowIdx = sr1 + rr;
                    for (var cc = 0; cc < nc; cc++) {
                        var v = valAt(vals, rr, cc, subRows, nc);
                        var empty = (v === null || v === undefined || v === "");
                        if (!hasMerge && empty) continue;      /* 无合并块：空格零 COM 调用 */
                        var cell;
                        try { cell = subRange.Cells.Item(rr + 1, cc + 1); } catch (eC) { continue; }
                        if (!cell) continue;
                        var isMerged = false;
                        if (hasMerge) {
                            try { isMerged = !!cell.MergeCells; } catch (eM) {}
                        }
                        if (isMerged) processMerged(cell, rowIdx);
                        else if (!empty) processNormal(cell, rowIdx, c1 + cc);
                    }
                }
            }
        }
    }

    /* 汇总需要调整的行（普通单元格行 ∪ 合并区涉及行） */
    var rowsMap = {};
    for (var k1 in autoRows) if (Object.prototype.hasOwnProperty.call(autoRows, k1)) rowsMap[k1] = true;
    for (var k2 in mergeRows) if (Object.prototype.hasOwnProperty.call(mergeRows, k2)) rowsMap[k2] = true;
    var rows = [];
    for (var k3 in rowsMap) if (Object.prototype.hasOwnProperty.call(rowsMap, k3)) rows.push(Number(k3));
    rows.sort(function (x, y) { return x - y; });
    if (rows.length === 0) throw new Error("选中区域内没有可调整的内容。");

    /* 改动前记录“纯合并区行”的原行高（v1.0.46 收窄保护范围）：
     * 只对“该行除合并区外没有任何普通单元格内容”的行以原高为下限——这类行
     * AutoFit 管不到，全靠公式估算，估矮了会截字，所以保底不压矮。
     * 混有普通单元格的行（如左侧跨行合并 + 右侧普通内容）不再锁原高：
     * 普通内容由 AutoFit 真实测量可靠，合并区需求由差额补足保证（v1.0.48），
     * 参数调整（升/降）都能生效；公式幂等，反复点击不会膨胀。
     * 只对“可能含合并”的行做精确 rowHasMerge：mergeRows 是已处理合并区涉及的行，
     * mergeCandidateRows 是含合并块内的行（可覆盖选区外的合并区），
     * 普通数据块不会逐行发 COM 请求。 */
    var origH = {};
    for (var r0 = 0; r0 < rows.length; r0++) {
        var rn0 = rows[r0];
        if (autoRows[rn0]) continue;                        /* 混有普通内容的行：不锁原高（v1.0.46） */
        if (!mergeCandidateRows[rn0] && mergeRows[rn0] === undefined) continue;
        if (!rowHasMerge(rn0)) continue;
        var oh = readRowHeight(rn0);
        if (isFinite(oh)) origH[rn0] = oh;
    }

    var clamped = 0, usedAutoFit = false, estimated = 0, skippedHidden = 0;
    var autofitAttempted = false, autofitFailed = false;
    var autoBase = {};        /* 行号 -> AutoFit 量得的内容高度（不含留白） */

    var oldScreen = null;
    try { oldScreen = app.ScreenUpdating; app.ScreenUpdating = false; } catch (eS) {}
    try {
        /* 1) 普通单元格：按连续行号分块调用 AutoFit（一块一次 COM 调用，减少开销）。
         *    AutoFit 会按真实字体/字号/折行重算整行高度；合并区被它忽略，由第 2 步补齐。
         *    隐藏行不参与（给隐藏行设行高会使其重新显示）。 */
        var autoList = [];
        for (var k4 in autoRows) {
            if (!Object.prototype.hasOwnProperty.call(autoRows, k4)) continue;
            if (rowHidden(Number(k4))) continue;
            autoList.push(Number(k4));
        }
        autoList.sort(function (x, y) { return x - y; });
        var i = 0;
        while (i < autoList.length) {
            var j = i;
            while (j + 1 < autoList.length && autoList[j + 1] === autoList[j] + 1) j++;
            var br1 = autoList[i], br2 = autoList[j];
            autofitAttempted = true;
            try {
                ws.Range(br1 + ":" + br2).EntireRow.AutoFit();
                usedAutoFit = true;
                for (var fr = br1; fr <= br2; fr++) {
                    autoBase[fr] = readRowHeight(fr);
                }
            } catch (eF) {
                /* 当前 WPS 不支持 AutoFit（或本次执行失败）：停止尝试，普通单元格退回估算 */
                autofitFailed = true;
                break;
            }
            i = j + 1;
        }

        /* 2) 两遍定稿（v1.0.48 差额补足制）：
         *    第一遍按普通格定每行底高（AutoFit 结果/估算 + 普通留白 nPad）；
         *    第二遍逐个合并区比较"各行底高之和"与"合并区总需求（含合并留白）"，
         *    差额 > 0 时平均补到本区可见行——普通格需求优先满足，合并区只补不足，
         *    不再强迫每行 ≥ 平均分摊值（普通格需求不均时旧算法会整体虚高）。
         *    需求已被底高之和覆盖的合并区计入 mergeCovered（结果提示明示，
         *    合并参数对它们不生效）。纯合并区行仍以改动前原行高为下限（v1.0.46）；
         *    超过上限按上限写入并统计；隐藏行跳过。 */
        var base = {};        /* 行号 -> 普通格底高（含 nPad）；纯合并区行初始为 0 */
        for (var j0 = 0; j0 < rows.length; j0++) {
            var rn0 = rows[j0];
            if (!autoRows[rn0] || rowHidden(rn0)) continue;
            var b = autoBase[rn0];
            if (!(typeof b === "number" && isFinite(b) && b > 0)) {
                b = estHeights[rn0] || 0;
                estimated++;
            }
            base[rn0] = b + padNormal;
        }
        var mergeCovered = 0;
        for (var q3 = 0; q3 < mergeReqs.length; q3++) {
            var req = mergeReqs[q3];
            var sumBase = 0;
            for (var q4 = 0; q4 < req.visList.length; q4++) sumBase += (base[req.visList[q4]] || 0);
            var deficit = req.mh - sumBase;
            if (deficit <= 0) { mergeCovered++; continue; }   /* 普通格高度已覆盖合并区需求 */
            var add = deficit / req.visList.length;           /* 差额平均补到本区可见行 */
            for (var q5 = 0; q5 < req.visList.length; q5++) {
                base[req.visList[q5]] = (base[req.visList[q5]] || 0) + add;
            }
        }
        for (var j2 = 0; j2 < rows.length; j2++) {
            var rn = rows[j2];
            if (rowHidden(rn)) { skippedHidden++; continue; }
            var h = base[rn] || 0;
            if (origH[rn] !== undefined && origH[rn] > h) h = origH[rn];   /* 纯合并区行不低于原行高 */
            if (h < 1) h = 1;                       /* 留白为负时不让行高 ≤ 0（0 会隐藏该行） */
            if (h > FT_RH_MAX_HEIGHT) { clamped++; h = FT_RH_MAX_HEIGHT; }
            ws.Rows.Item(rn).RowHeight = h;
        }
    } finally {
        try { if (oldScreen !== null) app.ScreenUpdating = oldScreen; } catch (eS2) {}
    }
    return { rows: rows.length - skippedHidden, cells: cellCount, merges: mergeCount, clamped: clamped,
             autofit: usedAutoFit, autofitAttempted: autofitAttempted, autofitFailed: autofitFailed,
             estimated: estimated, hidden: skippedHidden, mergeCovered: mergeCovered };
}

/* 触顶提示文案（功能区按钮与【设置】对话框共用） */
function ftRhClampNote(r) {
    if (!r || !r.clamped) return "";
    return "\n\n注意：有 " + r.clamped + " 行的内容超过行高上限 " + FT_RH_MAX_HEIGHT +
        " 磅（表格软件的硬限制），已按上限设置但仍无法完整显示。\n" +
        "请把这些单元格的内容拆分到多个单元格/多行，或减小字号、加宽列。";
}

/* 结果说明：当前模式（AutoFit 是否可用）与所用参数（v1.0.48 差额补足制） */
function ftRhModeNote(r, cfg) {
    var s = "\n\n";
    if (r && r.autofitFailed) {
        s += "普通单元格：WPS 自动测量失败，按公式估算 + 留白 " + cfg.nPad + " 磅\n";
    } else if (r && r.autofitAttempted) {
        s += "普通单元格：WPS 自动测量行高 + 留白 " + cfg.nPad + " 磅\n";
    } else {
        s += "普通单元格：按内容估算行高 + 留白 " + cfg.nPad + " 磅\n";
    }
    s += "合并单元格：行数 × 字号 × " + cfg.line + " + " + cfg.mPad + "（磅）";
    if (r && r.autofitFailed) {
        s += "\n（AutoFit 执行失败，普通单元格已按公式估算）";
    } else if (r && !r.autofitAttempted) {
        s += "\n（本次选区没有需要自动测量的普通单元格，普通单元格按公式估算）";
    } else if (r && r.estimated > 0) {
        s += "\n（其中 " + r.estimated + " 行无法自动测量，已按公式估算）";
    }
    if (r && r.mergeCovered > 0) {
        s += "\n（其中 " + r.mergeCovered + " 个合并区的高度已由普通格覆盖，行高系数/合并留白对它们不生效）";
    }
    if (r && r.hidden > 0) s += "\n（已跳过 " + r.hidden + " 个隐藏行，未改动）";
    return s;
}

/* 防止双击功能区按钮时重复执行（第二次通常幂等，但大选区会翻倍耗时） */
var FT_RH_BUSY = false;
function OnFtRowHeightClick(control) {
    if (FT_RH_BUSY) return;
    FT_RH_BUSY = true;
    try {
        var cfg = ftRhCfg();
        var r = ftApplyRowHeight(cfg);
        ftRhAlert("行高设置完成！共调整 " + r.rows + " 行" + (r.merges ? "（含 " + r.merges + " 个合并单元格）" : "") + "。" +
            ftRhModeNote(r, cfg) + "\n可在【设置】中修改（已记忆）。" + ftRhClampNote(r));
    } catch (e) {
        ftRhAlert("调整行高失败：" + (e && e.message ? e.message : e));
    } finally {
        FT_RH_BUSY = false;
    }
}

/* 【设置】：模态对话框（settings.html）。窗口打不开时退化为输入框逐项询问。 */
function OnFtSettingsClick(control) {
    /* 独立宏环境可能没有 main.js 的 ftOpenSettingsDialog：跳过弹窗，走 prompt 兜底 */
    try {
        if (typeof ftOpenSettingsDialog === "function" && ftOpenSettingsDialog()) return;
    } catch (eD) {}

    /* 回退：WPS 不支持 Web 对话框时，用输入框逐项设置并记忆 */
    if (typeof prompt !== "function") {
        ftRhAlert("当前环境不支持输入框，请用功能区【设置】按钮打开对话框修改。");
        return;
    }
    var cur = ftRhCfg();
    var l = prompt("合并单元格：行高 = 行数 × 字号 × 行高系数 + 合并留白（磅）\n普通单元格由 WPS 自动测量行高，再加普通留白。\n\n请输入【行高系数】（默认 1.3，范围 0.5～5）：", String(cur.line));
    if (l === null) return;
    var line = ftRhParseNum(l);
    if (isNaN(line) || line < 0.5 || line > 5) { ftRhAlert("行高系数无效，未保存。"); return; }
    var p1 = prompt("请输入【合并单元格留白】（磅，默认 12，范围 -50～200）：", String(cur.mPad));
    if (p1 === null) return;
    var mPad = ftRhParseNum(p1);
    if (isNaN(mPad) || mPad < -50 || mPad > 200) { ftRhAlert("合并单元格留白无效，未保存。"); return; }
    var p2 = prompt("请输入【普通单元格留白】（磅，默认 12，范围 -50～200；加在 WPS 自动测量的行高上）：", String(cur.nPad));
    if (p2 === null) return;
    var nPad = ftRhParseNum(p2);
    if (isNaN(nPad) || nPad < -50 || nPad > 200) { ftRhAlert("普通单元格留白无效，未保存。"); return; }
    if (ftRhSave(nPad, line, mPad)) {
        ftRhAlert("已保存并记忆：普通单元格自动测量 + " + nPad + " 磅；合并单元格行高 = 行数 × 字号 × " + line + " + " + mPad + "（磅）");
    } else {
        ftRhAlert("保存失败：无法写入 localStorage 或本机记忆文件 rhcfg.json，参数本次有效但可能不会被记忆。");
    }
}
