/*
 * ============================================================
 *  字体批量修改工具 · 核心引擎 engine.js
 *  ------------------------------------------------------------
 *  在指定范围内逐单元格查找文字，只对“匹配到的字符”应用字体
 *  格式（或替换文字后套用格式），单元格内其他文字的格式全部保留。
 *  入口：ftMainRun(preview)
 *  ------------------------------------------------------------
 *  性能策略：优先用整块 Range.Value() 读取区域内容（少量 COM
 *  调用），在 JS 内完成查找，再只对命中单元格做 COM 操作；
 *  大区域自动分块读取（每块 ≤ FT_CHUNK_CELLS 个单元格），
 *  降低一次性读取的内存峰值；读取失败时自动退回逐格读取。
 *  ------------------------------------------------------------
 *  v1.0.21：大区域分块读取。
 *  v1.0.31：移除恢复点/撤销功能（引擎不再快照、不再创建隐藏工作表）。
 *  v1.0.20：入口处惰性初始化运行环境（配合外壳按需加载引擎）。
 * ============================================================
 */

var FT_VERSION = "1.0.51";

/* ---------- 运行环境（惰性初始化；外壳/对话框各自注入 FT_APP） ---------- */
function ftEnsureApp() {
    var hasApp = (typeof FT_APP !== "undefined") && !!FT_APP;
    if (!hasApp && typeof ftApp === "function") {
        try { ftApp(); hasApp = (typeof FT_APP !== "undefined") && !!FT_APP; } catch (eApp) {}
    }
    return hasApp ? FT_APP : null;
}

/* 颜色名 → WPS 颜色值（BGR）；返回 null 表示没有可用的有效颜色 */
function ftColorValue() {
    var s = FT_STATE;
    if (s.color === -1) {
        var h = String(s.colorCustom || "").toUpperCase();
        if (!/^[0-9A-F]{6}$/.test(h)) return null;      /* 无有效自定义色 */
        var r = parseInt(h.substr(0, 2), 16), g = parseInt(h.substr(2, 2), 16), b = parseInt(h.substr(4, 2), 16);
        return r + g * 256 + b * 65536;                 /* RRGGBB → BGR 数值 */
    }
    /* 预设索引 → BGR 数值（1 红 2 黑 3 蓝 4 绿 5 白 6 黄 7 橙 8 紫 9 青
       10 深红 11 深蓝 12 深绿 13 棕 14 粉红 15 灰 16 金橙） */
    var map = {
        1: 255, 2: 0, 3: 16711680, 4: 65280,
        5: 16777215, 6: 65535, 7: 51455, 8: 8388736, 9: 16776960,
        10: 128, 11: 8388608, 12: 32768, 13: 2763429, 14: 13353215,
        15: 8421504, 16: 2336501
    };
    return (map[s.color] !== undefined) ? map[s.color] : null;
}

/* 全角→半角归一（不区分全/半角时使用；逐字符 1:1 映射，不改变字符位置） */
function ftNarrowW(ch) {
    var c = ch.charCodeAt(0);
    if (c === 0x3000) return " ";                        /* 全角空格 */
    if (c >= 0xFF01 && c <= 0xFF5E) return String.fromCharCode(c - 0xFEE0);
    return ch;
}
function ftNormText(t, widthSens) {
    if (widthSens) return String(t);
    var s = String(t), out = [];
    for (var i = 0; i < s.length; i++) out.push(ftNarrowW(s.charAt(i)));
    return out.join("");
}
function ftRegexEscape(c) {
    return /[\\^$.*+?()|[\]{}]/.test(c) ? "\\" + c : c;
}

/* 中英文混合词边界：JS 的 \b 对中文无效，优先使用环视；
 * 老内核不支持 lookbehind 时退回 \b（仅对英文生效）。 */
var FT_HAS_LOOKBEHIND = false;
try { new RegExp("(?<!a)b"); FT_HAS_LOOKBEHIND = true; } catch (eLB) {}
var FT_BOUNDARY_START = FT_HAS_LOOKBEHIND ? "(?<![0-9A-Za-z_\\u4e00-\\u9fff])" : "\\b";
var FT_BOUNDARY_END   = "(?![0-9A-Za-z_\\u4e00-\\u9fff])";

/* 查找结果缓存：同一模式只编译一次，避免逐单元格 new RegExp */
var FT_FIND_CACHE = {};
var FT_CHUNK_CELLS = 65536;          /* 分块读取：每块最大单元格数 */
var FT_IDX_FLAG = null;

function ftHasIndices() {
    if (FT_IDX_FLAG !== null) return FT_IDX_FLAG;
    try {
        var probe = new RegExp("(x)(y)", "gd").exec("xy");
        FT_IDX_FLAG = !!(probe && probe.indices);
    } catch (eD) { FT_IDX_FLAG = false; }
    return FT_IDX_FLAG;
}

/* Word 风格通配符 → JS RegExp 源码（递归下降）
 * 支持：* 任意串(最短匹配，Word语义)  ? 单字符  [0-9]/[a-z]/[!x] 字符类
 *       < 词首  > 词尾  (…|…) 分组与或  {n}/{n,}/{n,m} 次数  @ 前一元素一次以上
 *       \x 转义特殊字符（Word 风格）；~x 转义（Excel 风格，兼容旧用法）
 * 分组捕获供“替换为”中 \1…\9 引用（环境支持 indices 时可用） */
function ftWildcardToRegex(p2) {
    var P_SPEC = "*?[](){}<>|@\\~";
    function part(a, b) {
        var s = "", k = a, lastQuant = false;   /* lastQuant：上一 token 是否量词（防 a*+ 类语法错误） */
        while (k < b) {
            var ch = p2.charAt(k);
            if (ch === "~" && k + 1 < b) { s += ftRegexEscape(p2.charAt(++k)); k++; lastQuant = false; continue; }
            if (ch === "\\" && k + 1 < b && P_SPEC.indexOf(p2.charAt(k + 1)) !== -1) {
                s += ftRegexEscape(p2.charAt(++k)); k++; lastQuant = false; continue;
            }
            if (ch === "*") { s += "[\\s\\S]*?"; k++; lastQuant = true; continue; }
            if (ch === "?") { s += "[\\s\\S]"; k++; lastQuant = false; continue; }
            if (ch === "<") { s += FT_BOUNDARY_START; k++; lastQuant = false; continue; }
            if (ch === ">") { s += FT_BOUNDARY_END; k++; lastQuant = false; continue; }
            if (ch === "@") {   /* 前一元素一次以上 */
                if (s === "" || lastQuant) { s += ftRegexEscape(ch); k++; lastQuant = false; continue; }
                s += "+"; k++; lastQuant = true; continue;
            }
            if (ch === "|") { s += "|"; k++; lastQuant = false; continue; }
            if (ch === "(") {
                var depth = 1, e = k + 1;
                while (e < b) {
                    if (p2.charAt(e) === "(") depth++;
                    else if (p2.charAt(e) === ")") { depth--; if (depth === 0) break; }
                    e++;
                }
                if (depth !== 0) { s += ftRegexEscape(ch); k++; lastQuant = false; continue; }   /* 未闭合按字面 */
                s += "(" + part(k + 1, e) + ")";   /* 捕获组：供 \1…\9 引用 */
                k = e + 1; lastQuant = false; continue;
            }
            if (ch === "[") {
                var j2 = -1;
                for (var q = k + 1; q < b; q++) { if (p2.charAt(q) === "]") { j2 = q; break; } }
                if (j2 === -1) { s += ftRegexEscape(ch); k++; lastQuant = false; continue; }
                var body = p2.substring(k + 1, j2), neg = "";
                if (body.charAt(0) === "!" || body.charAt(0) === "^") { neg = "^"; body = body.substring(1); }
                var safe = body.replace(/[\\\]\^]/g, "\\$&");
                if (!safe) { s += "[^\\s\\S]"; k = j2 + 1; lastQuant = false; continue; }   /* 空类恒不匹配 */
                s += "[" + neg + safe + "]";
                k = j2 + 1; lastQuant = false; continue;
            }
            if (ch === "{") {   /* {n} {n,} {n,m} */
                var j3 = -1;
                for (var q3 = k + 1; q3 < b; q3++) { if (p2.charAt(q3) === "}") { j3 = q3; break; } }
                var inner = (j3 === -1) ? "" : p2.substring(k + 1, j3);
                var ok3 = (s !== "" && !lastQuant && j3 !== -1) &&
                          /^\d+(,\d*)?$/.test(inner) && (inner.indexOf(",") === -1 || inner.length > 1);
                if (ok3) { s += "{" + inner + "}"; k = j3 + 1; lastQuant = true; continue; }
                s += ftRegexEscape(ch); k++; lastQuant = false; continue;
            }
            s += ftRegexEscape(ch); k++; lastQuant = false;
        }
        return s;
    }
    return part(0, p2.length);
}

/* 编译查找模式；返回 {literal} / {re, idxFlag} / {error} */
function ftCompilePattern(pat, opts) {
    var matchCase = !!opts.matchCase;
    var wildcard  = !!opts.wildcard;
    var widthSens = (opts.widthSens !== false);   /* 缺省视为区分 */
    var key = String(pat) + "\u0000" + (matchCase ? 1 : 0) + (wildcard ? 1 : 0) + (widthSens ? 1 : 0);
    var hit = FT_FIND_CACHE[key];
    if (hit) return hit;

    var p2 = ftNormText(String(pat), widthSens);
    if (!matchCase) p2 = p2.toLowerCase();

    var out;
    if (!wildcard) {
        out = { literal: p2 };
    } else {
        var reStr = ftWildcardToRegex(p2);
        var idxFlag = ftHasIndices();
        var flags = "g" + (idxFlag ? "d" : "");
        try {
            out = { re: new RegExp(reStr, flags), idxFlag: idxFlag, reStr: reStr };
        } catch (e) {
            out = { error: (e && e.message) ? e.message : String(e) };
        }
    }
    FT_FIND_CACHE[key] = out;
    return out;
}

/* 在文本中查找全部出现位置，返回 [起始(1基), 长度, 分组文本] 数组
 * opts: { matchCase 区分大小写, wildcard 使用通配符, widthSens 区分全/半角 } */
function ftFindAll(txt, pat, opts) {
    var res = [];
    if (!pat) return res;
    var matchCase = !!opts.matchCase;
    var widthSens = (opts.widthSens !== false);
    var t2 = ftNormText(String(txt), widthSens);
    if (!matchCase) t2 = t2.toLowerCase();

    var c = ftCompilePattern(pat, opts);
    if (c.error) return res;

    if (c.literal !== undefined) {
        if (c.literal === "") return res;
        var idx = 0;
        while ((idx = t2.indexOf(c.literal, idx)) !== -1) {
            res.push([idx + 1, c.literal.length]);
            idx += c.literal.length;
        }
        return res;
    }

    var re = c.re, idxFlag = c.idxFlag;
    re.lastIndex = 0;
    var m;
    while ((m = re.exec(t2)) !== null) {
        if (m[0].length === 0) { re.lastIndex++; continue; }   /* 空匹配保护 */
        var gtexts = null;
        if (idxFlag && m.indices && m.indices.length > 1) {
            gtexts = [];
            for (var gi = 1; gi < m.indices.length; gi++) {
                var gpos = m.indices[gi];
                /* 位置在归一文本 t2 上，但归一为逐字符 1:1 映射，可直接切片原始文本 */
                gtexts.push((gpos && typeof gpos[0] === "number") ? String(txt).substr(gpos[0], gpos[1] - gpos[0]) : "");
            }
        }
        res.push([m.index + 1, m[0].length, gtexts]);
        re.lastIndex = m.index + m[0].length;
    }
    return res;
}

/* 对 Characters 片段应用所选格式（只动匹配片段） */
function ftApplyFormat(cell, start, len) {
    var f = cell.Characters(start, len).Font;
    var s = FT_STATE;
    if (s.fontName) {
        /* 同时写入西文/东亚/其他三个字体槽位：只设 Name 时中文可能仍走原字体 */
        f.Name = s.fontName;
        try { f.NameFarEast = s.fontName; } catch (eNF) {}
        try { f.NameAscii   = s.fontName; } catch (eNA) {}
        try { f.NameOther   = s.fontName; } catch (eNO) {}
    }
    if (s.fontSize !== "" && s.fontSize !== null && s.fontSize !== undefined) f.Size = parseFloat(s.fontSize);
    if (s.color !== 0) {                    /* 只有明确选了颜色才写入 */
        var cv = ftColorValue();
        if (cv !== null) f.Color = cv;
    }
    if (s.bold === 1) f.Bold = true; else if (s.bold === 2) f.Bold = false;
    if (s.italic === 1) f.Italic = true; else if (s.italic === 2) f.Italic = false;
    if (s.strike === 1) f.Strikethrough = true; else if (s.strike === 2) f.Strikethrough = false;
    if (s.under === 1) f.Underline = 2;       /* xlUnderlineStyleSingle：加下划线 */
    else if (s.under === 2) f.Underline = -4142; /* xlUnderlineStyleNone：去下划线，不能用 0 */
    else if (s.under === 3) f.Underline = -4119;  /* xlUnderlineStyleDouble */
    if (s.script === 1) { f.Superscript = true; f.Subscript = false; }
    else if (s.script === 2) { f.Subscript = true; f.Superscript = false; }
    else if (s.script === 3) { f.Superscript = false; f.Subscript = false; }
}

/* 判断是否为类数组对象（用于识别 Value() 返回的二维矩阵行） */
function ftIsArrayRow(x) {
    return (x !== null && typeof x === "object" && typeof x.length === "number");
}

/* 合并相邻命中（仅用于“只改格式/删除”场景；替换场景不能合并） */
function ftCoalesceRuns(runs) {
    if (runs.length < 2) return runs;
    var out = [runs[0]];
    for (var i = 1; i < runs.length; i++) {
        var p = out[out.length - 1], c = runs[i];
        if (c[0] === p[0] + p[1] && !c[2] && !p[2]) p[1] += c[1];
        else out.push(c);
    }
    return out;
}

/* ============================================================
 * 查找导航 / 查找全部（v1.0.29）
 *   ftCollectHits(selRange)  按当前 FT_STATE 条件收集范围内全部命中位置
 *   ftGetHits(selRange)      带缓存的收集（条件/工作表/范围变化自动重建）
 *   ftHitGo(item)            选中并滚动到命中单元格
 *   ftColLetter / ftHitContext  地址与上下文文本（纯函数）
 * ============================================================ */
var FT_HITS = null;      /* 命中缓存：{ key, items, scanned, truncated, sheetName } 或 { key, error } */

function ftCollectHits(selRange) {
    var app = ftEnsureApp();
    if (!app) return { error: "无法访问 WPS 表格接口，请关闭窗口后通过功能区按钮重新打开。" };
    var s = FT_STATE;
    var compiled = ftCompilePattern(s.find, s);
    if (compiled.error) return { error: "通配符语法错误：" + compiled.error + "\n请检查括号、方括号或 {n,m} 是否成对。" };

    var sheet = app.ActiveSheet;
    var sheetName = "";
    try { sheetName = sheet.Name; } catch (eSN) {}
    var target = null;
    try {
        if (s.scope === 1) {
            var sel = selRange || app.Selection;
            var inter = null;
            try { inter = app.Intersect(sel, sheet.UsedRange); } catch (ei) { inter = sel; }
            target = inter;
        } else {
            target = sheet.UsedRange;
        }
        if (target) { if (!target.Cells) target = null; }
    } catch (e1) { target = null; }
    if (!target) return { error: (s.scope === 1) ? "选区在已用区域之外或为空，请重新选择包含内容的单元格。" : "未找到可搜索的区域，请先打开工作表。" };

    var areas = [];
    try {
        var ac = target.Areas;
        for (var ai = 1; ai <= ac.Count; ai++) areas.push(ac.Item(ai));
    } catch (ea) {}
    if (!areas.length) areas = [target];

    var items = [], scanned = 0, truncated = false;
    var MAXSCAN = 2000000;
    function push(r, c, txt, runs, isText) {
        for (var k = 0; k < runs.length; k++) {
            items.push({ r: r, c: c, start: runs[k][0], len: runs[k][1], text: txt, kind: isText ? "" : "number" });
        }
    }
    for (var a = 0; a < areas.length && !truncated; a++) {
        var area = areas[a];
        var rowCount = area.Rows.Count, colCount = area.Columns.Count;
        if (rowCount <= 0 || colCount <= 0) continue;
        var areaCells = rowCount * colCount;
        if (scanned + areaCells > MAXSCAN) { truncated = true; break; }
        var row0 = 1, col0 = 1;
        try { row0 = area.Row; col0 = area.Column; } catch (eO) {}
        var chunkRows = (areaCells > FT_CHUNK_CELLS)
            ? Math.max(1, Math.floor(FT_CHUNK_CELLS / colCount))
            : rowCount;
        var rOff = 0;
        while (rOff < rowCount) {
            var nRows = Math.min(chunkRows, rowCount - rOff), m = null, base = -1;
            try {
                var sub = (nRows === rowCount) ? area : area.Cells.Item(rOff + 1, 1).Resize(nRows, colCount);
                var whole = sub.Value();
                if (typeof whole === "string" || typeof whole === "number") { m = [[whole]]; base = 0; }
                else if (ftIsArrayRow(whole) && whole.length > 0) {
                    if (ftIsArrayRow(whole[0])) { m = whole; base = 0; }
                    else if (ftIsArrayRow(whole[1])) { m = whole; base = 1; }
                }
            } catch (ew) { m = null; }
            if (m) {
                scanned += nRows * colCount;
                for (var r = 0; r < nRows; r++) {
                    var row = m[r + base];
                    if (!row) continue;
                    for (var c = 0; c < colCount; c++) {
                        var val = row[c + base];
                        if (val === null || val === undefined || val === "") continue;
                        var txt = String(val);
                        var runs = ftFindAll(txt, s.find, s);
                        if (!runs.length) continue;
                        push(row0 + rOff + r, col0 + c, txt, runs, typeof val === "string");
                    }
                }
            } else {
                /* 回退：逐格读取 */
                for (var r2 = 1; r2 <= nRows && !truncated; r2++) {
                    for (var c2 = 1; c2 <= colCount; c2++) {
                        if (scanned >= MAXSCAN) { truncated = true; break; }
                        scanned++;
                        var cell2 = null;
                        try { cell2 = area.Cells.Item(rOff + r2, c2); } catch (e3) { continue; }
                        var val2 = null;
                        try { val2 = cell2.Value(); } catch (e4) { continue; }
                        if (val2 === null || val2 === undefined || val2 === "") continue;
                        var txt2 = String(val2);
                        var runs2 = ftFindAll(txt2, s.find, s);
                        if (!runs2.length) continue;
                        push(row0 + rOff + r2 - 1, col0 + c2 - 1, txt2, runs2, typeof val2 === "string");
                    }
                }
            }
            rOff += nRows;
        }
    }
    return { items: items, scanned: scanned, truncated: truncated, sheetName: sheetName };
}

/* 列号 → 字母（1→A, 27→AA） */
function ftColLetter(c) {
    var out = "";
    while (c > 0) { var m = (c - 1) % 26; out = String.fromCharCode(65 + m) + out; c = Math.floor((c - 1) / 26); }
    return out;
}

/* 命中处上下文：匹配文字用【】标出，前后各带 ~10 个字符；换行显示为 ⏎ */
function ftHitContext(item) {
    var t = String(item.text || "").replace(/\r?\n/g, "⏎");
    var st = item.start - 1, en = st + item.len;
    var a = Math.max(0, st - 10), b = Math.min(t.length, en + 10);
    return (a > 0 ? "…" : "") + t.substring(a, st) + "【" + t.substring(st, en) + "】" + t.substring(en, b) + (b < t.length ? "…" : "");
}

/* 选区地址（用作缓存 key；Range 对象本身转字符串无法区分不同选区） */
function ftRangeAddr(rng) {
    try { return String(rng.Address(false, false, 1, true)); } catch (eA) {}
    try { return String(rng.Address); } catch (eB) { return "[range]"; }
}

/* 带缓存的命中收集；selRange 为“选中区域”范围锁定的 Range（可为 null） */
function ftGetHits(selRange) {
    var s = FT_STATE;
    var sheetName = "";
    try { sheetName = FT_APP.ActiveSheet.Name; } catch (e) {}
    var key = [s.find, s.matchCase ? 1 : 0, s.wildcard ? 1 : 0, s.widthSens ? 1 : 0, s.scope,
               selRange ? ftRangeAddr(selRange) : "", sheetName].join("\u0001");
    if (FT_HITS && FT_HITS.key === key) return FT_HITS;
    var res = ftCollectHits(selRange);
    FT_HITS = res.error
        ? { key: key, error: res.error, items: [], scanned: 0, truncated: false, sheetName: sheetName }
        : { key: key, items: res.items, scanned: res.scanned, truncated: res.truncated, sheetName: sheetName };
    return FT_HITS;
}

/* 选中并滚动到命中单元格；返回 { ok, note } */
function ftHitGo(item) {
    var app = FT_APP;
    var cell = null;
    try { cell = app.ActiveSheet.Cells.Item(item.r, item.c); } catch (eC) { cell = null; }
    if (!cell) return { ok: false, note: "" };
    try { cell.Select(); } catch (e1) {}
    var scrolled = false;
    try { app.ActiveWindow.ScrollIntoView(cell, true); scrolled = true; } catch (e2) { scrolled = false; }
    if (!scrolled) {
        try { app.ActiveWindow.ScrollRow = Math.max(1, item.r - 2); } catch (e3) {}
        try { app.ActiveWindow.ScrollColumn = Math.max(1, item.c - 2); } catch (e4) {}
    }
    var note = "";
    if (item.kind === "number") {
        note = "（数字/日期单元格：可定位，但无法按字符改格式）";
    } else {
        try { if (cell.HasFormula) note = "（公式单元格：可定位，但无法按字符替换/改格式）"; } catch (e5) {}
    }
    return { ok: true, note: note };
}

/* 主入口：preview=true 时只统计不修改 */
function ftMainRun(preview) {
    if (!ftEnsureApp()) {
        ftAlert("无法访问 WPS 表格接口，请关闭窗口后通过功能区按钮重新打开。");
        return;
    }
    var s = FT_STATE;
    if (!s.find) { ftAlert("请先在设置窗口的“查找内容”框中输入要查找的文字。"); return; }

    /* 替换为留空的语义（与 Word 一致按上下文区分）：
     *   - 留空 且 设置了任一字体格式 → 只改格式、不改文字（插件核心用法）
     *   - 留空 且 未设置任何格式     → 删除查找到的内容
     *   - 填写内容                   → 替换为该内容（同时可套格式） */
    var hasRepl = (s.repl !== null && s.repl !== undefined && s.repl !== "");
    var anyFmt = !!s.fontName ||
                 (s.fontSize !== "" && s.fontSize !== null && s.fontSize !== undefined) ||
                 s.color !== 0 ||
                 s.bold !== 0 || s.italic !== 0 || s.strike !== 0 || s.under !== 0 || s.script !== 0;
    var delMode = !preview && !hasRepl && !anyFmt;   /* 留空且无格式：删除模式 */
    if (s.color === -1 && ftColorValue() === null) {
        ftAlert("自定义颜色值无效（应为 6 位十六进制，如 FF0000），请重新设置颜色。");
        return;
    }

    /* 预编译一次通配符：语法错误直接提示，避免逐格静默返回 0 命中 */
    var compiled = ftCompilePattern(s.find, s);
    if (compiled.error) {
        ftAlert("通配符语法错误：" + compiled.error + "\n请检查括号、方括号或 {n,m} 是否成对。");
        return;
    }

    /* 批量修改期间关闭自动重算与事件，避免反复重算拖慢速度 */
    var oldCalc = null, oldEvents = null;
    try { oldCalc = FT_APP.Calculation; } catch (eC0) {}
    try { oldEvents = FT_APP.EnableEvents; } catch (eE0) {}
    if (oldCalc !== null && oldCalc !== undefined) { try { FT_APP.Calculation = -4135; } catch (eC1) {} }   /* xlCalculationManual */
    if (oldEvents !== null && oldEvents !== undefined) { try { FT_APP.EnableEvents = false; } catch (eE1) {} }

    try { FT_APP.ScreenUpdating = false; } catch (e0) {}
    var target = null, emptySelection = false;
    try {
        if (s.scope === 1) {
            var sel = FT_APP.Selection;
            try {
                var inter = FT_APP.Intersect(sel, FT_APP.ActiveSheet.UsedRange);
                if (inter) target = inter; else emptySelection = true;
            } catch (ei) { target = sel; }
        } else {
            target = FT_APP.ActiveSheet.UsedRange;
        }
        /* 选区与已用区域求交：整行/整列选择时避免扫描上百万个空单元格 */
        if (target) { var probe = target.Cells; if (!probe) target = null; }  /* 校验确为单元格区域（排除图表/形状等） */
    } catch (e1) { target = null; }

    if (!target) {
        try { FT_APP.ScreenUpdating = true; } catch (e2) {}
        if (oldCalc !== null && oldCalc !== undefined) { try { FT_APP.Calculation = oldCalc; } catch (eC2) {} }
        if (oldEvents !== null && oldEvents !== undefined) { try { FT_APP.EnableEvents = oldEvents; } catch (eE2) {} }
        ftAlert(emptySelection
            ? "选区在已用区域之外或为空，请重新选择包含内容的单元格。"
            : "未找到可处理的区域，请先打开工作表并选中单元格。");
        return;
    }

    /* 多区域（Ctrl 多选）Selection：逐个区域处理，而不是只做第一个 */
    var areas = [];
    try {
        var ac = target.Areas, acount = ac.Count;
        for (var ai = 1; ai <= acount; ai++) areas.push(ac.Item(ai));
    } catch (ea) {}
    if (!areas.length) areas = [target];

    var hitCells = 0, hitRuns = 0, scanned = 0, nonText = 0, formulaSkip = 0;
    var fmtFail = 0, delFail = 0, replFail = 0;
    var replWarned = false;
    var MAXSCAN = 2000000;    /* 扫描单元格上限（快速路径为本地计算，可放宽到 200 万） */
    var msg = "", truncated = false;
    var canMerge = !hasRepl;  /* 替换场景不能合并相邻命中（每处替换都要独立发生） */

    /* 对单个命中单元格：先快照、再执行替换 + 套格式（从后往前，避免位置偏移）
     * aRow/aCol 为区域内 1 基坐标；areaRow0/areaCol0 为区域左上角的工作表坐标 */
    function ftProcessCell(cell, runs, rawCount, aRow, aCol, text, areaRow0, areaCol0) {
        hitCells++; hitRuns += rawCount;
        if (preview) return;
        if (canMerge) runs = ftCoalesceRuns(runs);

        for (var k = runs.length - 1; k >= 0; k--) {
            var st = runs[k][0], ln = runs[k][1];
            var newLen = ln;
            var delOnly = false;
            if (delMode) {
                /* 删除模式：删除匹配片段（先试 Delete，再退回赋空串） */
                var del = false;
                try { cell.Characters(st, ln).Delete(); del = true; } catch (e7) {}
                if (!del) {
                    try { cell.Characters(st, ln).Text = ""; del = true; } catch (e8) {}
                }
                if (!del) {
                    delFail++;
                    if (!replWarned) {
                        replWarned = true;
                        msg += "提示：当前WPS版本不支持删除匹配文字，未做任何修改。\n";
                    }
                } else {
                    delOnly = true;   /* 片段已删除，无需再套格式 */
                }
            } else if (hasRepl) {
                /* 替换文本支持 \1…\9 引用通配符分组（Word 行为；无分组/环境不支持时按字面） */
                var repText = s.repl, gtexts = runs[k][2];
                if (gtexts && /\\([1-9])/.test(repText)) {
                    repText = repText.replace(/\\([1-9])/g, function (_, d) {
                        var gi = parseInt(d, 10) - 1;
                        return (gi < gtexts.length && gtexts[gi] !== undefined) ? gtexts[gi] : "";
                    });
                }
                var ok = true;
                try { cell.Characters(st, ln).Text = repText; } catch (e5) { ok = false; }
                if (!ok) {
                    replFail++;
                    if (!replWarned) {
                        replWarned = true;
                        msg += "提示：当前WPS版本不支持按字符替换文字，本次仅修改了格式（文字未变）。\n";
                    }
                } else {
                    newLen = repText.length;
                }
            }
            if (!delOnly) { try { ftApplyFormat(cell, st, newLen); } catch (e6) { fmtFail++; } }
        }
    }

    try {
        for (var a = 0; a < areas.length && !truncated; a++) {
            var area = areas[a];
            var rowCount = area.Rows.Count, colCount = area.Columns.Count;
            if (rowCount <= 0 || colCount <= 0) continue;
            var cellsObj = area.Cells;
            var areaCells = rowCount * colCount;

            /* 先判断再读取，避免超大 UsedRange 先把内存吃满 */
            if (scanned + areaCells > MAXSCAN) { truncated = true; break; }

            /* 区域左上角的工作表坐标（快照定位用；读不到则退回逐格取坐标） */
            var areaRow0 = null, areaCol0 = null;
            try { areaRow0 = area.Row; areaCol0 = area.Column; } catch (eO) { areaRow0 = areaCol0 = null; }

            /* ---- 快速路径：分块整块读取（每块少量 COM 调用，控制内存峰值） ---- */
            var chunkRows = (areaCells > FT_CHUNK_CELLS)
                ? Math.max(1, Math.floor(FT_CHUNK_CELLS / colCount))
                : rowCount;
            var rOff = 0;
            while (rOff < rowCount) {
                var nRows = Math.min(chunkRows, rowCount - rOff);
                var m = null, base = -1;
                if (nRows === rowCount) {
                    /* 小区域：整区域一次读取（与旧版行为一致） */
                    try {
                        var whole = area.Value();
                        if (typeof whole === "string" || typeof whole === "number") {
                            m = [[whole]]; base = 0;                 /* 单格区域返回标量 */
                        } else if (ftIsArrayRow(whole) && whole.length > 0) {
                            if (ftIsArrayRow(whole[0])) { m = whole; base = 0; }        /* 0 基矩阵 */
                            else if (ftIsArrayRow(whole[1])) { m = whole; base = 1; }   /* 1 基矩阵 */
                        }
                    } catch (ew) { m = null; }
                } else {
                    /* 大区域：按块读取（Resize 为坐标运算，合并单元格不影响对齐） */
                    var sub = null;
                    try { sub = cellsObj.Item(rOff + 1, 1).Resize(nRows, colCount); } catch (eRs) { sub = null; }
                    if (sub) {
                        try {
                            var whole2 = sub.Value();
                            if (typeof whole2 === "string" || typeof whole2 === "number") {
                                m = [[whole2]]; base = 0;
                            } else if (ftIsArrayRow(whole2) && whole2.length > 0) {
                                if (ftIsArrayRow(whole2[0])) { m = whole2; base = 0; }
                                else if (ftIsArrayRow(whole2[1])) { m = whole2; base = 1; }
                            }
                        } catch (ew2) { m = null; }
                    }
                }

                if (m) {
                    scanned += nRows * colCount;
                    for (var r = 0; r < nRows; r++) {
                        var row = m[r + base];
                        if (!row) continue;
                        for (var c = 0; c < colCount; c++) {
                            var val = row[c + base];
                            if (val === null || val === undefined || val === "") continue;
                            /* 数字/日期等非文本单元格无法按字符改格式：跳过并单独计数 */
                            if (typeof val !== "string") {
                                if (ftFindAll(String(val), s.find, s).length) nonText++;
                                continue;
                            }
                            var runs = ftFindAll(val, s.find, s);
                            if (!runs.length) continue;
                            var cell = null;
                            try { cell = cellsObj.Item(rOff + r + 1, c + 1); } catch (e3) {}
                            if (!cell) continue;
                            var isFormula = false;
                            try { isFormula = !!cell.HasFormula; } catch (eHF) {}
                            if (isFormula) { formulaSkip++; hitCells++; hitRuns += runs.length; continue; }
                            ftProcessCell(cell, runs, runs.length, rOff + r + 1, c + 1, val, areaRow0, areaCol0);
                        }
                    }
                } else {
                    /* ---- 回退路径：本块逐格读取（兼容不支持整块读取的环境） ---- */
                    for (var r2 = rOff + 1; r2 <= rOff + nRows; r2++) {
                        for (var c2 = 1; c2 <= colCount; c2++) {
                            if (scanned >= MAXSCAN) { truncated = true; r2 = rOff + nRows + 1; break; }
                            scanned++;
                            var cell2 = null;
                            try { cell2 = cellsObj.Item(r2, c2); } catch (e3) { continue; }
                            if (!cell2) continue;
                            var val2 = null;
                            try { val2 = cell2.Value(); } catch (e4) { continue; }
                            if (val2 === null || val2 === undefined || val2 === "") continue;
                            if (typeof val2 !== "string") {
                                if (ftFindAll(String(val2), s.find, s).length) nonText++;
                                continue;
                            }
                            var runs2 = ftFindAll(val2, s.find, s);
                            if (!runs2.length) continue;
                            var isFormula2 = false;
                            try { isFormula2 = !!cell2.HasFormula; } catch (eHF2) {}
                            if (isFormula2) { formulaSkip++; hitCells++; hitRuns += runs2.length; continue; }
                            ftProcessCell(cell2, runs2, runs2.length, r2, c2, val2, areaRow0, areaCol0);
                        }
                    }
                }
                rOff += nRows;
            }
        }
    } catch (err) {
        msg += "执行中出错：" + (err && err.message ? err.message : err) + "\n";
    }

    try { FT_APP.ScreenUpdating = true; } catch (e7) {}
    if (oldCalc !== null && oldCalc !== undefined) { try { FT_APP.Calculation = oldCalc; } catch (eC3) {} }
    if (oldEvents !== null && oldEvents !== undefined) { try { FT_APP.EnableEvents = oldEvents; } catch (eE3) {} }

    if (truncated) {
        msg += "区域过大（超过 " + MAXSCAN + " 个单元格），已跳过超出部分；建议用“选中区域”缩小范围。\n";
    }

    var action = preview ? "统计" : delMode ? "删除" : hasRepl ? "替换" : "修改格式";
    var head = preview ? "【统计结果·未做任何修改】" : "【执行完成】";
    var body = head + "\n" + msg +
        "扫描单元格：" + scanned + " 个\n" +
        "命中单元格：" + hitCells + " 个\n" +
        "匹配位置：" + hitRuns + " 处\n" +
        (nonText > 0 ? "跳过非文本单元格：" + nonText + " 个（数字/日期等无法按字符修改格式，如需处理请先转为文本）\n" : "") +
        (formulaSkip > 0 ? "跳过公式单元格：" + formulaSkip + " 个（公式单元格无法按字符修改，请先转换为值）\n" : "") +
        (fmtFail > 0 ? "格式应用失败：" + fmtFail + " 处（工作表可能受保护或为只读）\n" : "") +
        (delFail > 0 ? "删除失败：" + delFail + " 处\n" : "") +
        (replFail > 0 ? "替换失败：" + replFail + " 处\n" : "") +
        (preview ? "" : "已" + action + "匹配文字" + (anyFmt ? "并套用格式" : "") + "。\n") +
        (preview ? "" : "\n提示：只处理了匹配到的字符，其他文字格式未受影响。本插件不提供撤销，如需还原请用 Ctrl+Z 或关闭不保存。");
    if (!preview) FT_HITS = null;      /* 内容已变：查找导航缓存失效 */
    ftAlert(body);
}

