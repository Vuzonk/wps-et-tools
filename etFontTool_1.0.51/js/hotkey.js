/*
 * ============================================================
 *  WPS表格工具插件 · 全局快捷键通道 js/hotkey.js（v1.0.43 新增）
 *  ------------------------------------------------------------
 *  WPS 不允许把加载项按钮加入快捷工具栏、也没有自定义快捷键入口，因此由
 *  外挂助手 FtWinOwner.exe 用 RegisterHotKey 注册系统全局热键（默认
 *  Ctrl+Alt+F），本文件负责加载项与助手之间的本机回环 HTTP 通信：
 *    · ftHkStartPolling(onFire)   主页面(index.html)用：长轮询 /poll，
 *                                 助手在热键按下时立即回调，onFire() 弹出【查找替换】；
 *    · ftHkGet(cb) / ftHkSet(key, cb)   【设置】对话框用：查询 / 修改快捷键；
 *    · ftHkFromEvent(ev)          把按键事件转成 "Ctrl+Alt+F" 这样的文本。
 *  传输用 JSONP（<script src="http://127.0.0.1:端口/...?cb=回调名">）而不是 XHR：
 *  加载项页面是 file:// 源，JSONP 在任何 WPS 内核里都不受跨域限制，
 *  与 execute.html 的关闭信标（Image 请求）同一思路。
 *  端口候选 47321/47322/47323 与 helper/FtWinOwner.cs 保持一致；
 *  找到可用端口后记在 localStorage(ftHkPort)，下次直接连。
 * ============================================================ */

var FT_HK_PORTS = [47321, 47322, 47323];
var FT_HK_SEQ = 0;
var FT_HK_POLLING = false;
var FT_HK_CAP = null, FT_HK_CAP_AT = 0;

function ftHkApp() {
    try { if (typeof ftApp === "function") return ftApp(); } catch (e) {}
    try {
        if (typeof Application !== "undefined" && Application) return Application;
        if (typeof wps !== "undefined" && wps) {
            if (typeof wps.EtApplication === "function") return wps.EtApplication();
            if (typeof wps.Application === "function") return wps.Application();
            return wps.Application;
        }
    } catch (e2) {}
    return null;
}

/* 当前文档窗口标题（助手用它判断把热键事件投递给哪个 WPS 实例），缓存 3 秒 */
function ftHkCaption() {
    var now = new Date().getTime();
    if (FT_HK_CAP !== null && now - FT_HK_CAP_AT < 3000) return FT_HK_CAP;
    var cap = "";
    try {
        var a = ftHkApp();
        if (a && a.ActiveWindow) cap = String(a.ActiveWindow.Caption || "");
    } catch (e) { cap = ""; }
    FT_HK_CAP = cap;
    FT_HK_CAP_AT = now;
    return cap;
}

function ftHkPortIdx() {
    try { var p = parseInt(localStorage.getItem("ftHkPort"), 10); if (p >= 0 && p < FT_HK_PORTS.length) return p; } catch (e) {}
    return -1;
}
function ftHkPortRemember(i) { try { localStorage.setItem("ftHkPort", String(i)); } catch (e) {} }
function ftHkPortForget() { try { localStorage.removeItem("ftHkPort"); } catch (e) {} }

/* JSONP：依次尝试候选端口；成功 cb(对象)，全部失败 cb(null)。
 * timeoutMs 是“单个端口”的等待上限（长轮询时必须大于助手的挂起时间 12 秒）。 */
function ftHkJsonp(path, params, timeoutMs, cb) {
    var name = "__ftHkCb" + (++FT_HK_SEQ);
    var start = ftHkPortIdx();
    if (start < 0) start = 0;
    var idx = -1, curPort = -1, done = false, script = null, timer = null;

    function dropScript() {
        if (!script) return;
        script.onerror = null;
        try { if (script.parentNode) script.parentNode.removeChild(script); } catch (e) {}
        script = null;
    }
    function finish(res) {
        if (done) return;
        done = true;
        if (timer) { clearTimeout(timer); timer = null; }
        dropScript();
        /* 迟到的回调只落到空函数，不会报错 */
        try { window[name] = function () {}; } catch (e) {}
        cb(res);
    }
    window[name] = function (data) {
        if (curPort >= 0) ftHkPortRemember(curPort);
        finish(data);
    };
    function next() {
        if (done) return;
        if (timer) { clearTimeout(timer); timer = null; }
        dropScript();
        idx++;
        if (idx >= FT_HK_PORTS.length) { ftHkPortForget(); finish(null); return; }
        curPort = (start + idx) % FT_HK_PORTS.length;
        var q = [];
        params = params || {};
        for (var k in params) {
            if (params.hasOwnProperty(k)) q.push(encodeURIComponent(k) + "=" + encodeURIComponent(String(params[k])));
        }
        q.push("cb=" + name);
        q.push("_=" + new Date().getTime());
        script = document.createElement("script");
        script.type = "text/javascript";
        script.onerror = function () { setTimeout(next, 150); };
        script.src = "http://127.0.0.1:" + FT_HK_PORTS[curPort] + path + "?" + q.join("&");
        timer = setTimeout(function () { ftHkPortForget(); next(); }, timeoutMs);
        (document.head || document.body || document.documentElement).appendChild(script);
    }
    next();
}

/* 主页面：启动长轮询。热键触发时回调 onFire()；助手不在线时每 3 秒重试 */
function ftHkStartPolling(onFire) {
    if (FT_HK_POLLING) return;
    FT_HK_POLLING = true;
    function loop(delay) {
        setTimeout(function () {
            ftHkJsonp("/poll", { cap: ftHkCaption(), v: "1.0.51" }, 16000, function (res) {
                if (res && res.fire) {
                    try { onFire(); } catch (e) {}
                    loop(300);                 /* 触发后稍歇，再发起下一轮 */
                } else if (!res) {
                    loop(3000);                /* 助手未运行 / 不可达 */
                } else {
                    loop(0);                   /* 助手正常：立即发起下一轮长轮询 */
                }
            });
        }, delay);
    }
    loop(1000);
}

/* 【设置】对话框：查询当前快捷键状态  cb({ok, off, want, msg, ver}) */
function ftHkGet(cb) {
    ftHkJsonp("/gethk", { v: "1.0.51" }, 4000, cb);
}

/* 【设置】对话框：修改快捷键（"" 或 "无" = 停用）  cb({ok, off, want, msg}) */
function ftHkSet(key, cb) {
    ftHkJsonp("/sethk", { k: key, v: "1.0.51" }, 8000, cb);
}

/* 按键事件 → 快捷键文本（"Ctrl+Alt+F"）；没有 Ctrl/Alt 修饰或按键不支持时返回 "" */
function ftHkFromEvent(ev) {
    ev = ev || window.event;
    var kc = ev.keyCode, key = "";
    if (kc >= 65 && kc <= 90) key = String.fromCharCode(kc);
    else if (kc >= 48 && kc <= 57) key = String.fromCharCode(kc);
    else if (kc >= 112 && kc <= 135) key = "F" + (kc - 111);
    else if (kc === 32) key = "Space";
    else if (kc === 33) key = "PgUp";
    else if (kc === 34) key = "PgDn";
    else if (kc === 35) key = "End";
    else if (kc === 36) key = "Home";
    else if (kc === 37) key = "Left";
    else if (kc === 38) key = "Up";
    else if (kc === 39) key = "Right";
    else if (kc === 40) key = "Down";
    else if (kc === 45) key = "Ins";
    else if (kc === 46) key = "Del";
    else if (kc === 186) key = ";";
    else if (kc === 187) key = "=";
    else if (kc === 188) key = ",";
    else if (kc === 189) key = "-";
    else if (kc === 190) key = ".";
    else if (kc === 191) key = "/";
    else if (kc === 192) key = "`";
    else if (kc === 219) key = "[";
    else if (kc === 220) key = "\\";
    else if (kc === 221) key = "]";
    else if (kc === 222) key = "'";
    if (!key) return "";
    if (!ev.ctrlKey && !ev.altKey) return "";
    var mods = [];
    if (ev.ctrlKey) mods.push("Ctrl");
    if (ev.altKey) mods.push("Alt");
    if (ev.shiftKey) mods.push("Shift");
    mods.push(key);
    return mods.join("+");
}
