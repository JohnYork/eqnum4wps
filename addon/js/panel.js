/*
 * EQNUM 任务窗格逻辑
 *
 * 页面加载顺序（见 panel.html）：
 *   shim.js       → 提供 Application 别名、拦截 confirm/alert/console
 *   wps-eqnum.js  → 宏版核心逻辑（EQNUM_CURRENT / EQNUM_RENUMBER / ...）
 *   panel.js      → 本文件，负责界面、设置存储、动作调度、日志展示
 */

var EQNUM_PANEL_VERSION = "0.2.11";
var EQNUM_PANEL_BUILD = 6;
var MAX_LOG_LINES = 1500;
var g_busy = false;
var g_progText = "";

function uiApp() { return window.Application; }

function uiDoc() {
  try {
    var d = uiApp().ActiveDocument;
    return d ? d : null;
  } catch (e) {
    return null;
  }
}

function uiErr(e) {
  if (!e) return "未知错误";
  try { if (e.message) return String(e.message); } catch (e1) {}
  try { if (e.description) return String(e.description); } catch (e2) {}
  return String(e);
}

function $(id) { return document.getElementById(id); }

function bindDrawer(drawerId, toggleId, storageKey) {
  var drawer = $(drawerId);
  var toggle = $(toggleId);
  if (!toggle || !drawer) return;
  toggle.onclick = function () {
    drawer.classList.toggle("collapsed");
    try { localStorage.setItem(storageKey, String(!drawer.classList.contains("collapsed"))); } catch (e) {}
  };
  try {
    var open = localStorage.getItem(storageKey);
    if (open === "true") drawer.classList.remove("collapsed");
  } catch (e) {}
}

// 查文档里的自定义属性；不存在返回 null（用于区分“没有设置”和“设置值非法”）
function propFind(doc, name) {
  try {
    var props = doc.CustomDocumentProperties;
    for (var i = 1; i <= props.Count; i++) {
      var p = props.Item(i);
      if (String(p.Name) === name) return p;
    }
  } catch (e) {}
  return null;
}



function propSet(doc, name, value) {
  try {
    var props = doc.CustomDocumentProperties;
    for (var i = 1; i <= props.Count; i++) {
      var p = props.Item(i);
      if (String(p.Name) === name) {
        p.Value = String(value);
        return true;
      }
    }
    props.Add(name, false, 4, String(value));
    return true;
  } catch (e) {
    appendLog({ text: "保存属性失败 " + name + "：" + uiErr(e), level: "err" });
    return false;
  }
}

function appendLog(item) {
  var area = $("logArea");
  if (!area) return;
  var line = document.createElement("div");
  line.className = item.level || "log";
  line.textContent = item.text;
  area.appendChild(line);
  while (area.childNodes.length > MAX_LOG_LINES) {
    area.removeChild(area.firstChild);
  }
  area.scrollTop = area.scrollHeight;
}

// 把日志窗格里的文本整段复制到剪贴板，便于贴到编辑器里分析
function copyLog() {
  var area = $("logArea");
  var lines = [];
  if (area) {
    for (var i = 0; i < area.childNodes.length; i++) {
      var n = area.childNodes[i];
      if (n && n.textContent) lines.push(n.textContent);
    }
  }
  var text = lines.join("\n");
  if (!text) {
    appendLog({ text: "日志为空，没有可复制的内容", level: "warn" });
    return;
  }

  function done(ok) {
    appendLog({
      text: ok ? ("日志已复制（" + text.length + " 字符）") : "复制失败，请手动选择日志文本复制",
      level: ok ? "info" : "warn"
    });
  }

  function fallback() {
    var ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.left = "-9999px";
    ta.style.top = "0";
    document.body.appendChild(ta);
    ta.select();
    var ok = false;
    try { ok = document.execCommand("copy"); } catch (eC) {}
    try { document.body.removeChild(ta); } catch (eR) {}
    done(ok);
  }

  try {
    if (navigator && navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(function () { done(true); }, fallback);
      return;
    }
  } catch (e0) {}
  fallback();
}

// 核心逻辑（wps-eqnum.js）通过该回调上报进度：done/total 为已处理数/总数，
// total <= 0 表示当前阶段总量未知，只在文字上提示。
function setProgress(done, total, text) {
  g_progText = String(text || "");

  var pct = 0;
  if (total > 0) {
    pct = Math.round(Number(done) / Number(total) * 100);
    if (!(pct >= 0)) pct = 0;
    if (pct > 100) pct = 100;
  }

  var bar = $("progBar");
  if (bar) {
    bar.style.width = pct + "%";
    bar.className = (pct >= 100) ? "bar-in done" : "bar-in";
  }

  var txt = $("progText");
  if (txt) {
    txt.textContent = g_progText +
      (total > 0 ? "（" + done + "/" + total + "，" + pct + "%）" : "");
  }
}

window.EQNUM_PROGRESS = setProgress;

function setBusy(busy, label) {
  g_busy = !!busy;
  var ids = ["btnCurrent", "btnChapter", "btnRenumber", "btnInsertRef", "btnUpdateRefs", "btnReflowWidths", "btnStats"];
  for (var i = 0; i < ids.length; i++) {
    var el = $(ids[i]);
    if (el) el.disabled = g_busy;
  }
  var cancel = $("btnCancel");
  if (cancel) cancel.disabled = !g_busy;
  var st = $("stateText");
  if (st) {
    st.textContent = g_busy ? ("运行中：" + (label || "")) : "空闲";
    st.className = g_busy ? "state busy" : "state";
  }
}

function refreshDocInfo() {
  var doc = uiDoc();
  var el = $("docText");
  if (!el) return;
  if (!doc) {
    el.textContent = "没有打开的文档";
    return;
  }
  var name = "";
  try { name = String(doc.Name); } catch (e) {}
  el.textContent = "当前文档：" + name;
}

// 统计本工具生成的编号书签数（EQNUM_NUM_），用于判断文档是否已处理过
function countOurBookmarks(doc) {
  var n = 0;
  try {
    var bms = doc.Bookmarks;
    for (var i = 1; i <= bms.Count; i++) {
      if (String(bms.Item(i).Name).indexOf("EQNUM_NUM_") === 0) n++;
    }
  } catch (e) {
    return -1;
  }
  return n;
}

function refreshStats() {
  var doc = uiDoc();
  function set(id, v) { var el = $(id); if (el) el.textContent = v; }
  if (!doc) {
    set("stPara", "-"); set("stOm", "-"); set("stField", "-");
    set("stBm", "-"); set("stTable", "-"); set("stProp", "-"); set("stOurs", "-");
    return;
  }
  function count(fn) {
    try { var n = fn(); return (n === null || n === undefined) ? "-" : String(n); } catch (e) { return "-"; }
  }
  set("stPara", count(function () { return doc.Paragraphs.Count; }));
  set("stOm", count(function () { return doc.OMaths.Count; }));
  set("stField", count(function () { return doc.Fields.Count; }));
  set("stBm", count(function () { return doc.Bookmarks.Count; }));
  set("stTable", count(function () { return doc.Tables.Count; }));
  set("stProp", count(function () { return doc.CustomDocumentProperties.Count; }));

  var ours = countOurBookmarks(doc);
  set("stOurs", ours < 0 ? "-" : String(ours));

  var hint = $("hintOurs");
  if (hint) {
    if (ours === 0) {
      hint.textContent = "当前文档还没有本工具生成的编号：请点「本章重编号」或「全文重编号」。";
    } else if (ours > 0) {
      hint.textContent = "本工具已生成 " + ours + " 个编号；「本章重编号」会扫描并重排该章节。";
    } else {
      hint.textContent = "";
    }
  }
}

// 读取单个设置项：不存在→返回默认值；存在但格式非法→记入 problems，返回默认值
function readSetting(doc, name, def, valid, problems) {
  var p = propFind(doc, name);
  if (!p) return def;
  var v = "";
  try { v = String(p.Value); } catch (e) { problems.push(name + "（无法读取）"); return def; }
  if (!valid(v)) { problems.push(name + "=" + v); return def; }
  return v;
}

function applyDefaults(gap) {
  $("selMode").value = "chapter";
  $("selLevel").value = "1";
  $("inpStart").value = "1";
  $("inpRefPrefix").value = "式";
  $("selRefreshRefs").value = "ours";
  var sel = $("selGap");
  if (sel) sel.value = "50";
  window.EQNUM_UI_GAP = (gap >= 0) ? gap : 50;
  updateAnchorEnabled();
}

// 「编号重置于」状态只在本会话内通过 PluginStorage 共享给加载项页面，
// 不写入文档；WPS 启动时由 main.js 重置为未选中。
function saveAnchorState() {
  var c = $("chkAnchor");
  try {
    window.Application.PluginStorage.setItem("EQNUM_ANCHOR_ON", (c && c.checked) ? "1" : "0");
  } catch (e) {}
}

function updateAnchorEnabled() {
  var c = $("chkAnchor");
  var s = $("inpStart");
  var m = $("selMode");
  if (!c || !s) return;
  var continuous = m ? (m.value !== "chapter") : true;
  c.disabled = !continuous;
  s.disabled = !continuous || !c.checked;
}

function loadAnchorState() {
  var on = false;
  try {
    on = String(window.Application.PluginStorage.getItem("EQNUM_ANCHOR_ON")) === "1";
  } catch (e) {}
  var c = $("chkAnchor");
  if (c) c.checked = on;
  updateAnchorEnabled();
}

// 需要用户注意的提示：写日志并展开日志抽屉，避免消息藏在折叠区里
function notifyUser(msg) {
  appendLog({ text: msg, level: "err" });
  try {
    var d = $("drawerLog");
    if (d) {
      d.classList.remove("collapsed");
      try { localStorage.setItem("EQNUM_DRAWER_LOG", "true"); } catch (e2) {}
    }
  } catch (e1) {}
}

// 从当前文档加载设置；文档里没有的属性用默认值，值格式错误则提示并整体回退默认值
function loadSettings() {
  var doc = uiDoc();
  if (!doc) { applyDefaults(50); return; }

  var problems = [];
  var mode = readSetting(doc, "EQNUM_MODE", "chapter",
    function (v) { return v === "chapter" || v === "continuous"; }, problems);
  var level = readSetting(doc, "EQNUM_LEVEL", "1",
    function (v) { return v === "1" || v === "2"; }, problems);
  var start = readSetting(doc, "EQNUM_START", "1",
    function (v) { return /^\d+$/.test(v) && Number(v) >= 1; }, problems);
  var prefix = readSetting(doc, "EQNUM_REF_PREFIX", "式",
    function (v) { return v.length > 0; }, problems);
  var refresh = readSetting(doc, "EQNUM_REFRESH_REFS", "ours",
    function (v) { return v === "all" || v === "ours" || v === "none"; }, problems);
  var gap = readSetting(doc, "EQNUM_UI_GAP", "50",
    function (v) { return /^\d+$/.test(v); }, problems);

  if (problems.length > 0) {
    var msg = "当前文档的编号设置格式有误（" + problems.join("，") + "），已加载默认参数。";
    notifyUser(msg);
    applyDefaults(50);
    return;
  }

  $("selMode").value = mode;
  $("selLevel").value = level;
  $("inpStart").value = start;
  $("inpRefPrefix").value = prefix;
  $("selRefreshRefs").value = refresh;

  var sel = $("selGap");
  if (sel) {
    var g = Number(gap);
    if (!(g >= 0)) g = 50;
    var found = false;
    for (var i = 0; i < sel.options.length; i++) {
      if (Number(sel.options[i].value) === g) { found = true; break; }
    }
    sel.value = found ? String(g) : "50";
  }
  window.EQNUM_UI_GAP = currentGap();
  updateAnchorEnabled();
}

// 把界面上的设置写入当前文档（任何一项被修改后立即调用）
function persistSettings() {
  var doc = uiDoc();
  if (!doc) return;

  var start = Number($("inpStart").value);
  if (!(start >= 1)) {
    start = 1;
    $("inpStart").value = "1";
  }

  var prefix = String($("inpRefPrefix").value);
  if (!prefix.length) prefix = "式";  // 空前缀会被判为格式错误，这里回退默认值

  var ok = true;
  ok = propSet(doc, "EQNUM_MODE", $("selMode").value) && ok;
  ok = propSet(doc, "EQNUM_LEVEL", $("selLevel").value) && ok;
  ok = propSet(doc, "EQNUM_START", String(start)) && ok;
  ok = propSet(doc, "EQNUM_REF_PREFIX", prefix) && ok;
  ok = propSet(doc, "EQNUM_REFRESH_REFS", $("selRefreshRefs").value) && ok;
  ok = propSet(doc, "EQNUM_UI_GAP", String(currentGap())) && ok;

  if (!ok) appendLog({ text: "设置保存失败", level: "err" });
}

// 文本输入逐字符触发写入代价太高，停止输入 400ms 后再保存
var g_persistTimer = null;
function debouncePersist() {
  if (g_persistTimer) {
    try { clearTimeout(g_persistTimer); } catch (e) {}
  }
  g_persistTimer = setTimeout(function () {
    g_persistTimer = null;
    persistSettings();
  }, 400);
}

function actionLabel(kind, scope) {
  if (kind === "current") return "编号当前公式";
  if (kind === "renumber") return "全文重编号";
  if (kind === "refresh") {
    if (String(scope) === "3") return "本章重编号";
    if (String(scope) === "2") return "刷新全文已编号";
    return "刷新当前章节已编号";
  }
  if (kind === "insertref") return "插入引用";
  if (kind === "updaterefs") return "刷新引用";
  if (kind === "reflowwidths") return "适配编号列宽";
  return kind;
}

// 读取界面上当前的编号设置，动作执行时传给核心，保证所见即所得
function uiSettings() {
  var o = {};
  var m = $("selMode");
  if (m) o.mode = (m.value === "continuous") ? "continuous" : "chapter";
  var l = $("selLevel");
  if (l) o.level = (l.value === "2") ? 2 : 1;
  var s = $("inpStart");
  if (s) {
    var n = Number(s.value);
    o.start = (n >= 1) ? n : 1;
  }
  var p = $("inpRefPrefix");
  if (p) o.refPrefix = String(p.value);
  var r = $("selRefreshRefs");
  if (r) o.refreshRefs = r.value;
  var c = $("chkAnchor");
  o.anchorOn = !!(c && c.checked && (!m || m.value !== "chapter"));
  return o;
}

// 与加载项页面共用的运行互斥标记：功能区按钮可能在加载项页面里直接执行任务
function panelOtherRunning() {
  try {
    var v = uiApp().PluginStorage.getItem("EQNUM_RUNNING");
    if (!v) return false;
    var ts = Number(v);
    return ts > 0 && (Date.now() - ts) < 30 * 60 * 1000;
  } catch (e) { return false; }
}

function panelClaimRun() {
  try { uiApp().PluginStorage.setItem("EQNUM_RUNNING", String(Date.now())); } catch (e) {}
}

function panelReleaseRun() {
  try { uiApp().PluginStorage.setItem("EQNUM_RUNNING", ""); } catch (e) {}
}

function runAction(kind, scope) {
  if (g_busy) {
    appendLog({ text: "上一个任务还在执行，请稍候", level: "warn" });
    return;
  }
  if (panelOtherRunning()) {
    appendLog({ text: "另一个窗口的任务正在执行，请稍候", level: "warn" });
    return;
  }

  var doc = uiDoc();
  if (!doc) {
    appendLog({ text: "请先打开文档", level: "err" });
    return;
  }

  if (kind === "refresh" && (scope === "1" || scope === "2") && countOurBookmarks(doc) === 0) {
    appendLog({
      text: "提示：「刷新」只处理本工具已生成编号的公式，当前文档还没有；首次请选「扫描并重编号当前章节」。",
      level: "warn"
    });
  }

  var label = actionLabel(kind, scope);
  panelClaimRun();
  setBusy(true, label);
  setProgress(0, 0, "准备：" + label);
  appendLog({ text: "=== " + label + " 开始 ===", level: "info" });

  // 以界面上的设置为准，避免“设置存到了 A 文档、操作发生在 B 文档”导致模式不一致
  window.EQNUM_SETTINGS_OVERRIDE = uiSettings();
  window.EQNUM_CANCEL = false;

  function finish() {
    appendLog({ text: "=== " + label + " 结束 ===", level: "info" });
    window.EQNUM_CANCEL = false;
    window.EQNUM_SETTINGS_OVERRIDE = null;
    panelReleaseRun();
    setBusy(false);
    // 核心没有上报过任何进度时，给一个结束提示，避免一直停在“准备”
    if (/^准备/.test(g_progText)) setProgress(0, 0, "结束：" + label);
    refreshDocInfo();
    refreshStats();
  }

  // 先让界面把“运行中”画出来，再进入 COM 调用
  setTimeout(function () {
    var ret = null;
    try {
      if (kind === "current") ret = window.EQNUM_CURRENT();
      else if (kind === "renumber") ret = window.EQNUM_RENUMBER();
      else if (kind === "refresh") {
        window.__EQNUM_INPUT_QUEUE.push(String(scope || "1"));
        ret = window.EQNUM_REFRESH();
      }
      else if (kind === "insertref") ret = window.EQNUM_INSERT_REF();
      else if (kind === "updaterefs") ret = window.EQNUM_UPDATE_REFS();
      else if (kind === "reflowwidths") ret = window.EQNUM_REFLOW_WIDTHS();
    } catch (e) {
      appendLog({ text: "执行异常：" + uiErr(e), level: "err" });
      finish();
      return;
    }

    if (ret && typeof ret.then === "function") {
      ret.then(finish, function (e) {
        appendLog({ text: "执行异常：" + uiErr(e), level: "err" });
        finish();
      });
    } else {
      finish();
    }
  }, 30);
}

// 功能区按钮通过 PluginStorage 投递动作，面板轮询后执行
function pollAction() {
  if (g_busy) return;

  var raw = null;
  try { raw = uiApp().PluginStorage.getItem("EQNUM_ACTION"); } catch (e) { return; }
  if (!raw) return;
  try { uiApp().PluginStorage.setItem("EQNUM_ACTION", ""); } catch (e) {}

  var req = null;
  try { req = JSON.parse(raw); } catch (e) { return; }
  if (!req || !req.action) return;
  if (req.action === "settings") return;

  runAction(req.action, req.scope);
}

function bind() {
  // 设置抽屉切换
  bindDrawer("drawerSettings", "toggleSettings", "EQNUM_DRAWER_OPEN");
  bindDrawer("drawerStats",   "toggleStats",   "EQNUM_DRAWER_STATS");
  bindDrawer("drawerLog",     "toggleLog",     "EQNUM_DRAWER_LOG");

  $("btnStats").onclick = function () {
    refreshDocInfo();
    refreshStats();
    appendLog({ text: "统计已刷新", level: "info" });
  };
  $("btnClearLog").onclick = function () {
    $("logArea").innerHTML = "";
  };
  $("btnCopyLog").onclick = copyLog;

  // 6 个主操作按钮
  $("btnCurrent").onclick = function () { runAction("current"); };
  $("btnChapter").onclick = function () { runAction("refresh", "3"); };  // 扫描并重编号当前章节
  $("btnRenumber").onclick = function () { runAction("renumber"); };
  $("btnInsertRef").onclick = function () { runAction("insertref"); };
  $("btnUpdateRefs").onclick = function () { runAction("updaterefs"); };
  $("btnReflowWidths").onclick = function () { runAction("reflowwidths"); };

  $("btnCancel").onclick = function () {
    if (!g_busy) return;
    window.EQNUM_CANCEL = true;
    setProgress(0, 0, "已请求中止：当前公式处理完后停止");
    appendLog({ text: "已请求中止：当前公式处理完后停止", level: "warn" });
  };

  $("selGap").onchange = function () {
    window.EQNUM_UI_GAP = currentGap();
    persistSettings();
  };

  // 设置项改动后立即写入当前文档，不再需要「保存 / 重新读取」按钮
  $("selMode").onchange = function () {
    persistSettings();
    updateAnchorEnabled();
  };
  $("selLevel").onchange = persistSettings;
  $("selRefreshRefs").onchange = persistSettings;
  $("inpStart").onchange = persistSettings;
  $("inpRefPrefix").onchange = persistSettings;
  $("inpStart").oninput = debouncePersist;
  $("inpRefPrefix").oninput = debouncePersist;

  // 复选框只改变本次编号是否写入 \r 锚点；起始值仍走 EQNUM_START
  $("chkAnchor").onchange = function () {
    saveAnchorState();
    updateAnchorEnabled();
  };
}

// 当前下拉框选中的界面响应间隔（毫秒）
function currentGap() {
  var sel = $("selGap");
  var gap = sel ? Number(sel.value) : 50;
  if (!(gap >= 0)) gap = 50;
  return gap;
}

// 活动文档切换后重新加载该文档的设置；文档没有设置就用默认值
var g_docKey = null;

function docKeyOf(doc) {
  if (!doc) return "";
  try { return String(doc.FullName || doc.Name || ""); } catch (e) { return ""; }
}

function syncActiveDoc() {
  var key = docKeyOf(uiDoc());
  if (key === g_docKey) return;
  g_docKey = key;

  loadSettings();
  refreshDocInfo();
  refreshStats();
  if (key) {
    appendLog({ text: "已载入当前文档的编号设置（无设置或格式错误时使用默认值）", level: "info" });
  }
}

function init() {
  $("verText").textContent = "v" + EQNUM_PANEL_VERSION + " build " + EQNUM_PANEL_BUILD;

  if (window.EQNUM_BUS) {
    for (var i = 0; i < EQNUM_BUS.lines.length; i++) appendLog(EQNUM_BUS.lines[i]);
    EQNUM_BUS.on(function (item) { appendLog(item); });
  }

  bind();
  g_docKey = docKeyOf(uiDoc());

  loadAnchorState();
  refreshDocInfo();
  loadSettings();
  refreshStats();
  appendLog({ text: "面板就绪，核心版本见下方日志", level: "info" });

  setInterval(pollAction, 700);
  setInterval(syncActiveDoc, 1000);
}

init();
