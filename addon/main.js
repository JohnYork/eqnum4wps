/*
 * EQNUM WPS 加载项入口
 *
 * 约定（同官方模板）：index.html 引入 shim.js + wps-eqnum.js + main.js；
 * 对象模型走 window.Application。功能区的执行按钮在本页面直接运行核心逻辑，
 * 不显示面板；只有「编号设置」显示面板，面板负责设置、统计与日志。
 */

var EQNUM_ADDON_VERSION = "0.2.12";
var EQNUM_ADDON_BUILD = 6;
var g_ribbonUI = null;

// 诊断：每个功能区回调都先 alert 一下，便于定位问题（稳定后关闭）
var EQNUM_DIAG = false;

// 功能区按钮在本页面直接执行核心逻辑。本页面是后台页面，计时器可能被挂起，
// 因此让核心跳过 setTimeout 让步，改用微任务推进（见 wps-eqnum.js 的 eqnumUiGap）。
try { window.EQNUM_SYNC = true; } catch (eSync) {}

// 加载项根目录 URL，用于拼 ShowDialog / CreateTaskPane 的相对路径
function GetUrlPath() {
  var e = document.location.toString();
  e = decodeURI(e);
  if (e.indexOf("/") !== -1) e = e.substring(0, e.lastIndexOf("/"));
  return e;
}

function OnAddinLoad(ribbonUI) {
  try {
    g_ribbonUI = ribbonUI;
    try { window.Application.ribbonUI = ribbonUI; } catch (e) {}
    try { window.Application.PluginStorage.setItem("EQNUM_LOADED", EQNUM_ADDON_VERSION + " build " + EQNUM_ADDON_BUILD); } catch (e2) {}
    // 清掉上次异常退出可能残留的互斥标记与待执行动作
    try { window.Application.PluginStorage.setItem("EQNUM_RUNNING", ""); } catch (e4) {}
    try { window.Application.PluginStorage.setItem("EQNUM_ACTION", ""); } catch (e5) {}
    // 「编号重置于」只在本次会话内保持勾选，WPS 每次启动都回到未选中
    try { window.Application.PluginStorage.setItem("EQNUM_ANCHOR_ON", "0"); } catch (e6) {}
    try { console.log("[EQNUM] 加载项已载入，版本 " + EQNUM_ADDON_VERSION + " build " + EQNUM_ADDON_BUILD + "，路径 " + GetUrlPath()); } catch (e3) {}
    // 加载时就把面板页面建好（隐藏），功能区按钮点下即可执行，不必等第一次显示
    eqnumPreloadPanel();
  } catch (eAll) {
    try { alert("EQNUM OnAddinLoad 异常：" + eqnumErr(eAll)); } catch (ex) {}
  }
  return true;
}

function OnGetEnabled(control) { return true; }
function OnGetVisible(control) { return true; }

// 功能区按钮图标。WPS 只认 getImage 回调，不认 ribbon.xml 的 image 属性。
// 返回相对路径时，根路径是加载项根目录。
function GetImage(control) {
  var id = "";
  try { id = String(control.Id); } catch (e) {}
  var file = "";
  if (id === "btnCurrent") file = "images/eqnum-current.png";
  else if (id === "btnInsertRef") file = "images/eqnum-insert-ref.png";
  else if (id === "btnReflowWidths") file = "images/eqnum-reflow-widths.png";
  if (!file) return "";
  try { console.log("[EQNUM] GetImage " + id + " -> " + file); } catch (e2) {}
  return file;
}

function eqnumApp() { return window.Application; }

function eqnumErr(e) {
  if (!e) return "未知错误";
  try { if (e.message) return String(e.message); } catch (e1) {}
  try { if (e.description) return String(e.description); } catch (e2) {}
  return String(e);
}

// 加载项启动时预创建面板页面（保持隐藏，不显示）。WPS 的 CreateTaskPane 默认不显示，
// 页面会立即开始加载，功能区按钮点下就能执行。失败时静默跳过，等首次需要再按需创建。
function eqnumPreloadPanel() {
  try {
    var app = eqnumApp();
    if (!app) return null;
    if (eqnumFindPanel()) return null;

    var url = GetUrlPath() + "/ui/panel.html";
    var pane = app.CreateTaskPane(url);
    if (!pane) return null;

    try { app.PluginStorage.setItem("EQNUM_PANEL_ID", pane.ID); } catch (eS) {}
    try { pane.DockPosition = 2; } catch (eD) {}
    try { console.log("[EQNUM] 面板已预创建（隐藏）"); } catch (eL) {}
    return pane;
  } catch (eAll) {
    try { console.log("[EQNUM] 预创建面板失败，改为按需创建：" + eqnumErr(eAll)); } catch (eL2) {}
    return null;
  }
}

// 找已创建的任务窗格；没有或已失效时返回 null
function eqnumFindPanel() {
  var app = eqnumApp();
  if (!app) return null;
  var id = null;
  try { id = app.PluginStorage.getItem("EQNUM_PANEL_ID"); } catch (eP) {}
  if (!id) return null;
  try { return app.GetTaskPane(id) || null; } catch (eG) { return null; }
}

// 保证面板页面已创建。show=true 时显示面板；show=false 只创建、不改可见性。
// 面板仅承担界面（设置/统计/日志），执行类按钮由加载项页面直接跑核心逻辑。
function eqnumEnsurePanel(show) {
  try {
    var app = eqnumApp();
    if (!app) { alert("eqnumEnsurePanel: window.Application 为空"); return null; }

    var pane = eqnumFindPanel();
    if (!pane) {
      var url = GetUrlPath() + "/ui/panel.html";
      try { console.log("[EQNUM] CreateTaskPane url=" + url); } catch (el) {}
      pane = app.CreateTaskPane(url);
      try { app.PluginStorage.setItem("EQNUM_PANEL_ID", pane.ID); } catch (eS) {}
      try { pane.DockPosition = 2; } catch (eD) {}
    }

    if (show) pane.Visible = true;
    return pane;
  } catch (eAll) {
    try { alert("eqnumEnsurePanel 异常：" + eqnumErr(eAll)); } catch (ex) {}
    return null;
  }
}

// 面板是否可见。可见时按钮动作交给面板执行（有进度条、日志与中止按钮）；
// 不可见时不能投给面板——隐藏面板页的计时器会被挂起，动作不会被执行。
function eqnumPanelVisible() {
  var pane = eqnumFindPanel();
  if (!pane) return false;
  try { return !!pane.Visible; } catch (e) { return false; }
}

// 把动作投给可见的面板
function eqnumQueueToPanel(action, scope) {
  try {
    var app = eqnumApp();
    if (!app) return false;
    app.PluginStorage.setItem("EQNUM_ACTION",
      JSON.stringify({ action: action, scope: scope || "", ts: Date.now() }));
    return true;
  } catch (e) {
    try { console.log("[EQNUM] 投递动作失败：" + eqnumErr(e)); } catch (e2) {}
    return false;
  }
}

// 跨页面互斥：面板页与加载项页可能同时发起任务，用 PluginStorage 记一个时间戳
var EQNUM_RUN_KEY = "EQNUM_RUNNING";
var EQNUM_RUN_TTL = 30 * 60 * 1000;

function eqnumOtherRunning() {
  try {
    var v = eqnumApp().PluginStorage.getItem(EQNUM_RUN_KEY);
    if (!v) return false;
    var ts = Number(v);
    return ts > 0 && (Date.now() - ts) < EQNUM_RUN_TTL;
  } catch (e) { return false; }
}

function eqnumClaimRun() {
  try { eqnumApp().PluginStorage.setItem(EQNUM_RUN_KEY, String(Date.now())); } catch (e) {}
}

function eqnumReleaseRun() {
  try { eqnumApp().PluginStorage.setItem(EQNUM_RUN_KEY, ""); } catch (e) {}
}

function eqnumStatus(msg) {
  try { eqnumApp().StatusBar = "EQNUM：" + msg; } catch (e) {}
}

// 在加载项页面里直接执行核心逻辑（不经过面板，不需要面板页面在运行）
var g_runningHere = false;

function eqnumRunHere(action, scope, label) {
  if (g_runningHere) { eqnumStatus("上一个任务还在执行"); return; }
  if (eqnumOtherRunning()) { eqnumStatus("另一个窗口的任务正在执行，请稍候"); return; }

  var fn = null;
  if (action === "current") fn = window.EQNUM_CURRENT;
  else if (action === "renumber") fn = window.EQNUM_RENUMBER;
  else if (action === "refresh") {
    // 核心通过 InputBox 询问刷新范围，shim 从队列里取答案
    try {
      window.__EQNUM_INPUT_QUEUE = window.__EQNUM_INPUT_QUEUE || [];
      window.__EQNUM_INPUT_QUEUE.push(String(scope || "1"));
    } catch (eQ) {}
    fn = window.EQNUM_REFRESH;
  }
  else if (action === "insertref") fn = window.EQNUM_INSERT_REF;
  else if (action === "updaterefs") fn = window.EQNUM_UPDATE_REFS;
  else if (action === "reflowwidths") fn = window.EQNUM_REFLOW_WIDTHS;

  if (typeof fn !== "function") {
    eqnumStatus("核心逻辑未加载，无法执行：" + (label || action));
    return;
  }

  g_runningHere = true;
  eqnumClaimRun();
  eqnumStatus(label + "：执行中…");

  function done() {
    g_runningHere = false;
    eqnumReleaseRun();
    eqnumStatus(label + "：完成");
  }
  function fail(e) {
    g_runningHere = false;
    eqnumReleaseRun();
    eqnumStatus(label + "：失败 " + eqnumErr(e));
  }

  try {
    var ret = fn();
    if (ret && typeof ret.then === "function") ret.then(done, fail);
    else done();
  } catch (e) {
    fail(e);
  }
}

function eqnumDispatch(action, scope, label) {
  if (eqnumPanelVisible() && eqnumQueueToPanel(action, scope)) return;
  eqnumRunHere(action, scope, label);
}

function OnBtnCurrent() {
  try { if (EQNUM_DIAG) alert("[EQNUM] 点击：编号当前公式"); } catch (e) {}
  eqnumDispatch("current", "", "编号当前公式");
}
function OnBtnChapter() {
  try { if (EQNUM_DIAG) alert("[EQNUM] 点击：本章重编号"); } catch (e) {}
  eqnumDispatch("refresh", "3", "本章重编号");
}
function OnBtnRenumber() {
  try { if (EQNUM_DIAG) alert("[EQNUM] 点击：全文重编号"); } catch (e) {}
  eqnumDispatch("renumber", "", "全文重编号");
}
function OnBtnInsertRef() {
  try { if (EQNUM_DIAG) alert("[EQNUM] 点击：插入引用"); } catch (e) {}
  eqnumDispatch("insertref", "", "插入引用");
}
function OnBtnUpdateRefs() {
  try { if (EQNUM_DIAG) alert("[EQNUM] 点击：刷新引用"); } catch (e) {}
  eqnumDispatch("updaterefs", "", "刷新引用");
}
function OnBtnReflowWidths() {
  try { if (EQNUM_DIAG) alert("[EQNUM] 点击：适配编号列宽"); } catch (e) {}
  eqnumDispatch("reflowwidths", "", "适配编号列宽");
}
function OnBtnSettings() {
  try { if (EQNUM_DIAG) alert("[EQNUM] 点击：编号设置"); } catch (e) {}
  eqnumEnsurePanel(true);
}
