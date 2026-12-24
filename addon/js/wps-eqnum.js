/*
 * WPS 公式自动编号（题注版）
 *
 * 入口：
 *   EQNUM_CURRENT()     编号光标所在公式（不限 Type）
 *   EQNUM_RENUMBER()    全文重编号并刷新引用（仅公式后已有编号的公式）
 *   EQNUM_REFRESH()     刷新已编号公式（当前章节 / 全文）
 *   EQNUM_SETTINGS()    查看/修改设置
 *   EQNUM_INSERT_REF()  打开交叉引用对话框（失败回退输入框）
 *
 * 编号实现：
 *   - 右单元格题注字段：按章 ( STYLEREF <层级> \n . SEQ 公式 \s <层级> )
 *   - 连续模式：( SEQ 公式 )
 *   - 原生题注引用选「整项题注」可显示带括号编号
 *   - 保留 EQNUM_NUM_xxxx 书签作为内部标识
 *
 * 范围：
 *   - 编号当前：Type=0 / Type=1 均可；混排会先拆段
 *   - 全文重编号：只处理“公式后面已有编号”的公式；
 *     允许空格、制表符、软换行、硬回车，不跨分页/分节符
 *   - 同段多公式、表格内非本工具公式：跳过
 *   - MathType 公式不处理，保留原有编号
 *
 * 安全：会修改当前文档，执行前请先备份。
 */

function EQNUM_CURRENT() { return EQNUM_MAIN("current"); }
function EQNUM_RENUMBER() { return EQNUM_MAIN("renumber"); }
function EQNUM_REFRESH() { return EQNUM_MAIN("refresh"); }
function EQNUM_SETTINGS() { return EQNUM_MAIN("settings"); }
function EQNUM_INSERT_REF() { return EQNUM_MAIN("insertref"); }
function EQNUM_UPDATE_REFS() { return EQNUM_MAIN("updaterefs"); }
function EQNUM_REFLOW_WIDTHS() { return EQNUM_MAIN("reflowwidths"); }

function EQNUM_MAIN(mode) {
var PROGRESS_STEP = 500;
var BM_PREFIX = "EQNUM_NUM_";
var CFG = {
  mode: "chapter",      // continuous | chapter
  level: 1,             // 1 | 2
  start: 1,
  refPrefix: "式",
  refreshRefs: "ours",  // all | ours | none
  anchorOn: false,      // 是否在本次第一个待编号公式上写 \r 起始锚点
  sub: 0,               // v1 仅保存，不启用
  subStyle: "alpha"
};

var state = {
  doc: null,
  info: 0,
  warn: 0,
  fail: 0,
  messages: []
};

// 书签文本缓存：WPS 的书签集合可能返回远超编号范围的隐藏书签，
// 捕获旧编号书签时必须校验“书签文本 == 旧编号文本”，否则会把整章
// 的 _Ref 书签当成当前编号的，重建时逐个抢占，导致正文引用错位。
var bmTextCache = {};

function consoleLog(s) {
  try {
    if (typeof console !== "undefined" && console && console.log) console.log(s);
  } catch (e) {}
}

function log(level, msg) {
  if (level === "FAIL") state.fail++;
  else if (level === "WARN") state.warn++;
  else state.info++;
  state.messages.push("[" + level + "] " + msg);
  consoleLog("[" + level + "] " + msg);
}

function section(title) {
  state.messages.push("");
  state.messages.push("=== " + title + " ===");
  consoleLog("");
  consoleLog("=== " + title + " ===");
}

function errText(e) {
  if (!e) return "未知错误";
  try { if (e.message) return String(e.message); } catch (e1) {}
  try { if (e.description) return String(e.description); } catch (e2) {}
  try { return String(e); } catch (e3) { return "无法读取的错误"; }
}

function run(fn) {
  try { return { ok: true, value: fn() }; }
  catch (e) { return { ok: false, error: errText(e) }; }
}

// 让出一次线程：加载项页面里 setTimeout 可用，可实时刷新面板并响应中止；
// 宏环境没有 setTimeout 时直接继续，不改变原有同步行为。
function yieldToUi() {
  return new Promise(function (resolve) {
    if (typeof setTimeout === "function") setTimeout(resolve, 0);
    else resolve();
  });
}

function cancelRequested() {
  try {
    if (typeof window !== "undefined" && window && window.EQNUM_CANCEL) return true;
  } catch (e) {}
  return false;
}

// 让 WPS 主线程有机会重绘文档：临时打开屏幕更新并停留一小段时间。
// 间隔由面板设置 window.EQNUM_UI_GAP（毫秒），0 表示不等待。
function eqnumUiGap() {
  // 在加载项后台页面执行时（功能区按钮直接调用），计时器可能被挂起，
  // 这里跳过等待，改用纯微任务推进，保证流程不会卡在 setTimeout 上。
  var sync = false;
  try {
    if (typeof window !== "undefined" && window && window.EQNUM_SYNC) sync = true;
  } catch (eS) {}
  if (sync) return Promise.resolve();

  var gap = 0;
  try {
    if (typeof window !== "undefined" && window && typeof window.EQNUM_UI_GAP === "number") {
      gap = window.EQNUM_UI_GAP;
    }
  } catch (e0) {}

  if (!(gap > 0) || typeof setTimeout !== "function") return yieldToUi();

  return new Promise(function (resolve) {
    var restored = false;
    try { Application.ScreenUpdating = true; restored = true; } catch (e1) {}
    // 尽量强制重绘一次；接口不存在时静默跳过
    try { Application.ScreenRefresh(); } catch (eR1) {}
    try { Application.ActiveWindow.ScreenRefresh(); } catch (eR2) {}
    setTimeout(function () {
      if (restored) {
        try { Application.ScreenUpdating = false; } catch (e2) {}
      }
      resolve();
    }, gap);
  });
}

// 确定=继续，取消=放弃；不支持 confirm 时用默认值为 YES 的 InputBox
function askConfirm(msg, title) {
  if (typeof confirm === "function") return confirm(msg);

  if (typeof InputBox === "function") {
    var a = InputBox(msg, title || "EQNUM 确认", "YES");
    if (a === null || a === undefined || a === false) return false;
    return String(a).replace(/\s/g, "") !== "";
  }

  return false;
}

function clip(s, n) {
  s = String(s);
  if (s.length <= n) return s;
  return s.substring(0, n) + "...(共" + s.length + "字符)";
}

function esc(s) {
  s = String(s);
  s = s.replace(/\r/g, "\\r").replace(/\n/g, "\\n").replace(/\t/g, "\\t");
  s = s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, function (ch) {
    var code = ch.charCodeAt(0).toString(16);
    while (code.length < 4) code = "0" + code;
    return "\\u" + code;
  });
  return s;
}

function toText(v) {
  if (v === null) return "null";
  if (typeof v === "undefined") return "undefined";
  var t = "";
  try { t = String(v); } catch (e) { t = "<无法转字符串>"; }
  return esc(clip(t, 120));
}

function status(msg) {
  try { Application.StatusBar = msg; } catch (e) {}
}

// 必须让用户看见的提示：加载项页面的 alert 被 shim 改成写日志，
// 面板隐藏时看不到，这里优先用原生弹窗。
function popupAlert(msg) {
  var a = null;
  try {
    if (typeof window !== "undefined" && window && typeof window.__EQNUM_NATIVE_ALERT === "function") {
      a = window.__EQNUM_NATIVE_ALERT;
    }
  } catch (e0) {}
  if (a) {
    try { a(String(msg)); return; } catch (e1) {}
  }
  try { alert(msg); } catch (e2) {}
}

// 必须让用户真正选择的确认：起始锚点会改变编号计数方式，不能用 shim 的
// “点击即确认”模拟，否则用户没有取消的机会。
function popupConfirm(msg, title) {
  var c = null;
  try {
    if (typeof window !== "undefined" && window && typeof window.__EQNUM_NATIVE_CONFIRM === "function") {
      c = window.__EQNUM_NATIVE_CONFIRM;
    }
  } catch (e0) {}
  if (c) {
    try { return !!c(String(msg)); } catch (e1) {}
  }
  return askConfirm(msg, title);
}

// 连续模式下，只有在用户勾选「编号重置于」时才写 \r 锚点；
// 按章模式由 STYLEREF/SEQ \s 控制，不写锚点。
function confirmAnchorStart(kind) {
  if (CFG.mode !== "continuous" || !CFG.anchorOn) return true;

  var msg;
  if (kind === "current") {
    msg = "即将把该公式编号设为 " + CFG.start + "，并从 " + CFG.start +
      " 重新开始计数；该公式之后的编号将以 " + CFG.start + " 为起点。\r\r" +
      "写入后，在该公式前再插入公式不会自动递增。\r\r" +
      "点“确定”继续，点“取消”放弃。";
  } else {
    msg = "将从编号 " + CFG.start + " 开始重新编号公式：锚点写在本次第一个待编号公式上，" +
      "已有编号表跳过。\r\r写入后，在该公式前再插入公式不会自动递增。\r\r" +
      "点“确定”继续，点“取消”放弃。";
  }

  if (!popupConfirm(msg, "EQNUM 起始编号")) {
    log("WARN", "用户取消：不写入起始锚点");
    return false;
  }
  return true;
}

// 进度回调：加载项面板注册了 window.EQNUM_PROGRESS 时实时更新进度条；
// 宏环境没有该回调，静默跳过。total <= 0 表示阶段未知。
function reportProgress(done, total, text) {
  try {
    if (typeof window !== "undefined" && window && typeof window.EQNUM_PROGRESS === "function") {
      window.EQNUM_PROGRESS(Number(done) || 0, Number(total) || 0, String(text || ""));
    }
  } catch (e) {}
}

function styleName(p) {
  try { return String(p.Style.NameLocal); } catch (e1) {}
  try { return String(p.Style); } catch (e2) {}
  return "读取失败";
}

function isHeadingLevel(style, level) {
  if (level === 1) return /^(标题|Heading)\s*1$/i.test(style);
  if (level === 2) return /^(标题|Heading)\s*2$/i.test(style);
  return false;
}

function headingNumber(p) {
  var s = "";
  try { s = String(p.Range.ListFormat.ListString); } catch (e1) {}
  s = s.replace(/^\s+|\s+$/g, "");
  if (s) return s;
  var t = "";
  try { t = String(p.Range.Text); } catch (e2) {}
  var m = t.match(/^\s*(\d+(?:\.\d+)*)/);
  return m ? m[1] : "";
}

// 去掉空白、制表位、段落标记、单元格标记和旧编号。
// 还要去掉 WPS 在公式/分段附近可能留下的零宽字符与对象占位符，
// 否则拆分后会被误判成“仍与正文混排”。
function cleanAllowed(s) {
  s = String(s);
  s = s.replace(/[\(（]\s*\d+(?:\s*[-.]\s*\d+)*\s*[\)）]/g, "");
  s = s.replace(/[\s\u0000-\u001F\u007F\u00A0\u3000\u200B-\u200D\u2028\u2029\uFEFF\uFFFC]/g, "");
  return s;
}

// 只识别“公式后面紧跟的尾部编号”，避免误伤正文引用
function trailingNumber(s) {
  s = String(s);
  s = s.replace(/[\r\u0007]/g, "");
  var m = s.match(/^[\s]*([\(（]\s*\d+(?:\.\d+)*\s*[\)）])[\s]*$/);
  return m ? m[1] : "";
}

function hasPageBreakText(s) {
  return String(s).indexOf("\f") >= 0;
}

// 判断范围是否位于表格内：优先用 Information(12)（wdWithInTable），
// 失败时回退到 Tables.Count，兼容不支持 Information 的 WPS 版本。
// 性能试验：批量编号里原 Tables.Count 调用较多，Information 通常更轻。
function rangeInTable(rng) {
  try { if (rng && rng.Information) return !!rng.Information(12); } catch (e1) {}
  try { return Number(rng.Tables.Count) > 0; } catch (e2) {}
  return false;
}

// 判断段落是否只剩空白和段落标记
function paragraphIsEmpty(p) {
  var raw = "";
  try { raw = String(p.Range.Text); } catch (e0) { return false; }
  if (raw.indexOf("\f") >= 0) return false;

  // 空白 + 段落/单元格标记 + StyleSeparator 等非打印字符一律忽略
  var clean = raw.replace(/[\r\n\t\v\u00A0\u3000\u0007\u001E\u001F\u2028\u2029 ]/g, "");
  if (clean.length > 0) return false;

  try { if (Number(p.Range.Fields.Count) > 0) return false; } catch (e1) { return false; }
  try { if (Number(p.Range.OMaths.Count) > 0) return false; } catch (e2) { return false; }
  try { if (Number(p.Range.InlineShapes.Count) > 0) return false; } catch (e3) { return false; }
  try { if (rangeInTable(p.Range)) return false; } catch (e4) { return false; }

  return true;
}

// 判断段落是否只有这个编号（允许前后空白）
function paragraphOnlyNumber(p, numberText) {
  var raw = "";
  try { raw = String(p.Range.Text); } catch (e0) { return false; }
  if (raw.indexOf("\f") >= 0) return false;

  var clean = raw.replace(/[\r\n\t\v\u00A0\u3000\u0007\u001E\u001F\u2028\u2029 ]/g, "");
  var num = String(numberText).replace(/[\r\n\t\v\u00A0\u3000\u0007\u001E\u001F\u2028\u2029 ]/g, "");

  return clean.length > 0 && clean === num;
}

// 旧编号单独成段时判断整段是否只剩编号。
// 不依赖 Range.Text（WPS 可能把域代码/域标记算进文本），改用位置关系：
// findTrailingNumber 已确认编号前后只有空白/分隔符，且段落内没有公式或嵌入对象，
// 只要编号范围落在该段落内，就可以整段删除。
function paragraphHoldsOnlyNumber(p, trail) {
  if (!p || !trail || !trail.range) return false;
  try {
    if (Number(p.Range.OMaths.Count) > 0) return false;
    if (Number(p.Range.InlineShapes.Count) > 0) return false;
    // 段落内含分页/分节符时不能整段删除，否则会把分页/分节一起删掉
    var raw = String(p.Range.Text);
    if (raw.indexOf("\f") >= 0) return false;
    var ps = Number(p.Range.Start);
    var pe = Number(p.Range.End);
    var rs = Number(trail.range.Start);
    var re = Number(trail.range.End);
    return (rs >= ps && re <= pe);
  } catch (e) {
    return false;
  }
}

// 段落末尾带分页/分节符时，删除编号一侧的全部内容（连同编号域），保留分页/分节符。
// 仅当分页/分节符是段落标记本身、且标记前只剩空白与编号时执行。
function deleteNumberSideKeepBreak(doc, p, tag) {
  var raw = "";
  try { raw = String(p.Range.Text); } catch (e0) { return false; }
  var bi = raw.lastIndexOf("\f");
  if (bi < 0) return false;

  // 段内有独立分页符（不是段落标记）时不做整段清除，避免把分页符一起删掉
  if (bi !== raw.length - 1) {
    log("WARN", "编号段落含独立分页符，未自动整段清除");
    return false;
  }

  var before = raw.substring(0, bi);
  if (cleanAllowed(before).length > 0) {
    log("WARN", "编号段落在分页/分节符前还有其他内容，未自动删除：" + esc(clip(before, 40)));
    return false;
  }

  var ps = -1, pe = -1;
  try {
    ps = Number(p.Range.Start);
    pe = Number(p.Range.End);
  } catch (e1) { return false; }
  if (!(pe > ps)) return false;

  // 删到段落标记之前：编号、域代码、书签一并清除，段落标记（含分节属性）保留。
  // 不能用字符数推算结束位置，否则域代码会让删除范围落在域中间，留下残片。
  var del = run(function () { doc.Range(ps, pe - 1).Delete(); return true; });
  if (!del.ok) {
    log("WARN", "删除分页/分节符前的旧编号失败：" + del.error);
    return false;
  }
  log("INFO", "已删除分页/分节符前的旧编号" + (tag || "") + "（保留分页/分节符）");
  return true;
}

// 判断段落是否只剩旧编号的残片，例如 "(1.1)" 被删成 "1.1)"
function paragraphHasNumberRemnant(p, numberText) {
  var raw = "";
  try { raw = String(p.Range.Text); } catch (e0) { return false; }
  if (raw.indexOf("\f") >= 0) return false;

  var clean = raw.replace(/[\r\n\t\v\u00A0\u3000\u0007\u001E\u001F\u2028\u2029 ]/g, "");
  var num = String(numberText).replace(/[\r\n\t\v\u00A0\u3000\u0007\u001E\u001F\u2028\u2029 ]/g, "");
  var noOpen = num.replace(/^[\(（]/, "");

  return clean.length > 0 &&
    (clean === num || clean === noOpen || clean === ")" || clean === "）");
}

function stripLeadingAllowed(s) {
  var m = String(s).match(/^[ \t\v\n\r\u00A0\u3000\u001E\u001F\u2028\u2029]*/);
  return m ? m[0].length : 0;
}

// 只包含空白和 StyleSeparator 等非打印字符
function onlySeparators(s) {
  return String(s).replace(/[ \t\v\n\r\u00A0\u3000\u001E\u001F\u2028\u2029]/g, "").length === 0;
}

// 编号之后允许空白/StyleSeparator，也允许分页符/分节符：
// 编号已经完整找到，后面的分页/分节不影响它属于当前公式。
function onlySeparatorsAfterNumber(s) {
  return String(s).replace(/[ \t\v\n\r\f\u00A0\u3000\u001E\u001F\u2028\u2029]/g, "").length === 0;
}

function matchLeadingNumber(s) {
  var m = String(s).match(/^[\(（][ \t\u00A0\u3000\u001E\u001F\u2028\u2029]*[0-9]+(?:[.\-][0-9]+)*[ \t\u00A0\u3000\u001E\u001F\u2028\u2029]*[\)）]/);
  return m ? m[0] : "";
}

// 取段落之后的下一段。不依赖段落序号，编辑后仍然有效。
// 依次尝试 Paragraph.Next、段尾折叠区域；拿到的仍是本段则返回 null。
function nextParagraphAfter(doc, p) {
  var ps = -1;
  try { ps = Number(p.Range.Start); } catch (ePS) { return null; }

  var cands = [];
  try {
    var nx = p.Next;
    if (nx) cands.push(nx);
  } catch (eNx) {}

  try {
    var pe = Number(p.Range.End);
    cands.push(doc.Range(pe, pe).Paragraphs.Item(1));
  } catch (ePe) {}

  for (var i = 0; i < cands.length; i++) {
    var c = cands[i];
    var cs = -1;
    try { cs = Number(c.Range.Start); } catch (eC) { continue; }
    if (cs > ps) return c;
  }
  return null;
}

// 在公式后面查找“已有编号”。
// 允许空格、制表符、软换行、硬回车、StyleSeparator。
// 编号**之前**遇到分页/分节符立即停止（编号属于下一分页/分节）；
// 编号之后的分页/分节符不影响识别（“旧编号 + 分节符”是常见排版）。
// paraIndex 为扫描时的段落序号，仅在无法用对象定位下一段时兜底，可为 0。
function findTrailingNumber(doc, p, om, paraIndex) {
  var pos = -1;
  try { pos = Number(om.Range.End); } catch (e0) { return { found: false }; }

  var curPara = p;
  var baseIndex = (paraIndex > 0) ? paraIndex : 0;
  var curIndex = baseIndex;
  var maxLook = 4;

  for (var step = 0; step < maxLook; step++) {
    var fullEnd = -1;
    var segEnd = -1;
    try {
      fullEnd = Number(curPara.Range.End);
      segEnd = fullEnd - 1;
    } catch (e1) { return { found: false }; }
    if (segEnd < pos) segEnd = pos;

    var segText = "";
    try { segText = String(doc.Range(pos, segEnd).Text); } catch (e3) {}

    var wsLen = stripLeadingAllowed(segText);
    var rest = segText.substring(wsLen);
    var restPos = pos + wsLen;

    if (rest.length > 0) {
      // 编号前先遇到分页/分节符：这个编号属于下一分页/分节，不能算本公式的
      if (hasPageBreakText(rest.charAt(0))) return { found: false, blocked: true };

      var num = matchLeadingNumber(rest);
      if (!num) return { found: false };

      // 编号后面允许空白/分隔符，也允许分页/分节符（旧编号后紧跟分节符）
      var afterNum = rest.substring(num.length);
      if (!onlySeparatorsAfterNumber(afterNum)) return { found: false };

      return {
        found: true,
        text: num,
        range: doc.Range(restPos, restPos + num.length),
        paraIndex: curIndex,
        sameParagraph: (step === 0),
        nextPara: null
      };
    }

    // 本段没有编号且以分页/分节符结尾：不能跨到下一节/页去借编号
    var endCh = "";
    try { endCh = String(doc.Range(fullEnd - 1, fullEnd).Text); } catch (eEnd) {}
    if (hasPageBreakText(endCh)) return { found: false, blocked: true };

    var nextPara = nextParagraphAfter(doc, curPara);
    if (!nextPara && baseIndex > 0) {
      // 仅扫描阶段（有可靠段落序号）才用序号兜底，避免编辑后序号错位误判
      try { nextPara = doc.Paragraphs.Item(curIndex + 1); } catch (e4) {}
    }
    if (!nextPara) return { found: false };

    var ntInTable = false;
    try { ntInTable = rangeInTable(nextPara.Range); } catch (e5) { ntInTable = false; }
    if (ntInTable) return { found: false };

    var ntStart = -1;
    try { ntStart = Number(nextPara.Range.Start); } catch (e6) { return { found: false }; }

    var ntFull = "";
    try { ntFull = String(doc.Range(ntStart, Number(nextPara.Range.End)).Text); } catch (e7) {}

    var ntOmCount = 0;
    try { ntOmCount = Number(nextPara.Range.OMaths.Count); } catch (e8) {}
    var ntShapeCount = 0;
    try { ntShapeCount = Number(nextPara.Range.InlineShapes.Count); } catch (e9) {}

    // 下一段如果有公式/嵌入对象，只接受“编号 + 非打印字符 + 对象”的结构
    var objectStart = -1;
    if (ntOmCount > 0) {
      try { objectStart = Number(nextPara.Range.OMaths.Item(1).Range.Start); } catch (e10) {}
    } else if (ntShapeCount > 0) {
      try { objectStart = Number(nextPara.Range.InlineShapes.Item(1).Range.Start); } catch (e11) {}
    }

    var ntText = "";
    if (objectStart > ntStart) {
      try { ntText = String(doc.Range(ntStart, objectStart).Text); } catch (e12) {}
    } else if (objectStart === -1) {
      try { ntText = String(doc.Range(ntStart, Number(nextPara.Range.End) - 1).Text); } catch (e13) {}
    } else {
      // 段落一开头就是公式/对象，没有前导编号
      return { found: false };
    }

    var ntWs = stripLeadingAllowed(ntText);
    var ntRest = ntText.substring(ntWs);

    // 编号前有分页/分节符 → 编号属于下一分页/分节
    if (hasPageBreakText(String(ntRest).charAt(0))) return { found: false, blocked: true };

    var ntNum = matchLeadingNumber(ntRest);
    if (ntNum) {
      var ntAfter = ntRest.substring(ntNum.length);
      if (onlySeparatorsAfterNumber(ntAfter)) {
        return {
          found: true,
          text: ntNum,
          range: doc.Range(ntStart + ntWs, ntStart + ntWs + ntNum.length),
          paraIndex: curIndex + 1,
          sameParagraph: false,
          nextPara: nextPara
        };
      }
      // 编号后还有正文，视为正文引用
      return { found: false };
    }

    // 下一段有公式/对象但没有前导编号，不能继续往后借用编号
    if (objectStart >= 0) return { found: false };

    // 准备继续往后找：分页/分节符处停止，不跨页/跨节借用编号
    if (hasPageBreakText(ntFull)) return { found: false, blocked: true };

    // 下一段只有空白/StyleSeparator 才继续往后找
    if (!onlySeparators(ntText)) return { found: false };

    curPara = nextPara;
    curIndex = curIndex + 1;
    pos = ntStart;
  }

  return { found: false };
}

// 读取编号范围里域代码的 \r N（从 N 重新开始计数）。
// 用于「编号当前公式」：未勾选「编号重置于」却要重写带 \r 的旧编号时，
// 必须先把“改为连续递增”这件事告诉用户。没有 \r 或读不到时返回 0。
function readRestartFromRange(rng) {
  if (!rng) return 0;
  var cnt = 0;
  try { cnt = Number(rng.Fields.Count); } catch (e0) { return 0; }
  for (var i = 1; i <= cnt; i++) {
    var code = "";
    try {
      var f = rng.Fields.Item(i);
      code = String(f.Code.Text);
    } catch (e1) {
      try { code = String(rng.Fields.Item(i).Code); } catch (e2) { continue; }
    }
    var m = code.match(/\\r\s*(\d+)/);
    if (m) {
      var n = Number(m[1]);
      if (n >= 1) return n;
    }
  }
  return 0;
}

// 本工具已编号的表：原地改写右栏 SEQ 域代码。
// startValue > 0 → 从 N 重新开始（写 \r N）；0 → 连续递增（去掉 \r）。
// 表格、书签、引用关系都保持原样，不重建编号单元格。
function setNumberRestartInCell(doc, table, startValue) {
  var cell = null;
  try { cell = table.Cell(1, 2); } catch (e0) { return false; }

  var fields = null;
  try { fields = cell.Range.Fields; } catch (e1) { return false; }
  var cnt = 0;
  try { cnt = Number(fields.Count); } catch (e2) { return false; }

  for (var i = 1; i <= cnt; i++) {
    var f = null;
    try { f = fields.Item(i); } catch (e3) { continue; }

    var code = "";
    try { code = String(f.Code.Text); } catch (e4) {
      try { code = String(f.Code); } catch (e5) { continue; }
    }
    if (!/SEQ/i.test(code)) continue;

    var restart = Number(startValue);
    var newCode = " SEQ 公式 " +
      (restart > 0 ? "\\r " + restart + " " : "") +
      "\\* ARABIC ";

    var wr = run(function () { f.Code.Text = newCode; return true; });
    if (!wr.ok) {
      log("WARN", "改写编号域代码失败：" + wr.error);
      return false;
    }
    var ur = run(function () { f.Update(); return true; });
    if (!ur.ok) log("WARN", "更新编号域失败：" + ur.error);
    log("INFO", "该公式编号已改为" +
      (restart > 0 ? ("从 " + restart + " 重新开始") : "连续递增") +
      "（原域代码：" + clip(code, 60) + "）");
    return true;
  }
  return false;
}

// 公式前后是否还有可见正文（旧编号不算正文）
function formulaMixed(doc, p, om, trailing) {
  var pStart = -1, pEnd = -1, omStart = -1, omEnd = -1;
  try {
    pStart = Number(p.Range.Start);
    pEnd = Number(p.Range.End);
    omStart = Number(om.Range.Start);
    omEnd = Number(om.Range.End);
  } catch (e0) { return true; }

  var before = "";
  var after = "";
  try { before = String(doc.Range(pStart, omStart).Text); } catch (e1) {}
  try { after = String(doc.Range(omEnd, Math.max(omEnd, pEnd - 1)).Text); } catch (e2) {}

  if (hasPageBreakText(before) || hasPageBreakText(after)) return true;

  var b = before.replace(/[ \t\v\n\r\u00A0\u3000\u001E\u001F\u2028\u2029]/g, "");
  var a = after.replace(/[ \t\v\n\r\u00A0\u3000\u001E\u001F\u2028\u2029]/g, "");

  if (trailing && trailing.found && trailing.sameParagraph && trailing.text) {
    var idx = a.indexOf(trailing.text);
    if (idx >= 0) a = a.substring(0, idx) + a.substring(idx + trailing.text.length);
  }

  return (b.length > 0 || a.length > 0);
}

// 把公式从混排段落中拆出来，使其独占一个段落
function isolateFormula(doc, p, om) {
  var raw = "";
  try { raw = String(p.Range.Text); } catch (eRaw) {}
  if (hasPageBreakText(raw)) {
    return { ok: false, reason: "段落中含分页/分节符" };
  }

  var info = standaloneInfo(doc, p, om);
  if (info.standalone) return { ok: true, p: p, om: om };

  var pStart = -1, pEnd = -1, omStart = -1, omEnd = -1;
  try {
    pStart = Number(p.Range.Start);
    pEnd = Number(p.Range.End);
    omStart = Number(om.Range.Start);
    omEnd = Number(om.Range.End);
  } catch (e0) { return { ok: false, reason: "无法读取公式范围" }; }

  // 参考公式在拆段前记录；这里不再做“行内→显示”转换——
  // WPS 转换后会插入软回车，导致公式看似独立成行却仍与正文同段。
  // 显示转换改到公式进入表格左栏之后再做。
  var wantKey = mathKeyOf(om);
  var refStart = omStart;
  var wantXml = mathXmlOf(om);
  var refXmlCore = mathXmlCore(wantXml);
  if (wantKey || refXmlCore) {
    log("INFO", "拆分校验：参考公式 文本=" + clip(wantKey, 30) +
      "，XML=" + refXmlCore.length + " 字符，起点=" + refStart);
  }

  var before = "";
  var after = "";
  try { before = String(doc.Range(pStart, omStart).Text); } catch (e1) {}
  try { after = String(doc.Range(omEnd, Math.max(omEnd, pEnd - 1)).Text); } catch (e2) {}

  if (hasPageBreakText(before) || hasPageBreakText(after)) {
    return { ok: false, reason: "公式前后存在分页/分节符" };
  }

  // 删除紧跟在公式后面的旧编号，避免拆分后残留
  var wsLen = stripLeadingAllowed(after);
  var rest = after.substring(wsLen);
  var num = matchLeadingNumber(rest);
  if (num) {
    var afterNum = rest.substring(num.length);
    if (onlySeparators(afterNum)) {
      var numStart = omEnd + wsLen;
      run(function () { doc.Range(numStart, numStart + num.length).Delete(); return true; });
      after = after.substring(0, wsLen) + after.substring(wsLen + num.length);
    }
  }

  var needBefore = cleanAllowed(before).length > 0;
  var needAfter = cleanAllowed(after).length > 0;

  var brkB = -1;
  var brkA = -1;
  if (needBefore) {
    brkB = splitBeforeOmath(doc, om);
    if (brkB === -1) return { ok: false, reason: "公式前插入段落标记失败" };
  }
  if (needAfter) {
    brkA = splitAfterOmath(doc, om);
    if (brkA === -1) return { ok: false, reason: "公式后插入段落标记失败" };
  }

  // 插段后 OMath.Range 可能停在旧位置（实测 Start 会落在上一段的段落标记上），
  // 所以改用“插入点”定位公式所在段落，再用文本/XML 找回公式对象。
  var guess = omStart;
  if (brkB >= 0) guess = brkB + 1;
  else if (brkA >= 0) guess = Math.max(0, brkA - 1);
  else if (brkB === -2 || brkA === -2) guess = omStart + (needBefore ? 1 : 0);

  var om2 = null;
  var p2 = null;
  var verified = false;

  var pr = run(function () { return doc.Range(guess, guess).Paragraphs.Item(1); });
  if (pr.ok && pr.value) p2 = pr.value;

  if (p2) {
    // 把该段内残留的软回车换成段落标记（WPS 偶尔仍插软回车）
    var fixedBreaks = hardenSoftBreaksInPara(doc, p2);
    if (fixedBreaks > 0) {
      log("INFO", "拆分校验：已把 " + fixedBreaks + " 个软回车替换为段落标记");
      var pr2 = run(function () { return doc.Range(guess, guess).Paragraphs.Item(1); });
      if (pr2.ok && pr2.value) p2 = pr2.value;
    }

    om2 = reacquireOmath(p2, guess, wantKey, wantXml);
    if (om2) {
      verified = (!wantKey && !wantXml) ||
        (!!wantKey && mathKeyOf(om2) === wantKey) ||
        (!!wantXml && mathXmlCore(mathXmlOf(om2)) === refXmlCore);
    }
  }

  if (!om2) om2 = nearestOmath(doc, guess);
  if (!om2) return { ok: false, reason: "拆分后无法读取公式（位置 " + guess + "）" };

  if (!p2) {
    try {
      var ps2 = Number(om2.Range.Start);
      p2 = doc.Range(ps2, ps2).Paragraphs.Item(1);
    } catch (e7) {}
  }
  if (!p2) return { ok: false, reason: "拆分后无法读取段落" };

  // 与拆分前记录的本体 XML/文本核对；核对通过就不用搜索，未通过才搜索兜底
  var matched = null;
  if (verified) {
    log("INFO", "拆分校验：按插入点找回公式（未搜索）");
  } else if (wantXml || wantKey) {
    matched = findMathMatch(doc, wantXml, wantKey, p2);
    if (matched) {
      log("INFO", "拆分校验：搜索命中（" + matched.by + "）");
      if (matched.p) p2 = matched.p;
      if (matched.om) om2 = matched.om;
    } else {
      log("WARN", "拆分校验：未找到与原公式一致的 OMath，沿用找回结果");
    }
  }

  var extraP = null;

  var info2 = standaloneInfo(doc, p2, om2);
  if (!info2.standalone) {
    // 诊断：把运行时读到的原始文本与位置写进日志，便于判断段落标记是否生效
    var rawB = "";
    var rawA = "";
    var pS2 = -1, pE2 = -1, oS2 = -1, oE2 = -1;
    try {
      pS2 = Number(p2.Range.Start);
      pE2 = Number(p2.Range.End);
      oS2 = Number(om2.Range.Start);
      oE2 = Number(om2.Range.End);
      rawB = String(doc.Range(pS2, oS2).Text);
      rawA = String(doc.Range(oE2, Math.max(oE2, pE2)).Text);
    } catch (eDg) {}
    log("WARN", "拆分校验诊断：段落=" + pS2 + ".." + pE2 + " 公式=" + oS2 + ".." + oE2);
    log("WARN", "拆分校验诊断：前原文=" + esc(rawB));
    log("WARN", "拆分校验诊断：后原文=" + esc(rawA));
    return {
      ok: false,
      reason: "拆分后公式仍与正文混排（前=" + esc(info2.before) + "，后=" + esc(info2.after) + "）"
    };
  }

  return { ok: true, p: p2, om: om2, wxml: wantXml, extraP: extraP };
}

// 全文 OMaths 中找离 pos 最近的一个，供拆分后对象失效时兜底
function nearestOmath(doc, pos) {
  var all = null;
  try { all = doc.OMaths; } catch (e0) { return null; }

  var total = 0;
  try { total = Number(all.Count); } catch (e1) { return null; }

  var best = null;
  var bestD = 1e12;
  for (var i = 1; i <= total; i++) {
    var o = null;
    try { o = all.Item(i); } catch (e2) { continue; }
    var s = 0, e = 0;
    try { s = Number(o.Range.Start); e = Number(o.Range.End); } catch (e3) { continue; }
    var d = (pos < s) ? (s - pos) : (pos > e ? pos - e : 0);
    if (d < bestD) { bestD = d; best = o; }
  }
  return best;
}

// 读取公式的 WordOpenXML 片段，失败返回空串
function mathXmlOf(om) {
  try {
    var w = om.Range.WordOpenXML;
    return (typeof w === "function") ? String(w.call(om.Range)) : String(w);
  } catch (e) { return ""; }
}

function mathKeyOf(om) {
  try { return String(om.Range.Text).replace(/\s/g, ""); } catch (e) { return ""; }
}

// 只取 oMath 本体，忽略行内/显示包装（m:oMathPara），便于两种形态互相比对
function mathXmlCore(s) {
  s = String(s || "");
  var m = s.match(/<m:oMath(?:\s[^>]*)?>[\s\S]*?<\/m:oMath>/);
  return m ? m[0] : s;
}

// 在段落里按“文本 → XML → 最近位置”找回指定公式，避免 Item(1) 选错对象
function reacquireOmath(p, refStart, refKey, refXml) {
  var c = 0;
  try { c = Number(p.Range.OMaths.Count); } catch (e0) { c = 0; }
  if (!(c > 0)) return null;

  var i, o;

  if (refKey) {
    for (i = 1; i <= c; i++) {
      o = null;
      try { o = p.Range.OMaths.Item(i); } catch (e1) { continue; }
      if (mathKeyOf(o) === refKey) return o;
    }
  }

  if (refXml) {
    var refCore = mathXmlCore(refXml);
    for (i = 1; i <= c; i++) {
      o = null;
      try { o = p.Range.OMaths.Item(i); } catch (e2) { continue; }
      if (mathXmlCore(mathXmlOf(o)) === refCore) return o;
    }
  }

  var best = null;
  var bestD = 1e12;
  for (i = 1; i <= c; i++) {
    o = null;
    try { o = p.Range.OMaths.Item(i); } catch (e3) { continue; }
    var s = 0, e = 0;
    try { s = Number(o.Range.Start); e = Number(o.Range.End); } catch (e4) { continue; }
    var d = (refStart < s) ? (s - refStart) : (refStart > e ? refStart - e : 0);
    if (d < bestD) { bestD = d; best = o; }
  }
  return best;
}

// 收集段落及前后 span 段内的所有公式（按起始位置去重）
function nearbyOmaths(p, span) {
  var out = [];
  var seen = {};

  function addPara(par) {
    if (!par) return;
    var c = 0;
    try { c = Number(par.Range.OMaths.Count); } catch (e0) { return; }
    for (var i = 1; i <= c; i++) {
      var o = null;
      try { o = par.Range.OMaths.Item(i); } catch (e1) { continue; }
      var st = -1;
      try { st = Number(o.Range.Start); } catch (e2) { continue; }
      if (seen[st]) continue;
      seen[st] = 1;
      out.push({ om: o, p: par });
    }
  }

  addPara(p);
  var cur = p;
  for (var a = 0; a < span; a++) {
    try { cur = cur.Next; } catch (eN) { cur = null; }
    if (!cur) break;
    addPara(cur);
  }
  cur = p;
  for (var b = 0; b < span; b++) {
    try { cur = cur.Previous; } catch (eP) { cur = null; }
    if (!cur) break;
    addPara(cur);
  }
  return out;
}

// 用拆分前记录的 XML/文本校对新位置上的公式；本地找不到时才全文搜索（兜底）
function findMathMatch(doc, wantXml, wantKey, p) {
  var cands = nearbyOmaths(p, 2);
  var i;
  var wantCore = wantXml ? mathXmlCore(wantXml) : "";

  for (i = 0; i < cands.length; i++) {
    if (wantCore && mathXmlCore(mathXmlOf(cands[i].om)) === wantCore) {
      return { om: cands[i].om, p: cands[i].p, by: "XML" };
    }
  }

  for (i = 0; i < cands.length; i++) {
    if (wantKey && mathKeyOf(cands[i].om) === wantKey) {
      return { om: cands[i].om, p: cands[i].p, by: "文本" };
    }
  }

  var total = 0;
  try { total = Number(doc.OMaths.Count); } catch (e0) { return null; }
  if (!(total > 0)) return null;
  if (total > 4000) {
    log("WARN", "拆分校验：文档公式过多（" + total + "），跳过全文搜索");
    return null;
  }

  for (i = 1; i <= total; i++) {
    var o = null;
    try { o = doc.OMaths.Item(i); } catch (e1) { continue; }
    if (wantCore && mathXmlCore(mathXmlOf(o)) === wantCore) {
      var par = null;
      try {
        var st = Number(o.Range.Start);
        par = doc.Range(st, st).Paragraphs.Item(1);
      } catch (e2) {}
      return { om: o, p: par, by: "全文 XML" };
    }
  }
  return null;
}

// 把一个位置的软回车（\v）换成段落标记（\r），成功返回 true
function hardenSoftBreakAt(doc, pos) {
  var ch = "";
  try { ch = String(doc.Range(pos, pos + 1).Text); } catch (e0) { return false; }
  if (ch !== "\v" && ch !== "\u000B" && ch !== "\u2028") return false;

  var r1 = run(function () { doc.Range(pos, pos + 1).Text = "\r"; return true; });
  if (r1.ok) {
    try { if (String(doc.Range(pos, pos + 1).Text) === "\r") return true; } catch (e1) {}
  }

  var r2 = run(function () {
    doc.Range(pos, pos + 1).Delete();
    doc.Range(pos, pos).InsertParagraphAfter();
    return true;
  });
  if (r2.ok) {
    try { if (String(doc.Range(pos, pos + 1).Text) === "\r") return true; } catch (e2) {}
  }
  return false;
}

// 在公式前的正文与公式之间插入段落标记：操作正文最后一个字符，避免触碰数学区。
// 返回插入点位置；-2 表示成功但位置不可知（走了回退方案）；-1 表示失败。
function splitBeforeOmath(doc, om) {
  var os = -1;
  var ps = -1;
  try {
    os = Number(om.Range.Start);
    ps = Number(om.Range.Paragraphs.Item(1).Range.Start);
  } catch (e0) {}

  if (os > ps) {
    var a = run(function () { doc.Range(os - 1, os).InsertParagraphAfter(); return true; });
    if (a.ok) return os;
  }

  var b = run(function () { om.Range.InsertParagraphBefore(); return true; });
  return b.ok ? -2 : -1;
}

// 返回插入点位置；-2 成功但位置未知；-1 失败
function splitAfterOmath(doc, om) {
  var oe = -1;
  var pe = -1;
  try {
    oe = Number(om.Range.End);
    pe = Number(om.Range.Paragraphs.Item(1).Range.End);
  } catch (e0) {}

  if (oe < pe - 1) {
    var a = run(function () { doc.Range(oe, oe + 1).InsertParagraphBefore(); return true; });
    if (a.ok) return oe;
  }

  var b = run(function () { om.Range.InsertParagraphAfter(); return true; });
  return b.ok ? -2 : -1;
}

// 把段落内所有软回车换成段落标记，返回替换个数
function hardenSoftBreaksInPara(doc, p) {
  var n = 0;
  for (var pass = 0; pass < 4; pass++) {
    var txt = "";
    var s = -1;
    try {
      s = Number(p.Range.Start);
      txt = String(p.Range.Text);
    } catch (e0) { break; }

    var i = txt.indexOf("\v");
    if (i < 0) i = txt.indexOf("\u000B");
    if (i < 0) i = txt.indexOf("\u2028");
    if (i < 0) break;

    if (!hardenSoftBreakAt(doc, s + i)) break;
    n++;
  }
  return n;
}

// 版心宽度。传入 rng（段落/表格范围）时按该范围所在节判断：
// 分栏节返回单栏栏宽，单栏节仍返回整页版心宽。
// 不传 rng 时沿用文档默认节，兼容旧调用。
function getTextWidth(doc, rng) {
  var ps = null;
  try {
    if (rng) ps = rng.Sections.Item(1).PageSetup;
  } catch (eS0) {}
  if (!ps) {
    try { ps = doc.PageSetup; } catch (eS1) {}
  }
  if (!ps) return 426.1;

  var full = 0;
  try {
    full = Number(ps.PageWidth) - Number(ps.LeftMargin) - Number(ps.RightMargin);
  } catch (e0) {}
  if (!(full > 0)) full = 426.1;

  var cols = 1;
  try { cols = Number(ps.TextColumns.Count); } catch (e1) { cols = 1; }
  if (!(cols > 1)) return full;

  var colW = 0;
  try { colW = Number(ps.TextColumns.Width); } catch (e2) {}
  if (!(colW > 0)) {
    try { colW = Number(ps.TextColumns.Item(1).Width); } catch (e3) {}
  }
  if (!(colW > 0)) {
    // 栏宽读不到时按“版心宽 - 栏间距”均分兜底
    try {
      var sp = Number(ps.TextColumns.Spacing);
      if (!(sp >= 0)) sp = 0;
      colW = (full - sp * (cols - 1)) / cols;
    } catch (e4) {}
  }
  if (!(colW > 0)) return full;
  return colW;
}

// 文档中是否存在分栏节。批量编号先判断一次：单栏文档保持原来的
// “一次读取版心宽度、全程复用”，避免给每个公式增加 COM 调用。
function hasMultiColumn(doc) {
  try {
    var secs = doc.Sections;
    var n = Number(secs.Count);
    for (var i = 1; i <= n; i++) {
      var tc = Number(secs.Item(i).PageSetup.TextColumns.Count);
      if (tc > 1) return true;
    }
  } catch (e0) {}
  return false;
}

function getBodyFontSize(doc) {
  var r = run(function () { return Number(doc.Styles.Item("正文").Font.Size); });
  if (r.ok && Number(r.value) > 0) return Number(r.value);
  return 10.5;
}

// 「适配编号列宽」专用：按最宽编号的字符数估算右栏宽度。
// 公式编号固定用栏宽 1/8，不走这里。
function numberWidthFor(maxChars, fontSize) {
  var w = maxChars * fontSize * 0.55 + 8;
  if (w < 32) w = 32;
  if (w > 64) w = 64;
  return Math.round(w * 100) / 100;
}

function readProp(name, def) {
  try {
    var doc = state.doc || Application.ActiveDocument;
    var props = doc.CustomDocumentProperties;
    for (var i = 1; i <= props.Count; i++) {
      var p = props.Item(i);
      if (String(p.Name) === name) return String(p.Value);
    }
  } catch (e) {}
  return def;
}

function writeProp(name, value) {
  var props = null;
  try {
    var doc = state.doc || Application.ActiveDocument;
    props = doc.CustomDocumentProperties;
  } catch (e1) { return false; }

  for (var i = 1; i <= props.Count; i++) {
    var p = null;
    try { p = props.Item(i); } catch (e2) { continue; }
    if (String(p.Name) === name) {
      var r1 = run(function () { p.Value = String(value); return true; });
      return r1.ok;
    }
  }

  var r2 = run(function () {
    props.Add(name, false, 4, String(value));
    return true;
  });
  return r2.ok;
}

function readAnchorOn() {
  var v = "";
  try { v = String(Application.PluginStorage.getItem("EQNUM_ANCHOR_ON")); } catch (e) {}
  return v === "1";
}

function loadConfig() {
  var m = readProp("EQNUM_MODE", CFG.mode);
  CFG.mode = (m === "continuous") ? "continuous" : "chapter";
  CFG.level = readProp("EQNUM_LEVEL", "1") === "2" ? 2 : 1;
  CFG.start = Number(readProp("EQNUM_START", "1"));
  if (!(CFG.start >= 1)) CFG.start = 1;
  CFG.anchorOn = readAnchorOn();
  CFG.refPrefix = readProp("EQNUM_REF_PREFIX", "式");
  var rr = readProp("EQNUM_REFRESH_REFS", "ours");
  CFG.refreshRefs = (rr === "all" || rr === "none") ? rr : "ours";
  CFG.sub = readProp("EQNUM_SUB", "0") === "1" ? 1 : 0;
  CFG.subStyle = readProp("EQNUM_SUB_STYLE", "alpha");
  applyConfigOverride();
  if (CFG.mode === "chapter") CFG.anchorOn = false;
}

// 面板保存设置到 A 文档、操作却发生在 B 文档时，两者会不一致。
// 面板在每次执行动作前把界面上的设置放进 window.EQNUM_SETTINGS_OVERRIDE，
// 这里以它为准，保证“界面上选的是什么，实际就按什么执行”。
function applyConfigOverride() {
  var o = null;
  try {
    if (typeof window !== "undefined" && window && window.EQNUM_SETTINGS_OVERRIDE) {
      o = window.EQNUM_SETTINGS_OVERRIDE;
    }
  } catch (e0) { return; }
  if (!o) return;

  if (o.mode === "continuous" || o.mode === "chapter") CFG.mode = o.mode;
  if (Number(o.level) === 2) CFG.level = 2;
  else if (Number(o.level) === 1) CFG.level = 1;
  var sv = Number(o.start);
  if (sv >= 1) CFG.start = sv;
  if (typeof o.refPrefix === "string") CFG.refPrefix = o.refPrefix;
  if (o.refreshRefs === "all" || o.refreshRefs === "ours" || o.refreshRefs === "none") {
    CFG.refreshRefs = o.refreshRefs;
  }
  if (typeof o.anchorOn === "boolean") CFG.anchorOn = o.anchorOn;

  log("INFO", "本次使用面板设置：模式=" + (CFG.mode === "chapter" ? "按章" : "连续") +
    "，层级=" + CFG.level + "，起始值=" + CFG.start +
    (CFG.anchorOn ? "（写入起始锚点）" : "（不写起始锚点）") +
    "，引用前缀=" + (CFG.refPrefix || "（无）") + "，刷新引用=" + CFG.refreshRefs);
}

function saveConfig() {
  writeProp("EQNUM_MODE", CFG.mode);
  writeProp("EQNUM_LEVEL", String(CFG.level));
  writeProp("EQNUM_START", String(CFG.start));
  writeProp("EQNUM_REF_PREFIX", CFG.refPrefix);
  writeProp("EQNUM_REFRESH_REFS", CFG.refreshRefs);
  writeProp("EQNUM_SUB", String(CFG.sub));
  writeProp("EQNUM_SUB_STYLE", CFG.subStyle);
}

function ensureDocument() {
  // 加载项里必须跟随“当前正在编辑的窗口”，不能擅自激活其它文档：
  // 多文档时旧逻辑会挑 OMaths 最多的文档并激活它，导致操作总是落在第一个文档。
  var d = null;
  try { d = Application.ActiveWindow.Document; } catch (e0) {}
  if (!d) {
    try { d = Application.ActiveDocument; } catch (e1) {}
  }
  if (!d) {
    try { if (Number(Application.Documents.Count) > 0) d = Application.Documents.Item(1); } catch (e2) {}
  }
  if (!d) {
    alert("没有打开的文档");
    return null;
  }
  state.doc = d;
  return d;
}

// 多窗口时 Selection 也要跟随活动窗口
function activeSelection() {
  var s = null;
  try { s = Application.ActiveWindow.Selection; } catch (e0) {}
  if (!s) {
    try { s = Application.Selection; } catch (e1) {}
  }
  return s;
}

function showSummary(title) {
  status("");
  var text = title + "\r\r" + "INFO=" + state.info + "，WARN=" + state.warn + "，FAIL=" + state.fail;
  if (state.fail > 0) {
    text += "\r\r失败信息：\r";
    for (var i = 0; i < state.messages.length; i++) {
      if (state.messages[i].indexOf("[FAIL]") === 0) text += state.messages[i] + "\r";
    }
  }
  try { alert(text); } catch (e) {
    consoleLog(text);
  }
}

function settingsSummary() {
  var modeText = (CFG.mode === "chapter")
    ? "按章（标题 " + CFG.level + "）"
    : "连续";

  return "编号模式：" + modeText +
    "\r起始值：" + CFG.start + (CFG.mode === "chapter" ? "（按章模式忽略）" : "") +
    "\r引用前缀：" + (CFG.refPrefix ? CFG.refPrefix : "（无）") +
    "\r刷新引用：" + (CFG.refreshRefs === "all" ? "全部" : (CFG.refreshRefs === "none" ? "不刷新" : "仅本工具")) +
    "\r子公式编号：" + (CFG.sub ? "开启（预留）" : "关闭");
}

function parseSettingsLine(line) {
  var text = String(line).replace(/；/g, ";");
  var parts = text.split(";");
  var values = {};
  var errors = [];

  for (var i = 0; i < parts.length; i++) {
    var part = String(parts[i]).replace(/^\s+|\s+$/g, "");
    if (!part) continue;

    var eq = part.indexOf("=");
    if (eq < 0) eq = part.indexOf(":");
    if (eq < 0) eq = part.indexOf("：");
    if (eq < 0) {
      errors.push("缺少等号：" + part);
      continue;
    }

    var key = part.substring(0, eq).replace(/^\s+|\s+$/g, "");
    var val = part.substring(eq + 1).replace(/^\s+|\s+$/g, "");
    var k = key.toLowerCase();

    if (key === "编号模式" || k === "mode") {
      if (val === "按章" || /chapter/i.test(val)) values.mode = "chapter";
      else if (val === "连续" || /continuous/i.test(val)) values.mode = "continuous";
      else errors.push("编号模式只能是“按章”或“连续”");
    } else if (key === "章层级" || k === "level") {
      if (/^(1|一级|标题1|h1)$/i.test(val)) values.level = 1;
      else if (/^(2|二级|标题2|h2)$/i.test(val)) values.level = 2;
      else errors.push("章层级只能是 1 或 2");
    } else if (key === "起始值" || k === "start") {
      if (/^\d+$/.test(val)) {
        var n = parseInt(val, 10);
        if (n >= 1 && n <= 999) values.start = n;
        else errors.push("起始值需在 1-999 之间");
      } else {
        errors.push("起始值必须是整数");
      }
    } else if (key === "引用前缀" || k === "prefix") {
      values.refPrefix = val;
    } else if (key === "刷新引用" || k === "refs") {
      if (/^(全部|all)$/i.test(val)) values.refreshRefs = "all";
      else if (/^(仅本工具|本工具|ours)$/i.test(val)) values.refreshRefs = "ours";
      else if (/^(不刷新|无|none|off)$/i.test(val)) values.refreshRefs = "none";
      else errors.push("刷新引用只能是“全部/仅本工具/不刷新”");
    } else if (key === "子公式" || k === "sub") {
      if (/^(开|开启|是|on|true|1)$/i.test(val)) values.sub = 1;
      else if (/^(关|关闭|否|off|false|0)$/i.test(val)) values.sub = 0;
      else errors.push("子公式只能是“开”或“关”");
    } else {
      errors.push("未知设置项：" + key);
    }
  }

  if (errors.length > 0) return { ok: false, error: errors.join("\r") };
  return { ok: true, values: values };
}

function runSettings(doc) {
  loadConfig();

  var current =
    "编号模式=" + (CFG.mode === "chapter" ? "按章" : "连续") +
    "; 章层级=" + CFG.level +
    "; 起始值=" + CFG.start +
    "; 引用前缀=" + CFG.refPrefix +
    "; 刷新引用=" + (CFG.refreshRefs === "all" ? "全部" : (CFG.refreshRefs === "none" ? "不刷新" : "仅本工具")) +
    "; 子公式=" + (CFG.sub ? "开" : "关");

  if (typeof InputBox !== "function") {
    alert("当前宏环境不支持 InputBox。\r\r当前设置：\r" + settingsSummary());
    return;
  }

  var help =
    "一次编辑全部设置，各项用分号分隔，键和值用等号连接。\r" +
    "可只保留需要修改的项，未出现的项保持原值。\r\r" +
    "可用键：\r" +
    "  编号模式 = 按章 / 连续\r" +
    "  章层级 = 1 / 2\r" +
    "  起始值 = 1-999（仅连续模式）\r" +
    "  引用前缀 = 任意文本，可留空\r" +
    "  刷新引用 = 全部 / 仅本工具 / 不刷新（默认仅本工具，速度最快）\r" +
    "  子公式 = 开 / 关（预留）\r\r" +
    "当前值已填入输入框，改完点确定：";

  var input = InputBox(help, "EQNUM 编号设置", current);
  if (input === null || input === undefined) return;

  var text = String(input).replace(/^\s+|\s+$/g, "");
  if (text === "") return;

  var parsed = parseSettingsLine(text);
  if (!parsed.ok) {
    alert("设置未保存：\r" + parsed.error + "\r\r请使用“键=值”的格式，各项用分号分隔。");
    return;
  }

  var v = parsed.values;
  if (v.mode !== undefined) CFG.mode = v.mode;
  if (v.level !== undefined) CFG.level = v.level;
  if (v.start !== undefined) CFG.start = v.start;
  if (v.refPrefix !== undefined) CFG.refPrefix = v.refPrefix;
  if (v.sub !== undefined) CFG.sub = v.sub;

  saveConfig();
  alert("设置已保存：\r" + settingsSummary());
}

/* ============================================================
 * 扫描与识别
 * ============================================================ */
function chapterValue(h1, h2) {
  var c = (CFG.level === 2 && h2) ? h2 : h1;
  return c || "0";
}

function chapterFor(h1, h2) {
  if (CFG.mode === "continuous") return "";
  return chapterValue(h1, h2);
}

function cellBookmarkName(cell) {
  try {
    var bms = cell.Range.Bookmarks;
    for (var i = 1; i <= bms.Count; i++) {
      var n = String(bms.Item(i).Name);
      if (n.indexOf(BM_PREFIX) === 0) return n;
    }
  } catch (e) {}
  return "";
}

// 判断段落是否属于本工具生成的两栏编号表
function getOurTableInfo(p, doc) {
  var t = null;
  try {
    if (!rangeInTable(p.Range)) return null;
    t = p.Range.Tables.Item(1);
  } catch (e1) { return null; }

  var rows = -1;
  var cols = -1;
  try { rows = Number(t.Rows.Count); cols = Number(t.Columns.Count); } catch (e2) {}
  if (rows !== 1 || cols !== 2) return null;

  var cell2 = null;
  try { cell2 = t.Cell(1, 2); } catch (e3) { return null; }

  var bm = cellBookmarkName(cell2);
  if (!bm) return null;

  var om = null;
  try {
    if (Number(t.Cell(1, 1).Range.OMaths.Count) < 1) return null;
    om = t.Cell(1, 1).Range.OMaths.Item(1);
  } catch (e4) { return null; }

  return { table: t, bookmarkName: bm, om: om };
}

function standaloneInfo(doc, p, om) {
  var pStart = -1;
  var pEnd = -1;
  var omStart = -1;
  var omEnd = -1;

  try { pStart = Number(p.Range.Start); pEnd = Number(p.Range.End); } catch (e1) { return { standalone: false }; }
  try { omStart = Number(om.Range.Start); omEnd = Number(om.Range.End); } catch (e2) { return { standalone: false }; }

  var before = "";
  var after = "";
  try { before = String(doc.Range(Math.max(0, pStart), omStart).Text); } catch (e3) {}
  try { after = String(doc.Range(omEnd, Math.max(omEnd, pEnd)).Text); } catch (e4) {}

  // 以文本里实际存在的段落标记切出公式所在“行”：
  // WPS 插入分段后，段落对象有时仍指向旧段落，但文本中的 \r 已经生效。
  var bi = before.lastIndexOf("\r");
  if (bi >= 0) before = before.substring(bi + 1);
  var ai = after.indexOf("\r");
  if (ai >= 0) after = after.substring(0, ai);

  // 公式位置不在段落范围内，说明对象与实际段落已脱节
  if (omStart < pStart || omEnd > pEnd) {
    return { standalone: false, before: before, after: after, trailing: trailingNumber(after) };
  }

  var cleanB = cleanAllowed(before);
  var cleanA = cleanAllowed(after);

  return {
    standalone: (cleanB.length === 0 && cleanA.length === 0),
    before: before,
    after: after,
    trailing: trailingNumber(after)
  };
}

// 以文本里的段落标记为界，重新计算公式所在“行”的边界。
// 用于 WPS 插段后段落对象未及时刷新的情况。
function resolvePlainPara(doc, p, om) {
  var pS = -1, pE = -1, oS = -1, oE = -1;
  try {
    pS = Number(p.Range.Start);
    pE = Number(p.Range.End);
    oS = Number(om.Range.Start);
    oE = Number(om.Range.End);
  } catch (e0) { return null; }

  var startB = pS;
  try {
    var bt = String(doc.Range(pS, oS).Text);
    var bi = bt.lastIndexOf("\r");
    if (bi >= 0) startB = pS + bi + 1;
  } catch (e1) {}

  var endA = pE - 1;
  try {
    var at = String(doc.Range(oE, Math.max(oE, pE)).Text);
    var ai = at.indexOf("\r");
    if (ai >= 0) endA = oE + ai;
  } catch (e2) {}

  if (startB > oS) startB = oS;
  if (endA < oE) endA = oE;

  return { pStart: startB, pEnd: endA, omStart: oS, omEnd: oE };
}

function headingLevelOf(sn) {
  if (isHeadingLevel(sn, 1)) return 1;
  if (isHeadingLevel(sn, 2)) return 2;
  return 0;
}

function chapterBounds(doc, curPara) {
  var total = 1;
  var tr = run(function () { return doc.Paragraphs.Count; });
  if (tr.ok) total = Number(tr.value);
  if (!(curPara >= 1) || curPara > total) curPara = 1;

  var start = 1;
  for (var i = curPara; i >= 1; i--) {
    var p = null;
    try { p = doc.Paragraphs.Item(i); } catch (e1) { continue; }
    var lv = headingLevelOf(styleName(p));
    if (lv > 0 && lv <= CFG.level) { start = i; break; }
  }

  var end = total;
  for (var j = start + 1; j <= total; j++) {
    var p2 = null;
    try { p2 = doc.Paragraphs.Item(j); } catch (e2) { continue; }
    var lv2 = headingLevelOf(styleName(p2));
    if (lv2 > 0 && lv2 <= CFG.level) { end = j - 1; break; }
  }

  var h1 = "";
  var h2 = "";
  for (var k = start; k >= 1; k--) {
    var pk = null;
    try { pk = doc.Paragraphs.Item(k); } catch (e3) { continue; }
    var lvk = headingLevelOf(styleName(pk));
    if (lvk === 1) {
      h1 = headingNumber(pk);
      break;
    }
    if (lvk === 2 && CFG.level === 2 && !h2) h2 = headingNumber(pk);
  }
  if (CFG.level === 1) h2 = "";

  return { start: start, end: end, h1: h1, h2: h2 };
}

function collectFormulas(doc, options) {
  options = options || {};
  section("扫描公式");
  bmTextCache = {};

  var total = 0;
  var tr = run(function () { return doc.Paragraphs.Count; });
  if (!tr.ok) {
    log("FAIL", "无法读取段落总数：" + tr.error);
    return null;
  }
  total = Number(tr.value);

  var startPara = Number(options.startPara);
  if (!(startPara >= 1)) startPara = 1;
  var endPara = Number(options.endPara);
  if (!(endPara >= startPara) || endPara > total) endPara = total;
  if (startPara > 1 || endPara < total) {
    log("INFO", "扫描范围：段 #" + startPara + " – #" + endPara);
  }

  var out = {
    formulas: [],
    skipNoNumber: 0,
    skipBreak: 0,
    skipMulti: 0,
    skipTable: 0,
    mixedCount: 0,
    inlineCount: 0,
    crossParaCount: 0,
    existingTables: 0,
    h1: 0,
    h2: 0
  };

  var h1 = options.initH1 || "";
  var h2 = options.initH2 || "";

  var span = endPara - startPara + 1;
  for (var i = startPara; i <= endPara; i++) {
    var scanned = i - startPara + 1;
    if (scanned % PROGRESS_STEP === 0) {
      status("EQNUM 扫描中：" + scanned + " / " + span);
      log("INFO", "已扫描段落 " + i + " / " + endPara);
    }

    var p = null;
    try { p = doc.Paragraphs.Item(i); } catch (e1) { continue; }

    var sn = styleName(p);
    if (isHeadingLevel(sn, 1)) {
      out.h1++;
      var n1 = headingNumber(p);
      if (n1) { h1 = n1; h2 = ""; }
    } else if (isHeadingLevel(sn, 2)) {
      out.h2++;
      var n2 = headingNumber(p);
      if (n2) h2 = n2;
    }

    var omCount = -1;
    var cr = run(function () { return p.Range.OMaths.Count; });
    if (cr.ok) omCount = Number(cr.value);
    if (omCount <= 0) continue;

    var allOms = [];
    for (var j = 1; j <= omCount; j++) {
      var omItem = null;
      try { omItem = p.Range.OMaths.Item(j); } catch (e2) { continue; }
      allOms.push(omItem);
    }
    if (allOms.length === 0) continue;

    var inTable = false;
    var tcr = run(function () { return rangeInTable(p.Range); });
    if (tcr.ok) inTable = !!tcr.value;

    if (inTable) {
      var ours = getOurTableInfo(p, doc);
      if (ours) {
        out.formulas.push({
          kind: "table",
          para: i,
          p: p,
          table: ours.table,
          bookmarkName: ours.bookmarkName,
          om: ours.om,
          h1: h1,
          h2: h2,
          trailing: "",
          trailingRange: null,
          trailingSame: true,
          trailingPara: i,
          mixed: false,
          inline: false
        });
        out.existingTables++;
      } else {
        out.skipTable += allOms.length;
      }
      continue;
    }

    if (allOms.length > 1) {
      out.skipMulti += allOms.length;
      continue;
    }

    var om = allOms[0];
    var ty = 0;
    try { ty = Number(om.Type); } catch (e3) {}

    var trail = findTrailingNumber(doc, p, om, i);
    if (!trail.found) {
      if (trail.blocked) out.skipBreak++;
      else out.skipNoNumber++;
      continue;
    }

    var mixed = formulaMixed(doc, p, om, trail);

    // 删号前先记下旧编号上的原生书签（通常是 _RefXXXX），
    // 删掉编号后这些书签会消失，正文里的 REF 域需要改指到新书签。
    // 注意：WPS 的书签集合可能把整章/整段的隐藏书签都算进来，
    // 必须按“书签文本 == 旧编号文本”过滤，否则会抢走别的公式的引用。
    var oldRefBms = [];
    try {
      var trs = Number(trail.range.Start);
      var tre = Number(trail.range.End);
      var npForBm = trail.sameParagraph
        ? doc.Range(trs, trs).Paragraphs.Item(1)
        : trail.range.Paragraphs.Item(1);
      oldRefBms = captureOldRefBookmarks(doc, trs, tre, trail.text, npForBm);
      if (oldRefBms.length > 0) {
        log("INFO", "段 #" + i + " 旧编号 " + trail.text + " 上有原生书签：" + oldRefBms.join(", "));
      }
    } catch (eBm) {}

    out.formulas.push({
      kind: "plain",
      para: i,
      p: p,
      table: null,
      bookmarkName: "",
      om: om,
      h1: h1,
      h2: h2,
      trailing: trail.text,
      trailingRange: trail.range,
      trailingSame: trail.sameParagraph,
      trailingPara: trail.paraIndex,
      oldRefBms: oldRefBms,
      mixed: mixed,
      inline: (ty !== 0)
    });
    if (mixed) out.mixedCount++;
    if (ty !== 0) out.inlineCount++;
    if (!trail.sameParagraph) out.crossParaCount++;
  }

  status("");
  log("INFO", "带编号候选 " + out.formulas.length +
    "（已有编号表 " + out.existingTables +
    "，跨段旧号 " + out.crossParaCount +
    "；混排 " + out.mixedCount +
    "，行内 " + out.inlineCount + "）");
  log("INFO", "无编号跳过 " + out.skipNoNumber +
    "，分页/分节阻断 " + out.skipBreak +
    "，同段多公式跳过 " + out.skipMulti +
    "，表格内跳过 " + out.skipTable);
  log("INFO", "标题 1=" + out.h1 + "，标题 2=" + out.h2);
  log("INFO", "扫描完成");

  return out;
}

/* ============================================================
 * 表格排版与编号写入
 * ============================================================ */
function maxBookmarkId(doc) {
  var max = 0;
  try {
    var bms = doc.Bookmarks;
    for (var i = 1; i <= bms.Count; i++) {
      var n = String(bms.Item(i).Name);
      if (n.indexOf(BM_PREFIX) === 0) {
        var num = Number(n.substring(BM_PREFIX.length));
        if (num > max) max = num;
      }
    }
  } catch (e) {}
  return max;
}

function makeBookmarkName(id) {
  var s = String(id);
  while (s.length < 4) s = "0" + s;
  return BM_PREFIX + s;
}

function clearCell(cell) {
  var r = run(function () {
    cell.Range.Text = "";
    return String(cell.Range.Text);
  });

  var mathCount = -1;
  try { mathCount = Number(cell.Range.OMaths.Count); } catch (eM) {}

  // 文本为空不代表清干净：数学区（公式对象）没有文本，必须单独判断
  if (r.ok && String(r.value).replace(/[\s\u0007]/g, "") === "" && !(mathCount > 0)) return true;

  var r2 = run(function () {
    var rr = cell.Range;
    rr.MoveEnd(1, -1); // 1 = wdCharacter，排除单元格标记
    rr.Delete();
    return true;
  });
  if (!r2.ok) return false;

  var left = -1;
  try { left = Number(cell.Range.OMaths.Count); } catch (eM2) {}
  return !(left > 0);
}

function applyTableLayout(doc, table, layout) {
  var textWidth = (layout && layout.textWidth > 0) ? layout.textWidth : getTextWidth(doc, table.Range);
  // 编号列固定占栏宽的 1/8，左栏占其余部分
  var numWidth = Math.round(textWidth / 8 * 100) / 100;
  var leftWidth = Math.round((textWidth - numWidth) * 100) / 100;

  run(function () { table.TopPadding = 0; table.BottomPadding = 0; return true; });

  // 表级宽度、左右内边距、AllowAutoFit 都会触发大文档整篇重排；
  // 两栏列宽之和已等于版心宽度，因此只设置单元格列宽。
  run(function () { table.Borders.Enable = 0; return true; });

  // 表级段落格式，替代左右单元格各设一遍
  run(function () {
    var pf = table.Range.ParagraphFormat;
    pf.LeftIndent = 0;
    pf.RightIndent = 0;
    pf.FirstLineIndent = 0;
    pf.SpaceBefore = 0;
    pf.SpaceAfter = 0;
    return true;
  });

  run(function () { table.Cell(1, 1).Range.ParagraphFormat.Alignment = 1; return true; });
  run(function () { table.Cell(1, 2).Range.ParagraphFormat.Alignment = 2; return true; });

  // 批量垂直居中，失败再逐单元格回退
  var va = run(function () { table.Range.Cells.VerticalAlignment = 1; return true; });
  if (!va.ok) {
    run(function () { table.Cell(1, 1).VerticalAlignment = 1; return true; });
    run(function () { table.Cell(1, 2).VerticalAlignment = 1; return true; });
  }

  run(function () { table.Cell(1, 2).Width = numWidth; return true; });
  run(function () { table.Cell(1, 1).Width = leftWidth; return true; });

  return { numWidth: numWidth, leftWidth: leftWidth, textWidth: textWidth };
}

// 原位建表会在表格后留下原公式段落的空段落标记；写完编号后删除它，
  // 避免两张相邻表格之间多出空行（删除后 WPS 会把相邻表格合并）。
// 只删“紧跟表格、不在任何表格内、文本仅为一个段落标记”的段落，其余情况保留。
function removeLeftoverParagraph(doc, table) {
  var end = -1;
  try { end = Number(table.Range.End); } catch (e0) { return false; }

  var inTbl = false;
  try { inTbl = rangeInTable(doc.Range(end, end)); } catch (e1) {}
  if (inTbl) return false;

  var par = null;
  try { par = doc.Range(end, end).Paragraphs.Item(1); } catch (e2) {}
  if (!par) return false;

  var txt = "";
  try { txt = String(par.Range.Text); } catch (e3) { return false; }
  if (txt !== "\r") return false;

  var r = run(function () { par.Range.Delete(); return true; });
  if (!r.ok) log("WARN", "删除表格后的遗留空段落失败：" + r.error);
  return r.ok;
}

function deleteBookmarkIfExists(doc, name) {
  run(function () {
    var b = findBookmark(doc, name);
    if (b) b.Delete();
    return true;
  });
}

// 在右单元格写入题注字段 "( STYLEREF . SEQ 公式 )"
function cellParaEnd(cell) {
  try {
    var ps = cell.Range.Paragraphs;
    var p = ps.Item(ps.Count);
    return Number(p.Range.End) - 1;
  } catch (e) { return -1; }
}

function addFieldInCellAtEnd(doc, cell, code, doUpdate) {
  var end = cellParaEnd(cell);
  if (end < 0) return null;

  var fr = run(function () {
    return doc.Fields.Add(doc.Range(end, end), -1, code, false);
  });
  if (!fr.ok || !fr.value) return null;

  var f = fr.value;
  if (doUpdate !== false) {
    var up = run(function () { f.Update(); return true; });
    if (!up.ok) log("WARN", "域更新失败：" + up.error);
  }
  return f;
}

function removeOldNumber(doc, trail, label) {
  if (!trail || !trail.range) return false;

  var removedWhole = false;
  var tag = label ? "（" + label + "）" : "";

  // 旧编号所在段落：优先按编号范围实时定位，避免编辑后段落对象失效
  function numberParagraph() {
    var rs = -1;
    try { rs = Number(trail.range.Start); } catch (eR0) {}
    if (rs >= 0) {
      try {
        var byPos = doc.Range(rs, rs).Paragraphs.Item(1);
        if (byPos) return byPos;
      } catch (eR1) {}
    }
    if (trail.nextPara) return trail.nextPara;
    if (trail.paraIndex > 0) {
      try { return doc.Paragraphs.Item(trail.paraIndex); } catch (eNP0) {}
    }
    return null;
  }

  // 旧编号单独成段：直接删整段，避免域/书签导致只删掉一部分
  if (!trail.sameParagraph) {
    var np0 = numberParagraph();
    var npRaw = "";
    try { if (np0) npRaw = String(np0.Range.Text); } catch (eNP1) {}

    if (np0 && npRaw.indexOf("\f") >= 0) {
      // 编号段落末尾带分页/分节符：删掉编号一侧的全部内容，保留分页/分节符
      removedWhole = deleteNumberSideKeepBreak(doc, np0, tag);
    } else if (np0 && (paragraphHoldsOnlyNumber(np0, trail) || paragraphOnlyNumber(np0, trail.text))) {
      var wp = run(function () { np0.Range.Delete(); return true; });
      if (wp.ok) {
        removedWhole = true;
        log("INFO", "已删除旧编号所在段落：" + trail.text + tag);
      } else {
        log("WARN", "删除旧编号段落失败：" + wp.error);
      }
    }
  }

  if (!removedWhole) {
    var del = run(function () { trail.range.Delete(); return true; });
    if (del.ok) log("INFO", "已删除旧编号：" + trail.text + tag);
    else log("WARN", "删除旧编号失败：" + del.error);

    if (del.ok && !trail.sameParagraph) {
      var np = numberParagraph();

      if (np && (paragraphIsEmpty(np) || paragraphHasNumberRemnant(np, trail.text))) {
        // 用“最后一注”的实际段尾判断，避免删掉文档最后的段落标记
        var isLast = false;
        try {
          var npc = Number(doc.Paragraphs.Count);
          var lastP = doc.Paragraphs.Item(npc);
          isLast = (Number(np.Range.End) >= Number(lastP.Range.End));
        } catch (eLast) {}

        if (!isLast) {
          var dp = run(function () { np.Range.Delete(); return true; });
          if (dp.ok) log("INFO", "已删除旧编号所在的空段落" + tag);
          else log("WARN", "删除空段落失败：" + dp.error);
        } else {
          log("INFO", "旧编号段落是文档最后一段，保留段落标记");
        }
      }
    }
  }

  return removedWhole;
}

function writeNumberCell(doc, table, name, level, startValue, deferUpdate) {
  var cell = null;
  try { cell = table.Cell(1, 2); } catch (e0) { return null; }

  var oldSize = 0;
  try { oldSize = Number(cell.Range.Font.Size); } catch (eSize) {}
  if (!(oldSize > 0)) {
    try { oldSize = getBodyFontSize(doc); } catch (eSize2) {}
  }
  if (!(oldSize > 0)) oldSize = 10.5;

  deleteBookmarkIfExists(doc, name);
  if (!clearCell(cell)) {
    // 只告警不中断：确保用户仍能完成编号，事后可重排修正
    log("WARN", "编号单元格未完全清空（可能残留数学区），继续写入：" + name);
  }

  // 拆分/转表后单元格里可能残留数学区（空公式容器）。若不先删掉，
  // 随后插入的 "(" 、"." 会被 WPS 吸进公式区，编号变成 m:r 数学文本，
  // 结果就是：引用更新正常，但光标停在编号上会打开公式编辑器。
  var mathRemoved = 0;
  for (var mi = 0; mi < 6; mi++) {
    var mc = 0;
    try { mc = Number(cell.Range.OMaths.Count); } catch (eMath0) { break; }
    if (!(mc > 0)) break;

    // WPS 的 OMath 没有 Delete()，用它的 Range 删除；
    // 再退一步用 Text 清空，两种都试
    var md = run(function () {
      var om = cell.Range.OMaths.Item(1);
      om.Range.Delete();
      return true;
    });
    if (!md.ok) {
      md = run(function () {
        cell.Range.OMaths.Item(1).Range.Text = "";
        return true;
      });
    }
    if (!md.ok) {
      log("WARN", "删除编号单元格内残留公式失败：" + md.error);
      break;
    }
    mathRemoved++;
  }
  if (mathRemoved > 0) log("INFO", "已清除编号单元格内残留公式 " + mathRemoved + " 个");

  var start = -1;
  try { start = Number(cell.Range.Start); } catch (e1) { return null; }

  run(function () { doc.Range(start, start).InsertAfter("("); return true; });

  if (CFG.mode === "chapter") {
    var f1 = addFieldInCellAtEnd(doc, cell, " STYLEREF " + level + " \\n ", !deferUpdate);
    if (!f1) {
      log("FAIL", "插入 STYLEREF 域失败：" + name);
      return null;
    }

    var end1 = cellParaEnd(cell);
    run(function () { if (end1 >= 0) doc.Range(end1, end1).InsertAfter("."); return true; });
  }

  var seqCode = " SEQ 公式 " +
    (startValue > 0 ? "\\r " + startValue + " " : "") +
    "\\* ARABIC " +
    (CFG.mode === "chapter" ? "\\s " + level + " " : "");
  var seq = addFieldInCellAtEnd(doc, cell, seqCode, !deferUpdate);
  if (!seq) {
    log("FAIL", "插入 SEQ 公式 域失败：" + name);
    return null;
  }

  var end2 = cellParaEnd(cell);
  run(function () { if (end2 >= 0) doc.Range(end2, end2).InsertAfter(")"); return true; });

  run(function () {
    var p = null;
    try { p = cell.Range.Paragraphs.Item(1); } catch (e4) { return false; }

    var sn = styleName(p);
    if (sn !== "题注" && sn !== "Caption") {
      try { p.Style = "题注"; } catch (e5) {
        try { p.Style = "Caption"; } catch (e6) {}
      }
    }

    var curSize = 0;
    try { curSize = Number(cell.Range.Font.Size); } catch (e8) {}
    if (!(curSize > 0) || Math.abs(curSize - oldSize) > 0.01) {
      try { cell.Range.Font.Size = oldSize; } catch (e7) {}
    }
    return true;
  });

  // 写完后复核：编号不应落在数学区里
  try {
    var postMath = Number(cell.Range.OMaths.Count);
    if (postMath > 0) {
      log("FAIL", "编号仍落在公式区内（残留公式 " + postMath + " 个）：" + name +
        "，引用会显示为对象");
    }
  } catch (ePM) {}

  var bStart = start;
  var bEnd = (end2 >= 0) ? (end2 + 1) : -1;
  if (bEnd < 0) {
    try { bEnd = Number(cell.Range.End) - 2; } catch (e8) {}
  }

  if (bStart >= 0 && bEnd > bStart) {
    var br = run(function () {
      doc.Bookmarks.Add(name, doc.Range(bStart, bEnd));
      return true;
    });
    if (!br.ok) {
      log("WARN", "书签创建失败 " + name + "：" + br.error);
    } else {
      var bmOk = false;
      try { bmOk = !!doc.Bookmarks.Exists(name); } catch (eBmOk) {}
      if (!bmOk) {
        log("FAIL", "书签创建后不存在 " + name + "，编号引用将无法建立");
      }
      // 诊断：确认书签只包住编号文字，不包含公式对象
      try {
        var bmObj = doc.Bookmarks.Item(name);
        var bmText = String(bmObj.Range.Text).replace(/[\r\n]/g, "\\n");
        var bmMath = -1, bmParas = -1;
        try { bmMath = Number(bmObj.Range.OMaths.Count); } catch (eBm1) {}
        try { bmParas = Number(bmObj.Range.Paragraphs.Count); } catch (eBm2) {}
        log("INFO", "书签 " + name + " 范围 " + bStart + ".." + bEnd +
          " 文本=" + clip(bmText, 40) + " 公式数=" + bmMath + " 段落数=" + bmParas);
        if (bmMath > 0 || bmParas > 1) {
          log("WARN", "书签 " + name + " 范围异常（含公式或多段），引用可能显示为对象");
        }
      } catch (eBm3) {}
    }
  } else {
    log("WARN", "编号书签范围无效（" + bStart + ".." + bEnd + "），未创建 " + name);
  }

  run(function () { cell.Range.ParagraphFormat.Alignment = 2; return true; });
  return seq;
}

// 把独立段落整理成“公式 + 制表符”，再转两栏表格
function preparePlainFormula(doc, f) {
  var p = f.p;
  var om = f.om;

  var rawText = "";
  try { rawText = String(p.Range.Text); } catch (eRaw) {}
  if (hasPageBreakText(rawText)) {
    log("FAIL", "段 #" + f.para + " 含分页/分节符，跳过");
    return null;
  }

  // 拆分后传进来的公式对象可能还指向旧位置，先确认它在段落范围内，否则重取
  try {
    var ps0 = Number(p.Range.Start);
    var pe0 = Number(p.Range.End);
    var os0 = Number(om.Range.Start);
    var oe0 = Number(om.Range.End);
    if (!(os0 >= ps0 && oe0 <= pe0)) om = p.Range.OMaths.Item(1);
  } catch (eOmFix) {
    try { om = p.Range.OMaths.Item(1); } catch (eOmFix2) { om = null; }
  }
  if (!om) {
    log("FAIL", "段 #" + f.para + " 找不到公式对象，跳过");
    return null;
  }
  f.om = om;

  var preInfo = standaloneInfo(doc, p, om);
  if (!preInfo.standalone) {
    log("FAIL", "段 #" + f.para + " 公式未与正文隔离，跳过");
    return null;
  }

  // 按文本里的段落标记重新确定边界：WPS 插段后段落对象可能仍是旧的
  var bd = resolvePlainPara(doc, p, om);
  if (!bd) return null;

  var pStart = bd.pStart;
  var pEnd = bd.pEnd;
  var omStart = bd.omStart;
  var omEnd = bd.omEnd;

  // 清掉公式前后可能残留的空白/旧编号，只留公式本身
  var shift = 0;
  if (omStart > pStart) {
    run(function () { doc.Range(pStart, omStart).Delete(); return true; });
    shift = omStart - pStart;
  }

  var p2End = pEnd - shift;
  var om2End = omEnd - shift;
  if (p2End > om2End) {
    run(function () { doc.Range(om2End, p2End).Delete(); return true; });
  }

  var p2 = f.p;
  if (!p2) return null;

  // 表格建在“下一段开头”，单元格会继承下一段的段落样式；若下一段恰好是标题或
  // “编号”这类带列表编号的样式，公式就会被染成同样的样式。先记下公式原段落的样式。
  var srcStyle = styleName(p2);

  // 把单元格里的段落统一改成目标样式，并移除继承来的列表编号；
  // 目标样式不可用时依次回退「正文」→「Normal」。
  function resetCellParagraphs(t, col, style) {
    var r = run(function () {
      var cr = t.Cell(1, col).Range;
      try { cr.ListFormat.RemoveNumbers(); } catch (eLN) {}
      var ps = cr.Paragraphs;
      var n = Number(ps.Count);
      for (var i = 1; i <= n; i++) {
        var cp = ps.Item(i);
        var applied = false;
        if (style && style !== "读取失败") {
          try { cp.Style = style; applied = true; } catch (eS0) {}
        }
        if (!applied) {
          try { cp.Style = "正文"; applied = true; } catch (eS1) {}
        }
        if (!applied) {
          try { cp.Style = "Normal"; } catch (eS2) {}
        }
      }
      return true;
    });
    if (!r.ok) log("WARN", "第 " + col + " 栏单元格样式清理失败：" + r.error);
    return r.ok;
  }

  // 两栏统一使用公式原段落的行距，避免表格行高与其它已编号表格不一致。
  // 段前段后与缩进由 applyTableLayout 统一清零，这里只负责行距。
  function applyCellLineSpacing(t, pf) {
    if (!pf || !(pf.rule >= 0)) return;
    run(function () {
      for (var c = 1; c <= 2; c++) {
        var cp = t.Cell(1, c).Range.ParagraphFormat;
        try { cp.LineSpacingRule = pf.rule; } catch (e0) {}
        if ((pf.rule === 3 || pf.rule === 4 || pf.rule === 5) && pf.spacing > 0) {
          try { cp.LineSpacing = pf.spacing; } catch (e1) {}
        }
      }
      return true;
    });
  }

  // 建表方案的取舍（均经实测）：
  // 1) ConvertToTable("\t")：制表符被 WPS 吸进数学模型，右栏残留裸 m:r，
  //    编号变成数学文字，引用显示为对象，保存后数学区还会吞掉后续正文。
  // 2) 建空表 + FormattedText 赋值：加载项环境下写入必卡死（跨进程死锁）。
  // 3) 建空表 + 剪贴板：可用，但每处理一个公式就覆盖一次用户剪贴板。
  // 4) ConvertToTable(0) + Cell.Split：可用，但右栏从数学段落克隆了 m:rPr，
  //    编号仍被当成数学区，引用照样显示为对象。
  // 现方案：建 1×2 空表（两栏都是普通段落）+ 把公式的 WordOpenXML 片段插入左栏。
  // 左栏拿到公式，右栏始终是普通段落，既不碰剪贴板也不经过 FormattedText 赋值。

  // 删旧编号、裁剪空白后扫描阶段捕获的 OMath 可能已失效，重新取一次
  var freshOm = null;
  try { freshOm = p2.Range.OMaths.Item(1); } catch (eFO) {}

  // 拆段时已记录原公式 XML：直接用它搬运，避免拆分把公式切碎后只搬到碎片
  var wxml = null;
  if (f.wxml && String(f.wxml).length >= 50) {
    wxml = String(f.wxml);
    log("INFO", "段 #" + f.para + "：使用拆分前记录的公式 XML（" + wxml.length + " 字符）");
  }

  if (!wxml) {
    if (!freshOm) {
      log("FAIL", "段 #" + f.para + " 找不到可搬运的公式对象");
      return null;
    }

    var wr = run(function () {
      var w = freshOm.Range.WordOpenXML;
      wxml = (typeof w === "function") ? String(w.call(freshOm.Range)) : String(w);
      return true;
    });
    if (!wr.ok || !wxml || wxml.length < 50) {
      log("FAIL", "段 #" + f.para + " 读取公式 XML 失败：" + (wr.ok ? "内容为空" : wr.error));
      return null;
    }
  }

  // 统一建表位置：公式所在段落。先记录公式段落的直接格式，再删除公式内容
  // （保留段落标记），在空段落起点的折叠范围建 1×2 表，最后把公式 XML 插回左栏。
  // 这样表格始终建在正文段落上：既不会继承下一段的样式，也不会被嵌进下一张表。
  var bd2 = resolvePlainPara(doc, p2, f.om) || bd;
  if (bd2.pStart < 0) return null;

  var srcPf = null;
  try {
    var pf0 = p2.Range.ParagraphFormat;
    srcPf = { rule: Number(pf0.LineSpacingRule), spacing: Number(pf0.LineSpacing) };
  } catch (ePf) {}

  var delBody = run(function () { doc.Range(bd2.pStart, bd2.pEnd).Delete(); return true; });
  if (!delBody.ok) {
    log("FAIL", "段 #" + f.para + " 删除公式内容失败：" + delBody.error);
    return null;
  }
  var rest = "";
  try { rest = String(doc.Range(bd2.pStart, bd2.pStart + 1).Text); } catch (eRest) {}
  if (rest !== "\r") {
    log("FAIL", "段 #" + f.para + " 删除公式后段落不干净（" + esc(rest) + "），跳过");
    return null;
  }

  // 建表时适应窗口宽度；表级宽度与左右内边距均不再设置（都会触发整篇重排）
  var tbl = null;
  var tr = run(function () { return doc.Tables.Add(doc.Range(bd2.pStart, bd2.pStart), 1, 2, 1, 2); });
  if (!tr.ok || !tr.value) {
    log("FAIL", "段 #" + f.para + " 在公式段落原位建表失败：" + (tr.ok ? "返回空" : tr.error));
    return null;
  }
  tbl = tr.value;

    // 建表瞬间两个单元格已带上下一段的样式与列表编号，先清掉再插入公式
  resetCellParagraphs(tbl, 1, srcStyle);
  resetCellParagraphs(tbl, 2, srcStyle);

  var ins = run(function () { tbl.Cell(1, 1).Range.InsertXML(wxml); return true; });
  if (!ins.ok) {
    log("FAIL", "段 #" + f.para + " 公式插入左栏失败：" + ins.error);
    try { tbl.Delete(); } catch (eDI) {}
    return null;
  }

  var omLeft = -1;
  var omRight = -1;
  try { omLeft = Number(tbl.Cell(1, 1).Range.OMaths.Count); } catch (eML) {}
  try { omRight = Number(tbl.Cell(1, 2).Range.OMaths.Count); } catch (eMR) {}
  log("INFO", "段 #" + f.para + "：公式已插入左栏（左栏公式=" + omLeft + "，右栏公式=" + omRight + "）");

  if (!(omLeft > 0)) {
    log("FAIL", "段 #" + f.para + " 插入后左栏没有公式，放弃");
    try { tbl.Delete(); } catch (eDL) {}
    return null;
  }
  if (omRight > 0) {
    log("WARN", "段 #" + f.para + " 右栏含公式对象，编号可能显示异常");
  }

  // InsertXML 可能把原段落的段落属性一并带进左栏，插入后再清理一次
  resetCellParagraphs(tbl, 1, srcStyle);
  resetCellParagraphs(tbl, 2, srcStyle);
  applyCellLineSpacing(tbl, srcPf);

  // 公式进入左栏后再转为显示公式：此处四周没有正文，不会产生软回车粘连
  var toDisplay = run(function () {
    var lo = tbl.Cell(1, 1).Range.OMaths.Item(1);
    if (Number(lo.Type) !== 0) lo.Type = 0;
    return true;
  });
  if (!toDisplay.ok) {
    log("WARN", "段 #" + f.para + " 左栏公式转显示失败：" + toDisplay.error);
  }

  // 原位建表后公式内容已删、段落标记仍留在表格之后；
  // 空段落由调用方在写完编号后删除（见 removeLeftoverParagraph），
  // 以免合并相邻表格时破坏了后续排版/写号所用的 table 对象。

  // 拆分时如果公式被切成碎片，碎片会留在另一个段落里；只在它已无正文时清理
  if (f.extraP) {
    var canClean = false;
    try {
      canClean = cleanAllowed(String(f.extraP.Range.Text)).length === 0;
    } catch (eEp) {}
    if (canClean) {
      var dx = run(function () { f.extraP.Range.Delete(); return true; });
      if (dx.ok) log("INFO", "段 #" + f.para + "：已清理拆分残留段落");
      else log("WARN", "段 #" + f.para + "：清理残留段落失败 " + dx.error);
    } else {
      log("WARN", "段 #" + f.para + "：拆分残留段落含正文，未自动删除，请人工检查");
    }
  }

  return tbl;
}

function findBookmark(doc, name) {
  try {
    if (doc.Bookmarks.Exists(name)) return doc.Bookmarks.Item(name);
  } catch (e1) {}
  try {
    var bms = doc.Bookmarks;
    for (var i = 1; i <= bms.Count; i++) {
      var b = bms.Item(i);
      if (String(b.Name) === name) return b;
    }
  } catch (e2) {}
  return null;
}

// 更新本工具编号域。afterStart >= 0 时只更新起点在其之后的域：
// SEQ 按文档顺序计数，位于新编号之前的域不会因本次插入而变化。
function updateOurSeqFields(doc, afterStart) {
  var useFilter = (typeof afterStart === "number" && afterStart >= 0);
  var items = [];
  var skipped = 0;
  try {
    var bms = doc.Bookmarks;
    for (var i = 1; i <= bms.Count; i++) {
      var b = bms.Item(i);
      var n = String(b.Name);
      if (n.indexOf(BM_PREFIX) !== 0) continue;
      var st = -1;
      try { st = Number(b.Range.Start); } catch (e1) {}
      if (useFilter && st >= 0 && st <= afterStart) {
        skipped++;
        continue;
      }
      items.push({ name: n, start: st });
    }
  } catch (e2) {}

  items.sort(function (a, b) { return a.start - b.start; });

  log("INFO", "开始更新编号域：共 " + (items.length + skipped) + " 个" +
    (useFilter ? "，本次需更新 " + items.length + " 个，跳过前面的 " + skipped + " 个" : ""));

  var ok = 0;
  var fail = 0;
  for (var k = 0; k < items.length; k++) {
    if (k > 0 && k % 20 === 0) {
      log("INFO", "更新编号域 " + k + " / " + items.length);
    }

    var r = run(function () {
      var b = findBookmark(doc, items[k].name);
      if (!b) throw new Error("书签不存在");
      var fs = b.Range.Fields;
      var fn = Number(fs.Count);
      if (fn < 1) throw new Error("书签内没有域");
      for (var j = 1; j <= fn; j++) fs.Item(j).Update();
      return true;
    });

    if (r.ok) ok++;
    else {
      fail++;
      log("WARN", "更新编号域失败 " + items[k].name + "：" + r.error);
    }
  }

  log("INFO", "编号域更新完成：成功 " + ok + "，失败 " + fail +
    (useFilter ? "，跳过 " + skipped + " 个（位于新编号之前）" : ""));
  return { ok: ok, fail: fail };
}

function updateOurRefBookmarks(doc) {
  var tr = run(function () { return doc.Bookmarks.Count; });
  if (!tr.ok) return 0;

  var count = Number(tr.value);
  var updated = 0;
  log("INFO", "更新本工具引用书签：书签总数 " + count);

  for (var i = 1; i <= count; i++) {
    var b = null;
    try { b = doc.Bookmarks.Item(i); } catch (e1) { continue; }
    var name = "";
    try { name = String(b.Name); } catch (e2) { continue; }
    if (name.indexOf("EQNUM_REF_") !== 0) continue;

    var ur = run(function () { b.Range.Fields.Item(1).Update(); return true; });
    if (ur.ok) updated++;
    else log("WARN", "更新引用书签失败：" + name + "：" + ur.error);
  }

  log("INFO", "引用域更新完成：更新 " + updated + " 个");
  if (updated === 0) {
    log("INFO", "未找到 EQNUM_REF_ 书签；旧引用请用 EQNUM_UPDATE_REFS 或手动 F9");
  }
  return updated;
}

function updateRefFields(doc, mode) {
  mode = mode || CFG.refreshRefs || "ours";
  if (mode === "none") {
    log("INFO", "引用刷新：已设置为不刷新，跳过");
    return 0;
  }

  // 仅本工具：只更新带 EQNUM_REF_ 书签的引用，不扫描全部域
  if (mode === "ours") {
    return updateOurRefBookmarks(doc);
  }

  var wantCaption = true;
  var total = 0;
  var tr = run(function () { return doc.Fields.Count; });
  if (!tr.ok) return 0;
  total = Number(tr.value);

  log("INFO", "开始更新引用域：总域数 " + total +
    "，模式=" + (wantCaption ? "全部" : "仅本工具"));

  var updated = 0;
  for (var i = 1; i <= total; i++) {
    if (i % 2000 === 0) {
      status("刷新引用：" + i + " / " + total);
      log("INFO", "刷新引用 " + i + " / " + total);
    }
    var f = null;
    try { f = doc.Fields.Item(i); } catch (e1) { continue; }
    var code = "";
    try { code = String(f.Code.Text); } catch (e2) { continue; }

    var isOurs = (code.indexOf(BM_PREFIX) >= 0);
    var isCaption = (code.indexOf("_Ref") >= 0);
    if (/^\s*REF\b/i.test(code) && (isOurs || (wantCaption && isCaption))) {
      var r = run(function () { f.Update(); return true; });
      if (r.ok) updated++;
      else log("WARN", "引用域更新失败：" + r.error);
    }
  }

  log("INFO", "引用域更新完成：更新 " + updated + " 个");
  status("");
  return updated;
}

/* ------------------------------------------------------------
 * 旧编号引用修复
 * 用途：全文/本章重编号或单公式编号后，让正文里的原生 REF 域继续有效。
 *       做法是在新编号上重建旧书签，域代码完全不动。
 *       正文中手打的纯文本引用（如 式(1.1)）不替换。
 * ------------------------------------------------------------ */

// 在新编号上重建旧的原生书签（_RefXXXX），让正文 REF 域无需改写即可继续工作。
// 这比改写域代码更贴近原生交叉引用的行为：引用仍是原生的 REF 域。
function readdRefBookmarks(doc, oldNames, newName, oldText) {
  var res = { added: 0, failed: 0, skipped: 0, okNames: {}, skippedNames: {}, range: "" };
  if (!oldNames || oldNames.length === 0) return res;
  if (!newName) { res.failed = oldNames.length; return res; }

  var ns = -1, ne = -1;
  try {
    var bm = doc.Bookmarks.Item(newName);
    ns = Number(bm.Start);
    ne = Number(bm.End);
  } catch (e0) {
    try {
      var bm2 = doc.Bookmarks.Item(newName);
      ns = Number(bm2.Range.Start);
      ne = Number(bm2.Range.End);
    } catch (e1) {
      res.failed = oldNames.length;
      return res;
    }
  }
  if (!(ne > ns)) { res.failed = oldNames.length; return res; }
  res.range = ns + ".." + ne;

  var want = normNumberText(oldText);
  for (var i = 0; i < oldNames.length; i++) {
    var nm = oldNames[i];
    try {
      // 同名书签已存在时先确认归属：文本不是本公式旧编号的，绝不删除重建，
      // 否则会把别的公式/图表的引用书签抢到当前编号上。
      var exists = false;
      try { exists = !!doc.Bookmarks.Exists(nm); } catch (eE) {}
      if (exists) {
        var cur = null;
        try { cur = String(doc.Bookmarks.Item(nm).Range.Text); } catch (eT) {}
        if (cur === null || !numberTextMatches(cur, want)) {
          res.skipped++;
          res.skippedNames[nm] = true;
          log("WARN", "旧书签 " + nm + " 的文本与当前编号不一致，跳过重建（避免引用错位）");
          continue;
        }
        try { doc.Bookmarks.Item(nm).Delete(); } catch (eD) {}
      }
      doc.Bookmarks.Add(nm, doc.Range(ns, ne));
      // Add 在部分 WPS 版本上对下划线开头的隐藏书签不生效，必须复核
      var ok = false;
      try { ok = !!doc.Bookmarks.Exists(nm); } catch (eCk) {}
      if (!ok) {
        try { ok = Number(doc.Bookmarks.Item(nm).Start) >= 0; } catch (eCk2) {}
      }
      if (ok) {
        res.okNames[nm] = true;
        res.added++;
      } else {
        res.failed++;
        log("WARN", "重建原生书签未生效：" + nm);
      }
    } catch (e2) {
      res.failed++;
      log("WARN", "重建原生书签失败：" + nm + "（" + errText(e2) + "）");
    }
  }
  return res;
}

function escapeRegExpStr(s) {
  return String(s).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

// 归一化编号文本：去掉空白、统一全角括号，用于“书签文本是否等于编号”的比对
function normNumberText(s) {
  s = String(s === null || s === undefined ? "" : s);
  s = s.replace(/[\s\u00A0\u3000]/g, "");
  s = s.replace(/（/g, "(").replace(/）/g, ")");
  return s;
}

// 判断书签文本是否指向某个编号：完全一致，或仅多出很短的前缀标签（如“式(3.97)”）。
// 不允许长文本包含编号，避免把整段/整章的书签误判成该编号的引用。
function numberTextMatches(bookmarkText, numberText) {
  var a = normNumberText(bookmarkText);
  var b = normNumberText(numberText);
  if (!a || !b) return false;
  if (a === b) return true;
  if (a.length > b.length && a.length - b.length <= 8 && a.slice(a.length - b.length) === b) return true;
  return false;
}

// 读取书签文本并缓存。隐藏 _Ref 书签在部分 WPS 版本上无法通过 Item 访问，
// 返回 null 时由 XML 兜底填充缓存。
function cachedBookmarkText(doc, nm) {
  if (Object.prototype.hasOwnProperty.call(bmTextCache, nm)) return bmTextCache[nm];
  var t = null;
  try {
    var bm = doc.Bookmarks.Item(nm);
    try { t = String(bm.Range.Text); } catch (e1) {
      try { t = String(bm.Text); } catch (e2) {}
    }
  } catch (e3) {}
  bmTextCache[nm] = t;
  return t;
}

// 只保留文本与旧编号一致的书签；文本不可读时仅接受“唯一候选”，
// 宁可漏掉也不把别的编号/图表引用书签抢过来。
function filterRefBookmarksByText(doc, names, expected) {
  var hit = [];
  var unknown = [];
  var seen = {};
  for (var i = 0; i < names.length; i++) {
    var nm = names[i];
    if (!nm || seen[nm]) continue;
    if (nm.indexOf("EQNUM_") === 0) continue;
    if (nm === "_GoBack" || nm.indexOf("_Toc") === 0) continue;
    seen[nm] = true;
    var t = cachedBookmarkText(doc, nm);
    if (t === null) { unknown.push(nm); continue; }
    if (numberTextMatches(t, expected)) hit.push(nm);
  }
  if (hit.length > 0) return hit;
  if (unknown.length === 1) return unknown;
  return [];
}

// 捕获旧编号上的原生书签：先按范围取候选，再按文本筛选；
// 隐藏书签取不到时用段落 XML 补全文本后重新筛选。
function captureOldRefBookmarks(doc, start, end, oldText, paraForXml) {
  var cand = [];
  try { cand = bookmarksInRange(doc, start, end); } catch (e0) {}
  var hit = filterRefBookmarksByText(doc, cand, oldText);

  if (hit.length === 0) {
    var xmlNames = [];
    try { xmlNames = bookmarkNamesFromParagraphXml(paraForXml); } catch (e1) {}
    if (xmlNames.length > 0) {
      var merged = cand.slice(0);
      for (var k = 0; k < xmlNames.length; k++) {
        if (merged.indexOf(xmlNames[k]) < 0) merged.push(xmlNames[k]);
      }
      cand = merged;
      hit = filterRefBookmarksByText(doc, cand, oldText);
    }
  }

  if (hit.length === 0) {
    if (cand.length > 0) {
      log("WARN", "旧编号 " + oldText + " 有 " + cand.length +
        " 个候选书签，但文本均不匹配，已全部忽略（避免引用错位）");
    }
    return [];
  }
  if (cand.length > hit.length) {
    log("INFO", "旧编号 " + oldText + " 书签候选 " + cand.length +
      " 个，按文本匹配保留 " + hit.length + " 个");
  }
  return hit;
}

// 收集与 [start, end) 重叠的书签，排除本工具自己的 EQNUM_ 书签。
// 原生交叉引用会在被引用的编号上放一个 _RefXXXX 书签，删号时它一起消失，
// 正文里 REF 它就变成无来源引用，必须在删号前记下来。
//
// WPS Linux 上 Bookmarks 集合的行为与 Word 不完全一致，这里按三级策略取：
//   1) Range.Bookmarks（范围级集合，最直接）
//   2) doc.Bookmarks 枚举 + Start/End
//   3) doc.Bookmarks 枚举 + Range.Start/End
//   4) Range.InRange(bm.Range)（拿不到位置时的兜底）
function bookmarksInRange(doc, start, end) {
  var out = [];
  if (!(end > start)) return out;

  function pushName(nm, seen) {
    if (!nm) return seen;
    if (nm.indexOf("EQNUM_") === 0) return seen;
    if (seen[nm]) return seen;
    seen[nm] = true;
    out.push(nm);
    return seen;
  }

  var seen = {};
  var rng = null;
  try { rng = doc.Range(start, end); } catch (e0) { return out; }

  // WPS 默认屏蔽以 "_" 开头的隐藏书签，先尝试打开
  try { doc.Bookmarks.ShowHidden = true; } catch (eSH) {}

  // 1) 范围级书签集合（同时试编号范围与其所在整段，
  //    因为 WPS 可能只返回完全包含在范围内的书签，而 _Ref 常包住整段）
  var probeRanges = [rng];
  try { probeRanges.push(rng.Paragraphs.Item(1).Range); } catch (eP) {}

  for (var pr = 0; pr < probeRanges.length; pr++) {
    try {
      var rbms = probeRanges[pr].Bookmarks;
      var rn = Number(rbms.Count);
      for (var r = 1; r <= rn; r++) {
        try { seen = pushName(String(rbms.Item(r).Name), seen); } catch (e1) {}
      }
    } catch (e2) {}
  }

  if (out.length > 0) return out;

  // 注意：不要为“按名兜底”去遍历 doc.Fields。
  // 大文档有 7000+ 域，WPS 的 Fields.Item(索引) 是线性查找，
  // 循环会退化成 O(n²)，表现为点击按钮后长时间无响应。
  // 书签集合在 ShowHidden=true 后已能正常返回，无需这条路径。

  // 3) 全文档枚举
  var bms = null;
  try { bms = doc.Bookmarks; } catch (e3) {
    log("WARN", "doc.Bookmarks 不可用，无法捕获旧编号书签：" + errText(e3));
    return out;
  }

  var total = -1;
  try { total = Number(bms.Count); } catch (e4) {}

  var limit = (total >= 0) ? total : 500;
  var noPos = 0;
  var itemFail = 0;

  for (var i = 1; i <= limit; i++) {
    var bm = null;
    try { bm = bms.Item(i); } catch (e5) {
      itemFail++;
      if (total < 0) break;      // 无 Count 时逐个试，取到失败即停
      continue;
    }

    var nm = "";
    try { nm = String(bm.Name); } catch (e6) { continue; }
    if (!nm || nm.indexOf("EQNUM_") === 0) continue;

    var bs = -1, be = -1, posOk = false;

    try { bs = Number(bm.Start); be = Number(bm.End); posOk = true; }
    catch (e7) {
      try { bs = Number(bm.Range.Start); be = Number(bm.Range.End); posOk = true; }
      catch (e8) {}
    }

    if (posOk) {
      if (be > start && bs < end) seen = pushName(nm, seen);
      continue;
    }

    // 4) 拿不到位置：用 InRange 判断
    noPos++;
    try {
      if (rng.InRange(bm.Range)) seen = pushName(nm, seen);
    } catch (e9) {}
  }

  // 诊断：一次都不命中且存在定位失败时，把原因记进日志
  if (out.length === 0 && noPos > 0) {
    log("WARN", "旧编号范围 " + start + ".." + end + " 内有 " + noPos +
      " 个书签无法定位（Start/End 与 Range 均不可用），可能导致引用无法修复");
  }
  if (out.length === 0 && itemFail > 0 && total >= 0) {
    log("WARN", "Bookmarks.Item(索引) 有 " + itemFail + " 次失败，共 " + total + " 个书签");
  }

  return out;
}

// 从段落 XML 中提取书签名（含 WPS 书签集合里看不到的隐藏 _RefXXXX）。
// 删掉旧编号整段后书签会一起消失，正文 REF 域就会变成无来源引用；
// 某些 WPS 版本会屏蔽以下划线开头的隐藏书签，此时只能从 XML 里找。
function bookmarkNamesFromParagraphXml(p) {
  var out = [];
  if (!p) return out;
  var xml = "";
  try {
    var w = p.Range.WordOpenXML;
    xml = (typeof w === "function") ? String(w.call(p.Range)) : String(w);
  } catch (e0) {
    return out;
  }
  if (!xml) return out;

  function decode(s) {
    return String(s).replace(/&lt;/g, "<").replace(/&gt;/g, ">")
      .replace(/&quot;/g, "\"").replace(/&apos;/g, "'").replace(/&amp;/g, "&");
  }

  var seen = {};
  var open = {};
  // 依次匹配书签开始、书签结束、文本节点；文本节点会累加到所有已打开的书签上，
  // 这样能算出每个书签真正包住的文字，用于和旧编号比对。
  var re = /<[^>]*\bbookmarkStart\b[^>]*>|<[^>]*\bbookmarkEnd\b[^>]*>|<[A-Za-z0-9_.-]*:?t(?:\s[^>]*)?>([\s\S]*?)<\/[A-Za-z0-9_.-]*:?t>/g;
  var m;
  while ((m = re.exec(xml))) {
    if (m[1] !== undefined) {
      var tx = decode(m[1]);
      for (var k in open) {
        if (Object.prototype.hasOwnProperty.call(open, k)) open[k].text += tx;
      }
      continue;
    }

    var tag = m[0];
    if (/\bbookmarkStart\b/.test(tag)) {
      var idM = /\b(?:[A-Za-z0-9_.-]+:)?id\s*=\s*"([^"]*)"/.exec(tag);
      var nmM = /\b(?:[A-Za-z0-9_.-]+:)?name\s*=\s*"([^"]*)"/.exec(tag);
      if (idM && nmM) open[idM[1]] = { name: nmM[1], text: "" };
    } else if (/\bbookmarkEnd\b/.test(tag)) {
      var endM = /\b(?:[A-Za-z0-9_.-]+:)?id\s*=\s*"([^"]*)"/.exec(tag);
      if (!endM) continue;
      var o = open[endM[1]];
      if (!o) continue;
      delete open[endM[1]];
      var nm = String(o.name || "");
      if (!nm || nm.indexOf("EQNUM_") === 0) continue;
      // 缓存书签文本，供上层按“文本 == 旧编号”筛选。
      // API 对隐藏书签可能返回空串，XML 里的文本更可靠，允许覆盖空值。
      if (!Object.prototype.hasOwnProperty.call(bmTextCache, nm) ||
          bmTextCache[nm] === null || bmTextCache[nm] === "") {
        bmTextCache[nm] = o.text;
      }
      if (nm === "_GoBack" || nm.indexOf("_Toc") === 0) continue;
      if (seen[nm]) continue;
      seen[nm] = true;
      out.push(nm);
    }
  }
  return out;
}

// 修复域引用：把指向旧书签的 REF 域改指向新书签。
// 这条路径只改域代码、不碰正文文字，所以新旧编号文本相同也照样生效，
// 不会再留下"指向已删除书签"的死引用。
// map: { 旧书签名: 新书签名 }
function repointRefFields(doc, map, opts) {
  opts = opts || {};

  var names = [];
  for (var k in map) {
    if (Object.prototype.hasOwnProperty.call(map, k)) names.push(k);
  }
  if (names.length === 0) return { scanned: 0, repointed: 0 };

  // 长名优先，避免 _Ref1 抢先改掉 _Ref12 的前缀
  names.sort(function (a, b) { return b.length - a.length; });

  var fields = null;
  try { fields = doc.Fields; } catch (e0) {
    log("WARN", "无法访问文档域集合，跳过域引用修复：" + errText(e0));
    return { scanned: 0, repointed: 0 };
  }

  var total = 0;
  try { total = Number(fields.Count); } catch (e1) {}

  // WPS 的 Fields.Item(索引) 是线性查找，逐条遍历大文档会退化成 O(n²)。
  // 正常情况下引用已通过“重建同名书签”保持有效，这里只兜底，故设上限。
  if (total > 4000) {
    log("WARN", "文档域数过多（" + total + "），跳过逐域扫描以避免界面卡死；" +
      "引用依赖已重建的原生书签维持，如需彻底修复请先拆分成小文档");
    return { scanned: 0, repointed: 0 };
  }

  log("INFO", "=== 修复域引用：共 " + total + " 个域，待修复旧书签 " + names.length + " 个 ===");

  // 第一遍只读：收集需要改的域索引与新代码
  var jobs = [];
  for (var i = 1; i <= total; i++) {
    var fd = null;
    try { fd = fields.Item(i); } catch (e2) { continue; }

    var code = "";
    try { code = String(fd.Code.Text); } catch (e3) { continue; }
    if (!code || !/\bREF\b/i.test(code)) continue;

    var next = code;
    for (var j = 0; j < names.length; j++) {
      var oldName = names[j];
      var re = new RegExp("(^|[^A-Za-z0-9_])" + escapeRegExpStr(oldName) + "(?![A-Za-z0-9_])", "g");
      var rep = next.replace(re, function (m, p1) { return p1 + map[oldName]; });
      if (rep !== next) next = rep;
    }
    if (next !== code) {
      var cs = -1, ce = -1;
      try { cs = Number(fd.Code.Start); ce = Number(fd.Code.End); } catch (eCs) {}
      jobs.push({ index: i, from: code, to: next, cs: cs, ce: ce });
    }

    if (opts.progressCb && total > 500 && i % 500 === 0) {
      try { opts.progressCb(i, total, "扫描域引用 " + i + "/" + total); } catch (ePg) {}
    }
  }

  // 第二遍写入并更新
  var okCount = 0;
  for (var q = 0; q < jobs.length; q++) {
    var job = jobs[q];
    var f2 = null;
    try { f2 = fields.Item(job.index); } catch (e4) { continue; }

    var written = false;
    try { f2.Code.Text = job.to; written = true; } catch (e5) {}
    if (!written) {
      try { f2.Code = job.to; written = true; } catch (e6) {}
    }
    if (!written && job.cs >= 0 && job.ce > job.cs) {
      // 最后兜底：直接改写域代码所在的 Range
      try { doc.Range(job.cs, job.ce).Text = job.to; written = true; } catch (e6b) {}
    }
    if (!written) {
      log("WARN", "改写域代码失败（域 #" + job.index + "）：" + clip(job.from, 60));
      continue;
    }

    try { f2.Update(); } catch (e7) {}
    okCount++;
    log("INFO", "域引用修复 #" + job.index + "：" + clip(job.from, 50) + " → " + clip(job.to, 50));
  }

  log("INFO", "=== 域引用修复完成：修复 " + okCount + " 个 ===");
  return { scanned: total, repointed: okCount };
}

function listOurBookmarks(doc) {
  var items = [];
  try {
    var bms = doc.Bookmarks;
    for (var i = 1; i <= bms.Count; i++) {
      var b = bms.Item(i);
      var n = String(b.Name);
      if (n.indexOf(BM_PREFIX) !== 0) continue;
      var txt = "";
      var st = -1;
      try { txt = String(b.Range.Text); } catch (e1) {}
      try { st = Number(b.Range.Start); } catch (e2) {}
      items.push({ name: n, text: txt.replace(/[\r\u0007]/g, ""), start: st });
    }
  } catch (e3) {}
  items.sort(function (a, b) { return a.start - b.start; });
  return items;
}

// 向前查找当前公式所属的章号
// forScope=true 时忽略连续/按章模式，始终返回标题章号，用于“当前章节”范围判断
function chapterAt(doc, p, forScope) {
  if (!forScope && CFG.mode === "continuous") return "";

  var pStart = -1;
  try { pStart = Number(p.Range.Start); } catch (e0) {
    return forScope ? chapterValue("", "") : chapterFor("", "");
  }

  var idx = 0;
  try { idx = Number(doc.Range(0, pStart).Paragraphs.Count) + 1; } catch (e1) { idx = 0; }
  if (idx <= 0) return forScope ? chapterValue("", "") : chapterFor("", "");

  var h1 = "";
  var h2 = "";
  for (var k = idx; k >= 1; k--) {
    var q = null;
    try { q = doc.Paragraphs.Item(k); } catch (e2) { continue; }
    var sn = styleName(q);
    if (isHeadingLevel(sn, 1)) {
      var n1 = headingNumber(q);
      if (n1 && !h1) h1 = n1;
      break;
    }
    if (isHeadingLevel(sn, 2) && !h2) {
      var n2 = headingNumber(q);
      if (n2) h2 = n2;
    }
  }
  return forScope ? chapterValue(h1, h2) : chapterFor(h1, h2);
}

// 收集本工具已经生成的编号表，可按章过滤
function collectOurTables(doc, scopeChapter) {
  var items = listOurBookmarks(doc);
  var out = [];
  var skipped = 0;

  for (var i = 0; i < items.length; i++) {
    var st = items[i].start;
    if (st < 0) { skipped++; continue; }

    var p = null;
    try { p = doc.Range(st, st).Paragraphs.Item(1); } catch (e1) { skipped++; continue; }

    var info = getOurTableInfo(p, doc);
    if (!info) { skipped++; continue; }

    var ch = chapterAt(doc, p, true);
    if (scopeChapter && ch !== scopeChapter) continue;

    out.push({
      kind: "table",
      para: 0,
      p: p,
      table: info.table,
      bookmarkName: info.bookmarkName,
      om: info.om,
      h1: "",
      h2: "",
      chapter: ch,
      trailing: "",
      trailingRange: null,
      trailingSame: true,
      trailingPara: 0,
      mixed: false,
      inline: false
    });
  }

  return { formulas: out, skipped: skipped };
}

// 处理期间临时关闭会触发整篇重排/拼写的后台行为。
// 每一项都读回校验，不支持的 WPS 版本自动跳过，并在日志里说明。
function pauseHeavyUpdates() {
  var st = { pagination: null, spell: null, grammar: null, view: null, applied: [] };

  var o = null;
  try { o = Application.Options; } catch (e0) {}

  if (o) {
    try {
      st.pagination = !!o.Pagination;
      o.Pagination = false;
      st.applied.push(!!o.Pagination === false ? "自动分页=关闭" : "自动分页=未生效");
    } catch (e1) {
      st.pagination = null;
      st.applied.push("自动分页=不支持");
    }

    try {
      st.spell = !!o.CheckSpellingAsYouType;
      o.CheckSpellingAsYouType = false;
      st.applied.push(!!o.CheckSpellingAsYouType === false ? "拼写检查=关闭" : "拼写检查=未生效");
    } catch (e2) {
      st.spell = null;
      st.applied.push("拼写检查=不支持");
    }

    try {
      st.grammar = !!o.CheckGrammarAsYouType;
      o.CheckGrammarAsYouType = false;
      st.applied.push(!!o.CheckGrammarAsYouType === false ? "语法检查=关闭" : "语法检查=未生效");
    } catch (e3) {
      st.grammar = null;
      st.applied.push("语法检查=不支持");
    }
  } else {
    st.applied.push("Application.Options=不可用");
  }

  var win = null;
  try { win = Application.ActiveWindow; } catch (e4) {}
  if (win) {
    try {
      var vt = Number(win.View.Type);
      st.view = vt;
      if (vt === 3) {
        st.applied.push("视图=已是普通");
      } else {
        win.View.Type = 3;
        st.applied.push(Number(win.View.Type) === 3 ? "视图=已切普通" : "视图=切换未生效");
      }
    } catch (e5) {
      st.view = null;
      st.applied.push("视图=不支持");
    }
  } else {
    st.applied.push("ActiveWindow=不可用");
  }

  return st;
}

function resumeHeavyUpdates(st) {
  if (!st) return;

  var o = null;
  try { o = Application.Options; } catch (e0) {}
  if (o) {
    try { if (st.pagination !== null) o.Pagination = st.pagination; } catch (e1) {}
    try { if (st.spell !== null) o.CheckSpellingAsYouType = st.spell; } catch (e2) {}
    try { if (st.grammar !== null) o.CheckGrammarAsYouType = st.grammar; } catch (e3) {}
  }

  if (st.view !== null && st.view > 0) {
    try { Application.ActiveWindow.View.Type = st.view; } catch (e4) {}
  }
}

async function renumberAll(doc, collected, options) {
  options = options || {};
  if (!collected) collected = collectFormulas(doc);
  if (!collected) return { ok: false, count: 0, failed: 0, refs: 0 };
  var list = collected.formulas;

  if (options.scopeChapter) {
    var filtered = [];
    for (var q = 0; q < list.length; q++) {
      var fc = (list[q].chapter !== undefined) ? list[q].chapter : chapterValue(list[q].h1, list[q].h2);
      if (fc === options.scopeChapter) filtered.push(list[q]);
    }
    list = filtered;
  }

  if (list.length === 0) {
    log("WARN", "没有找到需要刷新的已编号公式");
    return { ok: true, count: 0, failed: 0, refs: 0 };
  }

  if (!options.skipConfirm && !collected.confirmed &&
      (collected.mixedCount > 0 || collected.inlineCount > 0 || collected.crossParaCount > 0)) {
    var msg = "将编号 " + list.length + " 个带编号公式：\r" +
      "混排需拆分 " + collected.mixedCount + " 个，行内公式 " + collected.inlineCount +
      " 个，跨段旧号 " + collected.crossParaCount + " 个。\r\r" +
      "拆分会在公式前后插入段落标记，改变原有排版。\r\r点“确定”继续，点“取消”放弃。";

    if (!askConfirm(msg, "EQNUM 确认")) {
      log("WARN", "用户取消编号");
      return { ok: false, cancelled: true, count: 0, failed: 0, refs: 0 };
    }
  }

  var nextId = maxBookmarkId(doc) + 1;
  for (var i = 0; i < list.length; i++) {
    if (!list[i].bookmarkName) list[i].bookmarkName = makeBookmarkName(nextId++);
  }

  // 连续模式默认不写 \r，编号自然接着前文递增；
  // 只有用户勾选「编号重置于」时，才在本次第一个“待编号”公式上写 \r N。
  // 前面已有的编号表会被跳过，锚点不会落在它们上面。
  if (CFG.mode === "continuous" && CFG.anchorOn && list.length > 0) {
    var firstPlain = -1;
    for (var si = 0; si < list.length; si++) {
      if (list[si].kind !== "table") { firstPlain = si; break; }
    }
    if (firstPlain < 0) {
      popupAlert("本次编号范围内没有待编号的公式，起始编号 " + CFG.start + " 未生效。");
      log("WARN", "起始编号：范围内没有待编号公式，已取消");
      return { ok: false, cancelled: true, count: 0, failed: 0, refs: 0 };
    }
    if (!confirmAnchorStart("batch")) {
      return { ok: false, cancelled: true, count: 0, failed: 0, refs: 0 };
    }
    list[firstPlain].startValue = CFG.start;
    log("INFO", "起始锚点：将写在本次第一个待编号公式上（列表第 " +
      (firstPlain + 1) + " 项），起始值 " + CFG.start);
  }

  // —— 旧编号引用：域引用由新编号上的同名书签自动修复 ——
  // 正文里手打的纯文本引用（如 式(1.1)）不做替换，避免误改。
  var refOldCount = 0;
  var refBmCount = 0;
  for (var rq = 0; rq < list.length; rq++) {
    var rqe = list[rq];
    if (rqe.trailing) refOldCount++;
    if (rqe.oldRefBms && rqe.oldRefBms.length > 0) refBmCount += rqe.oldRefBms.length;
  }
  if (refOldCount > 0 || refBmCount > 0) {
    log("INFO", "检测到旧编号 " + refOldCount + " 个（被正文域引用书签 " + refBmCount +
      " 个）：编号后将重建同名书签，纯文本引用不替换");
  }

  var done = 0;
  var failed = 0;
  var skippedTables = 0;
  var cancelled = false;
  // 分栏文档逐表取栏宽；单栏文档一次读取、全程复用，保持原有性能
  var docMultiCol = hasMultiColumn(doc);
  var layout = {
    textWidth: docMultiCol ? 0 : getTextWidth(doc)
  };

  log("INFO", "=== 全文重编号开始：候选 " + list.length +
    "，模式=" + CFG.mode + "，层级=" + CFG.level +
    "，刷新引用=" + CFG.refreshRefs + " ===");
  if (docMultiCol) log("INFO", "检测到分栏：表格宽度将按各公式所在栏宽计算");
  if (CFG.mode === "chapter") {
    log("INFO", "章节联动：STYLEREF " + CFG.level + " \\n + SEQ 公式 \\* ARABIC \\s " + CFG.level);
  } else if (CFG.anchorOn) {
    log("INFO", "连续编号：SEQ 公式 \\* ARABIC（首个待编号公式写入 \\r " + CFG.start + "）");
  } else {
    log("INFO", "连续编号：SEQ 公式 \\* ARABIC（不写起始锚点，接着前文递增）");
  }

  var oldScreen = true;
  try {
    var sv = Application.ScreenUpdating;
    if (sv !== undefined && sv !== null) oldScreen = !!sv;
  } catch (eScreen0) {}
  try { Application.ScreenUpdating = false; } catch (eScreen1) {}
  log("INFO", "屏幕更新已关闭");

  reportProgress(0, list.length, "准备编号（共 " + list.length + " 个）");

  var heavy = pauseHeavyUpdates();
  log("INFO", "性能开关：" + (heavy.applied.length ? heavy.applied.join("，") : "无"));

  try {
    // 倒序处理：前面的表格转换不会影响后面已捕获的 Range/OMath 对象。
    // 正序实测更慢（2556s vs 1883s），因为后续段落整体位移需要临时书签锚点，
    // 且每次编辑仍会触发整篇重排，已恢复倒序。
    for (var idx = list.length - 1; idx >= 0; idx--) {
      var f = list[idx];
      var seqNo = list.length - idx;
      var table = f.table;

      log("INFO", "编号 " + seqNo + "/" + list.length + "：段 #" + f.para +
        "，类型=" + (f.kind || "plain") + " 开始");

      reportProgress(seqNo - 1, list.length,
        "第 " + seqNo + "/" + list.length + " 个：段 #" + f.para);

      // 本工具早先编号成的两栏表：编号域已经存在，只需最后的统一域更新，
      // 不再重建表格、重写 SEQ 域（每张表都会触发一次全文重排）。
      if (f.kind === "table") {
        skippedTables++;
        log("INFO", "编号 " + seqNo + "/" + list.length + "：段 #" + f.para +
          " 已是本工具编号表，跳过（域统一在末尾更新）");
        continue;
      }

      if (f.kind === "plain") {
        // 倒序处理时，扫描阶段缓存的段落/范围对象可能已随前面的编辑失效；
        // 先用当前公式对象重新定位旧编号，找不到再回退到扫描结果。
        var freshP = null;
        try { freshP = f.om.Range.Paragraphs.Item(1); } catch (eFP) {}
        var freshTrail = freshP ? findTrailingNumber(doc, freshP, f.om, 0) : null;

        var useTrail = null;
        if (freshTrail && freshTrail.found && freshTrail.range) {
          useTrail = freshTrail;
        } else if (f.trailingRange) {
          useTrail = {
            found: true,
            text: f.trailing || "",
            range: f.trailingRange,
            sameParagraph: !!f.trailingSame,
            paraIndex: f.trailingPara || 0,
            nextPara: null
          };
        }

        if (useTrail) {
          status("段 #" + f.para + "：删除旧编号");
          removeOldNumber(doc, useTrail, "重编号");
          try { f.p = f.om.Range.Paragraphs.Item(1); } catch (eRe) {}
        }

        if (f.mixed || f.inline) {
          status("段 #" + f.para + "：拆分混排公式");
          log("INFO", "  段 #" + f.para + "：拆分开始");
          var iso = isolateFormula(doc, f.p, f.om);
          if (!iso.ok) {
            failed++;
            log("FAIL", "段 #" + f.para + " 拆分失败：" + iso.reason);
            continue;
          }
          f.p = iso.p;
          f.om = iso.om;
          f.wxml = iso.wxml || "";
          f.extraP = iso.extraP || null;
        }

        status("段 #" + f.para + "：转两栏表格");
        log("INFO", "  段 #" + f.para + "：转表格开始");
        table = preparePlainFormula(doc, f);
        if (!table) {
          failed++;
          log("FAIL", "段 #" + f.para + " 转为两栏表格失败");
          continue;
        }
      }

      status("段 #" + f.para + "：排版");
      log("INFO", "  段 #" + f.para + "：排版开始");
      applyTableLayout(doc, table, layout);

      status("段 #" + f.para + "：写入编号");
      log("INFO", "  段 #" + f.para + "：写号开始");
      var field = writeNumberCell(doc, table, f.bookmarkName, CFG.level, f.startValue || 0, false);
      if (!field) {
        failed++;
        log("FAIL", "段 #" + f.para + " 写入编号失败");
        continue;
      }
      removeLeftoverParagraph(doc, table);
      done++;
      f.doneOk = true;

      log("INFO", "编号 " + seqNo + "/" + list.length + "：段 #" + f.para + " 完成");

      await eqnumUiGap();
      if (cancelRequested()) {
        log("WARN", "收到中止请求，停止后续编号；已完成 " + done + " 个");
        cancelled = true;
        break;
      }
    }

    status("");
    var processed = done + failed;
    log("INFO", "=== 批量汇总：处理 " + processed + " 个（跳过已编号表 " + skippedTables +
      " 个），成功 " + done + "，失败 " + failed + " ===");

    if (cancelled) {
      reportProgress(done + failed, list.length, "已中止，仍在更新编号域");
    }

    reportProgress(list.length, list.length, "更新编号域");
    log("INFO", "=== 开始更新编号域 ===");
    updateOurSeqFields(doc);

    // —— 域引用修复：旧编号上的原生书签已随删号消失 ——
    // 把正文里 REF 旧书签的域改指向新书签。只改域代码，不看新旧编号文本，
    // 因此编号相同也照样修复，不会留下无来源引用。
    var refBmMap = {};
    var refBmMapped = 0;
    var readded = 0;
    for (var rb = 0; rb < list.length; rb++) {
      var fe = list[rb];
      if (!fe.oldRefBms || fe.oldRefBms.length === 0) continue;
      if (!fe.bookmarkName) continue;
      if (!fe.doneOk) continue;   // 编号写入失败的条目，新书签并不存在

      var newBmOk = false;
      try { newBmOk = !!doc.Bookmarks.Exists(fe.bookmarkName); } catch (eNB) {}
      if (!newBmOk) {
        log("WARN", "新编号书签不存在，跳过引用修复：" + fe.bookmarkName);
        continue;
      }

      // 首选：在新编号上重建同名原生书签，正文引用无需改写
      var rr = readdRefBookmarks(doc, fe.oldRefBms, fe.bookmarkName, fe.trailing);
      readded += rr.added;

      for (var rbi = 0; rbi < fe.oldRefBms.length; rbi++) {
        var onm = fe.oldRefBms[rbi];
        if (rr.skippedNames[onm]) continue;   // 不属于该编号，不能改指
        if (rr.okNames[onm]) continue;   // 已重建，保留原生引用
        refBmMap[onm] = fe.bookmarkName;
        refBmMapped++;
      }
    }
    if (readded > 0) {
      log("INFO", "在新编号上重建原生书签：" + readded + " 个（正文 REF 域保持原生，无需改写）");
    }
    // 重建失败的书签：改写域代码指向新书签
    if (refBmMapped > 0) {
      reportProgress(list.length, list.length, "修复域引用（" + refBmMapped + " 个旧书签）");
      repointRefFields(doc, refBmMap, { progressCb: reportProgress });
    } else {
      log("INFO", "旧编号上没有遗留原生书签，无域引用需修复");
    }

    reportProgress(list.length, list.length, "刷新引用");
    log("INFO", "=== 开始更新引用域 ===");
    var refs = updateRefFields(doc, CFG.refreshRefs);

    log("INFO", "=== 全文重编号结束：成功 " + done + "，失败 " + failed +
      "，跳过已编号表 " + skippedTables + "，引用 " + refs + " ===");
    reportProgress(list.length, list.length,
      (cancelled ? "已中止：完成 " : "完成：成功 ") + done + " 个");
    return {
      ok: true, count: done, failed: failed, refs: refs,
      skipped: skippedTables, cancelled: cancelled
    };
  } finally {
    resumeHeavyUpdates(heavy);
    try { Application.ScreenUpdating = oldScreen; } catch (eScreen2) {}
    status("");
  }
}

// 轻量识别本工具编号表：两栏表格，且表内含 EQNUM_NUM_ 书签。
// 不要求只有 1 行——相邻表被 WPS 合并后会变成多行，列宽仍可统一调整。
function ourTableInfoLite(p) {
  var t = null;
  try {
    if (!rangeInTable(p.Range)) return null;
    t = p.Range.Tables.Item(1);
  } catch (e1) { return null; }

  var cols = -1;
  try { cols = Number(t.Columns.Count); } catch (e2) {}
  if (cols !== 2) return null;

  var nums = [];
  try {
    var bs = t.Range.Bookmarks;
    for (var i = 1; i <= bs.Count; i++) {
      var b = bs.Item(i);
      var n = String(b.Name);
      if (n.indexOf(BM_PREFIX) !== 0) continue;
      var txt = "";
      try { txt = String(b.Range.Text); } catch (e3) {}
      nums.push({ name: n, text: txt.replace(/[\r\u0007]/g, "") });
    }
  } catch (e4) {}
  if (nums.length === 0) return null;

  return { table: t, numbers: nums };
}

// 适配编号列宽：只调整本工具生成的编号表。
// 有文本选区时处理选区内所有本工具编号表；无选区时只处理光标所在的编号表。
// 所有目标表统一按范围内最长的编号设置右栏宽度，左栏占满剩余版心。
function runReflowWidths(doc) {
  var sel = activeSelection();
  if (!sel) {
    popupAlert("无法读取当前选择，重排取消。");
    return;
  }

  var start = -1;
  var end = -1;
  try { start = Number(sel.Range.Start); end = Number(sel.Range.End); } catch (e0) {}

  var targets = [];
  var scopeText = "";

  if (start >= 0 && end > start) {
    scopeText = "选区";
    var bms = listOurBookmarks(doc);
    var seen = {};
    for (var i = 0; i < bms.length; i++) {
      var st = bms[i].start;
      if (!(st >= start && st < end)) continue;

      var p = null;
      try { p = doc.Range(st, st).Paragraphs.Item(1); } catch (e1) { continue; }
      var info = ourTableInfoLite(p);
      if (!info) continue;

      var key = "";
      try { key = String(info.table.Range.Start); } catch (e2) {}
      if (key && seen[key]) continue;
      if (key) seen[key] = true;

      targets.push(info);
    }
    if (targets.length === 0) {
      popupAlert("选区内没有本插件生成的表格公式编号，重排取消。");
      return;
    }
  } else {
    scopeText = "当前表格";
    var selP = null;
    try { selP = sel.Range.Paragraphs.Item(1); } catch (e3) {}
    var info2 = selP ? ourTableInfoLite(selP) : null;
    if (!info2) {
      popupAlert("没有表格公式编号被选中，重排取消。");
      return;
    }
    targets.push(info2);
  }

  // 「适配编号列宽」恢复按最宽编号字符数估算右栏：
  // 按章模式只统计当前章，全文连续模式统计全文。
  var scopeNums = listOurBookmarks(doc);
  var scopeLabel = "全文";
  if (CFG.mode === "chapter") {
    scopeLabel = "当前章";
    var selCh = null;
    try { selCh = activeSelection(); } catch (eCh0) {}
    var curP = null;
    if (selCh) { try { curP = selCh.Range.Paragraphs.Item(1); } catch (eCh1) {} }

    var bnd = curP ? chapterBounds(doc, curP) : null;
    if (bnd) {
      var sPos = -1, ePos = -1;
      try { sPos = Number(doc.Paragraphs.Item(bnd.start).Range.Start); } catch (eCh2) {}
      try { ePos = Number(doc.Paragraphs.Item(bnd.end).Range.End); } catch (eCh3) {}
      if (sPos >= 0 && ePos > sPos) {
        var scoped = [];
        for (var si = 0; si < scopeNums.length; si++) {
          if (scopeNums[si].start >= sPos && scopeNums[si].start < ePos) scoped.push(scopeNums[si]);
        }
        scopeNums = scoped;
        log("INFO", "按章模式：最宽编号统计范围限定当前章（段 #" + bnd.start +
          "–#" + bnd.end + "，编号 " + scoped.length + " 个）");
      }
    } else {
      scopeLabel = "全文（未能确定当前章）";
      log("WARN", "按章模式：无法确定当前章，最宽编号按全文统计");
    }
  } else {
    log("INFO", "全文连续模式：最宽编号统计范围为全文（编号 " + scopeNums.length + " 个）");
  }

  var maxChars = 0;
  for (var mi = 0; mi < scopeNums.length; mi++) {
    var nLen = String(scopeNums[mi].text).length;
    if (nLen > maxChars) maxChars = nLen;
  }
  // 兜底：书签列表读不到时用本次目标表格里的编号
  if (maxChars <= 0) {
    for (var mi2 = 0; mi2 < targets.length; mi2++) {
      var nums2 = targets[mi2].numbers;
      for (var ni2 = 0; ni2 < nums2.length; ni2++) {
        var nLen2 = String(nums2[ni2].text).length;
        if (nLen2 > maxChars) maxChars = nLen2;
      }
    }
  }
  if (maxChars <= 0) {
    popupAlert("没有读到编号文本，重排取消。");
    return;
  }

  var numWidth = numberWidthFor(maxChars, getBodyFontSize(doc));

  section("适配编号列宽");
  log("INFO", "范围：" + scopeText + "，表格 " + targets.length +
    " 个；最宽编号统计范围：" + scopeLabel + "，最长 " + maxChars + " 个字符");
  log("INFO", "目标列宽：右 " + numWidth + " pt（按字符数估算），左栏 = 所在栏宽 − 右栏");

  var ok = 0;
  var fail = 0;
  for (var ti = 0; ti < targets.length; ti++) {
    var t = targets[ti].table;
    var tnums = targets[ti].numbers;
    // 分栏节按单栏栏宽，单栏节仍是整页版心宽；右栏用估算宽度
    var tw = getTextWidth(doc, t.Range);
    var lw = Math.round((tw - numWidth) * 100) / 100;
    var wr = run(function () {
      t.Cell(1, 2).Width = numWidth;
      t.Cell(1, 1).Width = lw;
      return true;
    });
    if (wr.ok) {
      ok++;
      var label = (tnums.length > 0 ? tnums[0].name : "表格");
      if (tnums.length > 1) label += " 等 " + tnums.length + " 个编号";
      log("INFO", "  已调整：" + label + "（左 " + lw + " pt，右 " + numWidth +
        " pt，栏宽 " + tw + " pt）");
    } else {
      fail++;
      log("WARN", "  调整失败：" + (tnums.length > 0 ? tnums[0].name : "表格") +
        "：" + wr.error);
    }
    reportProgress(ti + 1, targets.length, "适配列宽 " + (ti + 1) + "/" + targets.length);
  }

  alert("适配编号列宽完成：\r范围：" + scopeText +
    "\r表格 " + ok + " 个，失败 " + fail + " 个，最长编号 " + maxChars + " 个字符。");
}

async function runRenumber(doc) {
  reportProgress(0, 0, "扫描全文候选（此阶段界面可能短暂无响应）");
  var collected = collectFormulas(doc);
  if (!collected) return;

  var list = collected.formulas;
  if (list.length === 0) {
    alert("没有找到“公式后面带编号”的公式。\r当前规则只重编号已有编号的公式。");
    return;
  }

  var samePara = list.length - collected.existingTables - collected.crossParaCount;
  if (samePara < 0) samePara = 0;

  var msg = "共找到 " + list.length + " 个带编号的公式：\r" +
    "已有编号表 " + collected.existingTables + " 个（本次跳过，只在末尾更新编号域）；同段旧号 " + samePara +
    " 个；跨段旧号 " + collected.crossParaCount + " 个。\r" +
    "混排需拆分 " + collected.mixedCount + " 个，行内公式 " + collected.inlineCount + " 个。\r\r" +
    "将重建非本工具编号的公式，建议先备份。\r\r点“确定”继续，点“取消”放弃。";

  var preview = "";
  var pv = Math.min(5, list.length);
  for (var pi = 0; pi < pv; pi++) {
    var ff = list[pi];
    preview += "\r  段 #" + ff.para + " " + (ff.inline ? "行内" : "显示") +
      " 旧号 " + (ff.trailing || "(空)") +
      (ff.trailingSame ? " 同段" : " 跨段");
  }
  if (preview) {
    msg += "\r\r前 " + pv + " 个候选：" + preview;
    log("INFO", "候选预览（前 " + pv + " 个）：" + preview.replace(/\r/g, " | "));
  }

  if (list.length > 200 && collected.crossParaCount === list.length && collected.inlineCount === list.length) {
    msg += "\r\r注意：本次候选全部是行内公式且旧编号都在后续段落，可能存在误判，请先核对上面的候选。";
  } else if (list.length > 500) {
    msg += "\r\r候选数量较多（" + list.length + "），预计耗时较长，建议先备份或先只刷新当前章节。";
  }

  if (!askConfirm(msg, "EQNUM 全文重编号")) {
    alert("已取消");
    return;
  }

  collected.confirmed = true;
  var res = await renumberAll(doc, collected);
  if (res.cancelled) return;

  alert("全文重编号完成：\r新建编号 " + res.count + " 个，跳过已编号表 " + (res.skipped || 0) +
    " 个，失败 " + res.failed + " 个，刷新引用 " + res.refs + " 个。");
}

function runUpdateRefs(doc) {
  if (!askConfirm("将刷新全文引用域，可能耗时较长。\r建议先备份。\r\r点“确定”继续，点“取消”放弃。",
      "EQNUM 刷新引用")) {
    return;
  }

  var n = updateRefFields(doc, "all");
  alert("引用刷新完成：" + n + " 个");
}

async function runRefresh(doc) {
  var curPara = null;
  var curChapter = "";
  try {
    var sel = activeSelection();
    curPara = sel.Range.Paragraphs.Item(1);
    curChapter = chapterAt(doc, curPara, true);
  } catch (e0) {}

  if (typeof InputBox !== "function") {
    alert("当前宏环境不支持 InputBox，无法选择刷新范围");
    return;
  }

  var msg = "请选择刷新范围：\r1 = 只刷新当前章节已有编号" +
    (curChapter ? "（第 " + curChapter + " 章）" : "") +
    "\r2 = 刷新全文已有编号" +
    "\r3 = 扫描并重编号当前章节（首次处理/性能测试）" +
    "\r\r输入 1、2 或 3：";
  var ans = String(InputBox(msg, "EQNUM 刷新已编号公式", "1")).replace(/\s/g, "");

  var scope = "";
  if (ans === "1") scope = "chapter";
  else if (ans === "2") scope = "all";
  else if (ans === "3") scope = "chapterScan";
  else {
    alert("已取消");
    return;
  }

  if ((scope === "chapter" || scope === "chapterScan") && !curChapter) {
    alert("无法确定当前章节。\r请把光标放到章节内的公式上，或选择刷新全文。");
    return;
  }

  if (scope === "chapterScan") {
    reportProgress(0, 0, "扫描当前章节候选（此阶段界面可能短暂无响应）");
    var selScan = activeSelection();
    var curPara = 1;
    try { curPara = Number(doc.Range(0, selScan.Range.Start).Paragraphs.Count) + 1; } catch (eSel) {}

    var bounds = chapterBounds(doc, curPara);
    log("INFO", "第 " + curChapter + " 章范围：段 #" + bounds.start + " – #" + bounds.end +
      "（章号上下文 h1=" + bounds.h1 + "，h2=" + bounds.h2 + "）");

    var scanned = collectFormulas(doc, {
      startPara: bounds.start,
      endPara: bounds.end,
      initH1: bounds.h1,
      initH2: bounds.h2
    });
    if (!scanned) return;

    var nChap = 0;
    for (var qi = 0; qi < scanned.formulas.length; qi++) {
      var qc = (scanned.formulas[qi].chapter !== undefined)
        ? scanned.formulas[qi].chapter
        : chapterValue(scanned.formulas[qi].h1, scanned.formulas[qi].h2);
      if (qc === curChapter) nChap++;
    }

    // 与「全文重编号」保持一致：本章扫描同样只收集“公式后面已带编号”的公式，
    // 一个都没有时不再走批量流程，也不弹出“完成：0 个”的误导性汇总。
    if (nChap === 0) {
      alert("当前章节没有找到“公式后面带编号”的公式。\r当前规则只重编号已有编号的公式。");
      return;
    }

    log("INFO", "第 " + curChapter + " 章候选 " + nChap +
      " 个（仅公式后已带编号），开始重编号");
    var resScan = await renumberAll(doc, scanned, {
      skipConfirm: true,
      scopeChapter: curChapter,
      chapterStart: bounds.start,
      chapterEnd: bounds.end
    });
    if (resScan.cancelled) return;

    alert("当前章节重编号完成：\r章节：" + curChapter +
      "\r新建编号 " + resScan.count + " 个，跳过已编号表 " + (resScan.skipped || 0) +
      " 个，失败 " + resScan.failed + " 个，刷新引用 " + resScan.refs + " 个。");
    return;
  }

  var collected = collectOurTables(doc, scope === "chapter" ? curChapter : "");
  var list = collected.formulas;
  if (list.length === 0) {
    alert(scope === "chapter"
      ? "当前章节没有本工具生成的编号公式"
      : "文档中没有本工具生成的编号公式");
    return;
  }

  var options = { skipConfirm: true };
  if (scope === "chapter") {
    options.scopeChapter = curChapter;
    var bounds2 = chapterBounds(doc, curPara);
    options.chapterStart = bounds2.start;
    options.chapterEnd = bounds2.end;
  }

  collected.confirmed = true;
  var res = await renumberAll(doc, collected, options);
  if (res.cancelled) return;

  alert("刷新完成：\r范围：" + (scope === "chapter" ? "当前章节 " + curChapter : "全文") +
    "\r跳过已编号表 " + (res.skipped || 0) + " 个并更新其编号域，失败 " +
    res.failed + " 个，刷新引用 " + res.refs + " 个。");
}

// 单公式路径也套用批量路径的重排抑制：关闭自动分页/拼写检查并禁止屏幕刷新，
// 避免每次表格属性写入都触发整篇分页（大文档可达数秒）。
function runCurrent(doc) {
  var sv = null;
  try {
    var v = Application.ScreenUpdating;
    if (v !== undefined && v !== null) sv = !!v;
  } catch (e0) {}
  try { Application.ScreenUpdating = false; } catch (e1) {}

  var heavy = null;
  try { heavy = pauseHeavyUpdates(); } catch (e2) {}
  if (heavy) {
    log("INFO", "性能开关：" + (heavy.applied.length ? heavy.applied.join("，") : "无"));
  }

  try {
    return runCurrentInner(doc);
  } finally {
    try { resumeHeavyUpdates(heavy); } catch (e3) {}
    if (sv !== null) {
      try { Application.ScreenUpdating = sv; } catch (e4) {}
    }
  }
}

function runCurrentInner(doc) {
  var sr = run(function () { return activeSelection(); });
  if (!sr.ok || !sr.value) {
    alert("无法获取光标位置");
    return;
  }
  var sel = sr.value;

  var selStart = 0;
  try { selStart = Number(sel.Range.Start); } catch (e0) {}

  function pickNearest(list, pos) {
    if (!list || list.length === 0) return null;

    // 光标落在某个公式范围内时，优先选它（多个包含时取范围最小的）
    var inside = null;
    var insideLen = 1e12;
    for (var a = 0; a < list.length; a++) {
      var as = 0, ae = 0;
      try { as = Number(list[a].Range.Start); ae = Number(list[a].Range.End); } catch (eA) { continue; }
      if (pos >= as && pos <= ae) {
        if (ae - as < insideLen) { insideLen = ae - as; inside = list[a]; }
      }
    }
    if (inside) return inside;

    var best = list[0];
    var bestD = 1e12;
    for (var k = 0; k < list.length; k++) {
      var st = 0, en = 0;
      try { st = Number(list[k].Range.Start); en = Number(list[k].Range.End); } catch (e) {}
      var d = (pos < st) ? (st - pos) : (pos > en ? pos - en : 0);
      if (d < bestD) { bestD = d; best = list[k]; }
    }
    return best;
  }

  var oms = [];
  var r = run(function () { return sel.Range.OMaths; });
  if (r.ok) {
    for (var i = 1; i <= r.value.Count; i++) {
      var om = null;
      try { om = r.value.Item(i); } catch (e1) { continue; }
      oms.push(om);
    }
  }

  if (oms.length === 0) {
    var pr = run(function () { return sel.Paragraphs.Item(1).Range.OMaths; });
    if (pr.ok) {
      for (i = 1; i <= pr.value.Count; i++) {
        var om2 = null;
        try { om2 = pr.value.Item(i); } catch (e3) { continue; }
        oms.push(om2);
      }
    }
  }

  if (oms.length === 0) {
    alert("光标附近没有公式");
    return;
  }

  var target = pickNearest(oms, selStart);
  if (!target) {
    alert("无法确定目标公式");
    return;
  }

  // 诊断：记录候选范围与选中项，用于定位“编号到错误公式”
  log("INFO", "编号当前：光标位置=" + selStart + "，选区公式 " +
    (r.ok ? Number(r.value.Count) : "读取失败") + " 个，候选 " + oms.length + " 个");
  for (var di = 0; di < oms.length; di++) {
    var ds = -1, de = -1, dt = "";
    try { ds = Number(oms[di].Range.Start); de = Number(oms[di].Range.End); } catch (eDS) {}
    try { dt = String(oms[di].Range.Text); } catch (eDT) {}
    log("INFO", "  候选 #" + (di + 1) + " 范围 " + ds + ".." + de + " 文本=" + clip(dt, 30));
  }
  try {
    log("INFO", "  选中范围 " + Number(target.Range.Start) + ".." + Number(target.Range.End));
  } catch (eSel) {}

  var p = null;
  try { p = target.Range.Paragraphs.Item(1); } catch (e5) {
    alert("无法读取公式所在段落");
    return;
  }

  var tCount = run(function () { return rangeInTable(p.Range); });
  if (tCount.ok && tCount.value) {
    var ours = getOurTableInfo(p, doc);
    if (ours) {
      var b = findBookmark(doc, ours.bookmarkName);
      var txt = "";
      try { if (b) txt = String(b.Range.Text).replace(/[\r\u0007]/g, ""); } catch (e6) {}

      // 本工具已编号的公式，按“编号是否含 \r”与「编号重置于」是否勾选判断：
      // 1) 已勾选 → 询问是否改为从当前起始编号重新开始（无论原来是否含 \r）；
      // 2) 未勾选且含 \r → 询问是否退回连续编号；
      // 3) 其余情况 → 只提示已编号。
      // 两种改写都只动右栏 SEQ 域代码，保留表格、书签与引用关系。
      var cellRng = null;
      try { cellRng = ours.table.Cell(1, 2).Range; } catch (eCR) {}
      var oldRestart = (CFG.mode === "continuous") ? readRestartFromRange(cellRng) : 0;
      var sinceBm = -1;
      try { sinceBm = b ? Number(b.Range.Start) : -1; } catch (eSB) {}

      if (CFG.mode === "continuous" && CFG.anchorOn) {
        var nmsg = (oldRestart > 0)
          ? ("该公式当前编号从 " + oldRestart + " 重新开始（\\r " + oldRestart + "）。\r\r" +
             "本次已勾选「编号重置于」，是否改为从 " + CFG.start + " 重新开始编号？\r\r" +
             "确认后其后的公式编号会随之变化。\r\r点“确定”继续，点“取消”放弃。")
          : ("该公式当前为连续编号。\r\r" +
             "本次已勾选「编号重置于」，是否让该公式从 " + CFG.start + " 重新开始编号？\r\r" +
             "确认后其后的公式编号会随之变化。\r\r点“确定”继续，点“取消”放弃。");
        if (!popupConfirm(nmsg, "EQNUM 编号当前")) {
          log("WARN", "用户取消：不把该公式改为从 " + CFG.start + " 重新开始");
          return;
        }
        if (!setNumberRestartInCell(doc, ours.table, CFG.start)) {
          alert("改写该公式编号失败，请查看宏日志。");
          return;
        }
        updateOurSeqFields(doc, sinceBm);
        alert("已把该公式编号改为从 " + CFG.start +
          " 重新开始。\r其后的公式编号已更新，正文引用请按需刷新。");
        return;
      }

      if (CFG.mode === "continuous" && oldRestart > 0) {
        var cmsg2 = "该公式当前编号从 " + oldRestart + " 重新开始（\\r " + oldRestart + "）。\r\r" +
          "本次未勾选「编号重置于」，是否改为随前文连续编号？\r\r" +
          "确认后该公式不再从 " + oldRestart + " 重启，其后的公式编号会随之变化。\r\r" +
          "点“确定”继续，点“取消”放弃。";
        if (!popupConfirm(cmsg2, "EQNUM 编号当前")) {
          log("WARN", "用户取消：保留该公式的 \\r " + oldRestart);
          return;
        }
        if (!setNumberRestartInCell(doc, ours.table, 0)) {
          alert("改写该公式编号失败，请查看宏日志。");
          return;
        }
        updateOurSeqFields(doc, sinceBm);
        alert("已把该公式编号改为连续递增。\r其后的公式编号已更新，正文引用请按需刷新。");
        return;
      }

      alert("该公式已编号：" + txt + "\r书签：" + ours.bookmarkName);
    } else {
      alert("该公式位于表格内，第一版暂不处理");
    }
    return;
  }

  // 勾选「编号重置于」时，必须在删除旧编号、建表之前确认
  if (!confirmAnchorStart("current")) return;

  // 删除公式后面已有的旧编号（同段或后续段落，不跨分页/分节符）
  var paraIndex = -1;
  var oldTrailText = "";
  var oldRefBms = [];
  bmTextCache = {};
  try { paraIndex = Number(doc.Range(0, p.Range.Start).Paragraphs.Count) + 1; } catch (eIdx) {}

  if (paraIndex > 0) {
    var trail = findTrailingNumber(doc, p, target, paraIndex);
    if (trail.found && trail.range) {
      oldTrailText = (trail.text || "").replace(/^\s+|\s+$/g, "");

      // 未勾选「编号重置于」时，旧编号里的 \r N 会在重写后消失，
      // 该公式随即改为连续递增，后面的编号也会跟着变，必须先告知用户。
      if (CFG.mode === "continuous" && !CFG.anchorOn) {
        var oldRestart = readRestartFromRange(trail.range);
        if (oldRestart > 0) {
          log("INFO", "当前公式旧编号含 \\r " + oldRestart + "（从 " + oldRestart + " 重新开始）");
          var cmsg = "该公式原有编号从 " + oldRestart + " 重新开始（\\r " + oldRestart + "）。\r\r" +
            "本次未勾选「编号重置于」，确认后该公式将改为连续递增，" +
            "其后的公式编号会随之变化。\r\r点“确定”继续，点“取消”放弃。";
          if (!popupConfirm(cmsg, "EQNUM 编号当前")) {
            log("WARN", "用户取消：不把 \\r " + oldRestart + " 改为连续编号");
            return;
          }
        }
      }
      // 删号前先记下旧编号上的原生书签，删完就找不回来了
      try {
        oldRefBms = captureOldRefBookmarks(doc,
          Number(trail.range.Start), Number(trail.range.End), trail.text,
          trail.range.Paragraphs.Item(1));
        if (oldRefBms.length > 0) {
          log("INFO", "当前公式旧编号 " + oldTrailText +
            " 上有原生书签：" + oldRefBms.join(", "));
        } else {
          var bmTotal = -1;
          try { bmTotal = Number(doc.Bookmarks.Count); } catch (eBmC) {}
          log("WARN", "当前公式旧编号上未检测到原生书签（文档书签总数=" +
            bmTotal + "）。若正文引用报“未定义书签”，请检查文档书签是否被隐藏");
        }
      } catch (eBm0) {}

      removeOldNumber(doc, trail, "当前");
      try { p = target.Range.Paragraphs.Item(1); } catch (eRe) {}
    }
  }

  var isoWxml = "";
  var isoExtraP = null;
  var info = standaloneInfo(doc, p, target);
  if (!info.standalone) {
    var msg = "该公式与正文混排，编号会在公式前后插入段落标记，把它拆成独立段落并生成两栏表格。\r\r点“确定”继续，点“取消”放弃。";
    if (!askConfirm(msg, "EQNUM 编号当前")) return;

    var iso = isolateFormula(doc, p, target);
    if (!iso.ok) {
      log("WARN", "公式拆分失败：" + iso.reason);
      alert("公式拆分失败：" + iso.reason);
      return;
    }
    p = iso.p;
    target = iso.om;
    isoWxml = iso.wxml || "";
    isoExtraP = iso.extraP || null;
  }

  // 类型转换统一放到公式进入表格左栏之后执行（见 preparePlainFormula），
  // 避免在正文里转换触发 WPS 的软回车粘连。

  var f = { para: 0, p: p, om: target, kind: "plain", h1: "", h2: "",
    wxml: isoWxml, extraP: isoExtraP };
  var table = preparePlainFormula(doc, f);
  if (!table) {
    alert("公式转为两栏表格失败，请查看宏日志");
    return;
  }

  applyTableLayout(doc, table, null);

  var nextId = maxBookmarkId(doc) + 1;
  var name = makeBookmarkName(nextId);
  var startValue = 0;
  if (CFG.mode === "continuous" && CFG.anchorOn) {
    startValue = CFG.start;
  }
  var field = writeNumberCell(doc, table, name, CFG.level, startValue);
  if (!field) {
    alert("写入编号失败，请查看宏日志。\r表格已生成但右列为空，可删除后重试。");
    return;
  }

  var shown = "";
  try { shown = String(table.Cell(1, 2).Range.Text).replace(/[\r\u0007]/g, ""); } catch (eShow) {}

  log("INFO", "当前公式已编号：" + shown + "，书签：" + name);

  // 删除原位建表遗留的空段落标记（相邻表格会被 WPS 合并）
  removeLeftoverParagraph(doc, table);

  // 只更新新编号之后的域：新编号的域在写入时已更新，前面的域不受影响
  var since = -1;
  try {
    var nb = findBookmark(doc, name);
    if (nb) since = Number(nb.Range.Start);
  } catch (eSince) {}
  updateOurSeqFields(doc, since);

  // —— 旧编号引用处理：域引用靠重建同名书签修好，纯文本引用不替换 ——
  var needRepoint = [];
  if (oldRefBms.length > 0) {
    var rrSingle = readdRefBookmarks(doc, oldRefBms, name, oldTrailText);
    if (rrSingle.added > 0) {
      log("INFO", "单公式：在新编号上重建原生书签 " + rrSingle.added +
        " 个，范围 " + rrSingle.range);
    }
    for (var rbk = 0; rbk < oldRefBms.length; rbk++) {
      if (rrSingle.skippedNames[oldRefBms[rbk]]) continue;
      if (!rrSingle.okNames[oldRefBms[rbk]]) needRepoint.push(oldRefBms[rbk]);
    }
  }

  // 重建失败的书签才改写域代码指向
  if (needRepoint.length > 0) {
    var singleRefMap = {};
    for (var rbm = 0; rbm < needRepoint.length; rbm++) singleRefMap[needRepoint[rbm]] = name;
    log("INFO", "单公式：修复 " + needRepoint.length + " 个旧书签的域引用");
    repointRefFields(doc, singleRefMap, {});
  }
}

function findControlInCollection(controls, depth) {
  if (!controls || depth > 3) return null;

  var n = -1;
  try { n = Number(controls.Count); } catch (e0) { return null; }
  if (n <= 0) return null;

  for (var i = 1; i <= n; i++) {
    var c = null;
    try { c = controls.Item(i); } catch (e1) { continue; }

    var id = -1;
    try { id = Number(c.Id); } catch (e2) {}
    var cap = "";
    try { cap = String(c.Caption); } catch (e3) {}

    if (id === 775 || /交叉引用/.test(cap)) return c;

    var sub = null;
    try { sub = c.Controls; } catch (e4) {}
    if (sub) {
      var found = findControlInCollection(sub, depth + 1);
      if (found) return found;
    }
  }

  return null;
}

// 查找 WPS「插入 → 引用 → 交叉引用」菜单命令
function findCrossRefControl() {
  var cb = null;
  try { cb = Application.CommandBars; } catch (e0) { return null; }
  if (!cb) return null;

  // 优先扫描菜单栏 #41
  var preferred = [41];
  for (var k = 0; k < preferred.length; k++) {
    var bar = null;
    try { bar = cb.Item(preferred[k]); } catch (e1) {}
    if (!bar) continue;

    var c = findControlInCollection(bar.Controls, 0);
    if (c) return c;
  }

  // 备用：扫描全部 CommandBars（较慢）
  var count = -1;
  try { count = Number(cb.Count); } catch (e2) { return null; }

  for (var i = 1; i <= count; i++) {
    if (i === 41) continue;

    var b = null;
    try { b = cb.Item(i); } catch (e3) { continue; }

    var c2 = findControlInCollection(b.Controls, 0);
    if (c2) return c2;
  }

  return null;
}

function nextOurRefName() {
  var seq = 0;
  var tr = run(function () { return readProp("EQNUM_REF_SEQ", "0"); });
  if (tr.ok) seq = Number(tr.value);
  if (!(seq >= 0)) seq = 0;
  seq++;
  writeProp("EQNUM_REF_SEQ", String(seq));
  return "EQNUM_REF_" + pad4(seq);
}

function runInsertRef(doc) {
  // 优先打开 WPS 原生交叉引用对话框
  var nativeCtrl = findCrossRefControl();
  if (nativeCtrl) {
    var nr = run(function () { nativeCtrl.Execute(); return true; });
    if (nr.ok) {
      log("INFO", "已打开原生交叉引用对话框，请选择「公式」和整项题注");
      return;
    }
    log("WARN", "打开原生交叉引用对话框失败，回退到输入框：" + nr.error);
  } else {
    log("WARN", "未找到原生交叉引用命令，回退到输入框");
  }

  var items = listOurBookmarks(doc);
  if (items.length === 0) {
    alert("文档中还没有已编号的公式");
    return;
  }

  if (typeof InputBox !== "function") {
    alert("当前宏环境不支持 InputBox，无法选择引用");
    return;
  }

  var hint = "可引用的编号：\r";
  for (var i = 0; i < items.length && i < 40; i++) {
    hint += (i + 1) + ". " + items[i].text + "\r";
  }
  if (items.length > 40) hint += "……\r";
  hint += "\r请输入编号，例如 2.1 或 (2.1)";

  var ans = InputBox(hint, "EQNUM 插入引用", "");
  if (ans === null || String(ans).replace(/\s/g, "") === "") return;

  var want = String(ans).replace(/\s/g, "");
  var target = null;
  for (i = 0; i < items.length; i++) {
    var t = items[i].text.replace(/\s/g, "");
    var bare = t.replace(/[\(\)（）]/g, "");
    var wantBare = want.replace(/[\(\)（）]/g, "");
    if (t === want || t === "(" + want + ")" || bare === wantBare) {
      target = items[i];
      break;
    }
  }

  if (!target) {
    alert("没有找到编号：" + want);
    return;
  }

  var sel = activeSelection();
  if (!sel) {
    alert("无法获取光标位置");
    return;
  }
  var start = Number(sel.Range.Start);
  var prefix = CFG.refPrefix || "";

  if (prefix) sel.Range.InsertAfter(prefix);

  var pos = start + prefix.length;
  var f = doc.Fields.Add(doc.Range(pos, pos), -1, " REF " + target.name + " \\h ", false);
  var ur = run(function () { f.Update(); return true; });
  if (!ur.ok) log("WARN", "引用域更新失败：" + ur.error);

  var refName = nextOurRefName();
  var br = run(function () { doc.Bookmarks.Add(refName, f.Range); return true; });
  if (br.ok) {
    log("INFO", "引用已加书签：" + refName);
  } else {
    log("WARN", "引用书签创建失败：" + br.error);
  }

  alert("已插入引用：" + prefix + target.text);
}


/* ============================================================
 * 入口分发
 * ============================================================ */
async function main() {
  // 加载项页面也会加载本文件，此时没有宏入口传入的 mode，直接返回
  if (typeof mode === "undefined" || !mode) return;

  log("INFO", "EQNUM 版本：2026-12-24-v92（0.2.12 build 6；功能区按钮在加载项页面直接执行；统一在公式段落原位建表；重编号跳过本工具已生成的编号表；适配编号列宽恢复按字符估算（按章统计当前章、连续统计全文）；旧编号书签按文本校验，修复引用书签错位；连续模式起始锚点改为手动勾选；编号当前公式按勾选状态与 \\r 情况询问后原地改写已编号公式；本章重编号无候选提示与全文一致；分栏文档按栏宽设置编号表宽度；公式编号右栏固定为栏宽的 1/8；分页/分节符前的旧编号整段清除且保留段落标记）");

  if (mode === "settings") {
    var d0 = ensureDocument();
    if (d0) {
      loadConfig();
      runSettings(d0);
    }
    return;
  }

  var doc = ensureDocument();
  if (!doc) return;
  loadConfig();

  try {
    if (mode === "current") return await runCurrent(doc);
    else if (mode === "renumber") return await runRenumber(doc);
    else if (mode === "refresh") return await runRefresh(doc);
    else if (mode === "insertref") return await runInsertRef(doc);
    else if (mode === "updaterefs") return await runUpdateRefs(doc);
    else if (mode === "reflowwidths") return await runReflowWidths(doc);
    else alert("未知操作：" + mode);
  } catch (e) {
    alert("执行异常：" + errText(e));
    consoleLog("执行异常：" + errText(e));
  }
}

return main();
}
