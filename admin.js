/* 价格管理：编辑 本地费 / 附加费 / 海运费，保存在本机 localStorage，可导出 rates.json */
var KEY = "quote_rates_v1";
var DATA = null;          // 完整 rates.json 结构
var EDITED = {};          // 被改过的单元格标记: "表|rowIndex|col" = true
var BOX_COLS = [
  ["20GP", "p20gp"], ["40GP", "p40gp"], ["40HQ", "p40hq"],
  ["45HQ", "b45hq"], ["20TK", "b20tk"], ["40TK", "b40tk"],
  ["20RF", "b20rf"], ["40RF", "b40rf"], ["20OT", "b20ot"],
  ["40OT", "b40ot"], ["20FR", "b20fr"], ["40FR", "b40fr"]
];
var OCEAN_PRICE_COLS = [
  ["20GP", "price20"], ["40GP", "price40gp"], ["40HQ", "price40hq"], ["45HQ", "price45hq"],
  ["20TK", "price20tk"], ["40TK", "price40tk"]
];
var OCEAN_IMO_COLS = [["20GP", "imo20"], ["40GP", "imo40"], ["45HQ", "imo45"]];
var LOCAL_EDIT_COLS = ["p20gp", "p40gp", "p40hq", "b45hq", "b20tk", "b40tk",
                       "b20rf", "b40rf", "b20ot", "b40ot", "b20fr", "b40fr"];

function $(id){ return document.getElementById(id); }
function esc(s){ return (s == null ? "" : String(s)).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])); }
function num(v){ return (v === "" || v == null) ? null : (isNaN(parseFloat(v)) ? null : parseFloat(v)); }
function msg(t, cls){
  $("msg").innerHTML = t ? `<div class="note ${cls || ""}">${t}</div>` : "";
}

function loadOverrides(){
  try{
    var raw = localStorage.getItem(KEY);
    if(!raw) return null;
    var o = JSON.parse(raw);
    return o && o.tables ? o : null;
  }catch(e){ return null; }
}

function init(){
  fetch("data/rates.json").then(r => r.json()).then(base => {
    DATA = base;
    var ov = loadOverrides();
    if(ov){
      ["local_rates", "puhuo_rates", "ocean_rates"].forEach(t => {
        if(ov.tables[t] && ov.tables[t].length){ DATA[t].rows = ov.tables[t]; }
      });
      var upd = (DATA.meta.rows.find(m => m.k === "ocean_updated") || {}).v || "-";
      $("stat").textContent = `线上费率版本 ${upd} ｜ 本机修改：${ov.savedAt}`;
      msg("已载入<b>本机保存的价格修改</b>（覆盖线上 rates.json）。", "ok");
    } else {
      var upd2 = (DATA.meta.rows.find(m => m.k === "ocean_updated") || {}).v || "-";
      $("stat").textContent = `线上费率版本 ${upd2} ｜ 未修改`;
    }
    var src = (DATA.meta.rows.find(m => m.k === "ocean_source") || {}).v || "-";
    $("srcInfo").textContent = "运价源：" + src;
    buildFilters(); renderLocal(); renderPuhuo(); renderOcean();
  }).catch(e => msg("加载 data/rates.json 失败：" + e, ""));
}

/* ---------------- 过滤器 ---------------- */
function uniq(arr){ return [...new Set(arr.filter(x => x !== undefined && x !== null && x !== ""))]; }
function buildFilters(){
  var rows = DATA.local_rates.rows;
  [["fMethod", "method"], ["fPort", "port"], ["fCargo", "cargo"]].forEach(([id, col]) => {
    var sel = $(id);
    sel.innerHTML = '<option value="">全部</option>' +
      uniq(rows.map(r => r[col])).map(v => `<option>${esc(v)}</option>`).join("");
  });
  $("fRoute").innerHTML = '<option value="">全部</option>' +
    uniq(DATA.ocean_rates.rows.map(r => r.route)).map(v => `<option>${esc(v)}</option>`).join("");
}
["fMethod", "fPort", "fCargo"].forEach(id => $(id).addEventListener("change", renderLocal));
$("fItem").addEventListener("input", renderLocal);
$("fRoute").addEventListener("change", renderOcean);
$("fPod").addEventListener("input", renderOcean);
$("fPuhuo").addEventListener("input", renderPuhuo);

/* ---------------- 本地费 ---------------- */
function cellInput(tbl, idx, col, val, wide){
  var cls = "cell " + (wide ? "wide" : "");
  if(EDITED[tbl + "|" + idx + "|" + col]) cls += " changed";
  return `<input class="${cls}" data-t="${tbl}" data-i="${idx}" data-c="${col}" value="${val == null ? "" : esc(val)}">`;
}
function renderLocal(){
  var rows = DATA.local_rates.rows;
  var m = $("fMethod").value, p = $("fPort").value, c = $("fCargo").value, q = $("fItem").value.trim();
  var head = `<tr><th class=l>做箱方式</th><th>港口</th><th>货类</th><th class=l>费用项</th><th>PER</th><th>档位</th>`
    + BOX_COLS.map(([b]) => `<th>${b}</th>`).join("")
    + `<th class=l>备注</th><th>操作</th></tr>`;
  var body = "";
  rows.forEach((r, i) => {
    if(m && r.method !== m) return;
    if(p && r.port !== p) return;
    if(c && r.cargo !== c) return;
    if(q && !(r.item || "").includes(q)) return;
    body += `<tr>`
      + `<td class=l>${cellInput("local_rates", i, "method", r.method, true)}</td>`
      + `<td>${cellInput("local_rates", i, "port", r.port)}</td>`
      + `<td>${cellInput("local_rates", i, "cargo", r.cargo)}</td>`
      + `<td class=l>${cellInput("local_rates", i, "item", r.item, true)}</td>`
      + `<td>${cellInput("local_rates", i, "per", r.per)}</td>`
      + `<td>${cellInput("local_rates", i, "tier", r.tier)}</td>`
      + BOX_COLS.map(([, col]) => `<td>${cellInput("local_rates", i, col, r[col])}</td>`).join("")
      + `<td class=l>${cellInput("local_rates", i, "remark", r.remark, true)}</td>`
      + `<td><button class="danger" data-del="local_rates" data-i="${i}">删</button></td>`
      + `</tr>`;
  });
  $("tblLocal").innerHTML = head + body;
}
$("btnAddLocal").addEventListener("click", () => {
  DATA.local_rates.rows.unshift({ method: "进仓内装", port: "*", cargo: "普货", item: "新费用项",
    per: "container", tier: "", p20gp: null, p40gp: null, p40hq: null, remark: "" });
  renderLocal(); msg("已新增一行，填好后点「保存到本机」。", "");
});

/* ---------------- 附加费 ---------------- */
function renderPuhuo(){
  var rows = DATA.puhuo_rates.rows, q = $("fPuhuo").value.trim();
  var head = `<tr><th class=l>费用项</th><th>箱型</th><th>金额</th><th>单位</th><th>区域</th><th class=l>触发条件</th><th class=l>备注</th><th>操作</th></tr>`;
  var body = "";
  rows.forEach((r, i) => {
    if(q && !((r.fee_name || "").includes(q))) return;
    body += `<tr>`
      + `<td class=l>${cellInput("puhuo_rates", i, "fee_name", r.fee_name, true)}</td>`
      + `<td>${cellInput("puhuo_rates", i, "box_type", r.box_type)}</td>`
      + `<td>${cellInput("puhuo_rates", i, "amount", r.amount)}</td>`
      + `<td>${cellInput("puhuo_rates", i, "unit", r.unit)}</td>`
      + `<td>${cellInput("puhuo_rates", i, "region", r.region)}</td>`
      + `<td class=l>${cellInput("puhuo_rates", i, "trigger_condition", r.trigger_condition, true)}</td>`
      + `<td class=l>${cellInput("puhuo_rates", i, "note", r.note, true)}</td>`
      + `<td><button class="danger" data-del="puhuo_rates" data-i="${i}">删</button></td>`
      + `</tr>`;
  });
  $("tblPuhuo").innerHTML = head + body;
}
$("btnAddPuhuo").addEventListener("click", () => {
  DATA.puhuo_rates.rows.unshift({ fee_name: "新附加费", box_type: "20GP", amount: "", unit: "单柜",
    region: "通用", trigger_condition: "", note: "" });
  renderPuhuo(); msg("已新增一行，填好后点「保存到本机」。", "");
});

/* ---------------- 海运费 ---------------- */
function renderOcean(){
  var rows = DATA.ocean_rates.rows;
  var rt = $("fRoute").value, q = $("fPod").value.trim().toUpperCase();
  var head = `<tr><th class=l>航线</th><th class=l>船司</th><th class=l>目的港</th>`
    + OCEAN_PRICE_COLS.map(([b]) => `<th>运费 ${b}</th>`).join("")
    + OCEAN_IMO_COLS.map(([b]) => `<th>IMO ${b}</th>`).join("")
    + `<th class=l>备注</th><th>操作</th></tr>`;
  var body = "";
  rows.forEach((r, i) => {
    if(rt && r.route !== rt) return;
    if(q && !((r.pod || "").toUpperCase().includes(q))) return;
    body += `<tr>`
      + `<td class=l>${cellInput("ocean_rates", i, "route", r.route, true)}</td>`
      + `<td class=l>${cellInput("ocean_rates", i, "carrier_raw", r.carrier_raw, true)}</td>`
      + `<td class=l>${cellInput("ocean_rates", i, "pod", r.pod, true)}</td>`
      + OCEAN_PRICE_COLS.map(([, col]) => `<td>${cellInput("ocean_rates", i, col, r[col])}</td>`).join("")
      + OCEAN_IMO_COLS.map(([, col]) => `<td>${cellInput("ocean_rates", i, col, r[col])}</td>`).join("")
      + `<td class=l>${cellInput("ocean_rates", i, "remarks", r.remarks, true)}</td>`
      + `<td><button class="danger" data-del="ocean_rates" data-i="${i}">删</button></td>`
      + `</tr>`;
  });
  $("tblOcean").innerHTML = head + body;
}
$("btnAddOcean").addEventListener("click", () => {
  DATA.ocean_rates.rows.unshift({ route: "新航线", carrier: "", carrier_raw: "", pod: "",
    price20: null, price40gp: null, price40hq: null, imo20: null, imo40: null, remarks: "" });
  renderOcean(); msg("已新增一行，填好后点「保存到本机」。", "");
});

/* ---------------- 编辑事件（事件委托） ---------------- */
document.addEventListener("input", e => {
  var el = e.target;
  if(!el.classList || !el.classList.contains("cell")) return;
  var t = el.dataset.t, i = +el.dataset.i, c = el.dataset.c;
  var v = el.value;
  var numeric = /^p\d|^b\d|^price|^imo|^amount$/.test(c);
  DATA[t].rows[i][c] = (c === "amount") ? v : (numeric ? num(v) : v);
  EDITED[t + "|" + i + "|" + c] = true;
  el.classList.add("changed");
  msg("有未保存的修改，记得点「保存到本机」。", "");
});
document.addEventListener("click", e => {
  var b = e.target.closest && e.target.closest("[data-del]");
  if(!b) return;
  var t = b.dataset.del, i = +b.dataset.i;
  if(!confirm("确定删除这一行？")) return;
  DATA[t].rows.splice(i, 1);
  EDITED = {};
  if(t === "local_rates") renderLocal();
  else if(t === "puhuo_rates") renderPuhuo();
  else renderOcean();
  msg("已删除（未保存）。", "");
});

/* ---------------- 保存 / 恢复 / 导出 / 导入 ---------------- */
$("btnSave").addEventListener("click", () => {
  var payload = {
    savedAt: new Date().toLocaleString("zh-CN"),
    tables: {
      local_rates: DATA.local_rates.rows,
      puhuo_rates: DATA.puhuo_rates.rows,
      ocean_rates: DATA.ocean_rates.rows
    }
  };
  localStorage.setItem(KEY, JSON.stringify(payload));
  EDITED = {};
  document.querySelectorAll("input.cell.changed").forEach(i => i.classList.remove("changed"));
  var upd = (DATA.meta.rows.find(m => m.k === "ocean_updated") || {}).v || "-";
  $("stat").textContent = `线上费率版本 ${upd} ｜ 本机修改：${payload.savedAt}`;
  msg("✅ 已保存到本机。返回报价页即刻生效。", "ok");
});

$("btnReset").addEventListener("click", () => {
  if(!confirm("弃用本机所有价格修改，恢复为线上 rates.json？")) return;
  localStorage.removeItem(KEY);
  EDITED = {};
  msg("已恢复线上默认，正在重新加载…", "ok");
  setTimeout(() => location.reload(), 400);
});

$("btnExport").addEventListener("click", () => {
  var out = JSON.parse(JSON.stringify(DATA));
  var blob = new Blob([JSON.stringify(out)], { type: "application/json" });
  var a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "rates.json";
  a.click();
  msg("已导出 rates.json —— 把它发给我即可发布给所有人。", "ok");
});

$("fileImp").addEventListener("change", e => {
  var f = e.target.files[0];
  if(!f) return;
  var fr = new FileReader();
  fr.onload = () => {
    try{
      var o = JSON.parse(fr.result);
      if(!o.local_rates || !o.puhuo_rates || !o.ocean_rates) throw new Error("格式不对");
      DATA = o;
      EDITED = {};
      buildFilters(); renderLocal(); renderPuhuo(); renderOcean();
      msg("已导入 rates.json（未保存）。点「保存到本机」生效。", "ok");
    }catch(err){ msg("导入失败：" + err.message, ""); }
  };
  fr.readAsText(f, "utf-8");
});

/* ---------------- Tab 切换 ---------------- */
document.querySelectorAll(".tab").forEach(t => {
  t.addEventListener("click", () => {
    document.querySelectorAll(".tab").forEach(x => x.classList.remove("on"));
    t.classList.add("on");
    var v = t.dataset.t;
    $("panelLocal").classList.toggle("hidden", v !== "local");
    $("panelPuhuo").classList.toggle("hidden", v !== "puhuo");
    $("panelOcean").classList.toggle("hidden", v !== "ocean");
  });
});

init();
