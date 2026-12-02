/* 密尔克卫 上海出口危化品 自动报价 — 纯前端版
 * 移植自 quote_app/db.py 的 build_quote / build_puhuo_quote / lookup_ocean
 * 数据来自 data/rates.json（local_rates / ocean_rates / puhuo_rates / customers / customer_overrides / meta）
 */
"use strict";

/* ============================================================================
 * 模块地图（本文件按功能分区；改动前先在此定位，避免误伤）
 * ----------------------------------------------------------------------------
 *  [数据访问]  LOCAL/OCEAN/PUHUO/OVERRIDES · localSheet · boxPrice · lookupOcean
 *  [常用航线]  oceanHist / rememberOcean / renderOceanHist / fillOceanHist
 *  [客户专属价] allCustomers / allOverrides / customerOverride（最具体优先）
 *  [算价引擎]  V4_FEES + v4Applies + buildQuote / buildQuotePlans（与 db.py 对齐）
 *  [费率兜底]  FX_FALLBACK + loadFx（实时抓取优先，兜底表定期 update_fx.py 刷新）
 *  [导出]      buildWorkbook（ExcelJS 加载 template.xlsx 填数）
 *  [UI/入口]   collectParams · compute · renderPreview · init
 * ----------------------------------------------------------------------------
 * 对应 Python 实现见 quote_app/db.py（build_quote / build_quote_plans / export_quote_excel_multi）
 * 改算价逻辑 → 两端同步改 + 跑 harness_v4.mjs + compare_v4.py 对账
 * ========================================================================== */

const COMPANY = {
  name: "密尔克卫智能供应链服务集团",
  contact: "杨奕泽",
  addr: "上海市浦东新区秋祥路/同发路危化品仓储基地",
  tel: "-",
  email: "-",
  web: "www.milkyway.com"
};

var RATES = null; // 加载后的数据（var 便于脚本环境注入）
var LAST = null;  // 最近一次计算结果（含 params），供导出

// ---------- 工具 ----------
const $ = id => document.getElementById(id);
const round2 = x => Math.round((x + Number.EPSILON) * 100) / 100;
const norm = s => (s == null ? "" : String(s).trim());
const normUpper = s => norm(s).toUpperCase();

const CC = new Set(["BR","MX","CA","NY","GA","TX","NJ","VA","SC","NC","FL","WA","OR","PA","MA",
  "IL","OH","MI","TN","MO","MD","BC","ON","QC","FR","DE","NL","BE","ES","IT","UK",
  "JP","KR","TW","HK","SG","AU","NZ","ZA","NG","GH","CI","CM","SN","TZ","KE","EG",
  "SA","AE","IN","PK","LK","BD","ID","MY","TH","VN","PH","US","CN"]);

function normPod(s){
  if(s == null) return "";
  s = String(s).toUpperCase().replace(/['"]/g, "");
  s = s.replace(/\s+/g, " ").trim();
  const toks = [];
  for(const t of s.split(" ")){
    if(CC.has(t)) continue;
    if(/[一-鿿]/.test(t)) continue;
    toks.push(t);
  }
  return toks.join(" ").trim();
}
function normCarrier(s){
  if(s == null) return "";
  return String(s).toUpperCase().replace(/主推/g, "").replace(/['"]/g, "").trim();
}

// ---------- 数据访问 ----------
const LOCAL = () => RATES.local_rates.rows;
const OCEAN = () => RATES.ocean_rates.rows;
const PUHUO = () => RATES.puhuo_rates.rows;
const OVERRIDES = () => RATES.customer_overrides.rows;

function localSheet(method, port, cargo){
  const specific = {}, merged = {};
  const key = r => (r.item || "") + "|" + (r.tier || "");
  for(const r of LOCAL()){
    if(r.method === method && r.cargo === cargo && r.port === port) specific[key(r)] = r;
    if(r.method === method && r.cargo === cargo && r.port === "*") merged[key(r)] = r;
  }
  return Object.values(Object.assign({}, merged, specific));
}
// ---------- 海运费常用航线记忆（localStorage）----------
const OCEAN_HIST_KEY = "mw_ocean_hist_v1";
function oceanHist(){ try{ return JSON.parse(localStorage.getItem(OCEAN_HIST_KEY) || "[]"); }catch(e){ return []; } }
function saveOceanHist(a){ try{ localStorage.setItem(OCEAN_HIST_KEY, JSON.stringify(a)); }catch(e){} }
function rememberOcean(p){
  const pod = (p.ocean_pod || "").trim();
  if(!pod) return;
  const prices = {};
  document.querySelectorAll("[name^='ocean_']").forEach(el => {
    const b = el.name.replace("ocean_", "");
    const v = parseFloat(el.value);
    if(!isNaN(v) && v > 0) prices[b] = v;
  });
  const rec = { pod, carrier: (p.ocean_carrier || "").trim(),
                validity: (p.ocean_validity || "").trim(), note: (p.ocean_note || "").trim(), prices };
  let a = oceanHist().filter(x => x.pod !== pod);
  a.unshift(rec);
  if(a.length > 20) a = a.slice(0, 20);
  saveOceanHist(a);
  renderOceanHist();
}
function renderOceanHist(){
  const sel = $("oceanHist"); if(!sel) return;
  const cur = sel.value;
  sel.innerHTML = '<option value="">（选一条历史录入）</option>';
  oceanHist().forEach((h, i) => {
    const o = document.createElement("option");
    o.value = String(i);
    const p20 = h.prices["20GP"], p40 = h.prices["40GP"] || h.prices["40HQ"];
    o.textContent = `${h.pod}｜${h.carrier || "—"}` + (p20 ? ` 20GP $${p20}` : "") + (p40 ? ` 40GP $${p40}` : "");
    sel.appendChild(o);
  });
  sel.value = cur;
}
function fillOceanHist(){
  const sel = $("oceanHist"); if(!sel || sel.value === "") return;
  const h = oceanHist()[parseInt(sel.value)];
  if(!h) return;
  $("ocean_pod").value = h.pod; $("ocean_carrier").value = h.carrier || "";
  $("ocean_validity").value = h.validity || ""; $("ocean_note").value = h.note || "";
  Object.keys(h.prices || {}).forEach(b => {
    const oc = document.querySelector('[name="ocean_' + b + '"]');
    if(oc) oc.value = h.prices[b];
  });
  schedulePreview();
}
// ---------- 客户与专属价：浏览器本机存储，叠加在 rates.json 之上 ----------
const CUST_KEY = "mw_customers_v1";
let CUST_STORE = (function(){
  try{
    const s = localStorage.getItem(CUST_KEY);
    if(s){ const j = JSON.parse(s); return { customers: j.customers || [], overrides: j.overrides || [] }; }
  }catch(e){ console.warn("客户数据读取失败", e); }
  return { customers: [], overrides: [] };
})();
function saveCustStore(){
  try{ localStorage.setItem(CUST_KEY, JSON.stringify(CUST_STORE)); }
  catch(e){ console.warn("客户数据保存失败", e); }
}
function baseCustomers(){
  return (RATES.customers.rows || []).map(c => ({
    code: c.code != null ? c.code : c.customer_code,
    name: c.name != null ? c.name : (c.customer_name || ""),
    note: c.note || "", full_card: c.full_card || 0
  }));
}
function allCustomers(){
  const map = {};
  baseCustomers().forEach(c => { map[c.code] = Object.assign({}, c, { _sys: true }); });
  CUST_STORE.customers.forEach(c => { map[c.code] = Object.assign({}, map[c.code] || {}, c, { _local: true }); });
  return Object.values(map).sort((a, b) => String(a.code).localeCompare(String(b.code)));
}
function ovKey(o){ return [o.customer_code, o.method, o.port, o.cargo, o.item].join("\u0001"); }
function allOverrides(){
  const map = {};
  (RATES.customer_overrides.rows || []).forEach(o => { map[ovKey(o)] = Object.assign({}, o, { _sys: true }); });
  CUST_STORE.overrides.forEach(o => { map[ovKey(o)] = Object.assign({}, o, { _local: true }); });
  return Object.values(map);
}
function ovSpec(o){ return (o.method === "*" ? 1 : 0) + (o.port === "*" ? 1 : 0) + (o.cargo === "*" ? 1 : 0); }
// 客户专属价：做箱方式/港口/货类均支持 * 通配，命中越具体越优先（与 db.py::customer_override 同口径）
function customerOverride(code, method, port, cargo, item){
  if(!code) return null;
  const cands = allOverrides().filter(o =>
    o.customer_code === code && o.item === item &&
    (o.method === method || o.method === "*") &&
    (o.port === port || o.port === "*") &&
    (o.cargo === cargo || o.cargo === "*"));
  if(!cands.length) return null;
  cands.sort((a, b) => ovSpec(a) - ovSpec(b));
  return cands[0];
}
// ---------- 箱型（扩展箱型无价则留空）----------
var BOXES = ["20GP", "40GP", "40HQ", "45HQ", "20TK", "40TK",
             "20RF", "40RF", "20OT", "40OT", "20FR", "40FR"];
var BOX_FIELD = { "20GP": "p20gp", "40GP": "p40gp", "40HQ": "p40hq", "45HQ": "b45hq",
                  "20TK": "b20tk", "40TK": "b40tk", "20RF": "b20rf", "40RF": "b40rf",
                  "20OT": "b20ot", "40OT": "b40ot", "20FR": "b20fr", "40FR": "b40fr" };
function boxPrice(rec, box){
  const f = BOX_FIELD[box];
  if(!f || !rec) return 0;
  return rec[f] || 0;
}
function lookupOcean(route, carrier, pod, box, is_dg){
  const rows = OCEAN().filter(r => r.route === route);
  if(!rows.length) return null;
  const podN = normPod(pod);
  let cand = rows.filter(r => normPod(r.pod) === podN);
  if(!cand.length){
    cand = rows.filter(r => podN && (podN.includes(normPod(r.pod)) || normPod(r.pod).includes(podN)));
  }
  if(!cand.length) return null;
  const carN = carrier ? normCarrier(carrier) : "";
  if(carN){
    const cc = cand.filter(r => {
      const c = normCarrier(r.carrier), cr = normCarrier(r.carrier_raw);
      return carN.includes(c) || carN.includes(cr) || c.includes(carN);
    });
    if(cc.length) cand = cc;
  } else {
    const cc = cand.filter(r => (r.carrier_raw || "").includes("主推"));
    if(cc.length) cand = cc;
  }
  const r = cand[0];
  // 箱型 → (海运费字段, IMO字段)；扩展箱型无价则留空(0)
  const OCEAN_BOX = { "20GP": ["price20", "imo20"], "40GP": ["price40gp", "imo40"],
                      "40HQ": ["price40hq", "imo40"], "45HQ": ["price45hq", "imo45"],
                      "20TK": ["price20tk", "imo20"], "40TK": ["price40tk", "imo40"] };
  const bf = OCEAN_BOX[box] || ["price40gp", "imo40"];
  const base = r[bf[0]] || 0;
  const imo = r[bf[1]] || 0;
  const rate = base + ((is_dg && imo) ? imo : 0);
  return {
    carrier: r.carrier_raw || r.carrier, pod: r.pod,
    base, imo: ((is_dg && imo) ? imo : 0), rate,
    remarks: r.remarks || "",
    note: (r.carrier_raw || "").includes("主推") ? "(主推)" : ""
  };
}
function getOceanRoutes(){ return [...new Set(OCEAN().map(r => r.route))].sort(); }
function getOceanCarriers(route){ return [...new Set(OCEAN().filter(r => r.route === route && r.carrier_raw).map(r => r.carrier_raw))].sort(); }
function getOceanPods(route){
  const seen = new Set(), out = [];
  for(const r of OCEAN()){
    if(r.route !== route || !r.pod) continue;
    const pk = normPod(r.pod);
    if(pk && !seen.has(pk)){ seen.add(pk); out.push(pk); }
  }
  return out;
}

// ============================================================
// v4 算价规则（与 Python db.py 完全一致 · 2026-09-20 用户逐条审核定稿）
// 顶层：货类（普货 / 9类 / 普危 / 高危） × 六大业务板块勾选
// ============================================================
const V4_CAT = {
  "拖车": "拖车 Trucking", "仓库": "仓库 Warehouse & Stuffing",
  "报关": "报关 Customs & Declaration", "申报": "报关 Customs & Declaration",
  "订舱": "订舱 Booking & Docs", "海运费": "订舱 Booking & Docs",
  "保险": "其他 Other", "海外": "其他 Other"
};
const V4_CAT_ORDER = ["拖车 Trucking", "仓库 Warehouse & Stuffing",
  "报关 Customs & Declaration", "订舱 Booking & Docs", "其他 Other"];

// key, 名称, 展示分组, 业务板块, 标记, 出现条件, 费率表项名, 计费单位
var V4_FEES = [
  ["T1", "拖车费（=提货费）", "拖车", "拖车", "●", "拖车", null, "车次"],
  ["T2", "洋山提箱费", "仓库", "拖车", "●", "拖车或仓库", "洋山提箱费", "Container"],
  ["T3", "洋山港附加费", "仓库", "拖车", "●", "拖车或仓库", "洋山附加费", "Container"],
  ["T4", "吊落箱费", "拖车", "拖车", "○", "普货拖车非进仓", "落箱费", "Container"],
  ["T5", "落箱堆存费", "拖车", "拖车", "○", "拖车", "堆存费", "Container/Day"],
  ["T6", "预提箱费", "拖车", "拖车", "○", "拖车", null, "Container"],

  ["W1", "仓库进门费", "仓库", "仓库", "●", "仓库", "仓库进门费", "Times"],
  ["W2", "进仓费", "仓库", "仓库", "●", "进仓内装", "进仓费", "CBM"],
  ["W3", "内装费", "仓库", "仓库", "●", "进仓内装", "内装费", "Container"],
  ["W4", "智慧装箱费", "仓库", "仓库", "●", "危品门点", "智慧装箱费", "Container"],
  ["W5", "直装费", "仓库", "仓库", "▲", "危品且订舱或仓库", "船边直装费", "Container"],
  ["W6", "加固费", "仓库", "仓库", "▲", "仓库危品或进仓", "加固费", "Container"],
  ["W7", "重箱堆存费", "仓库", "仓库", "●", "仓库危品或进仓", "重箱堆存费", "Container/Day"],

  ["C1", "报关费", "报关", "报关", "●", "报关或危品仓库", "报关费", "SET"],
  ["C2", "危申报", "申报", "报关", "●", "危品报关或仓库", "危申报", "Commodity"],
  ["C3", "海关查验服务费", "申报", "报关", "●", "仓库或报关", "海关查验服务费", "BL"],
  ["C4", "海关查验费", "申报", "报关", "●", "仓库或报关", "海关查验费", "BL"],

  ["B1", "订舱费", "订舱", "订舱", "●", "订舱", "订舱费", "Container"],
  ["B2", "THC", "订舱", "订舱", "●", "订舱", "THC", "Container"],
  ["B3", "VGM", "订舱", "订舱", "●", "订舱", "VGM", "Container"],
  ["B4", "舱单", "订舱", "订舱", "●", "订舱", "舱单", "BL"],
  ["B5", "文件费", "订舱", "订舱", "●", "订舱", "文件费", "BL"],
  ["B6", "电放费", "订舱", "订舱", "●", "订舱", "电放费", "BL"],
  ["B7", "封子费 + EDI", "订舱", "订舱", "●", "订舱", "封子费+EDI", "Container"],
  ["B8", "操作服务费 / 操作费", "订舱", "订舱", "●", "订舱", "操作服务费", "BL"],
  ["B9", "订舱取消费", "订舱", "订舱", "○", "订舱", "订舱取消费", "Container"],
  ["B10", "AMS/ACI/ENS", "海运费", "订舱", "○", "订舱", "AMS/ACI/ENS", "BL"],
  ["B11", "海运费", "海运费", "订舱", "●", "订舱", null, "Container"],
  ["B12", "IMO 附加费", "海运费", "订舱", "●", "危品订舱", null, "Container"],

  ["I1", "保险费", "保险", "保险", "●", "保险", null, "票"],
  ["O1", "海外段费用", "海外", "海外", "●", "海外", null, "-"]
];
var V4_BY_KEY = {};
V4_FEES.forEach(f => { V4_BY_KEY[f[0]] = f; });

// 费用项英文名（国外客户中英双列，国内客户仅中文）
const V4_EN = {
  "T1": "Trucking Fee (Pick-up)", "T2": "Yangshan Container Pick-up Fee",
  "T3": "Yangshan Port Surcharge", "T4": "Lift-on/Lift-off Fee",
  "T5": "Container Storage (Drop-off)", "T6": "Pre-pull Container Fee",
  "W1": "Warehouse Gate Fee", "W2": "Warehouse In-charge", "W3": "Container Stuffing",
  "W4": "Smart Loading Fee", "W5": "Direct Loading Fee", "W6": "Lashing",
  "W7": "Loaded Container Storage",
  "C1": "Customs Declaration", "C2": "DG Declaration",
  "C3": "Customs Inspection Service Charge", "C4": "Customs Inspection Fee",
  "B1": "Booking Fee", "B2": "THC", "B3": "VGM", "B4": "E-Manifest",
  "B5": "Document Fee", "B6": "Telex Release Fee", "B7": "Seal + EDI",
  "B8": "Handling Fee", "B9": "Booking Cancellation Fee", "B10": "AMS/ACI/ENS",
  "B11": "Ocean Freight", "B12": "IMO Surcharge",
  "I1": "Insurance", "O1": "Destination Charges"
};

function v4Applies(key, cargo, craft, blocks){
  const rule = V4_BY_KEY[key][5];
  const dg = (cargo !== "普货");
  const h = b => blocks.indexOf(b) >= 0;
  switch(rule){
    case "拖车": return h("拖车");
    case "拖车或仓库": return h("拖车") || h("仓库");
    case "普货拖车非进仓": return !dg && h("拖车") && craft !== "进仓内装";
    case "仓库": return h("仓库");
    case "进仓内装": return h("仓库") && craft === "进仓内装";
    case "危品门点": return h("仓库") && dg && craft === "门点做箱";
    case "危品且订舱或仓库": return dg && (h("订舱") || h("仓库"));
    case "仓库危品或进仓": return h("仓库") && (dg || craft === "进仓内装");
    case "报关或危品仓库": return h("报关") || (dg && h("仓库"));
    case "危品报关或仓库": return dg && (h("报关") || h("仓库"));
    case "仓库或报关": return h("仓库") || h("报关");
    case "订舱": return h("订舱");
    case "危品订舱": return dg && h("订舱");
    case "保险": return h("保险");
    case "海外": return h("海外");
  }
  return false;
}

function puhuoRate(name, box){
  for(const r of PUHUO()){
    if(r.fee_name === name && r.box_type === box){
      const v = parseFloat(String(r.amount).replace(/,/g, ""));
      if(!isNaN(v)) return v;
    }
  }
  return null;
}

// ---------- v4 统一算价 ----------
function buildQuote(p){
  const cargo = p.cargo || "普货", port = p.port || "外港", box = p.box || "20GP";
  const qty = parseInt(p.qty || 1) || 1;
  const dg = (cargo !== "普货");

  let blocks = (p.blocks && p.blocks.length) ? p.blocks.slice() : (p.ui_blocks || []).slice();
  blocks = blocks.map(b => b === "国外段" ? "海外" : b);
  let craft = p.craft || p.method || "";
  if(blocks.indexOf("仓库") < 0) craft = "";
  const rateSheet = p.rate_sheet || craft || "进仓内装";

  const customerType = p.customer_type || "国内";
  const fx = parseFloat(p.fx || 6.75) || 6.75;

  // ---- 汇率表（{币种: 兑USD}）：前端实时汇率优先，其次内置兜底；fx=1USD兑RMB 反推 CNY ----
  const rates = Object.assign({}, FX_FALLBACK);
  const live = (p.fx_rates && typeof p.fx_rates === "object")
    ? (p.fx_rates.rates || p.fx_rates) : null;
  if(live){
    Object.keys(live).forEach(k => {
      const f = parseFloat(live[k]);
      if(f > 0) rates[String(k).toUpperCase()] = f;
    });
  }
  if(fx >= 3 && fx <= 15) rates.CNY = rates.RMB = Math.round(1 / fx * 1e6) / 1e6;
  const toUSD = (amount, currency) => {
    let cur = (currency || "USD").toUpperCase();
    if(cur === "RMB") cur = "CNY";
    return (amount || 0) * (rates[cur] != null ? rates[cur] : 1);
  };

  const cust = p.customer_code || "";
  const cbm = parseFloat(p.cbm || 0) || 0;
  const ncomm = Math.max(1, parseInt(p.n_commodity || 1) || 1);
  const truckFee = parseFloat(p.truck_fee || p.pickup_fee || 0) || 0;
  const insurance = parseFloat(p.insurance || 0) || 0;
  const destCharges = p.dest_charges || [];
  const opt = new Set(p.opt_items || []);
  const optAmounts = p.opt_amounts || {};
  const optQty = p.opt_qty || {};

  const rows = localSheet(rateSheet, port, cargo);
  const byItem = {};
  for(const r of rows){ if(!(r.item in byItem)) byItem[r.item] = r; }

  const lines = [], notes = [];
  let localTotalRmb = 0;
  const hitItems = new Set();   // 命中客户专属价的费用项（用于报价单标注）

  function amountFor(key, itemName, per){
    if(key === "T1") return [truckFee, qty, truckFee * qty, p.pickup_addr || ""];
    if(key === "T6"){
      let v = optAmounts[key];
      v = (v === undefined || v === "") ? puhuoRate("预提箱费", box) : parseFloat(v);
      if(v == null || isNaN(v)) return [0, qty, 0, ""];
      return [v, qty, v * qty, "预提箱费（预提空箱落箱）"];
    }
    if(key === "W2"){
      const rec = byItem["进仓费"];
      if(!rec) return [0, 0, 0, ""];
      let unit = boxPrice(rec, box) || 0;
      if(cust){
        const ov = customerOverride(cust, rateSheet, port, cargo, "进仓费");
        if(ov){
          const m = { "20GP": ov.p20gp, "40GP": ov.p40gp, "40HQ": ov.p40hq };
          if(m[box] != null){ unit = m[box]; hitItems.add("进仓费"); }
        }
      }
      // 人工卸货费/拆拼单费 已并入进仓费备注（人工卸货在费率表 remark②，拆拼单费在此补充）
      const mn = (rec.remark || "") + "；拆拼单费：装箱货物超过5个品名，加收100元/个";
      if(cbm > 0) return [unit, cbm, unit * cbm, mn];
      return [unit, 0, 0, `单价 ${unit} 元/CBM，按实际立方结算；${mn}`];
    }
    if(key === "T3"){
      const rec = byItem["洋山附加费"];
      let price = rec ? (boxPrice(rec, box) || 0) : 0;
      if(!price) price = puhuoRate("洋山港附加费", box) || 0;
      return [price, qty, price * qty, (rec && rec.remark) ? rec.remark : "洋山码头额外费用"];
    }
    if(key === "T4"){
      const rec = byItem["落箱费"];
      let price = rec ? (boxPrice(rec, box) || 0) : 0;
      if(!price){
        const nm = (port === "外港") ? "吊落箱费（外高桥）" : "吊落箱费（芦潮港）";
        price = puhuoRate(nm, box);
        if(price == null) price = puhuoRate("吊落箱费", box);
        price = price || 0;
      }
      return [price, qty, price * qty, "未开港落箱（含送港）"];
    }
    if(key === "T5"){
      let v = optAmounts[key];
      v = (v === undefined || v === "") ? (box === "20GP" ? 30 : 60) : parseFloat(v);
      v = v || 0;
      return [v, 1, v, "落箱堆存费（超免堆期 元/天；免堆 3~5 天）"];
    }
    const rec = itemName ? byItem[itemName] : null;
    if(!rec){
      let v = optAmounts[key];
      if(v === undefined || v === "") return [0, qty, 0, ""];
      v = parseFloat(v) || 0;
      return [v, qty, v * qty, ""];
    }
    let price = boxPrice(rec, box) || 0;
    if(cust){
      const ov = customerOverride(cust, rateSheet, port, cargo, rec.item);
      if(ov){
        const m = { "20GP": ov.p20gp, "40GP": ov.p40gp, "40HQ": ov.p40hq };
        if(m[box] != null){ price = m[box]; hitItems.add(rec.item || itemName || key); }
      }
    }
    const pu = String(per || "").toUpperCase();
    let factor;
    if(key === "C2") factor = ncomm;
    else if(pu === "BL" || pu === "SET" || pu === "TIMES" || pu === "COMMODITY" || pu.indexOf("CBM") >= 0 || pu.indexOf("DAY") >= 0) factor = 1;
    else factor = qty;
    return [price, factor, price * factor, rec.remark || ""];
  }

  for(const f of V4_FEES){
    const key = f[0], name = f[1], grp = f[2], mk = f[4], itemName = f[6], unit = f[7];
    // 海运费 / 保险 / 海外段 由各自独立小节计算，不进本地费循环（避免重复列示）
    if(["B11", "B12", "I1", "O1"].indexOf(key) >= 0) continue;
    if(!v4Applies(key, cargo, craft, blocks)) continue;
    const cat = V4_CAT[grp];

    if(mk === "▲"){
      const r0 = amountFor(key, itemName, unit);
      notes.push({ key, item: name, category: cat, per: unit, price: r0[0],
                   remark: r0[3] || "备注项", charged: opt.has(key), optional: false });
      if(!opt.has(key)) continue;
    } else if(mk === "○" && !opt.has(key)){
      continue;
    }

    let r = amountFor(key, itemName, unit);
    let price = r[0], factor = r[1], amt = r[2], note = r[3];
    if(optQty[key] !== undefined && optQty[key] !== ""){
      factor = parseFloat(optQty[key]) || 0;
      amt = price * factor;
    }
    if(amt <= 0){
      if(key === "W2"){    // 进仓费：只给单价 + MIN，按实际立方结算
        notes.push({ key, item: name, category: cat, per: "CBM", price, factor: 0,
                     by_volume: true, remark: note || "按实际立方结算",
                     charged: false, optional: false, required: false });
        continue;
      }
      notes.push({ key, item: name, category: cat, per: unit, price, factor,
                   remark: note || (mk === "●" ? "金额待填" : "如有发生另计"),
                   charged: false, optional: mk !== "●", required: mk === "●" });
      continue;
    }
    localTotalRmb += amt;
    lines.push({ key, item: name, per: unit, price, factor, amount_rmb: amt,
                 amount_disp: amt, disp_currency: "RMB", remark: note, category: cat });
  }

  // 海运费：一律取自人工录入；公司运价表仅作参考（lookupOcean 只用于参考展示）
  let ocean = null, oceanTotal = 0;
  if(blocks.indexOf("订舱") >= 0){
    const o20 = parseFloat(p.ocean20 || 0) || 0, o40 = parseFloat(p.ocean40 || 0) || 0;
    const base = /^20/.test(box) ? o20 : o40;
    ocean = { carrier: (p.ocean_carrier || "").trim(), pod: (p.ocean_pod || "").trim(),
              base, imo: 0, rate: base,
              validity: (p.ocean_validity || "").trim(),
              remarks: (p.ocean_note || "").trim(), note: "" };
    oceanTotal = base * qty;
  }
  // ---- 保费 = 货值(按币种折算USD) × 费率% + 操作费；未填货值时退回「手填保费」 ----
  let insUsd = 0, insDetail = null;
  if(blocks.indexOf("保险") >= 0){
    const ival = parseFloat(p.insured_value || 0) || 0;
    const iccy = (p.insured_currency || "USD").toUpperCase();
    const irate = parseFloat(p.insurance_rate || 0) || 0;
    const iop = parseFloat(p.insurance_op_fee || 0) || 0;
    if(ival > 0 && irate > 0){
      const ivalUsd = toUSD(ival, iccy);
      const premium = ivalUsd * irate / 100;
      insUsd = premium + iop;
      insDetail = { insured_value: ival, insured_currency: iccy,
                    insured_value_usd: round2(ivalUsd), rate_pct: irate,
                    premium: round2(premium), op_fee: iop,
                    fx_used: (rates[iccy] != null ? rates[iccy] : 1) };
    } else {
      insUsd = insurance;
      if(iop){ insUsd += iop; insDetail = { op_fee: iop, premium: insurance, manual: true }; }
    }
  }
  const destLines = [];
  let destTotal = 0;
  if(blocks.indexOf("海外") >= 0){
    for(const d of destCharges){
      const amt = parseFloat(d.amount || 0) || 0;
      const cur = (d.currency || "USD").toUpperCase();
      const amtUsd = round2(toUSD(amt, cur));
      let note = "";
      if(cur !== "USD") note = cur + " " + amt + " × " + (Math.round((rates[cur] != null ? rates[cur] : 1) * 1e4) / 1e4);
      destLines.push({ item: d.item || "", amount: amtUsd, currency: "USD",
                       orig_amount: amt, orig_currency: cur, fx_note: note });
      destTotal += amtUsd;
    }
  }

  let localTotalDisp, localCur, grandDisp, grandCur;
  if(customerType === "国外"){
    for(const l of lines){ l.amount_disp = Math.round(l.amount_rmb / fx * 100) / 100; l.disp_currency = "USD"; }
    localTotalDisp = Math.round(localTotalRmb / fx * 100) / 100;
    localCur = "USD";
    grandDisp = Math.round((localTotalDisp + oceanTotal + insUsd + destTotal) * 100) / 100;
    grandCur = "USD";
  } else {
    localTotalDisp = localTotalRmb; localCur = "RMB";
    if(blocks.indexOf("订舱") >= 0 || blocks.indexOf("保险") >= 0 || blocks.indexOf("海外") >= 0){
      grandDisp = null; grandCur = "混合(RMB+USD)";
    } else { grandDisp = localTotalDisp; grandCur = "RMB"; }
  }

  const grp = {};
  V4_CAT_ORDER.forEach(k => { grp[k] = { disp: 0, lines: [] }; });
  for(const l of lines){ grp[l.category].disp += l.amount_disp; grp[l.category].lines.push(l); }
  const groups = V4_CAT_ORDER.filter(k => grp[k].lines.length).map(k => [k, grp[k].disp, grp[k].lines]);

  let methodDisp;
  if(blocks.indexOf("仓库") >= 0) methodDisp = craft || "进仓内装";
  else if(blocks.indexOf("拖车") >= 0) methodDisp = "仅拖车（客户自装）";
  else methodDisp = "不适用";

  const breakdown = [];
  if(lines.length || blocks.indexOf("仓库") >= 0 || blocks.indexOf("拖车") >= 0 || blocks.indexOf("报关") >= 0)
    breakdown.push({ key: "local", label: "本地费 Local Charges", amount: localTotalDisp, currency: localCur });
  if(ocean) breakdown.push({ key: "ocean", label: "海运费 Ocean Freight", amount: oceanTotal, currency: "USD" });
  if(blocks.indexOf("保险") >= 0) breakdown.push({ key: "insurance", label: "保险费 Insurance", amount: insUsd, currency: "USD" });
  if(blocks.indexOf("海外") >= 0) breakdown.push({ key: "dest", label: "海外段 Overseas Charges", amount: destTotal, currency: "USD" });

  return {
    method: rateSheet, method_disp: methodDisp, port, cargo, box, qty,
    customer_type: customerType, fx, is_dg: dg,
    customer_code: cust,
    override_items: Array.from(hitItems).sort(), has_override: hitItems.size > 0,
    pickup_addr: p.pickup_addr || "", delivery_addr: p.delivery_addr || "",
    blocks: blocks.slice().sort(), craft, cbm, n_commodity: ncomm,
    inc: { blocks, craft, rate_sheet: rateSheet },
    local: { currency: localCur, lines, groups, notes, total: localTotalDisp },
    ocean: ocean ? { currency: "USD", carrier: ocean.carrier, pod: ocean.pod, base: ocean.base,
                     imo: ocean.imo, rate: ocean.rate, total: oceanTotal,
                     validity: ocean.validity || "",
                     remarks: ocean.remarks, note: ocean.note || "" } : null,
    insurance: (blocks.indexOf("保险") >= 0) ? Object.assign({ amount: round2(insUsd), currency: "USD" }, insDetail || {}) : null,
    dest: (blocks.indexOf("海外") >= 0) ? { lines: destLines, total_rmb: 0, total_usd: destTotal, total_disp: destTotal } : null,
    grand_breakdown: breakdown, grand_total_disp: grandDisp, grand_currency: grandCur
  };
}

// 兼容旧入口
function buildPuhuoQuote(p){ const q = Object.assign({}, p); if(!q.cargo) q.cargo = "普货"; return buildQuote(q); }

// ---------- 表单参数收集 ----------
function collectParams(){
  const q = name => document.querySelector(`[name="${name}"]`);
  const checked = name => [...document.querySelectorAll(`[name="${name}"]:checked`)].map(e => e.value);
  const numOf = name => { const e = q(name); return e ? e.value : ""; };
  const flt = (name, d) => { const v = parseFloat(numOf(name)); return isNaN(v) ? d : v; };

  const dest = [];
  document.querySelectorAll("#destTbl tr").forEach(tr => {
    const it = tr.querySelector('[name="dest_item"]');
    const am = tr.querySelector('[name="dest_amount"]');
    const cu = tr.querySelector('[name="dest_cur"]');
    if(it && am && it.value && am.value){
      dest.push({ item: it.value.trim(), amount: parseFloat(am.value) || 0, currency: cu ? cu.value : "USD" });
    }
  });

  let opt = checked("opt_items");
  if(!opt.length){
    const legacy = { "预提箱费": "T6", "吊落箱费": "T4" };
    opt = checked("puhuo_selected").filter(s => legacy[s]).map(s => legacy[s]);
  }
  const optQty = {};
  ["T5", "W7"].forEach(k => { const v = numOf("opt_qty_" + k); if(v !== "" && v != null) optQty[k] = parseFloat(v); });

  // ---- 箱型方案（多箱型并列）：勾选的箱型 → [{box, qty, ocean, truck_fee}] ----
  const boxPlans = [];
  document.querySelectorAll(".boxrow input[type=checkbox]").forEach(cb => {
    if(!cb.checked) return;
    const b = cb.name.replace("boxsel_", "");
    const qt = parseInt((document.querySelector('[name="qty_' + b + '"]') || {}).value || 1) || 1;
    const oc = document.querySelector('[name="ocean_' + b + '"]');
    const tf = document.querySelector('[name="truck_fee_' + b + '"]');
    boxPlans.push({ box: b, qty: Math.max(1, qt), ocean: parseFloat((oc || {}).value || 0) || 0,
                    truck_fee: parseFloat((tf || {}).value || 0) || 0 });
  });

  return {
    blocks: checked("blocks"),
    craft: q("craft") ? q("craft").value : (q("method") ? q("method").value : "进仓内装"),
    port: q("port").value,
    cargo: q("cargo").value,
    box_plans: boxPlans,
    cbm: flt("cbm", 0),
    n_commodity: parseInt(numOf("n_commodity") || 1) || 1,
    truck_fee: (boxPlans[0] ? boxPlans[0].truck_fee : 0),   // 兼容单箱路径：取第一箱型的拖车费
    customer_code: (q("customer_code").value || "").trim(),
    customer_name: q("customer_name") ? q("customer_name").value.trim() : "",
    customer_type: q("customer_type").value,
    fx: flt("fx", 6.75),
    fx_rates: (() => { try{ return JSON.parse(numOf("fx_rates") || "{}"); }catch(e){ return {}; } })(),
    // 运价表参考查询（不计入报价单）
    route: q("route") ? q("route").value : "",
    carrier: q("carrier") ? q("carrier").value : "",
    pod: q("pod") ? q("pod").value : "",
    // 海运费人工录入（进报价单）
    ocean_pod: q("ocean_pod") ? q("ocean_pod").value.trim() : "",
    ocean_carrier: q("ocean_carrier") ? q("ocean_carrier").value.trim() : "",
    ocean_validity: q("ocean_validity") ? q("ocean_validity").value.trim() : "",
    ocean_note: q("ocean_note") ? q("ocean_note").value.trim() : "",
    pickup_addr: q("pickup_addr").value,
    delivery_addr: q("delivery_addr").value,
    insurance: flt("insurance", 0),
    insured_value: flt("insured_value", 0),
    insured_currency: q("insured_currency") ? q("insured_currency").value : "USD",
    insurance_rate: flt("insurance_rate", 0),
    insurance_op_fee: flt("insurance_op_fee", 0),
    // 危险品 UN 分类（记录在案，供后续核验）
    un_no: (($("unNo") || {}).value || "").trim(),
    un_classes: [...document.querySelectorAll(".uncls:checked")].map(x => x.value),
    un_pg: (($("unPg") || {}).value || ""),
    un_flags: [...document.querySelectorAll(".dgflag:checked")].map(x => x.value),
    dest_charges: dest,
    opt_items: opt,
    opt_qty: optQty
  };
}

function compute(){
  const p = collectParams();
  if(p.cargo === "储能柜"){
    return { special: true, msg: "储能柜（特种货）我司暂不自动报价，请转专项业务确认。" };
  }
  const res = buildQuotePlans(p);
  return { special: false, params: p, res };
}

// ---------- 预览渲染 ----------
function esc(s){ return (s == null ? "" : String(s)).replace(/[&<>]/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;" }[c])); }
function fmt(n){ return (n == null ? "" : Number(n).toLocaleString("zh-CN", { minimumFractionDigits: 2, maximumFractionDigits: 2 })); }

// ============================================================
// 多箱型并列 + 汇率 + 保费 + 客户（web 版）
// ============================================================
const CCYS = ["USD","CNY","EUR","GBP","JPY","HKD","SGD","AUD","CAD","CHF","TWD","KRW",
              "MYR","THB","VND","IDR","PHP","INR","AED","SAR","ZAR","BRL","MXN","TRY","EGP","NGN"];

function normPlans(p){
  const out=[];
  if(Array.isArray(p.box_plans) && p.box_plans.length){
    p.box_plans.forEach(x=>{
      if(x && x.box) out.push({ box:String(x.box), qty:Math.max(1, parseInt(x.qty||1)||1),
                                ocean:parseFloat(x.ocean||0)||0 });
    });
  }
  if(!out.length){
    const b=p.box||"20GP";
    out.push({ box:b, qty:Math.max(1, parseInt(p.qty||1)||1),
               ocean:parseFloat(/^20/.test(b)?(p.ocean20||0):(p.ocean40||0))||0 });
  }
  return out;
}
function mergeRowsRs(results, field){
  const n=results.length, order=[], map={};
  results.forEach((r,ri)=>{
    ((r.local||{})[field]||[]).forEach(l=>{
      const k=l.key||l.item;
      if(!map[k]){
        map[k]={ key:k, item:l.item, per:l.per||"", category:l.category||"", remark:l.remark||"",
                 amounts:new Array(n).fill(0), factors:new Array(n).fill(0), prices:new Array(n).fill(0),
                 charged:l.charged, optional:l.optional, required:l.required, by_volume:l.by_volume,
                 disp_currency:l.disp_currency||"RMB" };
        order.push(k);
      }
      const g=map[k];
      g.amounts[ri]=Math.round(parseFloat(l.amount_disp||l.amount||0)*100)/100;
      g.factors[ri]=l.factor||0; g.prices[ri]=l.price||0;
      if(!g.remark && l.remark) g.remark=l.remark;
    });
  });
  return order.map(k=>map[k]);
}
function buildQuotePlans(p){
  const plans=normPlans(p);
  const results=plans.map(pl=>{
    const pp=Object.assign({},p);
    pp.box=pl.box; pp.qty=pl.qty;
    pp.ocean20 = /^20/.test(pl.box) ? pl.ocean : 0;
    pp.ocean40 = /^20/.test(pl.box) ? 0 : pl.ocean;
    if(pl.truck_fee != null) pp.truck_fee = pl.truck_fee;
    return buildQuote(pp);
  });
  const n=results.length, base=results[0];
  const lines=mergeRowsRs(results,"lines"), notes=mergeRowsRs(results,"notes");
  const groups=[];
  V4_CAT_ORDER.forEach(cat=>{
    const sub=lines.filter(x=>x.category===cat);
    if(sub.length){
      const totals=[];
      for(let i=0;i<n;i++) totals.push(Math.round(sub.reduce((s,x)=>s+(x.amounts[i]||0),0)*100)/100);
      groups.push([cat, totals, sub]);
    }
  });
  const o=base.ocean;
  const ocean = o ? { currency:"USD", carrier:o.carrier, pod:o.pod,
                      validity:o.validity||"", remarks:o.remarks||"",
                      base:plans[0].ocean, rate:plans[0].ocean,
                      base_list:plans.map(x=>x.ocean),
                      totals:plans.map(x=>Math.round(x.ocean*x.qty*100)/100),
                      amounts:plans.map(x=>Math.round(x.ocean*x.qty*100)/100),
                      total:Math.round(plans[0].ocean*plans[0].qty*100)/100 } : null;
  const localTotals=results.map(r=>r.local.total);
  const breakdown=[];
  if(lines.length) breakdown.push({ key:"local", label:"本地费 Local Charges", amounts:localTotals, currency:base.local.currency });
  if(ocean) breakdown.push({ key:"ocean", label:"海运费 Ocean Freight", amounts:ocean.totals, currency:"USD" });
  if(base.insurance) breakdown.push({ key:"insurance", label:"保险费 Insurance", amounts:new Array(n).fill(base.insurance.amount), currency:"USD" });
  if(base.dest) breakdown.push({ key:"dest", label:"海外段 Overseas Charges", amounts:new Array(n).fill(base.dest.total_usd), currency:"USD" });
  return {
    multi: n>1, plans: plans, columns: plans.map(x=>x.box+" × "+x.qty),
    method: base.method, method_disp: base.method_disp, port: base.port, cargo: base.cargo,
    customer_type: base.customer_type, fx: base.fx, is_dg: base.is_dg,
    customer_code: base.customer_code || "",
    override_items: base.override_items || [], has_override: base.has_override || false,
    blocks: base.blocks, craft: base.craft,
    pickup_addr: base.pickup_addr, delivery_addr: base.delivery_addr,
    local: { currency: base.local.currency, rows: lines, lines: lines, notes: notes,
             groups: groups, totals: localTotals, total: localTotals[0] },
    ocean: ocean, insurance: base.insurance, dest: base.dest,
    grand_breakdown: breakdown, grand_total_disp: null,
    grand_currency: (ocean ? "混合(RMB+USD)" : base.local.currency)
  };
}

// ---------- 汇率 ----------
let FX = { rates:{}, source:"", updated:"" };
function renderFxBar(){
  const bar=$("fxBar"); if(!bar) return;
  const ks=["USD","EUR","CNY","GBP","HKD","SGD","JPY","AUD"];
  const line=ks.filter(k=>FX.rates[k]).map(k=>"1 "+k+" = "+Number(FX.rates[k]).toFixed(4)).join(" ｜ ");
  bar.innerHTML='<div class=pv-line><span><b>实时汇率（1 单位 = ? USD）</b> <span class=mut>'+esc(line)+'</span></span>'
    +'<span class=v><button type=button class="sm" id=btnFx>刷新</button> <button type=button class="sm" id=btnFxEdit>手动改</button></span></div>'
    +'<div class=mut style="margin-top:4px">来源 '+(FX.source||"内置兜底")+'，更新于 '+(FX.updated||"—")+'</div>'
    +'<div id=fxEdit hidden style="margin-top:8px">'+fxEditHtml()+'</div>';
  $("btnFx").addEventListener("click", ()=>loadFx(true));
  $("btnFxEdit").addEventListener("click", ()=>{ const e=$("fxEdit"); e.hidden=!e.hidden; });
  const tb=$("fxEditTbl");
  if(tb) tb.addEventListener("change", ev=>{
    const t=ev.target;
    if(t && t.name && t.name.indexOf("fx_")===0){
      const k=t.name.slice(3), v=parseFloat(t.value);
      if(v>0){ FX.rates[k]=v; FX.source="手动"; renderFxBar(); calcIns(); schedulePreview(); }
    }
  });
  const hid=$("fxRatesInput"); if(hid) hid.value=JSON.stringify(FX.rates);
}
function fxEditHtml(){
  let h='<table class=fxtable><tr><th>币种</th><th>1 单位 = ? USD</th></tr><tbody id=fxEditTbl>';
  CCYS.forEach(c=>{ h+='<tr><td>'+c+'</td><td><input name="fx_'+c+'" type=number step=0.0001 value="'+(FX.rates[c]||"")+'" style="padding:3px 6px;width:120px"></td></tr>'; });
  return h+"</tbody></table>";
}
const FX_FALLBACK = { USD:1, CNY:0.150319, EUR:1.0894, GBP:1.30482, JPY:0.006264, HKD:0.127675, SGD:0.774234, AUD:0.66107, CAD:0.700378, CHF:1.19021, TWD:0.031, KRW:0.000751, MYR:0.242424,
  THB:0.029503, VND:4e-05, IDR:5.4e-05, PHP:0.015686, INR:0.010833, AED:0.272, SAR:0.267, ZAR:0.057303, BRL:0.179879, MXN:0.050764, TRY:0.01968, EGP:0.021, NGN:0.00065 };
async function loadFx(force){
  try{
    const r=await fetch("/api/fx", {cache:"no-store"});
    if(r.ok){ const j=await r.json();
      if(j && j.rates && j.ok){ FX={rates:j.rates, source:j.source, updated:j.updated}; renderFxBar(); calcIns(); schedulePreview(); return; } }
  }catch(e){}
  const urls=["https://open.er-api.com/v6/latest/USD","https://api.frankfurter.app/latest?from=USD"];
  for(const u of urls){
    try{
      const r=await fetch(u); const j=await r.json();
      if(j && j.rates){
        const rr={USD:1};
        Object.keys(j.rates).forEach(k=>{ const f=parseFloat(j.rates[k]); if(f>0 && CCYS.indexOf(k)>=0) rr[k]=+(1/f).toFixed(6); });
        if(rr.CNY) rr.RMB=rr.CNY;
        FX={ rates:rr, source:(u.indexOf("er-api")>=0?"open.er-api.com":"frankfurter.app"),
             updated:new Date().toLocaleString("zh-CN",{hour12:false}).slice(0,16) };
        try{ localStorage.setItem("quote_fx_v1", JSON.stringify(FX)); }catch(e){}
        renderFxBar(); calcIns(); schedulePreview(); return;
      }
    }catch(e){}
  }
  try{
    const c=JSON.parse(localStorage.getItem("quote_fx_v1")||"null");
    if(c && c.rates){ FX=c; renderFxBar(); calcIns(); schedulePreview(); return; }
  }catch(e){}
  FX={ rates:FX_FALLBACK, source:"内置兜底", updated:"" };
  renderFxBar(); calcIns(); schedulePreview();
}

// ---------- 保费试算 ----------
function calcIns(){
  const el=$("insCalc"); if(!el) return;
  const v=parseFloat(($("insuredValue")||{}).value||0)||0;
  const c=$("insuredCcy")?$("insuredCcy").value:"USD";
  const r=parseFloat(($("insRate")||{}).value||0)||0;
  const op=parseFloat(($("insOp")||{}).value||0)||0;
  if(!v || !r){ el.textContent = op ? ("保费 = 手填保费 + 操作费 "+op+" USD") : ""; return; }
  const rate=FX.rates[c]||1;
  const usd=v*rate, prem=usd*r/100;
  el.textContent="试算："+v+" "+c+" → "+usd.toFixed(2)+" USD × "+r+"% = "+prem.toFixed(2)+" USD"+(op?(" + 操作费 "+op+" = "+(prem+op).toFixed(2)+" USD"):"");
}

// ---------- 箱型方案 / 客户 ----------
function boxselOf(){
  return Array.prototype.slice.call(document.querySelectorAll(".boxrow input[type=checkbox]"))
    .filter(c=>c.checked).map(c=>c.name.replace("boxsel_",""));
}
function syncBoxes(){
  document.querySelectorAll(".boxrow").forEach(row=>{
    const cb=row.querySelector("input[type=checkbox]");
    row.classList.toggle("on", cb.checked);
  });
  // 拖车运费按箱型分列（与海运费同样交互）
  const tg=$("truckGrid");
  if(tg){
    const old={};
    tg.querySelectorAll("input").forEach(i=>{ old[i.name]=i.value; });
    tg.innerHTML="";
    boxselOf().forEach(b=>{
      const d=document.createElement("div");
      d.innerHTML='<label>拖车运费 '+b+' (RMB/车)</label><input name="truck_fee_'+b+'" type=number step=0.01 value="'+(old["truck_fee_"+b]||"")+'">';
      tg.appendChild(d);
    });
  }
  const g=$("oceanGrid"); if(!g) return;
  const old={};
  g.querySelectorAll("input").forEach(i=>{ old[i.name]=i.value; });
  g.innerHTML="";
  boxselOf().forEach(b=>{
    const d=document.createElement("div");
    d.innerHTML='<label>海运费 '+b+' (USD)</label><input name="ocean_'+b+'" type=number step=0.01 value="'+(old["ocean_"+b]||"")+'">';
    g.appendChild(d);
  });
}
function syncCust(){
  const code=($("custCode")?$("custCode").value:"").trim();
  const map={};
  allCustomers().forEach(c=>{ map[c.code] = c.name; });
  if(code && map[code] && $("custName") && !($("custName").value||"").trim()) $("custName").value=map[code];
  const osel = $("ovCust");
  if(osel && code && allCustomers().some(c=>c.code===code) && osel.value !== code){
    osel.value = code; renderOvBox();
  }
}
function fillCustList(){
  const dl=$("custList"); if(!dl) return;
  dl.innerHTML="";
  allCustomers().forEach(c=>{
    const o=document.createElement("option");
    o.value=c.code; o.textContent=c.code+" ｜ "+(c.name||"");
    dl.appendChild(o);
  });
}

// ---------- 客户管理面板（客户列表 / 专属价 / 模板导入 / 备份）----------
function custMsg(html, bad){
  const el = $("custMsgs");
  if(el) el.innerHTML = html ? `<div class="cmsg${bad ? " bad" : ""}">${html}</div>` : "";
}
function upsertLocalOverride(o){
  const k = ovKey(o);
  CUST_STORE.overrides = CUST_STORE.overrides.filter(x => ovKey(x) !== k);
  CUST_STORE.overrides.push(o);
}
function removeLocalOverride(o){
  const k = ovKey(o);
  CUST_STORE.overrides = CUST_STORE.overrides.filter(x => ovKey(x) !== k);
}
function custRefresh(repaint){
  saveCustStore();
  renderCustPanel();
  fillCustList();
  if(repaint !== false) schedulePreview();
}
function ovRow(o){
  const dis = o._sys ? " disabled" : "";
  const txt = v => esc(v == null ? "" : v);
  const num = v => (v == null || v === "" ? "" : v);
  return `<tr data-k="${esc(ovKey(o))}" data-sys="${o._sys ? 1 : 0}">
    <td><input class=mini data-f=method value="${txt(o.method)}"${dis}></td>
    <td><input class=mini data-f=port value="${txt(o.port)}"${dis}></td>
    <td><input class=mini data-f=cargo value="${txt(o.cargo)}"${dis}></td>
    <td><input class=mini data-f=item value="${txt(o.item)}" list=itemList${dis}></td>
    <td><input class="mini num" data-f=p20gp value="${num(o.p20gp)}"${dis}></td>
    <td><input class="mini num" data-f=p40gp value="${num(o.p40gp)}"${dis}></td>
    <td><input class="mini num" data-f=p40hq value="${num(o.p40hq)}"${dis}></td>
    <td><input class=mini data-f=note value="${txt(o.note)}"${dis}></td>
    <td>${o._sys ? '<span class=tag-sys>内置</span>' : '<button type=button class=sm data-act=ovdel>删</button>'}</td>
  </tr>`;
}
function renderOvBox(){
  const box = $("ovBox"); if(!box) return;
  const code = $("ovCust") ? $("ovCust").value : "";
  if(!code){ box.innerHTML = '<div class=mut>先在上面选一个客户。</div>'; return; }
  const rows = allOverrides().filter(o => o.customer_code === code);
  if(!rows.length){
    box.innerHTML = '<div class=mut>该客户暂无专属价。点「+ 添加一行专属价」录入 —— 只填需要改的项目即可，留空的价格表示不覆盖、仍走基价。</div>';
    return;
  }
  box.innerHTML = `<table class=fxtable>
    <thead><tr><th style="width:92px">做箱方式</th><th style="width:70px">港口</th><th style="width:70px">货类</th><th>费用项</th>
      <th style="width:72px">20GP</th><th style="width:72px">40GP</th><th style="width:72px">40HQ</th><th>备注</th><th style="width:56px"></th></tr></thead>
    <tbody>${rows.map(ovRow).join("")}</tbody></table>
    <div class=mut style="margin-top:8px">做箱方式 / 港口 / 货类 填 <b>*</b> 表示不限；命中越具体的行越优先。改完自动重算报价。</div>`;
}
function renderCustPanel(){
  const list = allCustomers();
  const sel = $("ovCust");
  if(sel){
    const keep = sel.value;
    sel.innerHTML = list.map(c => `<option value="${esc(c.code)}">${esc(c.code)}${c.name ? " ｜ " + esc(c.name) : ""}</option>`).join("")
      || '<option value="">（暂无客户）</option>';
    if(keep && list.some(c => c.code === keep)) sel.value = keep;
  }
  const tb = $("custRows");
  if(tb){
    const ovs = allOverrides();
    tb.innerHTML = list.map(c => {
      const n = ovs.filter(o => o.customer_code === c.code).length;
      return `<tr data-code="${esc(c.code)}">
        <td><b>${esc(c.code)}</b>${c._sys ? ' <span class=tag-sys>内置</span>' : ''}</td>
        <td><input class=mini data-f=name value="${esc(c.name || "")}"></td>
        <td>${n}</td>
        <td><input class=mini data-f=note value="${esc(c.note || "")}"></td>
        <td><button type=button class=sm data-act=del>删除</button></td>
      </tr>`;
    }).join("") || '<tr><td colspan=5 class=mut>还没有客户 —— 用下面的表单添加，或点「导入模板」批量录入。</td></tr>';
  }
  const dl = $("itemList");
  if(dl && !dl.dataset.done){
    const items = {};
    LOCAL().forEach(r => { if(r.item) items[r.item] = 1; });
    dl.innerHTML = Object.keys(items).sort().map(v => `<option value="${esc(v)}"></option>`).join("");
    dl.dataset.done = "1";
  }
  renderOvBox();
}
function tplSheet(wb, ...names){
  for(const n of names){ const s = wb.getWorksheet(n); if(s) return s; }
  const head = names[0] ? String(names[0]).slice(0, 1) : "";
  return wb.worksheets.find(w => String(w.name).indexOf(head) === 0) || null;
}
const tplTxt = v => {
  if(v == null) return "";
  if(typeof v === "object"){
    if(v.richText) return v.richText.map(t => t.text).join("");
    if(v.text != null) return String(v.text);
    if(v.result != null) return String(v.result);
    return "";
  }
  return String(v);
};
const tplNum = v => {
  if(v == null || v === "") return null;
  if(typeof v === "number") return v;
  if(typeof v === "object" && typeof v.result === "number") return v.result;
  const n = parseFloat(tplTxt(v).replace(/[^\d.\-]/g, ""));
  return isNaN(n) ? null : n;
};
async function importCustTemplate(file){
  try{
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await file.arrayBuffer());
    const ws1 = tplSheet(wb, "① 客户清单", "客户清单");
    const ws2 = tplSheet(wb, "② 专属价明细", "专属价明细");
    if(!ws1 && !ws2){ custMsg("没找到「客户清单 / 专属价明细」工作表，请用「下载客户专属价模板」里的表填写。", true); return; }
    const errs = [], items = {}, codes = {}, newCust = [], newOv = [];
    LOCAL().forEach(r => { if(r.item) items[r.item] = 1; });
    if(ws1){
      for(let r = 2; r <= ws1.rowCount; r++){
        const code = tplTxt(ws1.getCell(r, 1).value).trim();
        if(!code) continue;
        const name = tplTxt(ws1.getCell(r, 2).value).trim();
        const note = tplTxt(ws1.getCell(r, 3).value).trim();
        if(note.indexOf("示例行") >= 0) continue;
        if(codes[code]){ errs.push(`客户清单第 ${r} 行：客户代码 ${code} 重复，已跳过`); continue; }
        codes[code] = 1;
        newCust.push({ code, name, note });
      }
    }
    if(ws2){
      for(let r = 2; r <= ws2.rowCount; r++){
        const g = c => tplTxt(ws2.getCell(r, c).value).trim();
        const code = g(1);
        if(!code) continue;
        const method = g(2) || "*", port = g(3) || "*", cargo = g(4) || "*", item = g(5), note = g(9);
        if(note.indexOf("示例行") >= 0) continue;
        if(!item){ errs.push(`专属价第 ${r} 行：没填费用项，已跳过`); continue; }
        if(!items[item]) errs.push(`专属价第 ${r} 行：费用项「${item}」不在费率表里，已按自定义项导入（请核对）`);
        const p20 = tplNum(ws2.getCell(r, 6).value), p40 = tplNum(ws2.getCell(r, 7).value), p40hq = tplNum(ws2.getCell(r, 8).value);
        if(p20 == null && p40 == null && p40hq == null){ errs.push(`专属价第 ${r} 行：三个箱型价格都空着，这行不生效，已跳过`); continue; }
        if(!codes[code]){ codes[code] = 1; newCust.push({ code, name: "", note: "由专属价明细自动创建" }); }
        newOv.push({ customer_code: code, method, port, cargo, item, p20gp: p20, p40gp: p40, p40hq: p40hq, note });
      }
    }
    newCust.forEach(c => {
      const old = CUST_STORE.customers.find(x => x.code === c.code);
      CUST_STORE.customers = CUST_STORE.customers.filter(x => x.code !== c.code);
      CUST_STORE.customers.push(Object.assign({}, old || {}, c));
    });
    const touched = {};
    newOv.forEach(o => { touched[o.customer_code] = 1; });
    CUST_STORE.overrides = CUST_STORE.overrides.filter(o => !touched[o.customer_code]);
    newOv.forEach(o => upsertLocalOverride(o));
    custRefresh();
    let msg = `导入完成：客户 <b>${newCust.length}</b> 个、专属价 <b>${newOv.length}</b> 行。`;
    if(errs.length) msg += `<ul>${errs.map(e => `<li>${esc(e)}</li>`).join("")}</ul>`;
    custMsg(msg, false);
  }catch(e){
    custMsg("模板解析失败：" + esc(e && e.message ? e.message : String(e)), true);
  }
}
function todayStr(){
  const d = new Date(), p = n => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}
function exportCustBackup(){
  const data = { version: 1, exported_at: new Date().toISOString(),
                 customers: CUST_STORE.customers, overrides: CUST_STORE.overrides };
  const blob = new Blob([JSON.stringify(data, null, 2)], { type: "application/json" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "客户资料备份_" + todayStr() + ".json";
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  custMsg(`已导出备份：客户 <b>${CUST_STORE.customers.length}</b> 个、专属价 <b>${CUST_STORE.overrides.length}</b> 行。`);
}
async function importCustBackup(file){
  try{
    const j = JSON.parse(await file.text());
    const cust = j.customers || [], ov = j.overrides || [];
    if(!confirm(`将用备份替换本机客户资料：客户 ${cust.length} 个、专属价 ${ov.length} 行。继续？`)) return;
    CUST_STORE = { customers: cust, overrides: ov };
    custRefresh();
    custMsg(`备份已恢复：客户 <b>${cust.length}</b> 个、专属价 <b>${ov.length}</b> 行。`);
  }catch(e){
    custMsg("备份文件读取失败：" + esc(e && e.message ? e.message : String(e)), true);
  }
}
function bindCustPanel(){
  const on = (id, ev, fn) => { const el = $(id); if(el) el.addEventListener(ev, fn); };
  const ovParts = tr => {
    const p = tr.dataset.k.split("\u0001");
    return { customer_code: p[0], method: p[1], port: p[2], cargo: p[3], item: p[4] };
  };
  on("custAdd", "click", () => {
    const code = ($("custNewCode").value || "").trim();
    if(!code){ custMsg("客户代码必填。", true); return; }
    const rec = { code, name: ($("custNewName").value || "").trim(), note: ($("custNewNote").value || "").trim() };
    CUST_STORE.customers = CUST_STORE.customers.filter(c => c.code !== code);
    CUST_STORE.customers.push(rec);
    $("custNewCode").value = ""; $("custNewName").value = ""; $("custNewNote").value = "";
    custRefresh();
    custMsg(`客户 <b>${esc(code)}</b> 已保存。在「客户专属价」里选它，即可录入专属价。`);
  });
  on("custRows", "input", e => {
    const tr = e.target.closest("tr"); if(!tr) return;
    const code = tr.dataset.code, f = e.target.dataset.f;
    if(!code || !f) return;
    const cur = allCustomers().find(c => c.code === code) || { code };
    const rec = { code, name: cur.name || "", note: cur.note || "" };
    rec[f] = e.target.value;
    CUST_STORE.customers = CUST_STORE.customers.filter(c => c.code !== code);
    CUST_STORE.customers.push(rec);
    saveCustStore();
    fillCustList();
  });
  on("custRows", "click", e => {
    const btn = e.target.closest("button[data-act=del]"); if(!btn) return;
    const code = e.target.closest("tr").dataset.code;
    if(!confirm(`删除客户 ${code}？其专属价会一并删除。`)) return;
    CUST_STORE.customers = CUST_STORE.customers.filter(c => c.code !== code);
    CUST_STORE.overrides = CUST_STORE.overrides.filter(o => o.customer_code !== code);
    custRefresh();
    custMsg(`客户 <b>${esc(code)}</b> 已删除。`);
  });
  on("ovCust", "change", () => renderOvBox());
  on("ovAdd", "click", () => {
    const code = $("ovCust") ? $("ovCust").value : "";
    if(!code){ custMsg("先在「选择客户」里选一个客户。", true); return; }
    upsertLocalOverride({ customer_code: code, method: "*", port: "*", cargo: "*",
                          item: "", p20gp: null, p40gp: null, p40hq: null, note: "" });
    custRefresh(false);
    renderOvBox();
    custMsg("已加一行：填好 做箱方式 / 港口 / 货类 / 费用项 与价格即可（* = 不限，价格留空 = 不覆盖）。");
  });
  on("ovBox", "change", e => {
    const tr = e.target.closest("tr"); if(!tr || tr.dataset.sys === "1") return;
    const f = e.target.dataset.f; if(!f) return;
    const old = ovParts(tr);
    const src = allOverrides().find(o => ovKey(o) === tr.dataset.k) || {};
    let val = e.target.value;
    if(["p20gp", "p40gp", "p40hq"].indexOf(f) >= 0){
      val = String(val).trim() === "" ? null : (parseFloat(val) || 0);
    }else{
      val = String(val).trim();
    }
    const cur = Object.assign({}, old, { note: src.note || "" }, { [f]: val });
    removeLocalOverride(old);
    upsertLocalOverride(cur);
    custRefresh();
    renderOvBox();
  });
  on("ovBox", "click", e => {
    const btn = e.target.closest("button[data-act=ovdel]"); if(!btn) return;
    removeLocalOverride(ovParts(e.target.closest("tr")));
    custRefresh();
    custMsg("已删除该行专属价。");
  });
  on("custTplImport", "click", () => $("custTplFile").click());
  on("custTplFile", "change", async e => { const f = e.target.files && e.target.files[0]; if(f) await importCustTemplate(f); e.target.value = ""; });
  on("custBakExport", "click", exportCustBackup);
  on("custBakImport", "click", () => $("custBakFile").click());
  on("custBakFile", "change", async e => { const f = e.target.files && e.target.files[0]; if(f) await importCustBackup(f); e.target.value = ""; });
}

// ---------- 多列版预览渲染 ----------
function renderPreview(d){
  const el = $("preview");
  if(!d){ el.innerHTML = '<div class=pv-empty>暂无数据</div>'; return; }
  if(d.special){
    el.innerHTML = `<div class="warn" style="margin-top:20px">⚠ ${esc(d.msg)}</div>`;
    return;
  }
  const r = d.res, p = d.params;
  const cols = r.columns || [];
  const A = (a) => (a && a.length ? a : [0]);
  let h = `<div class=pv-info>${esc(p.port)} ｜ ${esc(p.cargo)} ｜ ${cols.join(" + ")} ｜ ${esc(p.customer_type)}客户${p.customer_type==="国外"?`（汇率 ${fmt(p.fx)}）`:""}</div>`;

  if(r.local && r.local.groups && r.local.groups.length){
    h += '<div class=pv-sec>本地费用明细</div>';
    h += '<table class=pvtable><tr><th>项目</th>' + cols.map(c => `<th>${esc(c)}</th>`).join("") + '</tr>';
    r.local.groups.forEach(g => {
      h += `<tr class=grp><td>${esc(g[0])}</td>` + A(g[1]).map(v => `<td class=amt>${fmt(v)}</td>`).join("") + `</tr>`;
      g[2].forEach(l => {
        h += `<tr><td>${esc(l.item)}</td>` + A(l.amounts).map(v => `<td class=amt>${v?fmt(v):"—"}</td>`).join("") + `</tr>`;
      });
    });
    h += `<tr class=grp><td>本地费合计</td>` + A(r.local.totals).map(v => `<td class=amt>${fmt(v)}</td>`).join("") + `</tr></table>`;
    if(r.local.notes && r.local.notes.length){
      h += '<div class=pv-sec>备注项 / 可选（未计入合计）</div>';
      r.local.notes.forEach(n => {
        const tag = n.charged ? "（已计）" : (n.by_volume ? "（按实）" : (n.optional ? "（可选）" : (n.required ? "（待填）" : "（备注）")));
        const pr = (n.prices && n.prices.length) ? n.prices[0] : n.price;
        const v = pr ? (fmt(pr) + (n.per ? " /" + esc(n.per) : "")) : "—";
        h += `<div class="pv-line pv-sub"><span>${esc(n.item)}${tag}${n.remark?" ｜ "+esc(n.remark):""}</span><span class=v>${v}</span></div>`;
      });
    }
  }

  if(r.ocean){
    h += '<div class=pv-sec>海运费（USD）</div>';
    h += `<table class=pvtable><tr><th>${esc((r.ocean.carrier||"—")+(r.ocean.pod?" "+r.ocean.pod:""))}</th>` + cols.map(c => `<th>${esc(c)}</th>`).join("") + '</tr>';
    h += `<tr><td>单价 Unit</td>` + A(r.ocean.base_list).map(v => `<td class=amt>${fmt(v)}</td>`).join("") + `</tr>`;
    h += `<tr class=grp><td>海运费合计</td>` + A(r.ocean.totals).map(v => `<td class=amt>${fmt(v)}</td>`).join("") + `</tr></table>`;
    const meta = [r.ocean.validity?"有效期 "+esc(r.ocean.validity):"", esc(r.ocean.remarks||"")].filter(Boolean).join(" ｜ ");
    if(meta) h += `<div class="pv-line pv-sub"><span>${meta}</span><span class=v></span></div>`;
  }

  if(r.insurance){
    const i = r.insurance;
    h += '<div class=pv-sec>保险费（USD）</div>';
    h += `<div class=pv-line><span>保费</span><span class=v>${fmt(i.amount)} USD</span></div>`;
    if(i.insured_value){
      h += `<div class="pv-line pv-sub"><span>货值 ${fmt(i.insured_value)} ${esc(i.insured_currency||"")}${i.rate_pct?" × "+i.rate_pct+"%":""}${i.op_fee?" + 操作费 "+fmt(i.op_fee):""}</span><span class=v>${fmt(i.premium)}</span></div>`;
    } else if(i.op_fee){
      h += `<div class="pv-line pv-sub"><span>含操作费</span><span class=v>${fmt(i.op_fee)}</span></div>`;
    }
  }

  if(r.dest && r.dest.lines && r.dest.lines.length){
    h += '<div class=pv-sec>海外段费用（USD）</div>';
    r.dest.lines.forEach(x => {
      h += `<div class=pv-line><span>${esc(x.item)}${x.fx_note?` <span class=mut>${esc(x.fx_note)}</span>`:""}</span><span class=v>${fmt(x.amount)} USD</span></div>`;
    });
  }

  if(r.grand_total_disp != null){
    h += `<div class=pv-grand>报价总计：${fmt(r.grand_total_disp)} ${esc(r.grand_currency)}</div>`;
  } else if(r.grand_breakdown && r.grand_breakdown.length){
    h += '<div class=pv-sec>报价总计（本地费 RMB / 其余 USD，分列不合并）</div>';
    h += '<table class=pvtable><tr><th>费用块</th>' + cols.map(c => `<th>${esc(c)}</th>`).join("") + '</tr>';
    r.grand_breakdown.forEach(b => {
      h += `<tr><td>${esc(b.label)}（${esc(b.currency||"")}）</td>` + A(b.amounts).map(v => `<td class=amt>${fmt(v)}</td>`).join("") + `</tr>`;
    });
    h += '</table>';
  }
  el.innerHTML = h;
}

let _t;
function schedulePreview(){ clearTimeout(_t); _t = setTimeout(loadPreview, 300); }
function loadPreview(){
  const d = compute();
  LAST = d;
  renderPreview(d);
}
$("f").addEventListener("input", schedulePreview);
$("f").addEventListener("change", schedulePreview);

// ---------- UI 同步 ----------
function syncFx(){ $("fxrow").style.display = ($("custype").value === "国外") ? "block" : "none"; }
function syncBlocks(){
  document.querySelectorAll(".chip").forEach(ch => {
    const cb = ch.querySelector('input[type=checkbox]');
    ch.classList.toggle("on", cb.checked);
    const blk = document.querySelector(`.block[data-block="${cb.value}"]`);
    if(blk) blk.classList.toggle("collapsed", !cb.checked);
  });
}
document.querySelectorAll(".chip").forEach(ch => {
  const cb = ch.querySelector("input");
  cb.addEventListener("change", syncBlocks);
  ch.addEventListener("click", e => { if(e.target !== cb){ cb.checked = !cb.checked; cb.dispatchEvent(new Event("change")); } });
});

// 箱型勾选/箱量 → 同步海运费输入框 + 重算
document.querySelectorAll(".boxrow").forEach(row => {
  const cb = row.querySelector("input[type=checkbox]");
  cb.addEventListener("change", () => { syncBoxes(); schedulePreview(); });
  row.querySelectorAll("input[type=number]").forEach(i => i.addEventListener("input", schedulePreview));
});
// 客户代码（可输入可下拉）→ 自动带出客户名
$("custCode").addEventListener("change", () => { syncCust(); schedulePreview(); });
$("custCode").addEventListener("blur", syncCust);
// 保费试算联动
["insuredValue", "insuredCcy", "insRate", "insOp"].forEach(id => {
  const e = $(id); if(e){ e.addEventListener("input", calcIns); e.addEventListener("change", calcIns); }
});

function syncCargo(){
  syncWarehouse();
}
function syncWarehouse(){
  const cg = $("cargo").value;
  const sel = $("warehouse");
  if(!sel) return;
  sel.innerHTML = "";
  let opts = [];
  if(cg === "普货") opts = ["临港秋祥路仓（秋祥路153号，默认）"];
  else if(cg === "9类") opts = ["临港秋祥路仓（秋祥路153号，默认）","浦东同发路仓（同发路1088号，可改选）"];
  else if(cg === "普危" || cg === "高危") opts = ["浦东同发路仓（同发路1088号）"];
  else opts = ["(该类别暂不承接，请转专项确认)"];
  opts.forEach(o => { const op = document.createElement("option"); op.value = o; op.textContent = o; sel.appendChild(op); });
}
function syncCraft(){
  const c = $("craft") ? $("craft").value : "进仓内装";
  const box = document.querySelector(".block[data-block=仓库]");
  if(!box) return;
  const ps = box.querySelectorAll(".mut");
  const last = ps[ps.length - 1];
  if(last) last.textContent = (c === "门点做箱")
    ? "备注项：加固费、直装费（危险品，仅列示不计金额）。门点做箱不收进仓费/内装费；危险品改收智慧装箱费。"
    : "备注项：加固费、直装费（危险品，仅列示不计金额）。进仓内装含进仓费（CBM×单价）+ 内装费。";
}
if($("craft")) $("craft").addEventListener("change", syncCraft);
function loadCarriers(){  const route = $("route").value;
  const list = getOceanCarriers(route);
  const sel = $("carrier"); sel.innerHTML = "";
  list.forEach(c => { const o = document.createElement("option"); o.value = c; o.textContent = c; sel.appendChild(o); });
}
function loadPods(){
  const route = $("route").value;
  const list = getOceanPods(route);
  const sel = $("pod"); sel.innerHTML = "";
  if(!list.length){ const o = document.createElement("option"); o.value = ""; o.textContent = "(该航线暂无目的港)"; sel.appendChild(o); }
  list.forEach(c => { const o = document.createElement("option"); o.value = c; o.textContent = c; sel.appendChild(o); });
}
$("custype").addEventListener("change", syncFx);
const _btnOceanHist = $("btnOceanHist");
if(_btnOceanHist) _btnOceanHist.addEventListener("click", fillOceanHist);
const _btnOceanHistDel = $("btnOceanHistDel");
if(_btnOceanHistDel) _btnOceanHistDel.addEventListener("click", () => {
  const sel = $("oceanHist"); if(!sel || sel.value === "") return;
  const h = oceanHist()[parseInt(sel.value)];
  if(!h) return;
  if(!confirm(`删除常用航线 ${h.pod}？`)) return;
  saveOceanHist(oceanHist().filter((x, i) => String(i) !== sel.value));
  renderOceanHist();
});
$("cargo").addEventListener("change", syncCargo);
$("route").addEventListener("change", () => { loadCarriers(); loadPods(); });
$("btnPrev").addEventListener("click", () => {
  const box = boxselOf()[0] || "20GP";
  const j = lookupOcean($("route").value, $("carrier").value, $("pod").value, box, $("cargo").value !== "普货");
  const el = $("oceanPrev"); el.hidden = false;
  if(!j){ el.textContent = "该目的港不在公司运价表内，请直接在上方人工录入。"; return; }
  el.innerHTML = `<div class=pv-line><span><b>${esc(j.carrier)} ${esc(j.pod)}</b> ｜ 单价 ${fmt(j.rate)} USD`
    + `${j.imo ? "（含DG附加 " + fmt(j.imo) + "）" : ""} ｜ ${esc(j.remarks || "")}</span>`
    + `<span class=v><button type=button class="sm" id=btnFill>填入上方</button></span></div>`
    + `<div class=mut>仅供参考，不计入报价单。</div>`;
  $("btnFill").addEventListener("click", () => {
    $("ocean_pod").value = j.pod || ""; $("ocean_carrier").value = j.carrier || "";
    const oc = document.querySelector('[name="ocean_' + box + '"]');
    if(oc) oc.value = j.base || "";
    schedulePreview();
  });
});
$("btnAddDest").addEventListener("click", () => {
  const t = $("destTbl");
  const tr = document.createElement("tr");
  tr.innerHTML = `<td><input name="dest_item" placeholder="费用项目"></td><td><input name="dest_amount" type="number" step="0.01" placeholder="金额"></td><td><select name="dest_cur"><option>USD</option><option>RMB</option></select></td><td><button type="button" class="sm" onclick="this.closest('tr').remove()">删除</button></td>`;
  t.appendChild(tr);
});

// ---------- 历史（localStorage）----------
function yymm(){ const d = new Date(); return String(d.getFullYear()).slice(2) + String(d.getMonth() + 1).padStart(2, "0"); }
function nextQuoteNo(prefix){
  const ym = yymm();
  let seq = 1;
  for(let i = 0; i < localStorage.length; i++){
    const k = localStorage.key(i);
    if(k && k.startsWith("q_")){
      try{
        const q = JSON.parse(localStorage.getItem(k));
        if(q.quote_no && q.quote_no.startsWith(prefix + "-" + ym + "-")){
          const s = parseInt(q.quote_no.split("-").pop());
          if(s >= seq) seq = s + 1;
        }
      }catch(e){}
    }
  }
  return prefix + "-" + ym + "-" + String(seq).padStart(3, "0");
}
function saveQuote(){
  const d = compute();
  if(d.special){ alert(d.msg); return; }
  const p = d.params, r = d.res;
  const prefix = p.customer_code || "散客";
  const qno = nextQuoteNo(prefix);
  const localTotal = r.local ? r.local.total : 0;
  const oceanTotal = r.ocean ? r.ocean.total : 0;
  const grandTotal = (r.grand_total_disp != null) ? r.grand_total_disp : null;
  const grandCur = r.grand_currency || "";
  const q = {
    quote_no: qno, customer_code: prefix,
    customer_name: p.customer_name || (p.customer_code ? customerName(p.customer_code) : "散客"),
    method: r.method_disp, port: p.port, cargo: p.cargo,
    box: (p.box_plans && p.box_plans[0] ? p.box_plans[0].box : "20GP"),
    qty: (p.box_plans && p.box_plans[0] ? p.box_plans[0].qty : 1),
    boxes: (r.columns || []).join(" + "),
    trade_term: p.trade_term || "", customer_type: p.customer_type, fx: p.fx,
    route: p.route, carrier: p.carrier, pod: p.ocean_pod || p.pod,
    local_total: localTotal, ocean_total: oceanTotal,
    grand_total: grandTotal, grand_currency: grandCur,
    created_at: new Date().toLocaleString("zh-CN"), status: "已生成",
    detail_json: JSON.stringify(d), params_json: JSON.stringify(p)
  };
  localStorage.setItem("q_" + qno, JSON.stringify(q));
  LAST = d;
  rememberOcean(p);
  renderHistory();
  alert("已保存：" + qno);
}
function customerName(code){
  const c = RATES.customers.rows.find(x => x.code === code);
  return c ? c.name : code;
}
function renderHistory(){
  const rows = [];
  for(let i = 0; i < localStorage.length; i++){
    const k = localStorage.key(i);
    if(k && k.startsWith("q_")){
      try{ rows.push(JSON.parse(localStorage.getItem(k))); }catch(e){}
    }
  }
  rows.sort((a, b) => (b.created_at || "").localeCompare(a.created_at || ""));
  const el = $("histList");
  if(!rows.length){ el.className = "mut"; el.textContent = "暂无记录。生成报价单后会保存在此（仅存于本浏览器）。"; return; }
  el.className = "";
  let h = `<table><tr><th>报价编号</th><th>客户</th><th>维度</th><th>箱</th><th>量</th><th>航线→港</th><th>合计</th><th>日期</th><th></th></tr>`;
  for(const r of rows){
    const gt = r.grand_total != null ? `${fmt(r.grand_total)} ${esc(r.grand_currency)}` : "混合";
    h += `<tr><td><b>${esc(r.quote_no)}</b></td><td>${esc(r.customer_name)}</td><td>${esc(r.method)} / ${esc(r.port)} / ${esc(r.cargo)}</td><td>${esc(r.boxes || r.box)}</td><td>${esc(r.boxes ? "" : r.qty)}</td><td>${esc(r.route)}→${esc(r.pod)}</td><td class=total>${gt}</td><td class=mut>${esc(r.created_at)}</td><td><a class=dl href="javascript:void(0)" data-q="${esc(r.quote_no)}">查看/导出</a></td></tr>`;
  }
  h += `</table><p class=mut>历史仅保存在本浏览器（localStorage），换设备/清缓存会丢失。需要长期归档请用「导出 Excel」。</p>`;
  el.innerHTML = h;
  el.querySelectorAll("a[data-q]").forEach(a => a.addEventListener("click", () => openQuote(a.dataset.q)));
}
function openQuote(qno){
  const raw = localStorage.getItem("q_" + qno);
  if(!raw) return;
  const q = JSON.parse(raw);
  const d = JSON.parse(q.detail_json);
  LAST = d;
  renderPreview(d);
  // 切回报价页并高亮
  $("navQuote").click();
  const body = `
    <div class=quote-no>${esc(q.quote_no)}</div>
    <div class=mut>客户：${esc(q.customer_name)} ｜ ${esc(q.method)} / ${esc(q.port)} / ${esc(q.cargo)} ｜ ${esc(q.boxes || (q.box + " × " + q.qty))} ｜ 类型 ${esc(q.customer_type)} ｜ ${esc(q.created_at)}</div>
    <div id=prevInner></div>
    <div class=row-actions><button id=modalExport>导出 Excel</button></div>`;
  $("modalBody").innerHTML = body;
  $("prevInner").innerHTML = $("preview").innerHTML;
  $("modalExport").addEventListener("click", exportExcel);
  $("modal").classList.add("show");
}

// ---------- 危险品 UN 分类 → 货类桶（与 db.py::classify_cargo 逐格一致）----------
const CARGO_ORDER = ["普货", "9类", "普危", "高危", "特种货"];  // 由宽到严，双重危险从高归类
const UN_CLASSES = ["2.1", "2.2", "2.3", "3", "4.1", "4.2", "4.3", "5.1", "5.2", "6.1", "6.2", "7", "8", "9"];
const CLASSIFY_FLAGS = [
  ["剧毒品", "剧毒品（6.1 类，按国家八部委名录）"],
  ["退敏爆炸品", "退敏爆炸品（3 类 / 4.1 类）"],
  ["温控物质", "温控物质（自反应 / 聚合性 / 温控有机过氧化物）"],
  ["名录列明特殊品种", "名录列明特殊品种（漂白粉、金属钠、金属锂、球形铝粉等）"],
  ["带氧化性", "2.2 类带氧化性气体"],
  ["压力容器空罐", "压力容器空罐（2.1 / 2.3 / 4.3 类）"],
  ["9类名录内", "9 类属 2015 危化品目录内（名录内）"],
];
function classifyCargo(classes, pg, flags){
  const F = {}; (flags || []).forEach(x => F[x] = 1);
  const per = {}; const order = [];
  (classes || []).forEach(c => {
    if(order.indexOf(c) < 0) order.push(c);
    let r;
    if(F["名录列明特殊品种"]) r = "特种货";
    else if(c === "6.2" || c === "7") r = "特种货";
    else if(c === "2.1") r = F["压力容器空罐"] ? "普危" : "高危";
    else if(c === "2.2") r = F["带氧化性"] ? "高危" : "普危";
    else if(c === "2.3") r = F["压力容器空罐"] ? "普危" : "特种货";
    else if(c === "3")   r = F["退敏爆炸品"] ? "特种货" : (pg === "I" ? "高危" : "普危");
    else if(c === "4.1") r = (F["退敏爆炸品"] || F["温控物质"]) ? "特种货" : "普危";
    else if(c === "4.2") r = "高危";
    else if(c === "4.3") r = F["压力容器空罐"] ? "普危" : "高危";
    else if(c === "5.1") r = "高危";
    else if(c === "5.2") r = F["温控物质"] ? "特种货" : "高危";
    else if(c === "6.1") r = F["剧毒品"] ? "特种货" : "普危";
    else if(c === "8")   r = "普危";
    else if(c === "9")   r = F["9类名录内"] ? "普危" : "9类";
    else r = "普货";
    per[c] = r;
  });
  if(!order.length) return { cargo: "普货", per_class: {}, reasons: ["未选危险品类别 → 非危化工品（不在 IMDG 列表、不在 2015 危化品目录）→ 普货"] };
  let cargo = "普货";
  order.forEach(c => { if(CARGO_ORDER.indexOf(per[c]) > CARGO_ORDER.indexOf(cargo)) cargo = per[c]; });
  const reasons = order.map(c => c + " 类 → " + per[c]);
  if(order.length > 1) reasons.push("双重危险从高归类 → " + cargo);
  if(pg) reasons.push("包装类别 " + pg);
  return { cargo: cargo, per_class: per, reasons: reasons };
}

// ---------- 危险品 UN 分类面板 ----------
const UN_CLASS_LABEL = {
  "2.1": "2.1 易燃气体", "2.2": "2.2 不燃气体", "2.3": "2.3 毒性气体",
  "3": "3 易燃液体", "4.1": "4.1 易燃固体", "4.2": "4.2 自燃物质", "4.3": "4.3 遇水放气",
  "5.1": "5.1 氧化剂", "5.2": "5.2 有机过氧化物", "6.1": "6.1 毒性物质",
  "6.2": "6.2 感染性物质", "7": "7 放射性", "8": "8 腐蚀品", "9": "9 杂类",
};
function initDgPanel(){
  const ug = $("unGrid"), fg = $("dgFlags");
  if(!ug || !fg) return;
  ug.innerHTML = UN_CLASSES.map(c =>
    `<label class="unchip"><input type=checkbox class=uncls value="${c}"><span>${UN_CLASS_LABEL[c] || c}</span></label>`).join("");
  fg.innerHTML = CLASSIFY_FLAGS.map((f, i) =>
    `<label class="unchip"><input type=checkbox class=dgflag value="${f[0]}"><span>${f[1]}</span></label>`).join("");
  const mark = () => document.querySelectorAll(".unchip").forEach(el => {
    const cb = el.querySelector("input");
    el.classList.toggle("on", !!(cb && cb.checked));
  });
  ug.addEventListener("change", mark); fg.addEventListener("change", mark);
  $("btnClassify").addEventListener("click", () => {
    const classes = [...document.querySelectorAll(".uncls:checked")].map(x => x.value);
    const flags = [...document.querySelectorAll(".dgflag:checked")].map(x => x.value);
    const pg = ($("unPg").value || "").toUpperCase();
    const res = classifyCargo(classes, pg, flags);
    const box = $("dgRes");
    const un = ($("unNo").value || "").trim();
    if(res.cargo === "特种货"){
      box.className = "dgres bad";
      box.innerHTML = `<b>判定：特种货 → 不可自动报价，需转专项核价</b><br>` +
        res.reasons.join("<br>") + (un ? `<br>UN 编号：${un}` : "");
      box.style.display = "";
      return;
    }
    const sel = $("cargo");
    sel.value = res.cargo;
    if(typeof syncCargo === "function") syncCargo();
    if(typeof schedulePreview === "function") schedulePreview();
    box.className = "dgres";
    box.innerHTML = `<b>判定结果：${res.cargo}</b>（已带出到「货类」）<br>` +
      res.reasons.join("<br>") + (un ? `<br>UN 编号：${un}` : "");
    box.style.display = "";
  });
  $("btnClassifyReset").addEventListener("click", () => {
    document.querySelectorAll(".uncls,.dgflag").forEach(x => x.checked = false);
    $("unPg").value = ""; $("unNo").value = "";
    $("dgRes").style.display = "none";
    mark();
  });
}

// ---------- Excel 导出（ExcelJS，直接加载 Milkyway 官方模板填数据）----------
async function buildWorkbook(){
  if(!LAST){ alert("请先在左侧完成报价。"); return null; }
  const d = LAST;
  if(d.special){ alert(d.msg); return null; }
  const p = d.params, r = d.res;
  const quoteNo = nextQuoteNo(p.customer_code || "散客");
  LAST._quoteNo = quoteNo;

  const cols = r.columns || [];
  const n = cols.length || 1;
  const PRICE = 4; let RMK = 5;  // D=价格列, E=备注列（多箱型时右移）

  let wb;
  try{
    const resp = await fetch("template.xlsx");
    const buf = await resp.arrayBuffer();
    wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
  }catch(e){
    alert("模板 template.xlsx 加载失败，请确认与本页面同目录。");
    return null;
  }
  const ws = wb.worksheets[0];

  const cellText = cell => {
    const v = cell.value;
    if(v == null) return "";
    if(typeof v === "object") return (cell.text != null ? cell.text : "");
    return String(v);
  };
  const colToNum = s => { let v = 0; for(const ch of s) v = v * 26 + (ch.charCodeAt(0) - 64); return v; };
  const parseRange = m => {
    const [a, b] = String(m).split(":");
    const am = a.match(/([A-Z]+)(\d+)/), bm = b.match(/([A-Z]+)(\d+)/);
    return [Number(am[2]), colToNum(am[1]), Number(bm[2]), colToNum(bm[1])];
  };
  const mergesOf = () => (ws.model.merges || []).map(m => (typeof m === "string" ? m : (m.range || ""))).filter(Boolean);

  // ---- 多箱型：在 E 列前插入 n-1 列，复制 D 列样式 ----
  if(n > 1){
    const merges = mergesOf();
    merges.forEach(m => { try{ ws.unMergeCells(m); }catch(e){} });
    const styles = [];
    for(let rr = 1; rr <= ws.rowCount; rr++) styles[rr] = ws.getCell(rr, PRICE).style;
    ws.spliceColumns(RMK, 0, ...new Array(n - 1).fill([]));
    const dw = ws.getColumn(PRICE).width;
    for(let rr = 1; rr <= ws.rowCount; rr++){
      for(let i = 1; i < n; i++){
        ws.getCell(rr, PRICE + i).style = JSON.parse(JSON.stringify(styles[rr] || {}));
      }
    }
    for(let i = 1; i < n; i++) ws.getColumn(PRICE + i).width = dw;
    merges.forEach(m => {
      const [r1, c1, r2, c2] = parseRange(m);
      let c2n = c2;
      if(c2n >= RMK) c2n += (n - 1);
      ws.mergeCells(r1, c1, r2, c2n);
    });
    RMK = 5 + (n - 1);  // 备注列右移
  }

  // ---- 表头箱型列 ----
  for(const hr of [5, 7, 16]){
    for(let i = 0; i < n; i++) ws.getCell(hr, PRICE + i).value = cols[i];
  }

  // ---- 客户专属价标注（标题行追加，命中才显示）----
  if(r.has_override){
    const tc = ws.getCell(4, 1);
    const t = cellText(tc);
    if(t && t.indexOf("客户专属价") < 0) tc.value = t.replace(/\s+$/, "") + "   ·   客户专属价";
  }

  // ---- 名称 → 行（只保留首个，避免合并 slave 覆盖）----
  const name_row = {};
  for(let rr = 1; rr <= ws.rowCount; rr++){
    const key = cellText(ws.getCell(rr, 1)).trim();
    if(key && !(key in name_row)) name_row[key] = rr;
  }

  const KEY_TPL = { "B11": "海运费", "B1": "订舱费", "B2": "THC", "B5": "文件费", "B7": "封子费+EDI",
    "B3": "VGM", "B4": "舱单", "B6": "电放费", "B8": "操作服务费",
    "C1": "报关费", "C2": "危申报", "C3": "海关查验服务费",
    "T1": "提货费", "W1": "仓库进门费", "W2": "进仓费", "W3": "内装费",
    "W5": "船边直装费", "W7": "堆存费", "T2": "洋山提箱费", "W6": "加固费" };
  const FMT_RMB = "¥#,##0", FMT_USD = "$#,##0", FMT_USD2 = "$#,##0.00";

  // ---- 收集系统费用项（单价）；lines 优先于 notes（避免跨箱型分裂时被覆盖）----
  const sys_items = {};
  ((r.local && r.local.notes) || []).forEach(x => {
    const prices = x.prices || [];
    let remark = x.remark || "";
    if(x.by_volume && prices.length) remark = "单价 " + prices[0] + " /" + (x.per || "CBM") + "，按实际立方结算；" + remark;
    sys_items[x.key] = { prices, remark };
  });
  ((r.local && r.local.groups) || []).forEach(g => {
    g[2].forEach(x => { sys_items[x.key] = { prices: x.prices || [], remark: x.remark || "" }; });
  });

  const PLACEHOLDER = ["备注项", "金额待填", "如有发生另计", "", "洋山码头额外费用"];
  const SKIP_REMARK = { "B1": 1 };  // 订舱费（费率表「含安保费」不显示）
  const PRICE_PREFIX = /^(?:单价\s*[0-9.]+\s*元?\s*\/?\s*CBM[，,]\s*按实际立方结算[；;]\s*)+/;

  // ---- 删除 TOTAL 行（用户要求去掉 Total 栏）----
  const trDel = name_row["TOTAL(Local charge)"];
  if(trDel){
    const DELN = 2;   // TOTAL(Local charge) + USD 两行一起删
    const ms = mergesOf();
    ms.forEach(m => { try{ ws.unMergeCells(m); }catch(e){} });
    ws.spliceRows(trDel, DELN);
    ms.forEach(m => {
      const [r1, c1, r2, c2] = parseRange(m);
      if(r1 >= trDel + DELN){ try{ ws.mergeCells(r1 - DELN, c1, r2 - DELN, c2); }catch(e){} }
      else if(r2 < trDel){ try{ ws.mergeCells(r1, c1, r2, c2); }catch(e){} }
    });
  }

  // ---- 清空模板数据行价格（保留模板原备注；提货费备注也清空，等系统填地址后再显示）----
  for(const key in KEY_TPL){
    const rr = name_row[KEY_TPL[key]];
    if(!rr) continue;
    for(let i = 0; i < n; i++) ws.getCell(rr, PRICE + i).value = null;
    if(KEY_TPL[key] === "提货费") ws.getCell(rr, RMK).value = null;
  }

  // ---- 填模板内费用项（D 列 = 单价）----
  for(const key in KEY_TPL){
    const rr = name_row[KEY_TPL[key]];
    if(!rr || !sys_items[key]) continue;
    const it = sys_items[key];
    for(let i = 0; i < n; i++){
      const v = (i < it.prices.length) ? it.prices[i] : null;
      if(v){ const cell = ws.getCell(rr, PRICE + i); cell.value = v; cell.numFmt = FMT_RMB; }
    }
    let rmk = String(it.remark || "");
    if(SKIP_REMARK[key]){
      rmk = "";
    }else{
      rmk = rmk.replace(PRICE_PREFIX, "").replace(/^[；;\s]+|[；;\s]+$/g, "");
      if(key === "W2"){
        const p0 = (it.prices || []).filter(x => x)[0];
        if(p0) rmk = "单价 " + p0 + " 元/CBM，按实际立方结算；" + rmk;
      }
    }
    if(rmk.trim() && PLACEHOLDER.indexOf(rmk.trim()) < 0) ws.getCell(rr, RMK).value = rmk;
  }

  // ---- 海运费（模板格式：POL / Carrier / 备注, Valid till 有效期）----
  const ocean = r.ocean;
  const r6 = name_row["海运费"];
  if(ocean && r6){
    const bl = ocean.base_list || [];
    for(let i = 0; i < n; i++){
      const cell = ws.getCell(r6, PRICE + i);
      cell.value = (i < bl.length ? bl[i] : null);
      if(cell.value) cell.numFmt = FMT_USD;
    }
    const line3 = [ocean.remarks, ocean.validity ? ("Valid till " + ocean.validity) : ""].filter(Boolean).join(", ");
    let meta = "POL: SHA POD: " + (ocean.pod || "") + "\nCarrier: " + (ocean.carrier || "");
    if(line3) meta += "\n" + line3;
    ws.getCell(r6, RMK).value = meta;
  }

  // ---- 追加模板外费用项 + 保险 + 海外（在 Remarks 前）----
  const anchor = name_row["加固费"];
  let rmk_r = -1;
  for(let rr = 1; rr <= ws.rowCount; rr++){
    if(cellText(ws.getCell(rr, 1)).startsWith("Remarks")){ rmk_r = rr; break; }
  }
  if(rmk_r < 0) rmk_r = ws.rowCount + 1;

  const extras = Object.keys(sys_items).filter(k => !KEY_TPL[k] && k !== "B11");
  const ins = r.insurance;
  const destLines = (r.dest && r.dest.lines) || [];
  const extra_rows = [];
  extras.forEach(k => {
    const it = sys_items[k];
    const f = V4_BY_KEY[k];
    let rmk = String(it.remark || "").replace(PRICE_PREFIX, "").replace(/^[；;\s]+|[；;\s]+$/g, "");
    if(PLACEHOLDER.indexOf(rmk) >= 0) rmk = "";
    const vals = it.prices || [];
    if(!vals.some(x => x) && !rmk) return;   // 无价无备注的追加行不输出
    extra_rows.push({ name: (f ? f[1] : k), en: V4_EN[k] || "", per: (f ? f[7] : ""), vals: vals, remark: rmk, cur: "RMB" });
  });
  if(ins && (ins.amount || 0)){
    extra_rows.push({ name: "保险费", en: "Insurance", per: "票", vals: new Array(n).fill(ins.amount || 0), cur: "USD",
      remark: ins.insured_value ? (ins.insured_value + " " + (ins.insured_currency || "") + (ins.rate_pct ? " × " + ins.rate_pct + "%" : "") + (ins.op_fee ? " + 操作费 " + ins.op_fee : "")) : "" });
  }
  destLines.forEach(x => extra_rows.push({ name: x.item || "", en: "", per: "", vals: new Array(n).fill(x.amount || 0), remark: x.fx_note || "", cur: "USD" }));
  if(r.dest && destLines.length) extra_rows.push({ name: "海外段合计", en: "Overseas Total", per: "", vals: new Array(n).fill(r.dest.total_usd || 0), remark: "", cur: "USD" });

  if(extra_rows.length){
    const cnt = extra_rows.length;
    const merges2 = mergesOf();
    merges2.forEach(m => { try{ ws.unMergeCells(m); }catch(e){} });
    ws.spliceRows(rmk_r, 0, ...new Array(cnt).fill([]));
    for(let i = 0; i < cnt; i++){
      const rr = rmk_r + i;
      if(anchor){
        for(let c = 1; c <= RMK; c++){
          ws.getCell(rr, c).style = JSON.parse(JSON.stringify(ws.getCell(anchor, c).style || {}));
        }
        ws.getRow(rr).height = ws.getRow(anchor).height;
      }
      const er = extra_rows[i];
      ws.getCell(rr, 1).value = er.name;
      if(er.en) ws.getCell(rr, 2).value = er.en;
      ws.getCell(rr, 3).value = er.per;
      const fmt = (er.cur === "USD") ? FMT_USD2 : FMT_RMB;
      for(let ci = 0; ci < n; ci++){
        const v = (ci < er.vals.length) ? er.vals[ci] : null;
        if(v){ const cell = ws.getCell(rr, PRICE + ci); cell.value = v; cell.numFmt = fmt; }
      }
      if(er.remark) ws.getCell(rr, RMK).value = er.remark;
    }
    merges2.forEach(m => {
      const [r1, c1, r2, c2] = parseRange(m);
      let r1n = r1, r2n = r2;
      if(r1n >= rmk_r) r1n += cnt;
      if(r2n >= rmk_r) r2n += cnt;
      ws.mergeCells(r1n, c1, r2n, c2);
    });
  }

  return { wb, quoteNo };
}
async function exportExcel(){
  const r = await buildWorkbook();
  if(!r) return;
  const buf = await r.wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `报价单_${r.quoteNo}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(a.href);
}

// ---------- 导航 ----------
$("navQuote").addEventListener("click", () => { $("viewQuote").classList.remove("hidden"); $("viewHist").classList.add("hidden"); });
$("navHist").addEventListener("click", () => { $("viewHist").classList.remove("hidden"); $("viewQuote").classList.add("hidden"); renderHistory(); });
$("modalClose").addEventListener("click", () => $("modal").classList.remove("show"));
$("btnSave").addEventListener("click", saveQuote);
$("btnExport").addEventListener("click", exportExcel);

// 本机价格修改（价格管理页保存）覆盖线上 rates.json
function applyLocalRateOverrides(data){
  try{
    const raw = localStorage.getItem("quote_rates_v1");
    if(!raw) return false;
    const o = JSON.parse(raw);
    if(!o || !o.tables) return false;
    let hit = false;
    ["local_rates", "puhuo_rates", "ocean_rates"].forEach(t => {
      if(o.tables[t] && o.tables[t].length){ data[t].rows = o.tables[t]; hit = true; }
    });
    if(hit && data.meta && data.meta.rows){
      const m = data.meta.rows.find(x => x.k === "local_override");
      if(m) m.v = o.savedAt; else data.meta.rows.push({ k: "local_override", v: o.savedAt });
    }
    return hit;
  }catch(e){ return false; }
}

// ---------- 初始化 ----------
async function init(){
  try{
    const res = await fetch("data/rates.json");
    RATES = await res.json();
  }catch(e){
    alert("费率数据加载失败，请确认 data/rates.json 与本页面同目录。");
    return;
  }
  const _ov = applyLocalRateOverrides(RATES);
  const _badge = $("rateSrc");
  if(_ov && _badge){
    const saved = (RATES.meta.rows.find(m => m.k === "local_override") || {}).v || "";
    _badge.textContent = (_badge.textContent || "") + ` ｜ ⚙ 本机改价 ${saved}`;
  }
  // 客户库 datalist（可输入可下拉）+ 客户管理面板
  fillCustList();
  renderCustPanel();
  bindCustPanel();
  // 元信息
  const upd = RATES.meta.rows.find(m => m.k === "ocean_updated");
  const src = RATES.meta.rows.find(m => m.k === "ocean_source");
  if(upd) $("rateUpd").textContent = upd.v;
  if(src) $("rateSrc").textContent = src.v;
  // 航线（运价表参考）
  const rs = $("route");
  getOceanRoutes().forEach(rt => { const o = document.createElement("option"); o.value = rt; o.textContent = rt; rs.appendChild(o); });
  loadCarriers(); loadPods();

  syncFx(); syncCargo(); syncCraft();
  initDgPanel();
  syncBoxes(); syncCust(); calcIns(); loadFx();
  renderOceanHist();
  ["拖车","仓库","报关","订舱"].forEach(v => { const cb = document.querySelector(`.chip input[value="${v}"]`); if(cb) cb.checked = true; });
  syncBlocks();
  schedulePreview();
}
init();
