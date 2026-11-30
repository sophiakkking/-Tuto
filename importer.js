/* ============================================================
 * 途途 Tuto · importer.js
 * 多格式计划导入 / 结构化映射 / JSON 备份
 * ============================================================ */
import { store, esc, toast, downloadBlob, today, $, gazLookup } from "./core.js";
import { CATS, CURRENCIES, RATES, uid, SEED } from "./data.js";

let draft = [];        // 解析候选
let meta = { title:"", start:"", end:"", dest:"" }; // 识别出的旅程信息（可编辑）
let lastFileName = ""; // 最近一次文件名
let lastText = "";     // 最近一次解析的原文（重渲染后保留）

const CUR_WORDS = [
  [/(日元|円|JPY|jpy)/, "JPY"], [/(韩元|₩|KRW|krw)/, "KRW"],
  [/(美元|USD|usd|\$)/, "USD"], [/(英镑|GBP|gbp|£)/, "GBP"],
  [/(欧元|EUR|eur|€)/, "EUR"], [/(港币|港元|HKD|hkd)/, "HKD"],
  [/(人民币|元|块|CNY|cny|¥|￥)/, "CNY"],
];
function guessCur(raw){
  for (const [re, c] of CUR_WORDS) if (re.test(raw)) return c;
  return "CNY"; // 未给单位一律默认人民币
}
function guessCat(line){
  if (/(酒店|住宿|民宿|旅馆|hotel|check.?in|入住)/i.test(line)) return "stay";
  if (/(JR|地铁|巴士|公交|航班|机票|车票|交通|缆车|taxi|新干线)/i.test(line)) return "transport";
  if (/(餐|饭|汉堡|咖啡|居酒屋|寿司|拉面|甜品|小吃|人均|lunch|dinner)/i.test(line)) return "food";
  if (/(门票|景区|博物馆|券|票)/i.test(line)) return "ticket";
  if (/(购物|伴手礼|纪念品|药妆|商店)/i.test(line)) return "shop";
  return "other";
}
function guessIco(type){
  return { hotel:"🏨", transport:"🚄", food:"🍜", spot:"📍", activity:"🎡" }[type] || "📍";
}
const TARGETS = [
  ["title", "🏷 标题行"], ["time", "🕐 时间 · 仅日期"], ["spot", "📍 行程 · 地点"],
  ["activity", "🎡 行程 · 活动内容"], ["food", "🍜 行程 · 美食"],
  ["transport", "🚄 行程 · 交通"], ["budget", "💰 预算 · 一笔支出"], ["note", "备注 · 不导入"],
];

/* 按需加载解析库，避免拖慢首屏 */
function ensureLib(globalName, path){
  if (window[globalName]) return Promise.resolve(window[globalName]);
  return new Promise((resolve, reject) => {
    const s = document.createElement("script");
    s.src = path;
    s.onload = () => window[globalName] ? resolve(window[globalName]) : reject(new Error(globalName + " 未就绪"));
    s.onerror = () => reject(new Error(globalName + " 加载失败"));
    document.head.appendChild(s);
  });
}

/* ---------- 读取文件为纯文本 ---------- */
export async function readAsText(file){
  const ext = (file.name.split(".").pop() || "").toLowerCase();
  lastFileName = file.name;
  try {
    if (ext === "docx") {
      await ensureLib("mammoth", "vendor/mammoth.browser.min.js");
      const buf = await file.arrayBuffer();
      const res = await window.mammoth.convertToHtml({ arrayBuffer: buf });
      return htmlToText(res.value || "");
    }
    if (["xlsx","xls","csv"].includes(ext)) {
      await ensureLib("XLSX", "vendor/xlsx.full.min.js");
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type:"array" });
      return wb.SheetNames.map(n => window.XLSX.utils.sheet_to_csv(wb.Sheets[n])).join("\n");
    }
    if (ext === "pdf") {
      await ensureLib("pdfjsLib", "vendor/pdf.min.js");
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = "vendor/pdf.worker.min.js";
      const buf = await file.arrayBuffer();
      const pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
      let out = "";
      for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const tc = await page.getTextContent();
        out += tc.items.map(it => it.str).join(" ") + "\n";
      }
      return out;
    }
    if (ext === "json") {
      const obj = JSON.parse(await file.text());
      if (obj && obj.version && obj.trip) { importBackupObject(obj); return "__BACKUP__"; }
      return JSON.stringify(obj, null, 2);
    }
    return await file.text();
  } catch (e) {
    toast("⚠️ " + file.name + " 解析失败：" + e.message + "，可复制文字粘贴导入");
    return "";
  }
}
function htmlToText(html){
  const d = document.createElement("div");
  d.innerHTML = html;
  return (d.innerText || d.textContent || "").replace(/\n{3,}/g, "\n\n");
}

/* ---------- 严格的字段识别 ----------
 * 目标板块（按优先级）：
 * ① 行内只有日期/时间/时段、无实质内容 → 「时间 · 仅日期」（只补充行程日期，不生成卡片）；
 * ② 带日期/时间/时段的实质条目 → 行程（美食/活动/地点各自成卡）；
 * ③ 无时间，金额带货币单位/符号/预算关键词 → 「预算」；裸数字不算金额；
 * ④ 无时间无金额：美食词库 → 「美食」；酒店/交通 → 「地点」；活动体验词 → 「活动内容」；
 *    商店/地标词 → 「地点」；标题特征 → 「标题行」；其余 → 「备注」。
 * ============================================================ */
const RE_TIME    = /([01]?\d|2[0-3])\s*[:：]\s*([0-5]\d)(?!\d)/;
const RE_DATE_Y  = /(\d{4})\s*[./年-]\s*(\d{1,2})\s*[./月-]\s*(\d{1,2})\s*日?/;
const RE_DATE_M  = /(\d{1,2})\s*[./月]\s*(\d{1,2})\s*日?(?!\s*[个小]?\s*时)/;
const RE_DAY     = /(?:^|[\s(（])(?:D(\d{1,2})|Day\s*(\d{1,2})|第\s*([一二三四五六七八九十\d]{1,3})\s*天)/i;
const RE_DAYPART = /(清晨|凌晨|早上|早晨|上午|中午|午后|下午|傍晚|黄昏|晚上|夜里|夜晚|全天|白天|半夜|午夜)/;
const K_UNIT = String.raw`\s*([kK千]|[wW万])?`;   // 4k=4000 · 4w/4万=40000 · 3千=3000
const RE_MONEY   = new RegExp([
  `[¥￥$€£₩]\\s*(\\d[\\d,]*(?:\\.\\d+)?)${K_UNIT}`,
  "(\\d[\\d,]*(?:\\.\\d+)?)\\s*(?:人民币|元|块|日元|円|韩元|美元|英镑|欧元|港币|CNY|JPY|KRW|USD|GBP|EUR|HKD)",
  `(?:人均|花费|预算|费用|价格|票价|共计|合计|花了)\\D{0,4}(\\d[\\d,]*(?:\\.\\d+)?)${K_UNIT}`,
  "(\\d[\\d,]*(?:\\.\\d+)?)\\s*([kK千]|[wW万])(?![a-zA-Z0-9])",   // 独立写法：酒店 4k / 预算4w
].join("|"), "i");
/* 时长单位：4min / 30分钟 / 2h / 1.5小时 → 属于时间，不是金额 */
const RE_DUR = /(\d+(?:\.\d+)?)\s*(?:分钟|min(?:s|utes)?|小时|个小时|钟头|h\b|hr\b)/i;
const RE_TITLE_BAD = /^(酒店|住宿|活动|交通|住|航班|行程|备注|Day|D\d|第.{1,3}天)/i;
const RE_EMOJI = /[\u{1F000}-\u{1FAFF}]|[\u{2600}-\u{27BF}]|[\u{FE00}-\u{FE0F}]|[\u{2B00}-\u{2BFF}]|[\u{1F1E6}-\u{1F1FF}]|[\u{2300}-\u{23FF}]/gu;

/* 美食词库：具体菜品 + 地方名产 + 常见后缀启发式 */
const FOOD_WORDS = /(咖喱|咖哩|鸡肉饭|牛肉饭|猪排|炸猪排|寿喜烧|烧肉|烤肉|涮涮锅|火锅|拉面|乌冬|荞麦面|阳春面|刀削面|担担面|寿司|刺身|生鱼片|天妇罗|丼|盖饭|汉堡|汉堡肉|披萨|意面|意大利面|三明治|便当|饭团|饺子|小笼包|包子|串烧|串炸|章鱼烧|鲷鱼烧|铜锣烧|大福|团子|麻薯|和菓子|洋菓子|蛋糕|泡芙|甜甜圈|曲奇|饼干|雪饼|果冻|布丁|冰淇淋|雪糕|圣代|巧克力|马卡龙|可丽饼|舒芙蕾|提拉米苏|挞|奶茶|珍珠奶茶|咖啡|抹茶|可可|果汁|汽水|啤酒|清酒|梅酒|烧酒|早茶|早餐|午餐|晚餐|下午茶|夜宵|宵夜|零食|白色恋人|六花亭|LeTAO|Royce|生巧|薯条三兄弟)/i;
const FOOD_SUFFIX = /[\u4e00-\u9fa5]{1,4}(饭|面条?|米粉|汤|丼|甜点|甜品|布丁|奶昔|冰沙|茶饮)/;
/* 商业/购物场所：优先于美食判定（如「吉田商店 买伴手礼」应归地点而非美食） */
const RE_COMMERCE = /(商店|百货|药妆|免税|超市|便利店|店铺|门市|专门店|奥特莱斯|outlet|商场|卖店|纪念品店|手信店)/i;
/* 强地标词：优先于美食判定（避免「白色恋人公园」撞上零食名「白色恋人」） */
const RE_LANDMARK = /(公园|神社|城堡|游乐园|动物园|植物园|博物馆|美术馆|温泉|海滩|沙滩|灯塔|展望台|观景台|运河|寺|塔|山|岛|市场|广场|湖)/;
/* 交通：交通工具词 / 出行 emoji / 「函馆-札幌」这类 A→B 路线 */
const RE_VEHICLE = /(JR|新干线|特急|地铁|巴士|公交|航班|飞机|机票|车票|缆车|电车|火车|渡轮|轮渡|船|taxi|打车|包车|自驾|接驳|shuttle)/i;
const RE_MOVE_ICO = /✈|🚄|🚅|🚆|🚗|🚕|🚌|🚢|⛴|🛫|🛬/;
const RE_ROUTE = /[\u4e00-\u9fa5]{1,8}\s*[-–—→⇒＞>~～]{1,2}\s*[\u4e00-\u9fa5]{1,8}/;
function isTransportLine(raw){
  if (RE_VEHICLE.test(raw) || RE_MOVE_ICO.test(raw)) return true;
  return RE_ROUTE.test(raw) && !isFood(raw) && !RE_COMMERCE.test(raw);
}

function pad(n){ return String(n).padStart(2, "0"); }
function inferYear(m){
  const now = new Date(), y = now.getFullYear();
  return new Date(y, m - 1, 15) < new Date(y, now.getMonth(), now.getDate() - 60) ? y + 1 : y;
}
function extractWhen(raw){
  const t = raw.match(RE_TIME), dy = raw.match(RE_DATE_Y), dm = raw.match(RE_DATE_M);
  const day = raw.match(RE_DAY), part = raw.match(RE_DAYPART), dur = raw.match(RE_DUR);
  let date = "";
  if (dy) date = `${dy[1]}-${pad(dy[2])}-${pad(dy[3])}`;
  else if (dm) date = `${inferYear(+dm[1])}-${pad(dm[1])}-${pad(dm[2])}`;
  return {
    time: t ? t[0].replace(/\s/g, "") : "",
    dur: dur ? dur[0].replace(/\s+/g, "") : "",
    date, dateRaw: dy ? dy[0] : (dm ? dm[0] : ""),
    day: day ? day[0].trim() : "", part: part ? part[1] : "",
  };
}
function findMoney(raw){
  const m = raw.match(RE_MONEY);
  if (!m) return null;
  let amount = Number((m[1] || m[3] || m[4] || m[6]).replace(/,/g, ""));
  const unit = m[2] || m[5] || m[7] || "";   // 独立捕获的 k/千/w/万 后缀
  if (/[kK千]/.test(unit)) amount *= 1000;
  else if (/[wW万]/.test(unit)) amount *= 10000;
  return { amount, str: m[0] };
}
function stripTokens(raw, tokens){
  let n = raw;
  tokens.filter(Boolean).sort((a, b) => b.length - a.length).forEach(tk => { n = n.split(tk).join(" "); });
  n = n
    .replace(/^[^\p{L}\p{N}]+/u, "")                                        // 行首 emoji / 符号
    .replace(/^(酒店|住宿|活动|交通|美食|景点|早餐|午餐|晚餐|早饭|午饭|晚饭|下午茶|玩|住|吃|买)\s*[：:]?/, "") // 类别前缀
    .replace(/[，,、|。;；]+/g, " ").replace(/\s{2,}/g, " ").trim();
  // 剥离残留的孤立货币词（金额已被摘走时）
  n = n.split(/\s+/).filter(w => !/^(人民币|日元|韩元|美元|英镑|欧元|港币|円|元|块|CNY|JPY|KRW|USD|GBP|EUR|HKD|人均|合计|共计)$/i.test(w)).join(" ").trim();
  return n;
}
/* 常见城市词：用于给导入的新 Day 起城市名 */
const CITY_WORDS = /(东京|大阪|京都|奈良|北海道|札幌|函馆|小樽|名古屋|福冈|冲绳|横滨|神户|首尔|釜山|济州|伦敦|巴黎|柏林|慕尼黑|纽约|洛杉矶|旧金山|曼谷|清迈|新加坡|吉隆坡|巴厘岛|悉尼|上海|北京|杭州|苏州|南京|广州|深圳|厦门|成都|重庆|西安|青岛|大连|哈尔滨|香港|澳门|台北|台中|高雄)/;
function cityGuess(raw){
  const m = raw.match(CITY_WORDS);
  return m ? m[1] : ""; // 无匹配返回空，由调用方回退
}
function isFood(raw){
  return FOOD_WORDS.test(raw) || FOOD_SUFFIX.test(raw);
}
function guessSpotType(raw){
  if (/(酒店|住宿|民宿|旅馆|hotel|入住)/i.test(raw)) return "hotel";
  if (/(JR|地铁|巴士|公交|航班|机票|车票|新干线|缆车|电车|火车|渡轮|船|taxi|自驾)/i.test(raw) || RE_MOVE_ICO.test(raw) || RE_ROUTE.test(raw)) return "transport";
  if (isFood(raw) || /(餐|饭|咖啡|居酒屋|食堂|料理|点心|小吃)/i.test(raw)) return "food";
  return "spot";
}
function transportIco(raw){
  return /✈|航班|飞机|机票|🛫|🛬/.test(raw) ? "✈️" : /船|渡轮|轮渡|⛴|🚢/.test(raw) ? "⛴️" : "🚄";
}
function isTitleLike(raw){
  const t = raw.replace(RE_EMOJI, "").trim();   // 先剥 emoji，再判前缀（🏨酒店：… 也拦得住）
  if (t.length < 2 || t.length > 30) return false;
  if (RE_TIME.test(t) || RE_DATE_Y.test(t) || RE_DATE_M.test(t) || RE_MONEY.test(t)) return false;
  if (RE_DAYPART.test(t) || RE_TITLE_BAD.test(t)) return false;
  if (/(酒店|旅馆|民宿|宾馆|hotel|hostel|inn|航班|机场|车站|JR|地铁|交通)/i.test(t)) return false;
  if (!/[\u4e00-\u9fa5A-Za-z]/.test(t)) return false; // 至少含中文或字母
  return true;
}
function classify(raw, when, money, name){
  const hasWhen = when.time || when.date || when.day || when.part;
  if (hasWhen) {
    // 纯时间行：剥离日期/时间/时段后没有实质内容
    const bare = !name || name.replace(/\s/g, "").length <= 2
      || /^(第?\s*\d+\s*天|D\d+|Day\s*\d+|全天|白天|上午|下午|晚上|自由活动|机动)$/i.test(name.replace(/\s/g, ""));
    if (bare) return "time";
    if (isTransportLine(raw)) return "transport";
    if (RE_COMMERCE.test(raw) || RE_LANDMARK.test(raw)) return "spot";
    if (isFood(raw)) return "food";
    if (/(活动|游玩|参观|体验|游览|看展|泡汤|滑雪|演出|表演|落地|起飞|出发|到达|抵达|入住|退房)/.test(raw)) return "activity";
    return "spot";
  }
  if (money) {
    // 美食带金额也归「美食」（金额写入卡片人均）；交通+金额归「交通」（票价写入卡片）
    if (RE_COMMERCE.test(raw) || RE_LANDMARK.test(raw)) return "spot";
    if (isFood(raw)) return "food";
    if (isTransportLine(raw)) return "transport";
    return "budget";
  }
  if (RE_COMMERCE.test(raw) || RE_LANDMARK.test(raw)) return "spot";
  if (isFood(raw)) return "food";
  if (/(酒店|住宿|民宿|旅馆|hotel|check.?in|入住|退房)/i.test(raw)) return "spot";
  if (isTransportLine(raw)) return "transport";
  if (/(活动|游玩|参观|体验|游览|逛街|打卡|看展|泡汤|滑雪|演出|表演|漫步|探索|自由活动)/.test(raw)) return "activity";
  if (/(仓库|站|机场|餐厅|街|馆|桥|町|谷|村|城|商店|码头)/.test(raw)) return "spot";
  if (isTitleLike(raw)) return "title";
  return "note";
}
/* 从全文识别旅程标题与起止日期（导入端可修改） */
function parseMeta(lines){
  const dates = [];
  for (const raw of lines){
    const dy = raw.match(RE_DATE_Y), dm = raw.match(RE_DATE_M);
    if (dy) dates.push(new Date(+dy[1], +dy[2] - 1, +dy[3]));
    else if (dm) dates.push(new Date(inferYear(+dm[1]), +dm[1] - 1, +dm[2]));
  }
  /* 标题优先取全文前几行（标题几乎总在开头） */
  const head = lines.slice(0, 5), rest = lines.slice(5);
  const title = head.find(isTitleLike) || rest.find(isTitleLike) || "";
  const day = d => d ? `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}` : "";
  return {
    title,
    start: dates.length ? day(new Date(Math.min(...dates))) : "",
    end:   dates.length ? day(new Date(Math.max(...dates))) : "",
    dest: "",
  };
}

export function parseText(text){
  const lines = String(text || "").split(/[\r\n]+/).map(s => s.trim()).filter(Boolean);
  const out = [];
  lines.forEach(raw => {
    if (raw.length > 400) raw = raw.slice(0, 400);
    const when = extractWhen(raw);
    const money = findMoney(raw);
    let name = stripTokens(raw, [when.dateRaw, when.time, when.dur, money && money.str, when.day, when.part]);
    if (!name) name = raw.slice(0, 30);
    const target = classify(raw, when, money, name);
    // 名称只是「待定 / 待确认 / 机动」这类占位词 → 归入备注，不生成卡片
    const finalTarget = /^(待定|待确认|机动|待安排)$/.test(name.trim()) ? "note" : target;
    const hasWhen = when.time || when.date || when.day || when.part;
    const confidence = finalTarget === "time" ? 85
      : hasWhen ? 95 : money ? 90 : finalTarget === "title" ? 80 : finalTarget === "note" ? 70 : 82;
    out.push({
      id: uid("c"), raw, time: when.time, dur: when.dur, date: when.date, cityGuess: cityGuess(raw),
      name: name.slice(0, 40), amount: money ? money.amount : 0, cur: money ? guessCur(raw) : "CNY",
      target: finalTarget, cat: guessCat(raw), type: guessSpotType(raw),
      ico: finalTarget === "transport" ? transportIco(raw) : guessIco(guessSpotType(raw)),
      selected: true, confidence,
    });
  });
  return { rows: out, meta: parseMeta(lines) };
}

/* ---------- 重复检测：与现有行程 / 预算 / 草稿内部比对 ---------- */
function normName(s){
  return String(s || "").toLowerCase()
    .replace(CITY_WORDS, "")                                              // 城市前缀不算差异
    .replace(/(全天|白天|上午|中午|午后|下午|晚上|清晨|凌晨|傍晚|夜里|夜晚)/g, "") // 时段词不算差异
    .replace(/[\s\p{P}\p{S}]+/gu, "");
}
function markDupes(rows){
  const s = store.state;
  const existing = new Set();
  s.days.forEach(d => (d.spots || []).forEach(x => existing.add(normName(x.name))));
  s.budgets.forEach(b => existing.add(normName(b.name)));
  const seen = new Set();
  let dupes = 0;
  rows.forEach(c => {
    if (!["spot", "activity", "food", "transport", "budget"].includes(c.target)) return;
    const k = normName(c.name);
    if (existing.has(k) || seen.has(k)) { c.dup = true; c.selected = false; dupes++; }
    else c.dup = false;
    seen.add(k);
  });
  return dupes;
}

/* ---------- 导入视图 ---------- */
export function render(){
  const s = store.state;
  const rows = draft.length ? draft.map((c, i) => `
    <tr data-idx="${i}" class="${c.selected ? "" : "off"} ${c.dup ? "dup" : ""}">
      <td><input type="checkbox" data-input="imp-check" data-idx="${i}" ${c.selected ? "checked" : ""} title="勾选后写入计划"></td>
      <td class="raw" data-label="原文" title="${esc(c.raw)}">${esc(c.raw.slice(0, 46))}${c.dup ? ` <span class="chip" style="background:#fff3c9;color:#a06a00;">⚠ 重复</span>` : ""}</td>
      <td data-label="板块"><select data-change="imp-field" data-idx="${i}" data-field="target">
        ${TARGETS.map(t => `<option value="${t[0]}" ${c.target === t[0] ? "selected" : ""}>${t[1]}</option>`).join("")}
      </select></td>
      <td data-label="时间"><input data-input="imp-field" data-idx="${i}" data-field="time" value="${esc(c.time || c.dur || "")}" placeholder="09:00 / 40min"></td>
      <td data-label="名称"><input data-input="imp-field" data-idx="${i}" data-field="name" value="${esc(c.name)}"></td>
      <td data-label="金额"><input data-input="imp-field" data-idx="${i}" data-field="amount" type="number" step="0.01" value="${c.amount || ""}" placeholder="留空 = 无金额"></td>
      <td data-label="单位"><select data-change="imp-field" data-idx="${i}" data-field="cur">
        ${CURRENCIES.map(cu => `<option value="${cu}" ${c.cur === cu ? "selected" : ""}>${cu}</option>`).join("")}
      </select></td>
      <td data-label="置信"><span class="tag ${c.confidence >= 85 ? "ok" : "low"}">${c.confidence}%</span></td>
    </tr>`).join("") : "";

  return `
  <div class="page-head"><h2>📤 导入旅行计划</h2><p>上传已有计划或粘贴文字，自动拆成「时间 → 行程 / 地点 → 地点卡 / 金额 → 预算」，确认后写入各板块。</p></div>

  <div class="grid-2">
    <div class="card">
      <h3>① 选择文件</h3>
      <label class="drop-zone" for="impFile">
        <div class="dz-ico">📥</div>
        <b>点击选择 或 拖入文件</b>
        <span>支持 .txt .md .csv .json .docx .xlsx .pdf（可多选）</span>
      </label>
      <input type="file" id="impFile" data-change="imp-file" multiple accept=".txt,.md,.csv,.json,.docx,.xlsx,.xls,.pdf" hidden>
      <div class="hint">图片（截图）请走「📷 旅行记录」上传；PDF 若无文字层，请复制文字粘贴到右侧。</div>
      <div class="form-row" style="margin-top:14px;">
        <button class="btn small ghost" data-act="imp-seed">↺ 恢复示例旅程</button>
        <button class="btn small ghost" data-act="imp-export">⬇ 导出 JSON 备份</button>
        <label class="btn small ghost" for="impBackup" style="cursor:pointer;">⬆ 导入备份</label>
        <input type="file" id="impBackup" data-change="imp-backup" accept=".json" hidden>
      </div>
      <div class="hint">备份文件含行程、预算、记录与装饰设置，可用于换设备迁移。</div>
    </div>

    <div class="card">
      <h3>② 或直接粘贴文字</h3>
      <textarea id="impText" class="ta" placeholder="例如：&#10;10/24 09:00 金森红砖仓库 游玩 1.5 小时&#10;1.21 ✈️ 函馆-札幌 JR 特急 2h&#10;10/24 12:00 小丑汉堡 人均 1200 日元&#10;住 函馆WBF海景酒店 10.23-24&#10;酒店 4k（=4000 元）&#10;伴手礼预算 4w">&#10;${esc(lastText)}</textarea>
      <div class="form-row">
        <button class="btn" data-act="imp-parse">🧠 解析为结构化字段</button>
        <button class="btn small ghost" data-act="imp-clear">清空</button>
      </div>
      <div class="hint">${lastFileName ? "最近文件：" + esc(lastFileName) + " · " : ""}金额未写单位一律按 <b>人民币 CNY</b> 记账。</div>
    </div>
  </div>

  <div class="card">
    <div class="row-between imp-head">
      <h3>③ 解析结果 · 字段映射 <span class="dim">（${draft.length} 条，可逐条编辑）</span></h3>
      <div class="row-gap imp-actions">
        <button class="btn small ghost" data-act="imp-all" data-v="1">全选</button>
        <button class="btn small ghost" data-act="imp-all" data-v="0">全不选</button>
        <button class="btn small" data-act="imp-apply" ${draft.length ? "" : "disabled"}>✓ 确认并写入计划</button>
      </div>
    </div>
    ${draft.length ? `
    <div class="tbl-wrap"><table class="tbl">
      <thead><tr><th></th><th>原文片段</th><th>目标板块</th><th>时间</th><th>名称 / 备注</th><th>金额</th><th>单位</th><th>置信度</th></tr></thead>
      <tbody>${rows}</tbody>
    </table></div>
    <div class="imp-meta-box">
      <div class="imp-meta-title">🏷 旅程信息 <span>（识别自你导入的内容，可直接修改；确认写入后会成为首页海报的标题与日期）</span></div>
      <div class="form-row">
        <input data-input="imp-meta" data-field="title" value="${esc(meta.title)}" placeholder="旅程标题（如：Japan又又玩!）">
        <input data-input="imp-meta" data-field="dest" value="${esc(meta.dest)}" placeholder="目的地（可手填）">
      </div>
      <div class="form-row">
        <input type="date" data-input="imp-meta" data-field="start" value="${esc(meta.start)}" placeholder="开始日期">
        <input type="date" data-input="imp-meta" data-field="end" value="${esc(meta.end)}" placeholder="结束日期">
        <span class="dim" style="align-self:center;">日期由计划中出现的时间自动汇总</span>
      </div>
    </div>
    <div class="hint">低置信度条目建议人工确认；<b>⚠ 重复</b> 行默认不勾选（避免重复导入），勾选即覆盖导入。带日期/时间的行归入<b>行程</b>，只有带货币单位（元/日元/¥…）或“人均/费用”字样的行才归入<b>预算</b>；美食（咖喱鸡肉饭、朗姆葡萄饼干…）、商店与地标自动识别为对应类型。</div>` : `
    <div class="empty">还没有解析结果。上传文件或粘贴文字后点「🧠 解析为结构化字段」。</div>`}
  </div>

  <div class="card">
    <h3>④ 当前计划概览</h3>
    <div class="stat-row">
      <div class="stat"><b>${s.days.length}</b><span>天数</span></div>
      <div class="stat"><b>${s.days.reduce((a,d) => a + (d.spots||[]).length, 0)}</b><span>地点卡</span></div>
      <div class="stat"><b>${s.budgets.length}</b><span>预算条目</span></div>
      <div class="stat"><b>${s.records.length}</b><span>旅行记录</span></div>
    </div>
  </div>

  <div class="card share-entry">
    <h3>⑤ 和搭子共享这份计划</h3>
    <div class="hint">生成一条分享链接发给搭子，他打开就能收下这份计划（作为独立副本，不会互相覆盖）。各自改完再分享一次即可回传更新；需要照片请用「下载分享文件」。</div>
    <div class="row-gap">
      <button class="btn small" data-act="share-open">🔗 生成分享链接 / 收下搭子的计划</button>
    </div>
  </div>`;
}

/* ---------- 应用导入 ---------- */
/* 目的地 → 推荐风景主题：导入后自动匹配，避免「日本行程配纽约图」 */
const DEST_SCENES = [
  [/北海道|函馆|札幌|小樽|登别|富良野|洞爷/, "hokkaido"],
  [/东京|横滨|箱根|镰仓|富士|浅草|新宿|涩谷/, "tokyo"],
  [/京都|大阪|奈良|神户|宇治|岚山/, "kyoto"],
  [/首尔|釜山|济州|首尔塔|韩国|明洞/, "seoul"],
  [/伦敦|英国|爱丁堡|大本钟|剑桥|牛津/, "london"],
  [/纽约|洛杉矶|旧金山|美国|芝加哥|西雅图/, "newyork"],
  [/德国|慕尼黑|柏林|天鹅堡|法兰克福|科隆/, "germany"],
];
function matchScene(text){
  for (const [re, id] of DEST_SCENES) if (re.test(text)) return id;
  return "";
}
function applyImport(){
  const picked = draft.filter(c => c.selected);
  if (!picked.length) { toast("请至少勾选一条"); return; }
  store.update(s => {
    /* 旅程信息（标题 / 起止日期 / 目的地）：识别自导入内容，非空才覆盖 */
    if (meta.title && meta.title.trim()) s.trip.title = meta.title.trim();
    if (meta.dest && meta.dest.trim()) s.trip.dest = meta.dest.trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(meta.start || "")) s.trip.start = meta.start;
    if (/^\d{4}-\d{2}-\d{2}$/.test(meta.end || "")) s.trip.end = meta.end;
    /* 目的地变了 → 自动切换匹配的风景主题（用户上传的自定义背景优先，不受影响） */
    const sceneId = matchScene((meta.dest || "") + " " + picked.map(c => c.raw).join(" ").slice(0, 2000));
    if (sceneId && !s.prefs.customBg && s.prefs.theme !== sceneId) s.prefs.theme = sceneId;
    const notes = [];
    picked.forEach(c => {
      if (c.target === "title") { if (c.name && c.name.trim()) s.trip.title = c.name.trim(); return; }
      if (c.target === "time") {
        if (/^\d{4}-\d{2}-\d{2}$/.test(c.date || "")) {
          if (!s.trip.start || c.date < s.trip.start) s.trip.start = c.date;
          if (!s.trip.end || c.date > s.trip.end) s.trip.end = c.date;
        }
        return;
      }
      if (c.target === "note") { notes.push(c.name); return; }
      if (c.target === "budget") {
        s.budgets.push({ id:uid("b"), cat:c.cat, plan:0, name:c.name || "导入支出", amount:Number(c.amount)||0, cur:c.cur || "CNY", date:c.date || today() });
        return;
      }
      /* spot / activity / food / transport → 行程卡；按行内日期分配到对应 Day，无匹配则新建 */
      const type = c.target === "activity" ? "activity" : c.target === "food" ? "food"
        : c.target === "transport" ? "transport" : (c.type || "spot");
      const ico = type === "transport" ? transportIco(c.raw)
        : { hotel:"🏨", transport:"🚄", food:"🍜", spot:"📍", activity:"🎡" }[type] || "📍";
      let day = null;
      if (/^\d{4}-\d{2}-\d{2}$/.test(c.date || "")) day = s.days.find(d => d.date === c.date);
      if (!day) day = s.days[s.days.length - 1];
      if (!day || (c.date && day.date !== c.date)) {
        day = { id:uid("day"), no:s.days.length + 1, date:c.date || today(), city:c.cityGuess || "导入行程", transport:"", spots:[] };
        s.days.push(day);
        s.days.sort((a, b) => String(a.date).localeCompare(String(b.date)) || a.no - b.no);
        s.days.forEach((d, i) => { d.no = i + 1; });
      }
      /* 描述只保留名称以外的补充信息，避免与标题重复 */
      const rest = stripTokens(c.raw, [c.name]);
      day.spots.push({
        id:uid("sp"), time:c.time || c.dur || "", type, ico, name:c.name || "未命名地点",
        desc: rest && rest !== c.name ? rest.slice(0, 60) : "", addr:"", mapQ:c.name, kv:[], cost:Number(c.amount)||0,
        ...gazLookup(c.name, c.cityGuess || day.city),   // 内置坐标库命中的直接写入真实经纬度
        dist:{ mode:"🚶 步行", meters:0, minutes:0 },
        guide:{ src:["导入"], text:"", tips:"" },
      });
    });
    if (notes.length) s.trip.note = (s.trip.note ? s.trip.note + "\n" : "") + notes.join("；");
  });
  draft = [];
  toast(`✅ 已写入 ${picked.length} 条${meta.title ? "，旅程标题已更新" : ""}，去「🗺 行程」「💰 预算」查看`);
}

/* ---------- 备份 ---------- */
function exportBackup(){
  const blob = new Blob([JSON.stringify(store.state, null, 2)], { type:"application/json" });
  downloadBlob(blob, `途途备份_${store.state.trip.title || "我的旅行"}_${today()}.json`);
  toast("⬇ 备份已下载");
}
function importBackupObject(obj){
  if (!obj || !obj.trip || !Array.isArray(obj.days)) { toast("⚠️ 不是有效的途途备份文件"); return false; }
  store.replace(obj);
  toast("✅ 备份已恢复");
  return true;
}

/* ---------- 事件处理 ---------- */
export const handlers = {
  async "imp-file"(el, e){
    const files = [...(el.files || [])];
    if (!files.length) return;
    let all = [];
    for (const f of files) {
      const txt = await readAsText(f);
      if (txt === "__BACKUP__") return;
      if (txt.trim()) all.push(txt);
    }
    if (!all.length) { toast("未读到文字内容，请复制文字粘贴导入"); return; }
    lastText = all.join("\n").slice(0, 20000);
    const r = parseText(lastText);
    draft = r.rows; meta = Object.assign(meta, r.meta);
    const dupes = markDupes(draft);
    toast(`🧠 解析出 ${draft.length} 条候选${dupes ? `，已自动忽略 ${dupes} 条重复（勾选可覆盖导入）` : ""}`);
  },
  async "imp-backup"(el){
    const f = el.files && el.files[0]; if (!f) return;
    try { importBackupObject(JSON.parse(await f.text())); } catch (err) { toast("⚠️ 备份文件解析失败：" + err.message); }
    el.value = "";
  },
  "imp-parse"(){
    const txt = ($("#impText") && $("#impText").value || "").trim();
    if (!txt) { toast("请先粘贴文字"); return; }
    lastText = txt;
    const r = parseText(txt);
    draft = r.rows; meta = Object.assign(meta, r.meta);
    const dupes = markDupes(draft);
    toast(`🧠 解析出 ${draft.length} 条候选${dupes ? `，已自动忽略 ${dupes} 条重复` : ""}`);
  },
  "imp-clear"(){ draft = []; lastText = ""; toast("已清空"); },
  "imp-all"(el){ const v = el.dataset.v === "1"; draft.forEach(c => c.selected = v); },
  "imp-apply"(){ applyImport(); },
  "imp-export"(){ exportBackup(); },
  "imp-seed"(){
    if (!confirm("恢复示例旅程会覆盖当前所有数据，确定吗？")) return;
    store.reset(); draft = []; toast("已恢复示例旅程");
  },
  "imp-check"(el){ const c = draft[+el.dataset.idx]; if (c) c.selected = el.checked; },
  "imp-meta"(el){ meta[el.dataset.field] = el.value; },
  "imp-field"(el){
    const c = draft[+el.dataset.idx]; if (!c) return;
    const f = el.dataset.field;
    c[f] = (f === "amount") ? Number(el.value) : el.value;
    if (f === "cur" && !RATES[c.cur]) c.cur = "CNY";
  },
};

export const getDraftCount = () => draft.length;
