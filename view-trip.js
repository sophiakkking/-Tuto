/* ============================================================
 * 途途 Tuto · view-trip.js
 * 行程总览：Day / 地点 CRUD、时间轴、距离与交通、地图足迹、攻略卡
 * ============================================================ */
import { store, esc, toast, mapUrl, distText, autoDistance, findDay, today, mascot, mood, scene, gazLookup, geocode, haversine } from "./core.js";
import { uid as mkid } from "./data.js";
import { setPreselect } from "./view-records.js";

let curDay = null;
let openSpot = null;
let editing = null;   // {kind:'day'|'spot', id} | null
let adding = null;    // 'day' | 'spot' | null

const TYPES = [["hotel","🏨 酒店"],["spot","📍 景点"],["food","🍜 餐饮"],["transport","🚄 交通"],["activity","🎡 活动"]];
const typeIco = t => ({ hotel:"🏨", spot:"📍", food:"🍜", transport:"🚄", activity:"🎡" }[t] || "📍");

function currentDay(){
  const s = store.state;
  if (!s.days.length) return null;
  return findDay(curDay) || s.days[0];
}
/* 路线图：优先真实经纬度（导入时写入 / 异步地理编码补齐），按比例投影排布；
   相邻真实坐标点之间标注实际距离（Haversine 直线距离） */
function pinsHtml(day){
  if (!day) return "";
  const raw = day.spots || [];
  if (!raw.length) return "";
  const pts = raw.map(x => {
    let lat = x.lat, lng = x.lng;
    if (lat == null || lng == null){ const g = gazLookup(x.name, day.city); if (g){ lat = g.lat; lng = g.lng; } }
    return { id:x.id, ico:x.ico, name:x.name, mapQ:x.mapQ || x.name, lat, lng };
  });
  const geo = pts.filter(p => p.lat != null);
  let coords;
  if (geo.length) {
    const la = Math.min(...geo.map(p => p.lat)), lb = Math.max(...geo.map(p => p.lat));
    const lo = Math.min(...geo.map(p => p.lng)), lb2 = Math.max(...geo.map(p => p.lng));
    const padY = Math.max((lb - la) * 0.22, 0.004), padX = Math.max((lb2 - lo) * 0.22, 0.004);
    const spanX = ((lb2 + padX) - (lo - padX)) || 1, spanY = ((lb + padY) - (la - padY)) || 1;
    coords = pts.map(p => p.lat == null
      ? { ...p, x:null, y:null }
      : { ...p, x: 10 + (p.lng - (lo - padX)) / spanX * 80, y: 86 - (p.lat - (la - padY)) / spanY * 74 });
    let k = 0;   // 暂无坐标的点放在角落，等异步定位后归位
    coords.forEach(c => { if (c.x == null){ c.x = 4 + (k % 2) * 6; c.y = 6 + Math.floor(k / 2) * 7; k++; } });
    /* 真实位置过近的图钉轻微散开，避免标签互相压住（不改变相对方位） */
    for (let pass = 0; pass < 8; pass++) {
      for (let i = 0; i < coords.length; i++) for (let j = i + 1; j < coords.length; j++) {
        const a = coords[i], b = coords[j];
        if (a.x == null || b.x == null) continue;
        const dx = b.x - a.x, dy = b.y - a.y;
        if (Math.abs(dx) < 6.5 && Math.abs(dy) < 7.5) {
          const push = 2.1;
          if (dx >= 0) { a.x -= push; b.x += push; } else { a.x += push; b.x -= push; }
          if (dy >= 0) { a.y -= push; b.y += push; } else { a.y += push; b.y -= push; }
        }
      }
    }
    coords.forEach(c => { c.x = Math.min(97, Math.max(3, c.x)); c.y = Math.min(95, Math.max(4, c.y)); });
  } else {
    coords = pts.map((p, i) => ({ ...p, x: 14 + i * 17, y: 30 + (i % 3) * 20 }));
  }
  const line = coords.filter(c => c.lat != null);
  const path = line.map((c, i) => (i ? "L" : "M") + c.x.toFixed(1) + " " + c.y.toFixed(1)).join(" ");
  const labels = [];
  for (let i = 1; i < line.length; i++) {
    const a = line[i - 1], b = line[i];
    const m = haversine(a, b);
    if (m != null) labels.push({ x:(a.x + b.x) / 2, y:(a.y + b.y) / 2, txt: m >= 1000 ? (m / 1000).toFixed(1) + "km" : Math.round(m) + "m" });
  }
  return `<svg class="map-svg" viewBox="0 0 100 100" preserveAspectRatio="none">
      <rect width="100" height="100" fill="#eaf0e8"/>
      <path d="M0 28 H100 M0 62 H100 M26 0 V100 M62 0 V100 M84 0 V100" stroke="#dbe6d8" stroke-width="3" fill="none"/>
      <path d="M0 88 Q40 80 100 92 L100 100 L0 100Z" fill="#d6e6ef"/>
      ${line.length > 1 ? `<path d="${path}" stroke="var(--accent)" stroke-width=".8" stroke-dasharray="2 1.6" fill="none"/>` : ""}
    </svg>`
    + labels.map(l => `<span class="map-dist" style="left:${l.x}%;top:${l.y}%">${l.txt}</span>`).join("")
    + coords.map(c => `<span class="map-pin" data-sid="${c.id}" style="left:${c.x}%;top:${c.y}%">
      <span class="pin-ico">${c.ico || "📍"}</span><b>${esc(c.name)}</b></span>`).join("");
}
/* 整日路线的地图方向链接（Google Maps 多点导航） */
function dirUrl(day){
  const pts = (day && day.spots || []).filter(x => x.lat != null || x.name);
  return pts.length > 1
    ? "https://www.google.com/maps/dir/" + pts.map(p => encodeURIComponent((p.mapQ || p.name || "").trim())).join("/")
    : "";
}

function spotForm(sp, dayId){
  const isNew = !sp;
  const v = sp || { time:"", name:"", type:"spot", desc:"", addr:"", mapQ:"", lat:"", lng:"", cost:"", guide:{ text:"", tips:"" } };
  return `<form class="inline-form" data-form="spot-save" data-id="${isNew ? "" : sp.id}" data-day="${dayId}">
    <h4>${isNew ? "＋ 新增地点" : "✏️ 编辑地点"}</h4>
    <div class="form-row">
      <input name="time" value="${esc(v.time)}" placeholder="时间 09:00 – 10:30" style="flex:1;">
      <select name="type">${TYPES.map(t => `<option value="${t[0]}" ${v.type===t[0]?"selected":""}>${t[1]}</option>`).join("")}</select>
      <input name="name" value="${esc(v.name)}" placeholder="地点名称" required style="flex:2;">
    </div>
    <div class="form-row"><input name="desc" value="${esc(v.desc)}" placeholder="活动内容 / 一句话描述" style="flex:2;"><input name="cost" type="number" step="0.01" value="${v.cost||""}" placeholder="人均（默认 ¥）"></div>
    <div class="form-row"><input name="addr" value="${esc(v.addr)}" placeholder="详细地址（用于地图跳转）" style="flex:2;"><input name="mapQ" value="${esc(v.mapQ)}" placeholder="地图搜索关键词"></div>
    <div class="form-row"><input name="lat" type="number" step="any" value="${v.lat??""}" placeholder="纬度 lat"><input name="lng" type="number" step="any" value="${v.lng??""}" placeholder="经度 lng"></div>
    <div class="form-row"><input name="guideText" value="${esc((v.guide||{}).text||"")}" placeholder="攻略摘要（聚合自小红书 / 马蜂窝等）" style="flex:2;"><input name="guideTips" value="${esc((v.guide||{}).tips||"")}" placeholder="Tips 提示"></div>
    <div class="form-row"><input name="distMode" value="${esc((v.dist||{}).mode||"🚶 步行")}" placeholder="交通方式"><input name="distMeters" type="number" value="${(v.dist||{}).meters||""}" placeholder="距离 m"><input name="distMinutes" type="number" value="${(v.dist||{}).minutes||""}" placeholder="耗时 min"></div>
    <div class="form-row"><button class="btn small" type="submit">✓ 保存</button><button class="btn small ghost" type="button" data-act="cancel-edit">取消</button></div>
  </form>`;
}
function dayForm(day){
  return `<form class="inline-form" data-form="day-save" data-id="${day ? day.id : ""}">
    <h4>${day ? "✏️ 编辑这一天" : "＋ 新增一天"}</h4>
    <div class="form-row"><input name="no" type="number" min="1" value="${day ? day.no : store.state.days.length+1}" placeholder="第几天"><input name="date" type="date" value="${day ? esc(day.date) : today()}"><input name="city" value="${day ? esc(day.city) : ""}" placeholder="城市 / 区域" required></div>
    <div class="form-row"><input name="transport" value="${day ? esc(day.transport||"") : ""}" placeholder="主要交通（步行 + 市电）" style="flex:2;"></div>
    <div class="form-row"><button class="btn small" type="submit">✓ 保存</button><button class="btn small ghost" type="button" data-act="cancel-edit">取消</button></div>
  </form>`;
}

export function render(){
  const s = store.state, day = currentDay();
  if (day) curDay = day.id;
  const spots = day ? (day.spots || []) : [];
  const recsOf = id => (s.records || []).filter(r => r.spotId === id);

  return `
  <div class="page-head"><h2>🗺 行程总览</h2><p>时间、地点、活动内容、相邻地点距离与交通规划；点开卡片可看攻略与地址，一键跳转地图。</p></div>

  <div class="row-between" style="margin-bottom:12px;flex-wrap:wrap;gap:10px;">
    <div class="day-tabs">
      ${s.days.map(d => `<button class="${d.id === curDay ? "on" : ""}" data-act="day-select" data-v="${d.id}">Day ${d.no} · ${esc(d.city)}</button>`).join("")}
      <button data-act="day-add">＋ 加一天</button>
    </div>
    <div class="row-gap">
      <button class="btn small ghost" data-act="auto-dist" ${day ? "" : "disabled"}>📐 自动估算距离</button>
      <button class="btn small ghost" data-act="day-edit" ${day ? "" : "disabled"}>✏️ 编辑本日</button>
      <button class="btn small ghost" data-act="day-del" ${day ? "" : "disabled"}>🗑 删除本日</button>
    </div>
  </div>
  ${adding === "day" || (editing && editing.kind === "day") ? dayForm(editing && editing.kind === "day" ? findDay(editing.id) : null) : ""}

  <div class="trip-layout">
    <div class="card" style="margin:0;">
      <div class="row-between" style="margin-bottom:12px;">
        <h3 style="font-size:16px;">${day ? `Day ${day.no} · ${esc(day.city)} <span class="dim">${esc(day.date)} ${esc(day.transport||"")}</span>` : "还没有行程"}</h3>
        <button class="btn small" data-act="spot-add" ${day ? "" : "disabled"}>＋ 加地点</button>
      </div>      ${adding === "spot" ? spotForm(null, curDay) : ""}
      ${spots.length ? `<div class="timeline">${spots.map((sp,i) => {
        const isEdit = editing && editing.kind === "spot" && editing.id === sp.id;
        const open = openSpot === sp.id;
        const recs = recsOf(sp.id);
        return `<div class="tl-item">
          ${i ? `<span class="tl-dist">${esc(distText(sp) || "距离未填写")}</span>` : ""}
          <div class="tl-time">${esc(sp.time || "—")}</div>
          <div class="spot-card ${sp.type === "hotel" ? "hotel" : ""}" data-sid="${sp.id}">
            <h4>${sp.ico || typeIco(sp.type)} ${esc(sp.name)} ${recs.length ? `<span class="chip done">${recs.length} 条记录</span>` : ""}</h4>
            <div class="desc">${esc(sp.desc || "")}</div>
            <div class="spot-actions">
              <button class="map-btn" data-act="spot-toggle" data-v="${sp.id}">${open ? "收起详情 ▲" : "📖 详情 / 攻略"}</button>
              <a class="map-btn" href="${esc(mapUrl(sp))}" target="_blank" rel="noopener">🗺 在地图中打开 ↗</a>
              <button class="map-btn" data-act="spot-record" data-v="${sp.id}">📸 写记录</button>
              <button class="map-btn" data-act="spot-edit" data-v="${sp.id}">✏️ 编辑</button>
              <button class="map-btn" data-act="spot-move" data-v="${sp.id}" data-d="-1" title="上移">↑</button>
              <button class="map-btn" data-act="spot-move" data-v="${sp.id}" data-d="1" title="下移">↓</button>
              <button class="map-btn" data-act="spot-del" data-v="${sp.id}">🗑</button>
            </div>
            ${isEdit ? spotForm(sp, curDay) : ""}
            <div class="spot-detail ${open ? "open" : ""}">
              ${(sp.kv||[]).map(k => `<div class="kv"><b>${esc(k[0])}</b><span>${esc(k[1])}</span></div>`).join("")}
              ${sp.addr ? `<div class="kv"><b>地址</b><span>${esc(sp.addr)}</span></div>` : ""}
              ${sp.guide && (sp.guide.text || sp.guide.tips) ? `
                <div class="gtitle">📖 攻略摘要 ${(sp.guide.src||[]).map(x => `<span class="chip">${esc(x)}</span>`).join("")}</div>
                ${sp.guide.text ? `<p>${esc(sp.guide.text)}</p>` : ""}
                ${sp.guide.tips ? `<div class="warn-tip">💡 ${esc(sp.guide.tips)}</div>` : ""}` : ""}
              ${recs.length ? `<div class="gtitle">📸 我的记录</div>${recs.map(r => `<div class="rec-chip">${esc(r.text)} <span class="dim">${esc(r.ts)}</span></div>`).join("")}` : ""}
            </div>
          </div>
        </div>`;
      }).join("")}</div>` : `<div class="empty">这一天还没有地点，点「＋ 加地点」开始规划。</div>`}
    </div>

    <div class="trip-map">
      <div class="map-pins">${pinsHtml(day)}</div>
      <div class="map-tag">📍 ${day ? `Day ${day.no} 足迹 · ${spots.length} 个地点` : "暂无足迹"}${day && spots.length ? ` · <a href="${esc(mapUrl(spots[0]))}" target="_blank" rel="noopener">打开地图 ↗</a>${dirUrl(day) ? ` · <a href="${esc(dirUrl(day))}" target="_blank" rel="noopener">整日路线 ↗</a>` : ""}` : ""}</div>
    </div>
  </div>

  <div class="card" style="margin-top:16px;">
    <h3 style="font-size:15px;margin-bottom:8px;">🧭 路线概览</h3>
    <div class="dim">${s.days.map(d => `Day ${d.no} ${esc(d.city)}（${(d.spots||[]).length} 个地点 / ${esc(d.transport||"步行")}）`).join(" → ") || "暂无"}</div>
  </div>

  <div class="trip-buddy" id="tripBuddy" data-act="buddy-talk" title="点我聊聊今天的行程">
    <div class="tb-bubble" id="tbBubble"></div>
    <img src="${mascot().img}" alt="${esc(mascot().name)}">
    <span class="tb-badge">${mood().label}</span>
  </div>`;
}

/* 吉祥物的行程陪聊台词：全部由真实行程数据生成 */
function buddyLine(){
  const s = store.state, day = currentDay();
  const spots = day ? (day.spots || []) : [];
  const md = mood();
  if (!spots.length) return `${mascot().short || mascot().name}：这一天还没有地点哦，点「＋ 加地点」告诉我我们要去哪吧！`;
  const done = (s.records || []).filter(r => spots.some(x => x.id === r.spotId)).length;
  const pending = spots.filter(x => !(s.records || []).some(r => r.spotId === x.id));
  const next = pending[0];
  const dists = spots.map(x => (x.dist || {}).meters || 0).reduce((a, b) => a + b, 0);
  const pool = [
    `今天 Day ${day.no} 在${day.city}，一共 ${spots.length} 个地点要走哦，别落下我～`,
    next ? `下一站是「${next.name}」，${next.time ? next.time + " 出发，" : ""}带上水，我背上小书包！` : `这一天的地点都有记录啦，你真棒，摸摸头～`,
    dists > 300 ? `今天总共要走约 ${(dists / 1000).toFixed(1)} 公里，我的小短腿要加油了！` : `今天路程不远，可以慢慢逛～`,
    done ? `已经写过 ${done} 条记录啦，记得给好看的地方多拍点照片！` : `还没有写记录哦，每到一个地方点「📸 写记录」，回来做纪念手册要用！`,
    `点击地图上的小图钉，可以直接跳到对应的行程卡片～`,
    `${md.label.slice(0, 2)}的我今天状态不错，${md.label.slice(2) || "出发吧"}！`,
  ];
  return pool[Math.floor(Math.random() * pool.length)];
}

export const handlers = {
  "day-select"(el){ curDay = el.dataset.v; openSpot = null; adding = null; editing = null; },
  "day-add"(){ adding = "day"; editing = null; },
  "day-edit"(){ editing = { kind:"day", id:curDay }; adding = null; },
  "day-del"(){
    if (!confirm("删除这一天及其所有地点？")) return;
    store.update(s => { s.days = s.days.filter(d => d.id !== curDay); s.records = s.records.filter(r => r.dayId !== curDay); });
    curDay = null; toast("已删除该日");
  },
  "day-save"(el){
    const f = new FormData(el), id = el.dataset.id;
    store.update(s => {
      const d = id ? findDay(id) : null;
      const obj = d || { id:mkid("day"), spots:[] };
      obj.no = Number(f.get("no")) || 1; obj.date = f.get("date") || "";
      obj.city = f.get("city") || ""; obj.transport = f.get("transport") || "";
      if (!d) { s.days.push(obj); s.days.sort((a,b) => a.no-b.no); curDay = obj.id; }
    });
    adding = null; editing = null; toast("✓ 已保存");
  },
  "spot-add"(){ adding = "spot"; editing = null; },
  "spot-edit"(el){ editing = { kind:"spot", id:el.dataset.v }; adding = null; },
  "spot-del"(el){
    if (!confirm("删除这个地点？")) return;
    store.update(s => { const d = findDay(curDay); if (d) d.spots = d.spots.filter(x => x.id !== el.dataset.v); s.records = s.records.filter(r => r.spotId !== el.dataset.v); });
    toast("已删除地点");
  },
  "spot-save"(el){
    const f = new FormData(el), id = el.dataset.id, dayId = el.dataset.day;
    store.update(s => {
      const d = findDay(dayId); if (!d) return;
      const sp = id ? d.spots.find(x => x.id === id) : null;
      const obj = sp || { id:mkid("sp"), kv:[], guide:{ src:["自定义"], text:"", tips:"" } };
      obj.time = f.get("time") || ""; obj.name = f.get("name") || "未命名地点";
      obj.type = f.get("type") || "spot"; obj.ico = typeIco(obj.type);
      obj.desc = f.get("desc") || ""; obj.addr = f.get("addr") || ""; obj.mapQ = f.get("mapQ") || obj.name;
      obj.lat = f.get("lat") ? Number(f.get("lat")) : null; obj.lng = f.get("lng") ? Number(f.get("lng")) : null;
      obj.cost = Number(f.get("cost")) || 0;
      obj.guide = obj.guide || { src:[], text:"", tips:"" };
      obj.guide.text = f.get("guideText") || ""; obj.guide.tips = f.get("guideTips") || "";
      obj.dist = { mode:f.get("distMode") || "🚶 步行", meters:Number(f.get("distMeters"))||0, minutes:Number(f.get("distMinutes"))||0 };
      if (!sp) d.spots.push(obj);
    });
    adding = null; editing = null; toast("✓ 地点已保存");
  },
  "cancel-edit"(){ adding = null; editing = null; },
  "spot-toggle"(el){ openSpot = openSpot === el.dataset.v ? null : el.dataset.v; },
  "spot-record"(el){ setPreselect(el.dataset.v); window.location.hash = "#records"; toast("已切到记录页，可直接写这一站的图文"); },
  "spot-move"(el){
    const dir = Number(el.dataset.d);
    store.update(s => {
      const d = findDay(curDay); if (!d) return;
      const i = d.spots.findIndex(x => x.id === el.dataset.v), j = i + dir;
      if (i < 0 || j < 0 || j >= d.spots.length) return;
      [d.spots[i], d.spots[j]] = [d.spots[j], d.spots[i]];
    });
  },
  "auto-dist"(){
    store.update(s => { const d = findDay(curDay); if (d) autoDistance(d); });
    toast("📐 已按经纬度估算相邻地点距离与交通");
  },
  "buddy-talk"(el){
    const b = document.getElementById("tbBubble");
    if (!b) return;
    b.textContent = buddyLine();
    b.classList.add("show");
    const img = el.querySelector("img");
    img.classList.remove("m-anim-bounce", "m-anim-spin"); void img.offsetWidth; img.classList.add("m-anim-bounce");
    clearTimeout(b._tm);
    b._tm = setTimeout(() => b.classList.remove("show"), 4200);
    toast(b.textContent);
  },
};

/* ---------- 渲染后绑定：地图 ↔ 时间轴联动高亮 ---------- */
export function afterRender(){
  const cards = [...document.querySelectorAll(".spot-card[data-sid]")];
  const pins = [...document.querySelectorAll(".map-pin[data-sid]")];
  if (!cards.length || !pins.length) return;
  const pinOf = sid => pins.find(p => p.dataset.sid === sid);

  // 卡片悬停 → 对应图钉突出放大
  cards.forEach(card => {
    const p = pinOf(card.dataset.sid);
    if (!p) return;
    card.addEventListener("mouseenter", () => { p.classList.add("hot"); card.classList.add("link"); });
    card.addEventListener("mouseleave", () => { p.classList.remove("hot"); card.classList.remove("link"); });
  });
  // 点击图钉 → 滚动到对应卡片并突出显示
  pins.forEach(p => {
    p.classList.add("clickable");
    p.addEventListener("click", () => {
      const card = cards.find(c => c.dataset.sid === p.dataset.sid);
      if (!card) return;
      card.scrollIntoView({ behavior:"smooth", block:"center" });
      card.classList.add("flash");
      p.classList.add("hot");
      setTimeout(() => { card.classList.remove("flash"); p.classList.remove("hot"); }, 1800);
    });
  });
  // 滚动浏览时间轴时，进入视口的卡片其图钉自动突出
  if ("IntersectionObserver" in window) {
    const io = new IntersectionObserver(entries => {
      entries.forEach(en => {
        const p = pinOf(en.target.dataset.sid);
        if (p) p.classList.toggle("hot", en.isIntersecting && en.intersectionRatio > 0.6);
      });
    }, { rootMargin:"-20% 0px -35% 0px", threshold:[0.6] });
    cards.forEach(c => io.observe(c));
  }
  /* 异步补齐缺失坐标（内置坐标库 → Nominatim），定位成功后按真实坐标重算距离 */
  fillMissingGeo().catch(() => {});
}

/* 异步定位当前 Day 里没有经纬度的地点；内置库命中直接写入，未命中逐个请求（限速 1.05s） */
let geoBusy = false;
async function fillMissingGeo(){
  const day = currentDay(); if (!day || geoBusy) return;
  const need = (day.spots || []).filter(x => x.lat == null);
  if (!need.length) return;
  geoBusy = true;
  try {
    const got = [];
    for (const sp of need) {
      const c = await geocode(sp.name, day.city);
      if (c) got.push([sp.id, c]);
      if (need.length > 1) await new Promise(r => setTimeout(r, 1050));
    }
    if (!got.length) return;
    store.update(s => {
      const d = s.days.find(x => x.id === day.id); if (!d) return;
      got.forEach(([id, c]) => {
        const sp = d.spots.find(x => x.id === id);
        if (sp && sp.lat == null) { sp.lat = c.lat; sp.lng = c.lng; }
      });
      autoDistance(d);
    });
    toast(`📍 已自动定位 ${got.length} 个地点，相邻距离按真实坐标重新估算`);
  } finally { geoBusy = false; }
}
