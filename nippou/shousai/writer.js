/* 記入者ごとの日報（工事日報 Vr005 段階2。2026-11-15 ユーザー：データの持ち方は A＝記入者ごとのファイル）
   ・用紙（この詳細日報の書式）はそのまま。日報1つ（現場・日）の保存先を、記入者のファイル 工程データ\日報\個人_<記入者>_<年月>.json の行にする。
     行.書式 ＝ その日の用紙の中身（上・下・外注・車・天気・気温・担当者…）＋ 現場id。行の 行先・人・外注・機械・作業行 は書式から作る（工事日報の表・一覧にそのまま出る）。
   ・同じ現場・同じ日の日報は1つ。最初に書いた人（担当者）が記入者。現場ごとのファイル（現場_<id>.json）には、移した日は書かない（名簿・単価・決まりは残る）。
   ・他の人の日報も直せる（2026-11-17 ユーザー：見るだけをやめた。同時に直すのは「使用中」の札と交代で防ぐ）。
   ・記入者を押して人を選ぶと、その人の日報を見る。現場名を押すと「現場名を選ぶ」窓（2026-11-17 に入れる欄から窓へ戻した）。
   ・MOVE_FROM より前の日は今までどおり現場ごとのファイル（前の日報は動かさない）。 */
"use strict";
const MOVE_FROM = "2026-11-01";
const WS = { files: {}, cache: {}, seen: {}, sent: {}, where: {}, done: {}, allow: {}, busy: false, readOk: false, dups: [], lost: [], unknown: [], filled: [] };   // files: ファイル名 → eTag／sent・where・done: "現場id|日" ごと
const wKey = (sid, k) => sid + "|" + k;
const wFile = (who, k) => `個人_${nk(who)}_${k.slice(0, 7)}.json`;
const myName = () => (typeof ME !== "undefined" && ME && ME.名前) || "";

/* ---------- 日報のフォルダを読む・書く ---------- */
const WDEMO = "nippou_demo_v4";
const wDemo = () => { try { return JSON.parse(localStorage.getItem(WDEMO)) || {}; } catch (e) { return {}; } };
const wUrl = name => `${GRAPH}/drives/${CFG.kotei.driveId}/items/${CFG.kotei.itemId}:/${enc("日報" + (name ? "/" + name : ""))}`;
const wStore = {
  async list() {
    if (DEMO) return Object.entries(wDemo()).filter(([n]) => n.startsWith("日報/")).map(([n, x]) => ({ name: n.slice(3), eTag: x.eTag }));
    const out = []; let url = wUrl() + ":/children?$top=999";   // $select を付けない：中身のアドレスも一緒にもらう
    while (url) {
      const res = await fetch(url, { headers: { Authorization: "Bearer " + await token() } });
      if (res.status === 404) return out; if (!res.ok) throw httpErr(res, "日報の一覧");
      const j = await res.json(); j.value.forEach(x => { if (x.file) out.push({ name: x.name, eTag: x.eTag, url: x["@microsoft.graph.downloadUrl"] }); }); url = j["@odata.nextLink"] || null;
    }
    return out;
  },
  async get(name, it) {
    if (it && it.url) { const x = await getByUrl(it); if (x) return x; }
    if (DEMO) { const x = wDemo()["日報/" + name]; return x ? { data: JSON.parse(JSON.stringify(x.data)), eTag: x.eTag } : null; }
    const res = await fetch(wUrl(name), { headers: { Authorization: "Bearer " + await token() } });
    if (res.status === 404) return null; if (!res.ok) throw httpErr(res, name);
    const m = await res.json(), b = await fetch(m["@microsoft.graph.downloadUrl"], { cache: "no-store" });
    if (!b.ok) throw httpErr(b, name); return { data: await b.json(), eTag: m.eTag };
  },
  async put(name, data, eTag) {
    if (DEMO) { const a = wDemo(), cur = a["日報/" + name]; if (eTag ? (!cur || cur.eTag !== eTag) : cur) throw Object.assign(new Error("保存 412"), { status: 412 });
      const t = "w" + Date.now() + Math.random().toString(36).slice(2, 5); a["日報/" + name] = { data, eTag: t }; localStorage.setItem(WDEMO, JSON.stringify(a)); return { eTag: t }; }
    const res = await fetch(wUrl(name) + ":/content" + (eTag ? "" : "?@microsoft.graph.conflictBehavior=fail"), { method: "PUT",
      headers: { Authorization: "Bearer " + await token(), "Content-Type": "application/json", ...(eTag ? { "If-Match": eTag } : {}) }, body: JSON.stringify(data) });
    if (!res.ok) throw httpErr(res, name + " の保存");
    return { eTag: (await res.json()).eTag };
  }
};

/* ---------- 用紙の中身 → 工事日報の行 ---------- */
function rowOfDay(s, k, d, old) {
  const w = d.担当者, self = rowsOf(d).find(r => r && r[0] && nk(r[0]) === nk(w));
  const ppl = (d.下 || []).filter(r => r && r[0] && !noName(r[0]) && nk(r[0]) !== nk(w)).map(r => masterName(r[0]));
  const gai = new Map();
  // 名前がわからない人（1名・8名・（名前未定））は人数だけ足す。作業員の欄に書いた外注の「1名」も
  [...(d.下 || []).filter(r => r && noName(r[0]) && r[12] && nk(r[12]) !== nk(SELF)), ...(d.外注 || [])].forEach(r => { if (!r || !r[0]) return; const co = r[12] || "（会社不明）"; if (!gai.has(co)) gai.set(co, { 業者: co, 人数: "0", 名前: [] }); const g = gai.get(co); if (!noName(r[0])) g.名前.push({ 名前: r[0], 役: /職長/.test(r[3] || "") ? "職長" : "作業員" }); g.人数 = String(+g.人数 + rowNin(r)); });
  const mach = [...new Set((d.下 || []).filter(r => r && r[5] && Number(r[7]) > 0 && !/通勤/.test(r[5])).map(r => r[5] + (r[6] ? " " + r[6] : "")))];
  const L = (d.上 || []).filter(r => r && (r[1] || r[4])).map(r => ({ 予定: String(r[1] || ""), 報告: String(r[4] || "") }));
  const sh = self ? shiftOf(self, s) : s.勤務 === "夜" ? "夜" : "昼";
  // 本社（2026-11-18）：現場名が本社 → 行先「本社」。（本社）✓ → 工事日報の「本社＋現場名」と同じ形（行先「本社」・関連現場）
  const hon = isHonshaSite(s) || !!d.本社, place = hon ? { 行先: "本社", コード: "" } : { 行先: s.略称 || s.名前, コード: s.コード || "" };
  const row = { ...(old || {}), id: (old && old.id) || uid(), ...place, 始め: self ? self[1] || "" : "", 終わり: self ? self[2] || "" : "", 終日: false, 区分: sh,
    作業行: L.length ? L : [{ 予定: "", 報告: "" }], 作業: L.map(l => l.報告 || l.予定).join("\n"), 予定: (old && old.予定) || { 人: [], 外注: [], 機械: [] },
    人: ppl, 外注: [...gai.values()], 機械: mach, 記入者: w, 書式: { ...JSON.parse(JSON.stringify(d)), 現場id: honId(s.id) }, 更新: now() };
  if (self) delete row.本人; else row.本人 = false;   // 記入者が作業員に入っていなければ代理で書いた日報
  if (hon && !isHonshaSite(s)) row.関連現場 = { 名前: s.略称 || s.名前, コード: s.コード || "" }; else delete row.関連現場;
  return row;
}
const honId = id => { if (String(id || "").startsWith(HONSHA_ID)) return HONSHA_ID; const b = honBase(); return b && b.id === id ? HONSHA_ID : id; };   // 本社は記入者ごとに分けてあっても、ファイルでは c_honsha（スマホ・工事日報と同じ）
const isMine = (r, sid) => r && r.書式 && honId(r.書式.現場id) === honId(sid);

/* ---------- 読む（2026-12-30：並べて読む・開いた日の分を先に出す） ---------- */
const wListed = async () => (await wStore.list()).filter(it => { const m = /^個人_.+_(\d{4}-\d{2})\.json$/.exec(it.name); return m && m[1] >= MOVE_FROM.slice(0, 7); });
const wMonth = it => it.name.match(/_(\d{4}-\d{2})\.json$/)[1];
const wFresh = it => WS.files[it.name] === it.eTag && !!WS.cache[it.name];
async function wFetch(it) { if (wFresh(it)) return; const r = await wStore.get(it.name, it); if (!r) return; WS.files[it.name] = r.eTag; WS.cache[it.name] = r.data; }
// ファイルの中身を日報に入れる。early：先に読んだ分だけ（どのファイルにあるかの一覧 WS.seen は作り直さない）。現場の分からない日があった月を返す
function wApply(listed, early) {
  const miss = new Set(); honFit();
  for (const it of listed) {
    const data = WS.cache[it.name]; if (!data) continue;
    Object.entries(data.日 || {}).forEach(([k, dd]) => (dd.行 || []).forEach(row => {
      if (!row.書式 || k < MOVE_FROM) return;
      let s = DB.現場.find(x => x.id === row.書式.現場id) || (honId(row.書式.現場id) === HONSHA_ID ? honBase() : null) || DB.現場.find(x => row.コード && String(x.コード) === String(row.コード));
      if (!s) { miss.add(k.slice(0, 7)); if (!early) WS.unknown.includes(it.name + " " + k) || WS.unknown.push(it.name + " " + k); return; }
      if (isHonshaSite(s) && (row.書式.担当者 || data.名前)) s = honPart(row.書式.担当者 || data.名前);   // 本社は記入者ごと
      const key = wKey(s.id, k); if (!early) (WS.seen[key] ||= []).includes(it.name) || WS.seen[key].push(it.name);
      const b = { ...row.書式 }; delete b.現場id;
      WS.where[key] = it.name; WS.done[key] = true;
      if (s.消した日[k] && s.消した日[k] >= (b.更新 || "")) return;   // この端末で消した日は戻さない（書くときに記入者のファイルからも外す）
      const a = s.日[k], text = JSON.stringify(b);
      if (!a || a.仮 || (b.更新 || "") >= (a.更新 || "")) { if (!a || JSON.stringify(a) !== text) s.日[k] = b; WS.sent[key] = text; }
    }));
  }
  return miss;
}
/* 開いたとき：マスタや現場ごとのファイルを待たずに、開いた日の日報を先に読んで出す。
   順番：見ている人・自分のその月 → その月のほかの人 → ほかの月。読んだ中身は writerSync がそのまま使う（読み直さない） */
let WE = { listed: [] };
async function writerEarly() {
  try {
    earlySite();
    const listed = await wListed(), m = UI.day.slice(0, 7), q = typeof OPEN_Q !== "undefined" ? OPEN_Q : new URLSearchParams();
    const who = [q.get("p"), q.get("w"), myName(), (day() || {}).担当者].filter(Boolean).map(nk), mine = it => who.some(w => it.name === `個人_${w}_${m}.json`);
    WE.listed = listed; WL.all = listed.length; WL.n = 0;
    const one = async it => { await wFetch(it); WL.n++; paintLoad(); };
    const cur = listed.filter(it => wMonth(it) === m), first = cur.filter(mine), rest = cur.filter(it => !mine(it));
    const p1 = pool(first, one).then(() => { if (first.length) earlyShow(first); });
    await Promise.all([p1, pool(rest, one)]);
    WL.months.add(m); earlyShow(cur);
    const others = listed.filter(it => wMonth(it) !== m);
    await pool(others, one);
    others.forEach(it => WL.months.add(wMonth(it))); WL.allMonths = true; earlyShow(listed);
    // 一覧にファイルが1つも無い月も「読み終わった」
    WL.months.add(UI.day.slice(0, 7));
  } catch (e) { console.warn("先に読めませんでした（あとの共有でもう一度読みます）", e); }
}
function earlyShow(list) {
  if (busyEditing()) { wApply(list, true); paintLoad(); return; }
  WL.miss = wApply(list, true); refreshSheet();
  if (typeof MINE !== "undefined") try { openMine(); } catch (e) { console.warn(e); }
}
// 開いている現場の、現場ごとのファイル（前の日報・記入者の決まっていない日）。この日の分だけ先に入れる
async function earlySite() {
  const s = site(); if (!WL.on || !s) return;
  const id = s.id, put = () => {
    const x = DB.現場.find(v => v.id === id), b = WL.sites.get(id), k = UI.day, d = b && (b.日 || {})[k]; if (!x || !d || x.日[k] && !x.日[k].仮) return;
    const off = [x.消した日[k], (b.消した日 || {})[k]].filter(Boolean).sort().pop(); if (!off || off < (d.更新 || "")) x.日[k] = d;
  };
  if (WL.sites.has(id)) { put(); return; }
  if (isHonPart(s)) { WL.sites.set(id, null); return; }   // 本社は記入者のファイルだけ
  if ((WE.asked ||= new Set()).has(id + WL.t)) return; WE.asked.add(id + WL.t);
  try { const r = await store.get(fileOf(id)); WL.sites.set(id, r && r.data && r.data.現場 || null); if (UI.site === id) put(); if (!busyEditing()) refreshSheet(); }
  catch (e) { console.warn("現場のファイルを先に読めませんでした", e); }
}

/* ---------- 合わせる（読む → 書く）。sync（現場ごとのファイル）のあとに流す ---------- */
async function writerSync() {
  if (!signedIn() || WS.busy || !DB.現場.length) return;
  WS.busy = true;
  try {
    // 1) 読む：記入者ごとのファイル（MOVE_FROM の月から）。変わったファイルだけ取り直し（WS.cache に中身を持つ）、
    //    どの日報がどのファイルにあるか（WS.seen）は毎回、全部のファイルの中身から作り直す（2026-11-16：読み直さなかったファイルの分を「消された」と取り違えたので）
    WS.readOk = false; WS.err = "";
    if (WL.early) await WL.early;   // 開いたときに先に読んでいる分を待つ（同じファイルを2度読まない）
    const listed = await wListed();
    await pool(listed, wFetch);
    WS.seen = {}; WS.unknown = []; wApply(listed, false);
    // 同じ現場・同じ日に、2人（2つのファイル）の日報がある → 片方しか集計されないので知らせる
    WS.dups = Object.entries(WS.seen).filter(([, a]) => a.length > 1).map(([key, a]) => { const [sid, k] = key.split("|"), s = DB.現場.find(x => x.id === sid); return `${s ? siteLabel(s) : sid} ${k}（${a.map(n => n.replace(/^個人_|_\d{4}-\d{2}\.json$/g, "")).join("・")}）`; });
    // 記入者のファイルへ移した日が、どのファイルにも無い ＝ ほかの端末で消された？ → その記入者のファイルを取り直して、本当に無いときだけ控えから外す
    WS.lost = [];
    for (const s of DB.現場) for (const [k, d] of Object.entries(s.日)) {
      const key = wKey(s.id, k);
      if (k < MOVE_FROM || d.保存先 !== "記入者" || (WS.seen[key] || []).length || !d.担当者) continue;
      if (!WS.sent[key] || WS.sent[key] !== JSON.stringify(d)) continue;   // この端末で直して、まだ書いていない（または書いたことが分からない）ものは外さない
      const name = wFile(d.担当者, k), r = await wStore.get(name);
      if (r) { WS.files[name] = r.eTag; WS.cache[name] = r.data; }
      if (!r || !listed.some(it => it.name === name)) continue;   // ファイルが読めない・一覧に無い：判断しない
      if (((r.data.日 || {})[k] || { 行: [] }).行.some(row => isMine(row, s.id))) { (WS.seen[key] ||= []).push(name); continue; }
      delete s.日[k]; WS.lost.push(`${siteLabel(s)} ${k}`); delete WS.where[key]; delete WS.done[key]; delete WS.sent[key];
    }
    if (WS.lost.length) save();
    WS.readOk = true; WS.readOnce = true;   // readOnce：一度でも読み終わった（次の読み直しの最中も false に戻さない。link.js が待つのに使う）
    // 2) 書く：MOVE_FROM からの日で、記入者が決まっていて、変わったもの
    const jobs = new Map();   // ファイル名 → [{ s, k, d|null（消す） }]
    const add = (name, j) => { if (!jobs.has(name)) jobs.set(name, []); jobs.get(name).push(j); };
    for (const s of DB.現場) {
      for (const [k, d] of Object.entries(s.日)) {
        if (k < MOVE_FROM || !hasData(d)) continue;
        if (!d.担当者 && isHonPart(s)) d.担当者 = s.書き手;
        if (!d.担当者 && !(await fillFromHaichi(s, k, d))) continue;   // 記入者が空 → 配置表のこの現場の「担当」。決まらなければ現場ごとのファイルのまま
        d.保存先 = "記入者";
        const key = wKey(s.id, k), text = JSON.stringify(d); if (WS.sent[key] === text) continue;
        const name = wFile(d.担当者, k);
        add(name, { s, k, d, text });
        if (WS.where[key] && WS.where[key] !== name) add(WS.where[key], { s, k, d: null });   // 記入者が替わった → 前の人のファイルから外す
      }
      for (const k of Object.keys(s.消した日)) { const key = wKey(s.id, k); if (s.日[k]) continue; (WS.seen[key] || (WS.where[key] ? [WS.where[key]] : [])).forEach(name => add(name, { s, k, d: null })); }   // 消した日：入っている記入者のファイル全部から外す
    }
    for (const [name, list] of jobs) {
      for (let n = 0; n < 4; n++) {
        const cur = await wStore.get(name), m = name.match(/_(\d{4}-\d{2})\.json$/)[1];
        const doc = cur ? cur.data : { 形式: "私の日報", 版: 1, 名前: list.find(j => j.d) ? masterName(list.find(j => j.d).d.担当者) : "", アカウント: "", 月: m, 日: {} };
        list.forEach(({ s, k, d }) => {
          const dd = doc.日[k] ||= { 行: [], 報告: null }, i = dd.行.findIndex(r => isMine(r, s.id));
          if (!d) { if (i >= 0) dd.行.splice(i, 1); if (!dd.行.length) dd.報告 = null; return; }
          const row = rowOfDay(s, k, d, i >= 0 ? dd.行[i] : null);
          if (i >= 0) dd.行[i] = row; else dd.行.push(row);
          dd.報告 ||= { だれ: masterName(d.担当者), いつ: "詳細日報" }; dd.更新 = now();
        });
        doc.更新 = now();
        try {
          const r = await wStore.put(name, doc, cur ? cur.eTag : null); WS.files[name] = r.eTag; WS.cache[name] = JSON.parse(JSON.stringify(doc));   // 書いた中身を覚える（次の回の一覧に入る）
          list.forEach(({ s, k, d, text }) => { const key = wKey(s.id, k); if (d) { WS.sent[key] = text; WS.where[key] = name; WS.done[key] = true; } else if (WS.where[key] === name) { delete WS.where[key]; delete WS.sent[key]; } });
          break;
        } catch (e) { if ((e.status !== 412 && e.status !== 409) || n === 3) throw e; }
      }
    }
  } catch (e) { WS.err = e.message || "読めません"; console.warn("記入者ごとの日報を合わせられませんでした", e); syncMark("err", "日報を共有できません"); $("sync").title = e.message; }
  WS.busy = false;
}
// WS.seen："現場id|日" → その日報が入っている記入者のファイル名（2つ以上なら重複）。WS.cache：ファイル名 → 中身
// 記入者が空の日：配置表のその日・この現場の「担当」（名字）から、名簿の人を1人に決める（2026-11-16 ユーザー：配置表の担当の欄を参照）
// 配置表のその日・この現場の担当者（名字 → 名簿の人。1人に決まるときだけ）。現場の欄と外注の欄（2026-11-21：外注の欄の担当も）
async function haichiTanto(s, k) {
  let H = null; try { H = await haichiDay(k); } catch (e) { return null; }
  if (!H || !H.data) return null;
  const rows = bestOf([...(H.data.現場 || []), ...(H.data.外注 || [])].filter(r => r && r.現場名), r => siteScore(s, r.現場名, r.現場コード));
  const t = [...new Set(rows.map(r => String(r.担当 || "").replace(/\s/g, "")).filter(Boolean))];
  if (t.length !== 1) return null;
  const all = [...new Set([...MS.社員, ...MS.従業員, ...(s.作業員 || []).map(w => w.名前)].map(masterName))];
  const hit = all.filter(n => nk(n).startsWith(nk(t[0])));
  return hit.length === 1 ? { name: hit[0], 版: H.版 } : null;
}
async function fillFromHaichi(s, k, d) {
  const h = await haichiTanto(s, k); if (!h) return false;
  const hit = [h.name];
  d.担当者 = hit[0]; d.担当者の元 = `配置表の担当（${h.版}）`; d.更新 = now();
  WS.filled.push(`${siteLabel(s)} ${k} → ${hit[0]}`);
  return true;
}
// 集計（画面・PDF・Excel）の前の確かめ：記入者ごとのファイルを読み終わったか・重複・消された日・現場の分からない日報
function sumWarnings() {
  const w = [];
  if (signedIn() && !WS.readOk) w.push("記入者ごとの日報をまだ読み終わっていません（共有 ✓ が出るまで待ってください）。この集計は足りない日があるかもしれません。");
  WS.dups.forEach(x => w.push("同じ現場・同じ日に2人の日報があります：" + x + "。片方しか集計されていません。どちらかを消してください。"));
  WS.unknown.forEach(x => w.push("現場が分からない日報があります：" + x + "（現場・名簿に無い現場）。集計に入っていません。"));
  WS.lost.forEach(x => w.push("ほかの端末で消された日報を、この端末からも外しました：" + x));
  return w;
}
const wRenderSum0 = renderSum;
renderSum = function (all) {
  wRenderSum0(all);
  const w = sumWarnings(); if (!w.length) return;
  const box = document.createElement("div"); box.className = "sumwarn"; box.innerHTML = `<b>⚠ 集計を使う前に確かめてください</b><ul>${w.map(x => `<li>${esc(x)}</li>`).join("")}</ul>`;
  $("sumBody").prepend(box);
};
for (const f of ["exportXlsx", "printDays"]) {
  const f0 = window[f];
  window[f] = function (...a) { const w = sumWarnings(); if (w.length && !confirm("集計を使う前に確かめてください：\n・" + w.join("\n・") + "\n\nこのまま出しますか？")) return; return f0.apply(this, a); };
}
// 現場ごとのファイルには、記入者のファイルへ移した日を書かない（名簿・単価・決まりは残る）
siteForShare = s => { const days = {}; Object.entries(s.日).forEach(([k, d]) => { if (d && d.仮) return; if (!(k >= MOVE_FROM && WS.done[wKey(s.id, k)] && d.担当者)) days[k] = d; }); return { ...s, 日: days }; };
const wSync0 = sync;
// 工事日報から本社の行で開いたとき：日報を読み終わってから、押した人の入っている本社の日報を探し直す（1回だけ）
function honEntryAgain() {
  const H = LK.hon; if (!H || !WS.readOk) return; LK.hon = null;
  if (UI.site !== H.id || UI.day !== H.k || day()) return;
  const s = honOf(H.who, H.k); if (s && s.id !== UI.site) detailSelectSite(s.id, H.k);
}
// 一度でも読み終わったら「読み込み中」を消す。読めなかったときは、読めなかったと出す（次の回で読めたら消える）
function loadCheck() { if (WS.readOnce && !SY.err && !SY.busy) { if (WL.on || WL.err) loadEnd(); } else if (WL.on && !WS.busy && !SY.busy && (WS.err || SY.err)) loadEnd(WS.err || SY.err); else if (WL.on && !DB.現場.length && !SY.busy) loadEnd(); }
sync = async function () { await wSync0(); await writerSync(); loadCheck(); honEntryAgain(); if (UI.tab === "sheet") refreshSheet(); if (UI.tab === "sum") renderSum(); };

/* ---------- 他の人の日報も直せる（2026-11-17 ユーザー：見るだけをやめる。同時に直すのは「使用中」の札と交代で防ぐ） ----------
   前は「他の人の日報は見るだけ・同じ現場に行った人は『この日報を直す』で直せる」だった。いまは だれの日報でも直せる。
   上に「○○さんが書いた日報です」と出すだけ。同時に直すのは、現場ごとの「使用中」の札（app.js）で止める。 */
const otherWriter = () => { const d = day(), s = site(); return !!(s && d && d.担当者 && myName() && nk(d.担当者) !== nk(myName())); };
// 新しく書く日は、自分が記入者
const wEnsure0 = ensureDay;
// 工事日報で押した行から開いたとき（link.js LK.entry）は、その行の人が記入者（2026-11-21 ユーザー）
const entryNow = () => { const E = typeof LK !== "undefined" && LK.entry; return E && E.site === UI.site && E.k === UI.day ? E : null; };
// 配置表から取り込んだ行（imp）は、配置表のその現場の担当者（entryTanto が調べる。分からなければ空＝あとで共有するときにもう一度配置表の担当から）
const entryWriter = () => { const E = entryNow(); if (!E) return ""; if (E.imp) return E.tanto || ""; return E.w ? masterName(E.w) || E.w : ""; };
// 用紙の記入者欄に出すもの（日報がまだ無い日）。null＝工事日報の行から開いていない
const entryWriterShown = () => { const E = entryNow(); if (!E || (!E.w && !E.imp)) return null; return entryWriter(); };
async function entryTanto() {
  const E = LK.entry; if (!E || !E.imp) return;
  for (let i = 0; i < 10 && !DB.現場.some(v => v.id === E.site); i++) await new Promise(r => setTimeout(r, 1000));
  const s = DB.現場.find(v => v.id === E.site); if (!s) return;
  const h = await haichiTanto(s, E.k); if (LK.entry !== E) return;
  E.tanto = h ? h.name : ""; E.tantoDone = true;
  const d = s.日[E.k]; if (d && !d.担当者 && E.tanto) { d.担当者 = E.tanto; d.担当者の元 = `配置表の担当（${h.版}）`; d.更新 = now(); save(); }
  if (UI.site === E.site && UI.day === E.k) refreshSheet();
}
ensureDay = function () { const had = day(), d = wEnsure0(); if (d && !had && isHonPart(site())) { d.担当者 = site().書き手; return d; } if (d && !had && !d.担当者) { const E = entryNow(); d.担当者 = E && E.imp ? entryWriter() : entryWriter() || myName(); } return d; };   // 配置表から取り込んだ行は自分を記入者にしない

/* ---------- 記入者を押す → その人の日報を見る（2026-11-17 ユーザー：人を選んでもその人の日報に行かなかった） ----------
   1) この日に、その人が記入者の日報 → 2) この日に、その人が作業員・外注に入っている日報 → 3) この日より前で、いちばん近い日のその人の日報。
   現場を選んであれば（人の窓の「この現場に行った人」）その現場を先に探す。 */
$("hTan").onclick = () => detailOpenPeople("view");
/* 下の日付タブ（2026-11-21 ユーザー：佐相さんの日報を見ているとき、別の日を押したら佐相さんの日報へ）
   ほかの人の日報を見ているときは、その人がその日に記入者（なければ作業員）の日報へ。無ければこの現場のその日を開いて知らせる */
// VIEW_PERSON：だれの日報を見ているか（工事日報のカレンダーで押した人 &p=・記入者の欄で選んだ人）。日付タブはこの人の日報へ（2026-11-21 ユーザー：吉田さんの日報を見ているのだから吉田さんが参加している現場）
let VIEW_PERSON = (typeof OPEN_Q !== "undefined" && OPEN_Q.get("p")) || "";
let TAB_WHO = "", TAB_EMPTY = null;   // TAB_EMPTY：{ site, k, text } その人のその日の日報が無い → 用紙を出さずに知らせる（2026-11-21 ユーザー：日曜日にも国府支管工事がある）
// 工事日報の行に出てくる人（記入者・参加者・予定の人・同じ現場の人）
const rowPeople = (doc, r) => [...(r.本人 !== false && doc.名前 ? [doc.名前] : []), ...(r.人 || []), ...((r.予定 || {}).人 || []), ...(r.同行 || [])];
async function tabDay(d) {
  if (VB === "site") { TAB_EMPTY = null; setDay(d); return; }   // この現場の日報だけを見ているとき
  const who = viewWho(), self = !!who && nk(who) === nk(myName());
  if (who) VIEW_PERSON = who;
  TAB_EMPTY = null;
  if (WL.on && !WL.months.has(d.slice(0, 7)) && WL.early) { toast("日報を読み込んでいます。読み終わったら開きます", 6000); await WL.early; if (STEP_DAY && STEP_DAY !== d) return; }   // 読む前に「日報はありません」と出さない
  if (UI.detailView === "writer" || !who) { TAB_WHO = ""; setDay(d); return; }
  TAB_WHO = self ? "" : who;
  // 1) 日報の書式で書いた日報（記入者 → 作業員の順。今の現場を先に）
  const hit = vwDays(who, d, d)[0];   // その人が書いた日報が先
  // 自分がまだ書いていない日：いまの現場の用紙で書き始められる。その日のその現場をほかの人が書いているなら、現場名が空の用紙
  if (!hit && self) { const s = site(), x = s && s.日[d]; if (s && (hasData(x) || isHonPart(s) && nk(s.書き手) !== nk(who))) { detailSelectSite("", d); toast(`${who} さんの ${jpDate(d)} の日報はまだありません。書くときは現場名を押して選んでください`, 5000); } else setDay(d); return; }
  if (hit) { if (hit.s.id === UI.site) setDay(d); else { UI.detailView = "site"; detailSelectSite(hit.s.id, d); } return; }
  // 2) 工事日報の行（配置表の取り込みなど。まだ日報の書式で書いていない）→ その現場を開いて、上に工事日報の内容（見るだけ）
  let docs = []; try { docs = await nippouDocs(d.slice(0, 7)); } catch (e) { }
  if (STEP_DAY && STEP_DAY !== d) return;   // 待っている間に、さらに先の日へ移った
  const rows = []; docs.forEach(doc => ((((doc.日 || {})[d] || {}).行) || []).forEach(r => { if (rowPeople(doc, r).some(v => nk(v) === nk(who))) rows.push({ doc, r }); }));
  const siteFor = r => { const nm = r.関連現場 && r.関連現場.名前 ? r.関連現場.名前 : r.行先, cd = r.関連現場 && r.関連現場.名前 ? r.関連現場.コード : r.コード;
    if (!nm || (/^(本社|休み|機材センター)$/.test(nm) && !(r.関連現場 && r.関連現場.名前))) return null;
    return DB.現場.find(v => cd && String(v.コード) === String(cd)) || bestOf(DB.現場, v => siteScore(v, nm))[0] || null; };
  const pick = rows.map(x => ({ ...x, s: siteFor(x.r) })).filter(x => x.s).sort((a, b) => (a.s.id === UI.site ? 0 : 1) - (b.s.id === UI.site ? 0 : 1))[0];
  if (pick) {
    const imp = /^haichi:/.test(String(pick.r.取込 || ""));
    LK.entry = { site: pick.s.id, k: d, w: imp ? "" : pick.doc.名前 || who, rid: pick.r.id || "", hon: pick.r.行先 === "本社", imp };
    if (imp) entryTanto();
    // ほかの人のまだ書いていない日は見るだけで（編集中のまま移ると、その人の日報を勝手に作ってしまうので）。書くときは「編集する」
    if (!RO) { VIEW_FIRST = true; if (LOCK.mine && LOCK.site) releaseLock(LOCK.site); LOCK.mine = false; setRO({ self: true }); }
    if (pick.s.id === UI.site) setDay(d); else { UI.detailView = "site"; detailSelectSite(pick.s.id, d); }
    return;
  }
  // 3) どちらにも無い：用紙は出さず「ありません」（本社・休みなら工事日報の行先を添える）
  const where = [...new Set(rows.map(x => x.r.行先).filter(Boolean))].join("・");
  TAB_EMPTY = { site: UI.site, k: d, text: `${who} さんの ${jpDate(d)}（${WD[wd(d)]}）の日報はありません${where ? `（工事日報では「${where}」）` : ""}。下の日付で別の日を選ぶか、記入者の名前・現場名から選んでください。` };
  setDay(d);
}
// 日報が無い日（TAB_EMPTY）は用紙を隠して知らせる
const browse0 = detailRenderBrowse;
detailRenderBrowse = function () {
  browse0();
  [["bPrevD", "前"], ["bNextD", "次"]].forEach(([id, t]) => { $(id).disabled = false; $(id).title = `${t}の日へ（Alt+Page${t === "前" ? "Up" : "Down"}）。日報が無い日も飛ばしません`; $(id).setAttribute("aria-label", t + "の日"); });
  const E = TAB_EMPTY, on = !!(E && !loadHold() && E.k === UI.day && E.site === UI.site && !day());
  if (!on) { if (E && E.k !== UI.day) TAB_EMPTY = null; return; }
  $("sheet").hidden = true; document.querySelector(".sheet-actions").hidden = true;
  const fx = document.querySelector("#pSheet .fbar"); if (fx) fx.hidden = true;
  $("detailEmpty").hidden = false; $("detailEmptyText").textContent = E.text;
};
$("hTan").onkeydown = e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); detailOpenPeople("view"); } };
function wPersonDays(name) {
  const n = nk(name), out = [];
  for (const s of DB.現場) for (const [k, d] of Object.entries(s.日 || {})) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(k) || !d || !hasData(d)) continue;
    const w = nk(d.担当者) === n, inRow = [...(d.下 || []), ...(d.外注 || [])].some(r => r && r[0] && nk(r[0]) === n);
    if (w || inRow) out.push({ s, k, w });
  }
  return out;
}
detailPickPerson = function (name, again) {
  const person = detailMasterPeople().find(p => nk(p.name) === nk(name));
  if (!person) { toast("マスターに登録されている人を選んでください"); detailRenderPeople(); return; }
  if (detailPeopleState.purpose === "entry") {   // ▾：この日報の記入者を決める
    if (!site() || !canEdit()) return;
    $("hTan").value = person.name; $("hTan").dispatchEvent(new Event("change")); closeDlg($("dPeople")); return;
  }
  if (WL.on && !WL.allMonths && WL.early && !again) { toast("日報を読み込んでいます。読み終わったら開きます", 6000); WL.early.then(() => detailPickPerson(name, true)); return; }
  closeDlg($("dPeople"));
  VIEW_PERSON = person.name;   // この人の日報を見る（日付タブもこの人の日報へ）
  const k = UI.day, pref = detailPeopleState.onlySite ? detailPeopleState.site : "", all = wPersonDays(person.name);
  const ps = DB.現場.find(x => x.id === pref), inPref = x => x.s.id === pref || (isHonshaSite(ps) && isHonshaSite(x.s)), rank = x => (x.w ? 0 : 2) + (inPref(x) ? 0 : 1);   // その人が書いた日報が先（2026-12-30 ユーザー：書いた人別で見る）
  VB = "who";
  const today = all.filter(x => x.k === k).sort((a, b) => rank(a) - rank(b));
  let hit = today[0], moved = false;
  if (!hit) { const before = all.filter(x => x.k < k).sort((a, b) => (b.w - a.w) || b.k.localeCompare(a.k) || rank(a) - rank(b)); hit = before[0] || all.filter(x => x.k > k).sort((a, b) => (b.w - a.w) || a.k.localeCompare(b.k))[0]; moved = !!hit; }
  if (!hit) { toast(`${person.name} さんの日報はありません`, 5000); return; }
  UI.detailWriter = person.name; UI.detailView = "site";
  detailSelectSite(hit.s.id, hit.k);
  if (moved) toast(`${person.name} さんの ${jpDate(k)} の日報はありません。いちばん近い ${jpDate(hit.k)}（${siteLabel(hit.s)}）を開きました`, 6000);
  else if (!hit.w) toast(`${person.name} さんが作業員に入っている日報です（記入者：${hit.s.日[hit.k].担当者 || "未記入"}）`, 5000);
};

/* ---------- 現場名を押すと「現場名を選ぶ」窓（2026-11-17 ユーザー：入れる欄をやめて窓に戻す。navigation.js の detailOpenSites） ---------- */
function paintWriterBar() {
  let bar = $("wrBar");
  if (!bar) { bar = document.createElement("div"); bar.id = "wrBar"; bar.className = "wrbar"; $("roBar").after(bar); }
  const d = day();
  if (!otherWriter()) { bar.hidden = true; return; }
  bar.hidden = false;
  bar.innerHTML = `✎ <b>${esc(d.担当者)}</b> さんが書いた日報です。直したときは、${esc(d.担当者)} さんにも知らせてください。`;
}
const wRS0 = refreshSheet;
/* 現場名が空でも、記入者のその日の日報を見せる（2026-12-30 ユーザー：現場名が選択されていなくても、記入者が選択されているのでその人の日報を見れるように）。
   もとは「1月28日の日報が無い」：11月より前の日は作業報告のカレンダーに出ず、その日を押すと現場なしの白紙が開くので、消えたように見えた。
   ・記入者の日報（無ければ、作業員に入っている日報）が1つなら開く。2つ以上なら、上の帯で現場を選んでもらう。読み終わるまでは帯だけ（あとから2つ目が来ることがある）
   ・窓を開いている間・入力の最中は動かさない。別の現場の日報を書くときは、開いた日報の現場名から選ぶ */
const blankWho = () => $("hTan").value.trim() || myName();
function blankDays() {
  const who = blankWho(); if (site() || !who) return [];
  const L = wPersonDays(who).filter(x => x.k === UI.day), w = L.filter(x => x.w); return w.length ? w : L;
}
let BLANK_T = null;
function openBlank() {
  BLANK_T = null;
  if (site() || WL.on || busyEditing() || $("pSheet").hidden || document.querySelector("dialog[open]")) return;
  const L = blankDays(); if (L.length !== 1) return;
  UI.detailView = "site"; detailSelectSite(L[0].s.id, UI.day);
  toast(`${blankWho()} さんの ${jpDate(UI.day)} の日報（${siteLabel(L[0].s)}）を開きました。別の現場の日報を書くときは、現場名を押して選んでください`, 6000);
}
function paintDayBar() {
  let bar = $("dyBar");
  if (!bar) { bar = document.createElement("div"); bar.id = "dyBar"; bar.className = "wrbar"; $("roBar").after(bar);
    bar.onclick = e => { const b = e.target.closest("[data-sid]"); if (b) { UI.detailView = "site"; detailSelectSite(b.dataset.sid, UI.day); } }; }
  const L = blankDays();
  bar.hidden = !L.length;
  bar.innerHTML = L.length ? `<b>${esc(blankWho())} さんの ${jpDate(UI.day)} の日報があります。</b>押すと開きます： ${L.map(x => `<button type="button" data-sid="${esc(x.s.id)}">${esc(siteLabel(x.s))}</button>`).join(" ")}` : "";
  if (L.length === 1 && !BLANK_T) BLANK_T = setTimeout(openBlank, 0);
}
refreshSheet = function () { if (WL.on) earlySite(); wRS0(); paintWriterBar(); paintDayBar(); paintViewBar(); };

/* ================= だれの日報を見ているか（2026-12-30 ユーザー：基本は書いた人別で見る。その現場だけを追いたいときは、現場名を指定してこの現場の日報を見るようにする） =================
   VB "who"（いつもこちらで開く）：日付タブ・日付の窓・前後の日報は、見ている人（viewWho）が書いた日報へ。現場が変わっても追う。書いた日報が無い日は、作業員で入っている日報。
   VB "site"：いま開いている現場の日報だけ（だれが書いても）。上の帯のボタンか、「現場名を選ぶ」窓の「この現場の日報だけを見る」で切り替える。 */
var VB = "who";
function viewWho() {
  const d = day(), w = d && hasData(d) && !d.仮 ? String(d.担当者 || "").trim() : "";
  // 見ている人と関係のない日報を開いた（現場名から選んだ・検索から来たなど）：その日報を書いた人に替える
  if (w && VIEW_PERSON && nk(VIEW_PERSON) !== nk(w) && !rowsOf(d).some(r => r && nk(r[0]) === nk(VIEW_PERSON))) VIEW_PERSON = w;
  return VIEW_PERSON || w || TAB_WHO || entryWriter() || myName();
}
const NKM = new Map(), nkm = v => { let k = NKM.get(v); if (k === undefined) { if (NKM.size > 5000) NKM.clear(); NKM.set(v, k = nk(v)); } return k; };
// a〜b の、その人の日報 [{ s, k, w }]（w＝書いた人）。日の順、同じ日は 書いたもの → いまの現場 の順
function vwDays(name, a, b) {
  const n = nk(name), out = []; if (!n) return out;
  for (const s of DB.現場) for (const k of Object.keys(s.日 || {})) {
    if (k < a || k > b || !/^\d{4}-\d{2}-\d{2}$/.test(k)) continue; const d = s.日[k]; if (!d || d.仮 || !hasData(d)) continue;
    const w = nkm(d.担当者 || "") === n; if (w || rowsOf(d).some(r => r && r[0] && nkm(r[0]) === n)) out.push({ s, k, w, d });
  }
  const r = x => (x.w ? 0 : 2) + (x.s.id === UI.site ? 0 : 1); return out.sort((x, y) => x.k < y.k ? -1 : x.k > y.k ? 1 : r(x) - r(y));
}
const vwOpen = x => { TAB_EMPTY = null; UI.detailView = "site"; detailSelectSite(x.s.id, x.k); };
// 前・次の日報（いまの見かたで）
detailStep = function (n) {
  detailCommit(); const s = site(), who = viewWho();
  let L = VB === "site" ? (s ? Object.keys(s.日).filter(k => hasData(s.日[k])).sort().map(k => ({ s, k })) : []) : vwDays(who, "0", "9");
  if (VB === "who" && L.some(x => x.w)) L = L.filter(x => x.w || (s && x.s.id === s.id && x.k === UI.day));   // 書いた日報があれば、それだけを順に
  const i = L.findIndex(x => s && x.s.id === s.id && x.k === UI.day), x = i >= 0 ? L[i + n] : n > 0 ? L.find(y => y.k > UI.day) : L.filter(y => y.k < UI.day).pop();
  if (!x) { toast(`${VB === "site" ? "この現場" : who + " さん"}の${n > 0 ? "次" : "前"}の日報はありません`); return; }
  if (VB === "who") VIEW_PERSON = who; vwOpen(x);
};
function setView(v) {
  const who = viewWho(); if (v === "site" && !site()) { toast("先に現場名を押して、現場を選んでください", 4000); return; }
  VB = v; TAB_EMPTY = null; if (v === "who") VIEW_PERSON = who;
  refreshSheet(); toast(v === "site" ? `${siteLabel(site())} の日報だけを見ます。日付を押すと、だれが書いてもこの現場の日報を開きます` : `${who} さんの日報を見ます。日付を押すと、現場が変わってもこの人の日報を開きます`, 5000);
}
function paintViewBar() {
  let bar = $("vwBar");
  if (!bar) { bar = document.createElement("div"); bar.id = "vwBar"; bar.className = "wrbar vwbar"; $("roBar").before(bar);
    bar.onclick = e => { const b = e.target.closest("button"); if (!b) return; const v = b.dataset.vw;
      if (v === "site" || v === "who") setView(v); else if (v === "person") detailOpenPeople("view"); else if (v === "prev" || v === "next") detailStep(v === "next" ? 1 : -1); else if (v === "month") siteMonthOpen();
      else if (b.dataset.sid) { VIEW_PERSON = viewWho(); vwOpen({ s: { id: b.dataset.sid }, k: UI.day }); } }; }
  const s = site(), who = viewWho(), step = `<span class="vwst"><button type="button" class="sub small" data-vw="prev">◀ 前の日報</button><button type="button" class="sub small" data-vw="next">次の日報 ▶</button></span>`;
  bar.classList.toggle("bysite", VB === "site");
  if (VB === "site" && s) { bar.innerHTML = `<b>現場：${esc(s.略称 || s.名前)}</b> の日報だけを見ています<button type="button" class="small" data-vw="who">書いた人の日報に戻る</button><button type="button" class="sub small" data-vw="month">この現場のひと月分</button>${step}`; return; }
  const more = who ? vwDays(who, UI.day, UI.day).filter(x => !s || x.s.id !== s.id) : [];
  bar.innerHTML = `<b>${who ? esc(who) + " さん" : "（名前が未入力）"}</b> の日報を見ています<button type="button" class="sub small" data-vw="person">人を替える</button>${s ? `<button type="button" class="sub small" data-vw="site">この現場の日報だけを見る</button>` : ""}${step}` +
    (s && more.length ? `<div class="vwmore">この日のほかの日報：${more.map(x => `<button type="button" class="sub small" data-sid="${esc(x.s.id)}">${esc(siteLabel(x.s))}${x.w ? "" : "（作業員で参加）"}</button>`).join("")}</div>` : "");
}
/* 「現場名を選ぶ」窓：この現場の日報を書く・開く／この現場の日報だけを見る。見るだけのときは、その日の日報が無くても新しく作らない（いちばん近い日を開く） */
let SITE_LOOK = false;
function paintSiteLook() {
  let el = $("siteLook"); if (!el) { el = document.createElement("div"); el.id = "siteLook"; el.className = "sitelook"; $("sitePinned").before(el);
    el.onclick = e => { const b = e.target.closest("[data-look]"); if (b) { SITE_LOOK = b.dataset.look === "1"; paintSiteLook(); } }; }
  el.innerHTML = [["0", "この日の日報を開く・書く"], ["1", "この現場の日報だけを見る"]].map(([v, t]) => `<button type="button" class="sub" data-look="${v}" aria-pressed="${String(SITE_LOOK === (v === "1"))}">${t}</button>`).join("");
}
const openSites0 = detailOpenSites;
detailOpenSites = function () { SITE_LOOK = VB === "site"; paintSiteLook(); return openSites0.apply(this, arguments); };
$("detailChooseSite").onclick = () => detailOpenSites();
const pickSite1 = e => {
  const b = e.target.closest("[data-select-site]"); if (!b) return;
  const id = b.dataset.selectSite, k = UI.day; closeDlg($("dSite")); UI.detailView = "site"; TAB_EMPTY = null;
  if (!SITE_LOOK) { VB = "who"; VIEW_PERSON = ""; TAB_WHO = ""; detailSelectSite(id); if (!day()) detailNewDay(UI.site, k); else refreshSheet(); return; }
  VB = "site"; const s = DB.現場.find(x => x.id === id), L = s ? Object.keys(s.日).filter(x => hasData(s.日[x])).sort() : [];
  const to = L.includes(k) ? k : L.filter(x => x < k).pop() || L.find(x => x > k) || k; detailSelectSite(id, to);
  if (!L.length) toast("この現場の日報はまだありません", 4000); else if (to !== k) toast(`${jpDate(k)} の日報はありません。いちばん近い ${jpDate(to)} を開きました`, 5000);
};
$("siteResults").onclick = pickSite1; if ($("sitePinned")) $("sitePinned").onclick = pickSite1;
// 日付のタブの印：書いた人別のときは、その人の日報がある日（薄い印＝作業員で参加しただけの日）。現場が空でも出す
const wTabs0 = renderTabs;
renderTabs = function () {
  if (VB === "site" && site()) return wTabs0();
  const who = viewWho(), [a, b] = period(UI.day), has = new Map(), md = x => +x.slice(5, 7) + "/" + +x.slice(8);
  vwDays(who, a, b).forEach(x => { if (!has.has(x.k)) has.set(x.k, []); has.get(x.k).push(x); });
  $("tabs").innerHTML = `<span class="per">${md(a)}〜${md(b)}</span>` + datesIn(a, b).map(x => { const w = wd(x);
    return `<button data-d="${x}" class="${x === UI.day ? "on " : ""}${has.has(x) ? has.get(x)[0].w ? "has " : "has join " : ""}${has.has(x) && has.get(x)[0].d.サイン ? "signed " : ""}${w === 0 ? "sun" : w === 6 ? "sat" : ""}" title="${jpDate(x)}(${WD[w]})${has.has(x) ? "　" + esc(has.get(x).map(y => siteLabel(y.s) + (y.w ? "" : "（作業員で参加）")).join("、")) : ""}">${+x.slice(8)}(${WD[w]})</button>`; }).join("");
  const on = $("tabs").querySelector(".on"); on && on.scrollIntoView({ block: "nearest", inline: "nearest" });
};   // 読み込み中に現場を替えたら、その現場のファイルも先に読む
paintWriterBar();

/* ================= 配置表の本社勤務（2026-12-30 ユーザー：配置表で本社勤務の際、それも取り込んでおいて） =================
   その人の日報が無い日に、配置表のその人の行き先を帯に出す。本社内勤なら「本社」の日報に取り込める（この日だけ／締め期間の分をまとめて）。
   ・取り込むのは自分の分だけ・今日まで・MOVE_FROM から。日報がもうある日（作業員で入っている日も）・有給や休み・自分で消した日（まとめてのとき）は入れない。
   ・取り込むと共有の日報になり、カレンダーでは報告した日になる。だれの分も勝手に書かないよう、自動にするのは「これからは自動で」に ✓ を付けた端末だけ。
   ・カレンダーに自分で書いた「本社」の行があれば、その作業内容と時間を使う。自分で「休み」と書いた日は入れない。 */
const HAI_AUTO = "report_honsha_auto", HAI_D = new Map();
let HAI_RUN = "", HAI_NG = 0, HAI_TAKING = false;
const haiAuto = () => { try { return localStorage.getItem(HAI_AUTO) === "1"; } catch (e) { return false; } };
// その日の配置表での、その人の行き先 { 版, hon（作業予定に入れる言葉）, off, sites }。居なければ null
function haiOf(r, who) {
  if (!r || !r.data) return null;
  const n = nk(who), D = r.data, nm = w => nk(masterName(String((w && w.氏名) || (typeof w === "string" ? w : "")).trim()));
  const tanto = t => { const L = nk(t) ? MS.社員.filter(x => nk(x).startsWith(nk(t))) : []; return L.length === 1 && nk(L[0]) === n; };
  const sites = [...new Set([...(D.現場 || []).filter(x => x && x.現場名 && ((x.作業員 || []).some(w => nm(w) === n) || (x.担当が行った && tanto(x.担当)))), ...(D.外注 || []).filter(x => x && x.現場名 && x.担当が行った && !x.取りやめ && tanto(x.担当))].map(x => x.現場名))];
  const h = (D.本社 || []).find(x => x && nm(x) === n);
  if (!h) return sites.length ? { 版: r.版, sites } : null;
  const t = String(h.記載 || "").normalize("NFKC").trim();
  if (/有給|有休|休み|^休|明け|代休|振替|忌引/.test(t)) return { 版: r.版, off: t, sites };
  const m = /^本社(?:内勤)?\s*\((.+?)\)?$/.exec(t);
  return { 版: r.版, sites, hon: m ? `本社内勤（${m[1].trim()}）` : /^(本社)?(内勤)?$/.test(t) ? "本社内勤" : t };
}
async function haiRead(ks) {
  for (const k of ks) if (!HAI_D.has(k)) HAI_D.set(k, await haichiDay(k));
}
// 自分がカレンダーに書いた、日報の書式でない行（配置表から取り込んだ行は除く）
const haiHand = (who, k) => { const c = WS.cache[wFile(who, k)]; return ((((c && c.日) || {})[k] || {}).行 || []).filter(r => r && !r.書式 && !r.詳細 && !/^haichi:/.test(String(r.取込 || ""))); };
const haiSpan = () => { const [a, b] = period(UI.day), t = ymd(new Date()); return datesIn(a < MOVE_FROM ? MOVE_FROM : a, b > t ? t : b); };
// 取り込む日（who＝自分）
function haiTodo(who, ks, one) {
  if (!ks.length) return []; const has = new Set(vwDays(who, ks[0], ks[ks.length - 1]).map(x => x.k)), p = honFind(who);
  return ks.filter(k => { const h = HAI_D.has(k) && haiOf(HAI_D.get(k), who); return h && h.hon && !has.has(k) && (one || !(p && p.消した日[k])) && !haiHand(who, k).some(r => r.行先 === "休み"); });
}
async function haiTake(ks, auto) {
  const who = myName(); if (HAI_TAKING || !who) return; HAI_TAKING = true;
  try {
    if (signedIn() && !DEMO) await sync();   // ほかの端末で書いた分を先に読む
    if (signedIn() && !WS.readOk) { if (!auto) toast("共有の日報をまだ読み終わっていません。少し待ってから押してください", 5000); return; }
    ks = haiTodo(who, ks, ks.length === 1 && !auto); if (!ks.length) { if (!auto) toast("取り込む日はありません"); return; }
    const s = honPart(who), [st, en] = teiji(s, "昼");
    ks.forEach(k => {
      const h = haiOf(HAI_D.get(k), who), r = haiHand(who, k).find(x => x.行先 === "本社"), L = ((r && r.作業行) || []).filter(l => l && (l.予定 || l.報告)), row = Array(16).fill("");
      row[0] = masterName(who) || who; row[1] = (r && r.始め) || st; row[2] = (r && r.終わり) || en; row[12] = companyOf(row[0], s) || SELF; row[14] = "昼";
      s.日[k] = { 天気: "", 気温: "", 担当者: who, 上: L.length ? L.map(l => ["", l.予定 || "", "", "", l.報告 || ""]) : [["", h.hon, "", "", ""]], 下: [row], 外注: [], 車: [], 備考: "", サイン: "", サイン日時: "", 人員手: false, 更新: now(), 形態: nextForm(s), 取込元: `配置表（${h.版}）` };
      delete s.消した日[k];
    });
    save(); if (ks.includes(UI.day)) { UI.detailView = "site"; TAB_EMPTY = null; detailSelectSite(s.id, UI.day); } else { renderTabs(); refreshSheet(); }
    toast(`配置表の本社勤務を ${ks.length}日分 取り込みました（${ks.map(k => +k.slice(5, 7) + "/" + +k.slice(8)).join("・")}）`, 7000);
  } finally { HAI_TAKING = false; paintHai(); }
}
function paintHai() {
  let bar = $("haiBar");
  if (!bar) { bar = document.createElement("div"); bar.id = "haiBar"; bar.className = "wrbar haibar"; $("vwBar").after(bar);
    bar.onclick = e => { const b = e.target.closest("[data-hai]"); if (!b || HAI_TAKING) return; haiTake(b.dataset.hai === "1" ? [UI.day] : haiSpan()); };
    bar.onchange = e => { if (e.target.id !== "haiAuto") return; try { localStorage.setItem(HAI_AUTO, e.target.checked ? "1" : ""); } catch (x) { } if (e.target.checked) haiTake(haiSpan()); }; }
  bar.hidden = true;
  const who = viewWho(), k = UI.day; if (VB !== "who" || !who || WL.on || !signedIn() || k < MOVE_FROM) return;
  const self = nk(who) === nk(myName()), span = self ? haiSpan() : [], ks = [...new Set([k, ...span])];
  if (ks.some(x => !HAI_D.has(x))) {   // まだ読んでいない：読んでからもう一度。読めなかったら1分は読み直さない
    const run = who + "|" + ks[0] + "|" + ks.length; if (HAI_RUN || Date.now() - HAI_NG < 60000) return; HAI_RUN = run;
    haiRead(ks).catch(e => { HAI_NG = Date.now(); console.warn("配置表を読めませんでした", e); }).then(() => { HAI_RUN = ""; if (!$("pSheet").hidden) paintHai(); }); return;
  }
  const h = haiOf(HAI_D.get(k), who), mine = vwDays(who, k, k).length > 0, todo = self ? haiTodo(who, span) : [];
  if (self && todo.length && haiAuto() && !HAI_TAKING && !busyEditing() && !document.querySelector("dialog[open]")) { setTimeout(() => haiTake(haiSpan(), true), 0); return; }
  const one = self && !mine && h && h.hon && k <= ymd(new Date()) && haiTodo(who, [k], true).length, rest = todo.filter(x => x !== k).length;
  if ((mine || !h) && !todo.length) return;
  bar.hidden = false;
  bar.innerHTML = (!mine && h ? `配置表（${esc(h.版)}）では、${esc(who)} さんは <b>${esc(h.hon || h.off || h.sites.join("・"))}</b> です。` : "") + (one ? `<button type="button" class="small" data-hai="1">この日を本社の日報に取り込む</button>` : "") +
    (rest ? `<button type="button" class="sub small" data-hai="all">この期間の本社勤務 ${todo.length}日分をまとめて取り込む</button>` : "") + (todo.length ? `<label class="haiAuto"><input type="checkbox" id="haiAuto"${haiAuto() ? " checked" : ""}> これからは自動で取り込む</label>` : "");
}
const haiRS0 = refreshSheet;
refreshSheet = function () { haiRS0.apply(this, arguments); paintHai(); };

/* ---------- 開いたときは、今日の自分の日報（2026-11-19 ユーザー：前に見ていた現場（塩浜立体）の日報が出てしまう） ----------
   ふつうに開いたとき（?open=entry・?from が無い）：今日・自分が記入者の日報を開く。まだ書いていなければ空欄（現場名を選ぶ前）で開く。
   共有を読み終わったあと・名前を入れたあとにも探し直す（開いたままで、まだ何も触っていないときだけ。2分まで）。 */
const MINE = (() => { const q = typeof OPEN_Q !== "undefined" ? OPEN_Q : new URLSearchParams(location.search); return { on: q.get("open") !== "entry" && !q.has("from"), t: Date.now(), site: null, day: "" }; })();
function myReportOn(k) {
  const me = nk(myName()); if (!me) return null;
  let hit = null;
  for (const s of DB.現場) {
    const d = s.日[k];
    if (d && hasData(d) && nk(d.担当者 || "") === me && (!hit || String(d.更新 || "") > String(hit.d.更新 || ""))) hit = { s, d };
  }
  return hit;
}
function openMine(first) {
  if (!MINE.on) return;
  if (!first) {   // 探し直し：開いたときのまま（空欄の日報）で、2分以内のときだけ
    if (Date.now() - MINE.t > 120000 || UI.site !== MINE.site || UI.day !== MINE.day || site() || $("pSheet").hidden) { MINE.on = false; return; }
  }
  const k = ymd(new Date()), hit = myReportOn(k);
  if (hit) { MINE.on = false; UI.detailView = "site"; detailSelectSite(hit.s.id, k); return; }
  if (first) {
    UI.site = null; UI.gen = null; UI.newForm = ""; UI.day = k; UI.pg = 0; UNDO = []; REDO = [];
    saveUI(); showTab("sheet"); renderAll();
    MINE.site = null; MINE.day = k;
  }
}
openMine(true);
const mineSync0 = sync;
sync = async function () { const r = await mineSync0.apply(this, arguments); try { openMine(); } catch (e) { console.warn(e); } return r; };
const mineName0 = $("nmOk").onclick;
$("nmOk").onclick = function () { const r = mineName0.apply(this, arguments); try { openMine(); } catch (e) { console.warn(e); } return r; };
