/* 自社機械稼働表（2026-10-23 試作 Vr000 → 2026-10-24 Vr001：全体工程表と同じく OneDrive で共有）
   自社の機械の予約・稼働を、機械×日の表（昼／夜の2行）で持ち、遊んでいる日が見えるようにする。
   画面は GitHub Pages（kkodin/kotei の kikai\）、データは会社の OneDrive（下の「保存先」）。
   予約は全体工程表のバーと同じ形（開始・終了の文字列＋使う曜日＋その日だけの休み）にして、あとでつなげやすくする。 */
"use strict";

const LS_DATA = "kikai_v0_data", LS_VIEW = "kikai_v0_view";
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const lsGet = k => { try { return localStorage.getItem(k); } catch { return null; } };
const lsSet = (k, v) => { try { localStorage.setItem(k, v); return true; } catch { return false; } };

/* ---------- 日付（"YYYY-MM-DD" の文字列で持つ） ---------- */
const pad2 = n => String(n).padStart(2, "0");
const keyOf = d => d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
const dateOf = k => { const [y, m, d] = k.split("-").map(Number); return new Date(y, m - 1, d); };
const dayAdd = (k, n) => { const d = dateOf(k); d.setDate(d.getDate() + n); return keyOf(d); };
const dayDow = k => dateOf(k).getDay();
const dayDiff = (a, b) => Math.round((dateOf(b) - dateOf(a)) / 86400000);
const todayKey = () => keyOf(new Date());
const md = k => { const d = dateOf(k); return (d.getMonth() + 1) + "/" + d.getDate(); };
const WD = "日月火水木金土";
const addMonths = (k, n) => { const d = dateOf(k), day = d.getDate(); d.setDate(1); d.setMonth(d.getMonth() + n);
  const last = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate(); d.setDate(Math.min(day, last)); return keyOf(d); };

/* 日本の祝日（全体工程表・原価管理と同じ決まり） */
const JP_HOL = {};
function jpHolidays(y) {
  if (JP_HOL[y]) return JP_HOL[y];
  const h = {}, k = (m, d) => y + "-" + pad2(m) + "-" + pad2(d);
  const nthMon = (m, n) => { const w = new Date(y, m - 1, 1).getDay(); return 1 + ((8 - w) % 7) + (n - 1) * 7; };
  const add = (m, d, nm) => { h[k(m, d)] = nm; };
  add(1, 1, "元日"); add(1, nthMon(1, 2), "成人の日"); add(2, 11, "建国記念の日");
  if (y >= 2020) add(2, 23, "天皇誕生日");
  add(3, Math.floor(20.8431 + 0.242194 * (y - 1980) - Math.floor((y - 1980) / 4)), "春分の日");
  add(4, 29, "昭和の日"); add(5, 3, "憲法記念日"); add(5, 4, "みどりの日"); add(5, 5, "こどもの日");
  add(7, nthMon(7, 3), "海の日"); add(8, 11, "山の日"); add(10, nthMon(10, 2), "スポーツの日");
  add(9, nthMon(9, 3), "敬老の日");
  add(9, Math.floor(23.2488 + 0.242194 * (y - 1980) - Math.floor((y - 1980) / 4)), "秋分の日");
  add(11, 3, "文化の日"); add(11, 23, "勤労感謝の日");
  Object.keys(h).forEach(x => { const n = dayAdd(x, 2), mid = dayAdd(x, 1);
    if (h[n] && !h[mid] && dayDow(mid) !== 0 && mid.slice(0, 4) === String(y)) h[mid] = "国民の休日"; });
  Object.keys(h).sort().forEach(x => { if (dayDow(x) !== 0) return; let n = dayAdd(x, 1); while (h[n]) n = dayAdd(n, 1); if (n.slice(0, 4) === String(y)) h[n] = "振替休日"; });
  return JP_HOL[y] = h;
}
const holidayOf = k => jpHolidays(+k.slice(0, 4))[k] || "";
const isSunHol = k => dayDow(k) === 0 || !!holidayOf(k);
const isSat = k => dayDow(k) === 6 && !holidayOf(k);
/* 2026-12-08 ユーザー：使う曜日の「日・祝」を「日」と「祝」に分ける（日は休み・祝日は作業の現場がある）。
   祝日は曜日によらず「祝」で決める（日曜の祝日も「祝」。全体工程表の工種の 土・日・祝 と同じ）。
   予約は 日・祝 を持つ。前のデータ（日祝 だけ）は 日・祝 の両方に同じ値とみなす。日祝 は 日 と 祝 が両方 true のときだけ true にして残す（前の版の読み手のため） */
const isSun = k => dayDow(k) === 0 && !holidayOf(k);
const isHol = k => !!holidayOf(k);
const useSun = r => !!(r.日 ?? r.日祝);
const useHol = r => !!(r.祝 ?? r.日祝);
const setSunHol = (r, sun, hol) => { r.日 = !!sun; r.祝 = !!hol; r.日祝 = r.日 && r.祝; return r; };
const isWeekday = k => !isSunHol(k) && !isSat(k);          // 遊び・稼働率を数える日（月〜金・祝日を除く）
const dayClass = k => holidayOf(k) ? "hol" : dayDow(k) === 0 ? "sun" : dayDow(k) === 6 ? "sat" : "";

/* 全角の数字・記号を半角に（数字の欄。IME が入っていても受ける） */
const half = s => String(s ?? "").replace(/[０-９．，－＋]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/[,，\s]/g, "");
const num = s => { const v = parseFloat(half(s)); return isFinite(v) ? v : null; };
const yen = v => v == null ? "" : Math.round(v).toLocaleString("ja-JP");

/* ---------- データ ----------
   機械：{ id, 名前, 規格, 分類, 単価昼, 単価夜, メモ, 使わない, 台数(在庫。無ければ1), 単価品(単価表の品の key。無ければ自動) }
     分類・単価は単価表の品に対応していればそちらを使う（下の「単価表」）
   現場：{ 名前, 種類(現場／置場／整備), 色, コード, 完了, 元請・地域・工期自・工期至 など }  … 名前＝全体工程表の「社内工事名」（略称）でそろえる
   予約：{ id, 機械, 区分(昼／夜), 現場(名前), 積置き({ 現場, 請求 }。行き先が積置きのとき), 開始, 終了, 土, 日, 祝(日祝＝前の形), 休み:[日], 出勤:[日], 状態(確定／仮), メモ, メモ表示(true＝メモを稼働表にいつも出す), 更新, 交渉, 台数, 料金 }
     単価品：備考で単価が分かれるとき選んだ単価表の行の key（無ければ機械の品）。台数：その予約で使う台数（無ければ1）。料金：{ 方式(日／月／現場／基／m／枚／式), 数量, 金額(一式) }。無ければ単価表どおり
     交渉：予算の無い現場で、機材センター長と決めた特別単価（2026-10-27）。無ければ null
       { 結果(決まった／交渉中), 単価(円／日), 日, 相手, 方法(対面／電話／メール／その他), メモ, 記録(入れた時刻と人) } */
/* 2026-10-31 ユーザー：点検・整備・クレーン検査・車検 などはまとめて「整備」（現場扱いしない）。前の 修理・検査 は読むときに 整備 にする。
   予約の行き先を「整備」にすると「内容」を選ぶ（自由にも書ける）。内容がそのまま行き先の名前（Excel のセルの字）になる */
const KINDS = ["現場", "置場", "整備"];
const KIND_COLOR = { 置場: "#9aa3ad", 整備: "#b23b3b" };
const SVC_CHOICES = ["点検", "整備", "修理", "故障又は修理中", "車検", "クレーン検査", "特定自主検査", "整備(リコール)", "名義変更"];
const PALETTE = ["#3d7cc9", "#3f9a45", "#ef7d1a", "#d6457a", "#16a3a3", "#8d6e63", "#c9a400", "#5c6bc0",
  "#2e7d32", "#e65100", "#6d4c41", "#00838f", "#ad1457", "#558b2f", "#4527a0", "#f9a825"];

const emptyData = () => ({ 形式: "自社機械稼働表", 版: 1, 機械: [], 現場: [
  { 名前: "機材センター", 種類: "置場", 色: KIND_COLOR.置場, コード: "", 完了: false },
  { 名前: "故障又は修理中", 種類: "整備", 色: KIND_COLOR.整備, コード: "", 完了: false },
  { 名前: "特定自主検査", 種類: "整備", 色: KIND_COLOR.整備, コード: "", 完了: false }], 予約: [], 使いたい: [] });

/* 同じ現場の別の名前をそろえる（2026-11-13 ユーザー：阿久和南 と 阿久和南道路改良 は同じ現場。阿久和南道路改良 に統一）。読むたびに直す */
const SITE_MERGE = { "阿久和南": "阿久和南道路改良" };
function mergeSites(d) {
  Object.entries(SITE_MERGE).forEach(([a, b]) => {
    if (!d.現場.some(s => s.名前 === a) && !d.予約.some(r => r.現場 === a || r.積置き?.現場 === a)) return;
    d.予約.forEach(r => { if (r.現場 === a) r.現場 = b; if (r.積置き?.現場 === a) r.積置き.現場 = b; });
    const sa = d.現場.find(s => s.名前 === a), sb = d.現場.find(s => s.名前 === b);
    if (sa && sb) { Object.keys(sa).forEach(f => { if (sb[f] == null || sb[f] === "") sb[f] = sa[f]; }); d.現場 = d.現場.filter(s => s !== sa); }
    else if (sa) sa.名前 = b;
  });
}
function normalize(d) {
  if (!d || d.形式 !== "自社機械稼働表") throw new Error("自社機械稼働表のデータではありません");
  d.機械 = d.機械 || []; d.現場 = d.現場 || []; d.予約 = d.予約 || []; d.使いたい = d.使いたい || []; d.コメント = d.コメント || [];
  mergeSites(d);
  d.使いたい.forEach(w => { w.やり取り = w.やり取り || []; w.もと = w.もと || []; w.状態 = w.状態 || "相談中"; });
  d.予約.forEach(r => { r.休み = r.休み || []; r.出勤 = r.出勤 || []; r.未使用 = r.未使用 || []; r.状態 = r.状態 || "確定"; setSunHol(r, useSun(r), useHol(r)); });
  d.現場.forEach(s => { if (s.種類 === "修理" || s.種類 === "検査") { s.種類 = "整備"; s.色 = KIND_COLOR.整備; } });   // 2026-10-31 まとめて整備に
  return d;
}
/* ---------- 保存先 ----------
   公開した画面：会社の OneDrive「03_自社機械稼働表\稼働データ」フォルダの 稼働データ.json（Microsoft Graph。全体工程表と同じアプリ登録）。
     全員が同じファイルを読み書きする。同時に書いたときは eTag で止め、最新を読み直して自分の変更（関数）をかけ直して保存する（全体工程表の saveFile と同じ）。
   ?demo を付けたとき・ファイルを直接開いたとき（file://）：このブラウザの中だけ（localStorage）。 */
const CFG = window.KIKAI_CONFIG || {};
const DEMO = new URLSearchParams(location.search).has("demo") || location.protocol === "file:";
const SCOPES = ["User.Read", "Files.ReadWrite.All"];
const GRAPH = "https://graph.microsoft.com/v1.0";
const FILE = "稼働データ.json";
const POLL_MS = 30000;
let msalApp = null, me = { name: "試し" };

async function token() {
  try { return (await msalApp.acquireTokenSilent({ scopes: SCOPES })).accessToken; }
  catch (e) { if (e instanceof msal.InteractionRequiredAuthError) await msalApp.acquireTokenRedirect({ scopes: SCOPES }); throw e; }
}
async function g(path, opt = {}) { return fetch(GRAPH + path, { ...opt, headers: { Authorization: "Bearer " + await token(), ...(opt.headers || {}) } }); }
function httpErr(res, what) { const e = new Error(what + " " + res.status); e.status = res.status; return e; }

let folderBase = "";
async function resolveFolder() {
  const f = CFG.folder || {};
  if (f.itemId) {
    folderBase = `/drives/${f.driveId}/items/${f.itemId}`;
    /* 共有されていない人は、フォルダの中の 稼働データ.json も 404 になり「まだ機械がありません」と見えてしまう（2026-10-31）。
       先にフォルダそのものを開けるか確かめ、開けなければ「共有を頼んで」を出す */
    const res = await g(folderBase + "?$select=id");
    if (!res.ok) throw httpErr(res, "稼働データ フォルダ");
    return;
  }
  /* itemId をまだ config.js に入れていないとき（はじめだけ）：持ち主の OneDrive の道筋で探す（持ち主しか通らない）。
     見つけた ID は「データ」の小窓に出す → config.js に貼って公開し直す */
  const res = await g(`/drives/${f.driveId}/root:/${f.path.split("/").map(encodeURIComponent).join("/")}`);
  if (!res.ok) throw httpErr(res, "稼働データ フォルダ");
  const j = await res.json();
  window.FOLDER_ITEM_ID = j.id;
  folderBase = `/drives/${f.driveId}/items/${j.id}`;
}
const GraphStore = {
  p: () => folderBase + ":/" + encodeURIComponent(FILE),
  async eTag() { const res = await g(this.p() + "?$select=eTag"); if (res.status === 404) return null; if (!res.ok) throw httpErr(res, "確認"); return (await res.json()).eTag; },
  async get() {
    const res = await g(this.p());
    if (res.status === 404) return null;
    if (!res.ok) throw httpErr(res, "読み込み");
    const meta = await res.json(), dl = meta["@microsoft.graph.downloadUrl"];
    const body = dl ? await fetch(dl, { cache: "no-store" }) : await g(this.p() + ":/content");
    if (!body.ok) throw httpErr(body, "中身の読み込み");
    return { data: await body.json(), eTag: meta.eTag };
  },
  // eTag があれば If-Match（違えば 412）。無ければ新規（あれば 409）
  async put(data, eTag) {
    const res = await g(this.p() + ":/content" + (eTag ? "" : "?@microsoft.graph.conflictBehavior=fail"),
      { method: "PUT", headers: { "Content-Type": "application/json", ...(eTag ? { "If-Match": eTag } : {}) }, body: JSON.stringify(data) });
    if (!res.ok) throw httpErr(res, "保存");
    return { eTag: (await res.json()).eTag };
  }
};
const LocalStore = {
  async eTag() { return lsGet(LS_DATA + "_tag"); },
  async get() { const t = lsGet(LS_DATA); return t ? { data: JSON.parse(t), eTag: lsGet(LS_DATA + "_tag") } : null; },
  async put(data, eTag) {
    if (lsGet(LS_DATA) && (lsGet(LS_DATA + "_tag") || null) !== (eTag || null)) { const e = new Error("保存 412"); e.status = 412; throw e; }
    const t = "t" + Date.now();
    if (!lsSet(LS_DATA, JSON.stringify(data)) || !lsSet(LS_DATA + "_tag", t)) throw new Error("このブラウザに保存できませんでした（容量・設定）");
    return { eTag: t };
  }
};
const store = DEMO ? LocalStore : GraphStore;

let D = emptyData(), docTag = null, pending = [], saving = false, saveErr = null, saveT = 0, ready = false;

/* 変更は「関数」で持つ（commit）。保存がぶつかったら、読み直した最新の中身に同じ関数をもう一度かける。
   元に戻す・やり直すは、前後で変わった機械・現場・予約だけを戻す関数にする（ほかの人がその間に直した所は消さない） */
const hist = [], fut = [];
function commit(fn, opt = {}) {
  const before = JSON.parse(JSON.stringify(D));
  fn(D);
  if (!opt.noUndo) {
    const after = JSON.parse(JSON.stringify(D));
    hist.push({ undo: patchTo(before, after), redo: patchTo(after, before) }); if (hist.length > 60) hist.shift(); fut.length = 0;
  }
  pending.push(fn); D.更新 = { だれ: me.name, いつ: new Date().toLocaleString("ja-JP") };
  scheduleSave(); renderAll();
}
/* to の中身に戻す関数（from と to で違う所だけ） */
function patchTo(to, from) {
  const keys = { 機械: x => x.id, 予約: x => x.id, 現場: x => x.名前, 使いたい: x => x.id, コメント: x => x.id };
  const ops = [];
  Object.keys(keys).forEach(c => {
    const k = keys[c], A = new Map((from[c] || []).map(x => [k(x), JSON.stringify(x)])), B = new Map((to[c] || []).map(x => [k(x), x]));
    B.forEach((x, id) => { if (A.get(id) !== JSON.stringify(x)) ops.push({ c, id, x: JSON.parse(JSON.stringify(x)) }); });
    A.forEach((_, id) => { if (!B.has(id)) ops.push({ c, id, del: true }); });
  });
  const order = to.機械.map(m => m.id), orderChanged = order.join() !== from.機械.map(m => m.id).join();
  /* 請求書の残業の数量（D.請求書.残業日。2026-11-13）も1つずつ戻す */
  const OA = from.請求書?.残業日 || {}, OB = to.請求書?.残業日 || {}, otOps = [];
  new Set([...Object.keys(OA), ...Object.keys(OB)]).forEach(k => { if (OA[k] !== OB[k]) otOps.push([k, OB[k]]); });
  return d => {
    ops.forEach(o => {
      d[o.c] = d[o.c] || [];
      const i = d[o.c].findIndex(x => keys[o.c](x) === o.id);
      if (o.del) { if (i >= 0) d[o.c].splice(i, 1); }
      else if (i >= 0) d[o.c][i] = JSON.parse(JSON.stringify(o.x)); else d[o.c].push(JSON.parse(JSON.stringify(o.x)));
    });
    if (otOps.length) { d.請求書 = Object.assign({}, d.請求書); const o = d.請求書.残業日 = Object.assign({}, d.請求書.残業日); otOps.forEach(([k, v]) => { if (v == null) delete o[k]; else o[k] = v; }); }
    if (orderChanged) d.機械.sort((a, b) => (order.indexOf(a.id) + 1 || 1e9) - (order.indexOf(b.id) + 1 || 1e9));
  };
}
function undo() { const h = hist.pop(); if (!h) return; fut.push(h); commit(h.undo, { noUndo: true }); }
function redo() { const h = fut.pop(); if (!h) return; hist.push(h); commit(h.redo, { noUndo: true }); }
/* データを丸ごと入れ替える（読み込み・全部消す） */
const replaceAll = data => d => { Object.keys(d).forEach(k => delete d[k]); Object.assign(d, JSON.parse(JSON.stringify(data))); };

function scheduleSave(ms = 700) { clearTimeout(saveT); saveT = setTimeout(saveDoc, ms); showSync(); }
async function saveDoc() {
  if (saving) { scheduleSave(500); return; }
  if (!pending.length) return;
  saving = true; showSync();
  try {
    for (let tries = 0; tries < 5; tries++) {
      const n = pending.length;
      try { const r = await store.put(D, docTag); docTag = r.eTag; pending.splice(0, n); saveErr = null; break; }
      catch (e) {
        if (e.status !== 412 && e.status !== 409) throw e;
        // ほかの人が先に保存した → 最新を読んで、自分の変更を重ね直す
        const fresh = await store.get();
        const d = fresh ? normalize(fresh.data) : D;
        if (fresh) pending.forEach(fn => fn(d));
        D = d; docTag = fresh ? fresh.eTag : null;
        toast("ほかの人の変更を読み込んで、重ねて保存しました");
        renderAll();
      }
    }
  } catch (e) {
    saveErr = e.message; console.error(e);
    toast("保存できませんでした：" + e.message + "（自動でやり直します）");
    setTimeout(() => scheduleSave(0), 10000);
  } finally {
    saving = false; showSync();
    if (pending.length && !saveErr) scheduleSave(300);
  }
}
function showSync() {
  const el = $("sync"); if (!el) return;
  const busy = pending.length || saving;
  el.className = "sync " + (saveErr ? "err" : busy ? "busy" : "ok");
  el.textContent = saveErr ? "保存できていません" : busy ? "保存中…" : DEMO ? "このブラウザに保存済み" : "保存済み";
}
/* ほかの人の書き込みを取り込む（自分の保存待ちがあるときは、保存のときに重ねるので飛ばす） */
let pulling = false;
async function pull() {
  if (pulling || !ready || pending.length || saving) return;
  pulling = true;
  try {
    const t = await store.eTag();
    if (t && t !== docTag) {
      const r = await store.get();
      if (r && !pending.length && !saving) { D = normalize(r.data); docTag = r.eTag; renderAll(); }
    }
  } catch (e) {
    console.error(e);
    if (e.status === 404 || e.status === 403) toast("稼働データ フォルダを開けません。管理者に共有（編集可）を頼んでください");
    else toast("最新の読み込みに失敗：" + e.message);
  } finally { pulling = false; }
}
/* 単価表.json（稼働データ と同じフォルダ。tools\単価表を読む.py が NAS から作る）を読む。変わったときだけ描き直す */
let prTag = null;
async function loadPrices() {
  if (DEMO) return;
  try {
    const res = await g(folderBase + ":/" + encodeURIComponent("単価表.json"));
    if (!res.ok) return;
    const meta = await res.json();
    if (meta.eTag === prTag) return;
    const body = await fetch(meta["@microsoft.graph.downloadUrl"], { cache: "no-store" });
    if (!body.ok) return;
    setPrices(await body.json()); prTag = meta.eTag;
    if (ready) renderAll();
  } catch (e) { console.warn("単価表を読めませんでした", e); }
}
let toastT = 0;
function toast(msg) { const t = $("toast"); t.textContent = msg; t.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => { t.hidden = true; }, 5000); }

const newId = p => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const machine = id => D.機械.find(m => m.id === id);
const siteOf = name => D.現場.find(s => s.名前 === name) || { 名前: name, 種類: "現場", 色: "#8a96a3" };
const isReal = name => siteOf(name).種類 === "現場";
const isSvc = name => name === "整備" || siteOf(name).種類 === "整備";
/* 積置き（2026-10-31 ユーザー）：行き先「積置き」の予約は どこの現場か と 積置き中に請求するか を持つ（予約.積置き＝{ 現場, 請求 }）。
   請求するなら、その現場の予約と同じに稼働・金額へ数える（集計の現場ごとはその現場の下に「積置き」として出す） */
const tsumiAt = r => r.積置き?.現場 && r.積置き.現場 !== r.現場 ? r.積置き.現場 : "";   // どこの現場の積置きか
const isTsumi = name => /積置/.test(name || "");
const billTo = r => isReal(r.現場) ? r.現場 : r.積置き?.請求 && r.積置き.現場 && isReal(r.積置き.現場) ? r.積置き.現場 : null;
const isBill = r => !!billTo(r);
/* まだ無い行き先の名前から種類を決める（決まらなければ null＝現場を登録する小窓を出す） */
const kindGuess = name => isSvc(name) || SVC_CHOICES.includes(name) ? "整備" : /積置|置き?場|ヤード|機材センター/.test(name) ? "置場" : null;
const isLightColor = hex => { const v = parseInt(String(hex).slice(1), 16); const r = v >> 16, g = (v >> 8) & 255, b = v & 255; return (r * 299 + g * 587 + b * 114) / 1000 > 165; };
function ensureSite(d, name, kind = "現場") {
  if (!name || d.現場.some(s => s.名前 === name)) return;
  const used = d.現場.filter(s => s.種類 === "現場").length;
  d.現場.push({ 名前: name, 種類: kind, 色: kind === "現場" ? PALETTE[used % PALETTE.length] : KIND_COLOR[kind], コード: "", 完了: false });
  fillSite(d.現場[d.現場.length - 1]);
}
/* ---------- 受注台帳等の現場一覧（2026-10-31 ユーザー：現場に載っていない情報が多い。NAS の情報を定期的に読んでほしい） ----------
   tools\現場一覧を読む.py が毎朝 7:30 に 工事部会資料・注文書台帳・受注台帳（NAS）・原価管理表 から genba_master.json を作り直し、
   稼働データ フォルダの 現場一覧.json に書く。画面はそれを5分ごとに見て、登録してある現場（種類＝現場）の空いている欄だけ埋める（入っている値は変えない）。
   合わせ方：工事コードと名前が同じ → 名前が同じ（かっこ・空白・末尾の「工事」を無視）→ 工事コードが同じ（一覧に1件だけのとき） */
let GENBA = window.KIKAI_GENBA?.現場 || [], gnTag = null;
const GENBA_F = ["コード", "正式名", "元請", "発注者", "地域", "工期自", "工期至", "担当", "場所"];   // 役所から直に受けた工事は 元請＝自社請け・発注者＝役所
const gKey = s => String(s ?? "").normalize("NFKC").replace(/[\s()（）［］\[\]・]/g, "").replace(/工事$/, "");
function genbaOf(s) {
  const k = gKey(s.名前), byCode = s.コード ? GENBA.filter(g => g.コード === s.コード) : [];
  return byCode.find(g => gKey(g.名前) === k) || GENBA.find(g => gKey(g.名前) === k) || (byCode.length === 1 ? byCode[0] : null);
}
function fillSite(s) {   // 空いている欄を埋めた数
  if (s.種類 !== "現場") return 0;
  const g = genbaOf(s); if (!g) return 0;
  let n = 0; GENBA_F.forEach(f => { if (!s[f] && g[f]) { s[f] = g[f]; n++; } });
  return n;
}
function fillAll() {
  if (!ready || !GENBA.length) return;
  if (!D.現場.some(s => fillSite(JSON.parse(JSON.stringify(s))))) return;   // 埋める所が無ければ保存しない
  commit(d => d.現場.forEach(fillSite), { noUndo: true });
}
/* マスターの画面で 完了・削除 にした現場（2027-01-02 利用者の指示）は、現場の候補に出さない。予約・登録してある現場はそのまま */
let GMARK = null;
async function loadGenbaMark() {
  const f = CFG.koteiFolder; if (DEMO || !f?.itemId || !window.HX?.genbaMark) return;
  try { const r = await g(`/drives/${f.driveId}/items/${f.itemId}:/${["マスタ", "現場_手直し.json"].map(encodeURIComponent).join("/")}:/content`, { cache: "no-store" }); if (r.ok) { GMARK = await r.json(); syncBar(); } else if (r.status === 404) GMARK = null; }
  catch (e) { console.warn("マスターの現場の印を読めませんでした", e); }
}
const gHide = () => window.HX?.genbaMark && GMARK ? HX.genbaMark(GMARK, GENBA) : () => "";
async function loadGenba() {
  if (DEMO) { fillAll(); return; }
  try {
    const res = await g(folderBase + ":/" + encodeURIComponent("現場一覧.json"));
    if (!res.ok) return;
    const meta = await res.json();
    if (meta.eTag === gnTag) return;
    const body = await fetch(meta["@microsoft.graph.downloadUrl"], { cache: "no-store" });
    if (!body.ok) return;
    GENBA = (await body.json()).現場 || []; gnTag = meta.eTag;
    fillAll();
  } catch (e) { console.warn("現場一覧を読めませんでした", e); }
}
/* 現場を登録する小窓で入れた中身で足す（もうある名前なら何もしない） */
function addSite(d, x) {
  if (!x.名前 || d.現場.some(s => s.名前 === x.名前)) return;
  ensureSite(d, x.名前);
  const s = d.現場.find(y => y.名前 === x.名前);
  Object.entries(x).forEach(([k, v]) => { if (v !== "" && v != null) s[k] = v; });
  if (s.種類 !== "現場" && KIND_COLOR[s.種類]) s.色 = KIND_COLOR[s.種類];
}
const mLabel = m => m ? m.名前 + (m.規格 ? " " + m.規格 : "") : "（消した機械）";

/* その予約がその日に機械を使うか（使う曜日・その日だけの休み／出勤） */
/* planned＝予定で使う日。works＝実際に使う（使った）日＝予定から「使わなかった」と申告した日（未使用）を除く */
function planned(r, k) {
  if (k < r.開始 || k > r.終了) return false;
  if (r.出勤.includes(k)) return true;
  if (r.休み.includes(k)) return false;
  if (isHol(k)) return useHol(r);
  if (isSun(k)) return useSun(r);
  if (isSat(k)) return !!r.土;
  return true;
}
const works = (r, k) => planned(r, k) && !r.未使用.includes(k);
function workDays(r, from = r.開始, to = r.終了) {
  let n = 0; for (let k = from < r.開始 ? r.開始 : from; k <= to && k <= r.終了; k = dayAdd(k, 1)) if (works(r, k)) n++;
  return n;
}
/* ---------- 単価表（2026-10-27） ----------
   NAS の実行予算単価「機材センター」シートを tools\単価表を読む.py が OneDrive の 稼働データ\単価表.json にする（画面は NAS を読めない）。
   品：{ key, 種別, 名称, 能力, 備考, 単位(施工の単位：現場／基／枚／m), 履歴:[{ から(その日から。""＝はじめから), 日, 施工, 月 }], 無し? }
   対応：{ "名前|規格": 品の key }（道具が名前で決める）。機械の 単価品 があればそちらが先（""＝単価表を使わない）。
   金額は予約の日（月極・施工・一式は開始日）に有効な単価で出す。単価表に無い機械は機械の 単価昼・単価夜。 */
let PR = null, PRI = {};
function setPrices(p) {
  PR = p || null; PRI = {};
  /* 能力が空の行は、すぐ上の同じ名称の行の能力（Excel でセルを結合してある：セルフダンプ 4t の下の「セルフ使わない」） */
  let prev = null;
  (PR?.品 || []).forEach(i => { PRI[i.key] = i; i.能力2 = !i.能力 && prev && prev.行 === i.行 - 1 && prev.種別 === i.種別 && prev.名称 === i.名称 ? prev.能力2 : i.能力; prev = i; });
}
setPrices(window.KIKAI_PRICES);
const mKey = m => m.名前 + "|" + (m.規格 || "");
const itemKey = m => m.単価品 !== undefined ? m.単価品 : PR?.対応?.[mKey(m)] || "";
const itemOf = m => m && PRI[itemKey(m)] || null;
const itemLabel = i => i ? i.名称 + (i.能力 ? " " + i.能力 : "") : "";
function priceAt(i, f, k) { let v = null; for (const h of i.履歴) { if (!h.から || h.から <= k) v = h[f]; else break; } return v; }
/* 備考で単価が分かれる行（2026-10-28）：機械の品と同じ種別・名称で、能力が同じか空の行（セルフダンプ 8t ⇔ 8t「セルフ使わない」）。
   2行以上あれば予約ごとに選べる（予約の 単価品。無ければ機械の品） */
function variantsOf(m) {
  const b = itemOf(m); if (!b) return [];
  const L = (PR?.品 || []).filter(i => !i.無し && i.種別 === b.種別 && i.名称 === b.名称 && i.能力2 === b.能力2);
  return L.length > 1 ? L : [];
}
const resItem = (r, m = machine(r.機械)) => r.単価品 && PRI[r.単価品] && variantsOf(m).includes(PRI[r.単価品]) ? PRI[r.単価品] : itemOf(m);
const noteLabel = i => (i.能力2 ? i.能力2 + " " : "") + (i.備考 || "備考なし");
/* 分類：単価表の品に対応していればその種別、無ければ機械の 分類 */
const OLD_CATS = ["車両", "重機", "小型機械", "測量", "その他"];
/* 2026-11-13 ユーザー：レベル・光波距離計の分類は 小物 ではなく 測量（単価表では 小物 の行。単価表の品の key で分類だけ替える） */
const CAT_FIX = { "小物|レベル|": "測量", "小物|光波|": "測量" };
const catOf = m => { const i = itemOf(m); return i ? CAT_FIX[i.key] || i.種別 : m.分類 || "その他"; };
const catList = () => [...new Set([...(PR?.種別 || []), ...D.機械.map(catOf), ...OLD_CATS])];
const catIndex = () => { const L = catList(), o = {}; L.forEach((c, i) => { o[c] = i; }); return c => o[c] ?? 999; };

/* 料金の決め方（予約の 料金＝{ 方式, 数量, 金額 }。無ければ単価表の品から：日の単価があれば日極、無ければ施工の単位） */
const METHODS = { 日: "日極", 月: "月極", 現場: "1現場", 基: "立坑1基", m: "1m", 枚: "1枚", 式: "一式（金額）" };
const UNIT = { 日: "日", 月: "月", 現場: "現場", 基: "基", m: "m", 枚: "枚", 式: "式" };
function methodOf(r, i = resItem(r)) {
  if (r.料金?.方式) return r.料金.方式;
  const h = i?.履歴[i.履歴.length - 1];
  return h && h.日 == null && h.施工 != null && i.単位 ? i.単位 : "日";
}
const basePrice = (m, kb) => m ? (kb === "夜" ? m.単価夜 : m.単価昼) : null;
const special = r => r.交渉 && r.交渉.結果 === "決まった" && r.交渉.単価 != null;
/* その日の単価（交渉で決まった特別単価が先。noSp＝通常の単価） */
function unitPrice(r, m, k, meth = methodOf(r), noSp = false) {
  if (meth === "式") return null;
  if (!noSp && special(r)) return r.交渉.単価;
  const i = resItem(r, m), v = i ? priceAt(i, meth === "日" ? "日" : meth === "月" ? "月" : "施工", k) : null;
  return v == null && meth === "日" ? basePrice(m, r.区分) : v;
}
const monthsOf = r => Math.max(1, Math.ceil((dayDiff(r.開始, r.終了) + 1) / 30));
const qtyOf = (r, meth) => r.料金?.数量 ?? (meth === "月" ? monthsOf(r) : 1);
/* 期間 from〜to の金額。日極は使った日ごと、月極・施工・一式は開始日がその期間にあるときに全部 */
function costOf(r, from = r.開始, to = r.終了, noSp = false, m = machine(r.機械)) {
  const meth = methodOf(r, resItem(r, m)), n = r.台数 || 1, days = workDays(r, from, to);
  if (meth === "日") {
    let amt = null;
    for (let k = from < r.開始 ? r.開始 : from; k <= to && k <= r.終了; k = dayAdd(k, 1))
      if (works(r, k)) { const p = unitPrice(r, m, k, meth, noSp); if (p != null) amt = (amt || 0) + p * n; }
    return { meth, n, days, qty: days, unit: unitPrice(r, m, from < r.開始 ? r.開始 : from, meth, noSp), amt };
  }
  const here = r.開始 >= from && r.開始 <= to;
  if (meth === "式") return { meth, n, days, qty: 1, unit: null, amt: here ? r.料金?.金額 ?? null : 0 };
  const unit = unitPrice(r, m, r.開始, meth, noSp), qty = qtyOf(r, meth);
  return { meth, n, days, qty, unit, amt: !here ? 0 : unit == null ? null : unit * qty * n };
}
/* 「8,000円×3日×2台」 */
const costText = c => c.meth === "式" ? "一式" : c.unit == null ? "単価なし" :
  `${yen(c.unit)}円×${c.qty}${UNIT[c.meth]}${c.n > 1 ? "×" + c.n + "台" : ""}`;
const priceOf = (r, m = machine(r.機械)) => unitPrice(r, m, r.開始);
const overlap = (a, b) => a.開始 <= b.終了 && b.開始 <= a.終了;
/* 同じ機械・同じ区分で、同じ日に使う予約（二重の予約） */
function conflictDays(a, b) {
  if (a.id === b.id || a.機械 !== b.機械 || a.区分 !== b.区分 || !overlap(a, b)) return [];
  const out = [], s = a.開始 > b.開始 ? a.開始 : b.開始, e = a.終了 < b.終了 ? a.終了 : b.終了;
  for (let k = s; k <= e; k = dayAdd(k, 1)) if (works(a, k) && works(b, k)) out.push(k);
  return out;
}
/* 在庫の台数を超える日がある予約（1台の機械なら二重の予約） */
const capOf = id => machine(id)?.台数 || 1;
function conflictSet(list) {
  const bad = new Set(), by = {};
  list.forEach(r => (by[r.機械 + "|" + r.区分] ||= []).push(r));
  Object.values(by).forEach(a => {
    const cap = capOf(a[0].機械);
    if (a.length < 2 && (a[0].台数 || 1) <= cap) return;
    const use = {};
    a.forEach(r => { for (let k = r.開始; k <= r.終了; k = dayAdd(k, 1)) if (works(r, k)) (use[k] ||= []).push(r); });
    Object.values(use).forEach(rs => { if (rs.reduce((s, r) => s + (r.台数 || 1), 0) > cap) rs.forEach(r => bad.add(r.id)); });
  });
  return bad;
}
/* v と同じ機械・同じ区分で、同じ日に在庫の台数を超える ほかの予約 →［"現場（10/5〜10/9）", …］（2026-11-30 小窓の注意書きから関数に） */
function overOf(v) {
  if (!v || !v.機械 || !v.開始 || !v.終了) return [];
  const cap = capOf(v.機械), over = {}, mine = D.予約.filter(o => o.id !== v.id && o.機械 === v.機械 && o.区分 === v.区分 && overlap(o, v));
  for (let k = v.開始; k <= v.終了; k = dayAdd(k, 1)) {
    if (!works(v, k)) continue;
    const on = mine.filter(o => works(o, k));
    if (on.reduce((s, o) => s + (o.台数 || 1), 0) + (v.台数 || 1) > cap) on.length ? on.forEach(o => (over[o.現場] ||= []).push(k)) : (over["（台数が在庫より多い）"] ||= []).push(k);
  }
  return Object.entries(over).map(([s, ds]) => `${s}（${spanText(ds)}）`);
}
/* ---------- 工程との連動（2026-11-30 ユーザー） ----------
   全体工程表の 工程データ（会社の OneDrive。現場ごとの 現場_<id>.json と 休日.json）を読むだけ（工程表には書かない）。
   ・工程に予定が無い日に機械を入れる（小窓の保存・線を引く・動かす・伸ばす）ときに「入れる日付を間違えていませんか？」と聞く（入れることはできる）
   ・工程を直して、機械の予定が工程の無い日に残ったら、上の帯に「⚠ 工程に無い日の機械 n件」・線に「工程外」の札。押すと一覧で、表で見る／その日を使わない日にする
   機械の現場と工程の現場は、工事コード → 現場名（工程の略称・名前）で合わせる。工程表に無い現場・置場・整備は見ない。
   工程が有る日＝その現場の、同じ昼／夜の工種（段）の工程線（バー）が、その日に作業する日（段の土日祝・バーの休工日・会社の休み。全体工程表の barWorks と同じ決まり） */
const KT = { sites: [], rest: new Set(), tags: {}, ready: false, last: "" };
const ktNm = x => x.略称 || x.名前 || "";
/* 工程表が保存する正式なファイル（現場_<中身のid>.json）だけを使う。
   2026-12-08 ユーザー：工程表に線があるのに「工程外」。共有フォルダに同期の古い写し（現場_<id>-KKLAPTOP.json）があり、
   同じ工事コードの古い方を読んでいた。全体工程表の isSiteFile（12/04）と同じ決まり */
const ktIsSiteFile = (n, d) => !!d && typeof d.id === "string" && !!d.id && n === "現場_" + d.id + ".json";
const ktKubun = ln => !ln ? "昼" : ln.区分 || (/夜/.test(ln.名前 || "") ? "夜" : "昼");
function ktRule(ln, k) {
  if (holidayOf(k)) return ln.祝 === true;
  const w = dayDow(k); if (w === 0) return ln.日 === true; if (w === 6) return ln.土 !== false; return true;
}
function ktBarWorks(ln, b, k) {
  if (KT.rest.has(k)) return false;
  if ((b.休み || []).includes(k)) return false;
  if ((b.出勤 || []).includes(k)) return true;
  return !!ln && ktRule(ln, k);
}
/* 機械の現場名 → 工程の現場（無ければ null） */
function ktSite(name) {
  if (!KT.ready || !name) return null;
  const s = D.現場.find(x => x.名前 === name);
  if (s && (s.種類 || "現場") !== "現場") return null;
  const L = KT.sites;
  return (s?.コード && L.find(x => x.コード && String(x.コード) === String(s.コード))) || L.find(x => ktNm(x) === name) || L.find(x => x.名前 === name) || null;
}
/* その現場・その昼夜で、その日に工程があるか（工程表に無い現場は null） */
function ktWorks(name, kb, k) {
  const t = ktSite(name); if (!t) return null;
  return (t.バー || []).some(b => b.開始 <= k && k <= b.終了 && (() => { const ln = (t.段 || []).find(l => l.id === b.段); return ln && ktKubun(ln) === kb && ktBarWorks(ln, b, k); })());
}
/* 予約 v の使う日のうち、工程が無い日（from 以降） */
function noKotei(v, from = "") {
  if (!KT.ready || !v.現場 || !v.開始 || !v.終了 || !ktSite(v.現場)) return [];
  const out = [];
  for (let k = v.開始 > from ? v.開始 : from; k <= v.終了; k = dayAdd(k, 1)) if (works(v, k) && ktWorks(v.現場, v.区分, k) === false) out.push(k);
  return out;
}
/* 反対の区分の工程がある日を案内する。工程自体が無い日は日付を案内する。 */
function koteiNote(r, days) {
  const other = r.区分 === "夜" ? "昼" : "夜";
  const opposite = days.filter(k => ktWorks(r.現場, other, k));
  if (!opposite.length) return "予約の日付を確認してください。";
  const prefix = opposite.length === days.length ? "" : spanText(opposite.slice()) + "は";
  const rest = opposite.length === days.length ? "" : " 残りの日は予約の日付を確認してください。";
  return `${prefix}${other}の工程があります。予約の昼・夜を確認してください。${rest}`;
}
/* 入れる前の確認：工程の無い日（直す前から工程の無い日だった日は聞かない）。true＝入れてよい */
function koteiOk(v, before) {
  let ds = noKotei(v); if (!ds.length) return true;
  if (before) { const old = new Set(before.現場 === v.現場 && before.区分 === v.区分 ? noKotei(before) : []); ds = ds.filter(k => !old.has(k)); if (!ds.length) return true; }
  return confirm(`⚠ 工程表では、「${v.現場}」の${v.区分}の工程が無い日です：\n${spanText(ds.slice())}\n\n${koteiNote(v, ds)}\n\n［OK］このまま入れる　［キャンセル］予約を直す`);
}
/* 工程に無い日に残っている、これからの機械の予定 → [{ r, ds }] */
function koteiIssues() {
  if (!KT.ready) return [];
  const t = todayKey();
  return D.予約.filter(r => r.終了 >= t).map(r => ({ r, ds: noKotei(r, t) })).filter(x => x.ds.length);
}
function nkCallout(r, mark) {
  if (!mark) return "";
  const dates = [...NKD[r.id]], note = koteiNote(r, dates);
  return `<div class="nkc" data-nk="${r.id}" data-l="${mark.left}" data-max="${mark.max}" style="left:${mark.left}px;top:${mark.top}px;width:${mark.width}px;--ax:${mark.x - mark.left}px"
    title="${esc(mLabel(machine(r.機械)) + "（" + r.区分 + "）：工程外 " + spanText(dates) + "\n" + note)}"
    ><span>${esc(mark.label)}</span></div>`;
}
let NK = new Set(), NKD = {};   // NKD＝予約 id → 工程の無い日の Set（線のその日に黄色の斜線。2026-11-30 ユーザー：札が線の頭にあり 12/7 が悪いように見えた）
function showNk() {
  const L = koteiIssues(); NK = new Set(L.map(x => x.r.id)); NKD = {}; L.forEach(x => { NKD[x.r.id] = new Set(x.ds); });
  $("nkN").textContent = (L.length ? `⚠ 工程に無い日の機械 ${L.length}件` : "") + (KT.err ? `${L.length ? "　" : ""}⚠ ${KT.err}` : "");
  if (!$("nkBox").hidden) openNk();
  return L;
}
function openNk() {
  const L = koteiIssues(), box = $("nkBox");
  if (!L.length) { box.hidden = true; return; }
  box.innerHTML = `<div class="mfh"><b>⚠ 工程に無い日の機械の予定（${L.length}件）</b><span class="note">予約と同じ昼・夜の区分に工程が無い日です。</span><button type="button" class="sub" data-x>閉じる</button></div>
    <table class="t">` + L.sort((a, b) => a.ds[0] < b.ds[0] ? -1 : 1).map(x => `<tr><td><b>${esc(x.r.現場)}</b></td><td>${esc(mLabel(machine(x.r.機械)))}（${x.r.区分}）</td>
      <td>予約 ${md(x.r.開始)}〜${md(x.r.終了)}<br><span class="w">工程が無い日（${x.r.区分}）：${esc(spanText(x.ds.slice()))}</span><br>${esc(koteiNote(x.r, x.ds))}</td>
      <td><button type="button" class="sub" data-see="${x.r.id}">表で見る</button> <button type="button" data-off="${x.r.id}" title="工程が無い日を、この予約の使わない日（休み）にします">この日を使わない日にする</button></td></tr>`).join("") + `</table>`;
  box.hidden = false;
  const r = $("nkN").getBoundingClientRect();
  box.style.left = Math.max(4, Math.min(r.left, innerWidth - box.offsetWidth - 4)) + "px"; box.style.top = r.bottom + 4 + "px";
}
$("nkN").onclick = () => { if ($("nkBox").hidden) openNk(); else $("nkBox").hidden = true; };
$("nkBox").addEventListener("click", e => {
  const t = e.target.closest("button"); if (!t) return;
  if (t.dataset.x != null) { $("nkBox").hidden = true; return; }
  const id = t.dataset.see || t.dataset.off, r = D.予約.find(x => x.id === id); if (!r) return;
  if (t.dataset.see) {
    const k = noKotei(r, todayKey())[0] || r.開始;
    $("nkBox").hidden = true;
    if (k < S.from || k > rangeEnd()) S.from = dayAdd(k, -((dayDow(k) + 6) % 7));
    const m = machine(r.機械); if (m && S.fold) { delete S.fold[catOf(m)]; delete S.fold["§現場"]; }
    S.sel = r.id; saveView(); setTab("chart");
    requestAnimationFrame(() => document.querySelector(`#chart .bar[data-id="${id}"]`)?.scrollIntoView({ block: "center", inline: "center" }));
    return;
  }
  const ds = noKotei(r, todayKey());
  if (!ds.length || !confirm(`「${r.現場}」${mLabel(machine(r.機械))}（${r.区分}）の\n${spanText(ds.slice())}\nを使わない日にします。よろしいですか？`)) return;
  commit(d => { const x = d.予約.find(y => y.id === id); if (!x) return; ds.forEach(k => { if (planned(x, k)) togglePlan(x, k); }); trimDays(x); stamp(x); });
});
document.addEventListener("pointerdown", e => { if (!$("nkBox").hidden && !e.target.closest("#nkBox, #nkN, .nkc")) $("nkBox").hidden = true; });
document.addEventListener("keydown", e => { if (e.key === "Escape" && !$("nkBox").hidden) $("nkBox").hidden = true; });
/* 工程データを読む（変わったファイルだけ読み直す）。読めない人（共有されていない等）は、この機能を使わないだけ */
async function loadKotei() {
  const f = CFG.koteiFolder; if (DEMO || !f?.itemId) return;
  try {
    const base = `/drives/${f.driveId}/items/${f.itemId}`;
    let url = base + "/children?$select=name,eTag,id&$top=999", items = [];
    while (url) { const res = await g(url.replace(GRAPH, "")); if (!res.ok) throw httpErr(res, "工程データ"); const j = await res.json(); items = items.concat(j.value || []); url = j["@odata.nextLink"] || ""; }
    const want = items.filter(it => /^現場_.+\.json$/.test(it.name) || it.name === "休日.json");
    let changed = !KT.ready; const ng = [];   // ng＝読めなかったファイル（1つ読めなくても、ほかの現場の判定は続ける。2026-12-28）
    const docs = KT.docs || (KT.docs = {});
    await Promise.all(want.map(async it => {
      if (KT.tags[it.name] === it.eTag && docs[it.name]) return;
      try {
        const res = await g(`/drives/${f.driveId}/items/${it.id}/content`); if (!res.ok) throw httpErr(res, it.name);
        docs[it.name] = await res.json(); KT.tags[it.name] = it.eTag; changed = true;
      } catch (e) { ng.push(it.name); console.warn("工程データを読めませんでした", it.name, e); }
    }));
    Object.keys(docs).forEach(n => { if (!want.some(it => it.name === n)) { delete docs[n]; delete KT.tags[n]; changed = true; } });
    const er = ng.length ? `工程表の一部を読めていません（${ng.length}件。工程外の判定に抜けがあります）` : "";
    if (er !== (KT.err || "")) { KT.err = er; changed = true; }
    if (!changed) return;
    KT.sites = Object.entries(docs).filter(([n, d]) => ktIsSiteFile(n, d) && !d.消した).map(([, d]) => d);
    KT.rest = new Set((docs["休日.json"]?.休み) || []);
    const first = !KT.ready; KT.ready = true;
    const before = KT.last, L = koteiIssues(), now = L.map(x => x.r.id + ":" + x.ds.join(",")).sort().join("|"); KT.last = now;
    if (S.tab === "chart") renderChart(); else showNk();
    if (!first && now && now !== before) toast(`工程表が変わりました。工程に無い日に機械の予定が ${L.length}件あります（上の「⚠ 工程に無い日の機械」）`);
  } catch (e) { console.warn("工程データを読めませんでした", e); KT.err = `工程表を読めていません${KT.ready ? "（前に読んだ工程で判定）" : "（工程外は判定できません）"}`; showNk(); }
}
/* 入れる・動かす前の確認（2026-11-30 ユーザー：同じ機械を同じ時間帯にほかへ入れようとしたら警告。理由があって重ねることもあるので入れることはできる）。
   before＝直す前の予約（前から重なっていて、重なり方が変わらなければ聞かない）。true＝入れてよい */
function dupOk(v, before) {
  const cf = overOf(v); if (!cf.length) return true;
  if (before && overOf(before).join() === cf.join()) return true;
  return confirm(`⚠ 重複しています\n${mLabel(machine(v.機械))}（${v.区分}）は、同じ日にほかの予約があります：\n${cf.join("\n")}\n\nこのまま入れますか？（入れると、線に赤い「重複」の札が付きます）`);
}
/* 日付の並びを「10/5〜10/9、10/12」の形に */
function spanText(keys) {
  const out = []; let s = null, p = null;
  keys.sort().forEach(k => { if (p && dayAdd(p, 1) === k) { p = k; return; } if (s) out.push(s === p ? md(s) : md(s) + "〜" + md(p)); s = p = k; });
  if (s) out.push(s === p ? md(s) : md(s) + "〜" + md(p));
  return out.join("、");
}

/* ---------- 画面の状態（その人のブラウザに覚える） ---------- */
const S = Object.assign({ tab: "chart", from: "", months: 2, cat: "", q: "", unused: false, paint: "", idle: true, focus: "", sumBy: "machine", sumSort: "order", font: 2, showDone: false, rows: "machine", mid: "" },
  (() => { try { return JSON.parse(lsGet(LS_VIEW)) || {}; } catch { return {}; } })());
S.sel = null;
if (!/^\d{4}-\d\d-\d\d$/.test(S.from)) S.from = todayKey().slice(0, 8) + "01";
const saveView = () => { const { sel, ...v } = S; lsSet(LS_VIEW, JSON.stringify(v)); };
/* 表示の長さ：1週間・2週間・1か月・2か月（"1w"〜"2m"）。◀ ▶ はこの長さずつ動く */
if (!/^[12][wm]$/.test(S.span || "")) S.span = S.months === 1 ? "1m" : "2m";   // 前の「か月」の選び方から
const spanMove = (k, dir) => S.span.endsWith("w") ? dayAdd(k, dir * 7 * +S.span[0]) : addMonths(k, dir * +S.span[0]);
const rangeEnd = () => dayAdd(spanMove(S.from, 1), -1);
function rangeDays() { const out = [], e = rangeEnd(); for (let k = S.from; k <= e; k = dayAdd(k, 1)) out.push(k); return out; }
S.q = "";   // 2026-11-30 機械名の文字で絞るのをやめ、種別→機械のボタンで絞る（S.cat・S.mid）
function shownMachines() {
  const ci = catIndex();   // 分類（単価表の種別）の順にまとめる。分類の中は機械の並び
  return D.機械.filter(m => (S.unused || !m.使わない) && (!S.cat || catOf(m) === S.cat) &&
    (!S.mid || m.id === S.mid))
    .map((m, i) => [m, ci(catOf(m)), i]).sort((a, b) => a[1] - b[1] || a[2] - b[2]).map(x => x[0]);
}
/* 1日の幅：ふだん 24px。表が画面の幅より狭いとき（1か月表示など）は、画面いっぱいになるまで広げる（renderChart で決める） */
let curDW = 24;
const DW = () => curDW;
const cssPx = n => parseFloat(getComputedStyle(document.documentElement).getPropertyValue(n)) || 0;
/* 文字の大きさ（5段階）。--fs（文字の倍率）・--rh（行の高さ）・--nw（機械名の幅）を html に置く */
const FONTS = [{ 名: "小", k: 0.85 }, { 名: "やや小", k: 0.92 }, { 名: "標準", k: 1 }, { 名: "やや大", k: 1.15 }, { 名: "大", k: 1.3 }], FONT_STD = 2;
function applyFont() {
  const i = Math.min(FONTS.length - 1, Math.max(0, S.font ?? FONT_STD)), k = FONTS[i].k, st = document.documentElement.style;
  st.setProperty("--fs", k); st.setProperty("--rh", Math.round(22 * k) + "px"); st.setProperty("--nw", Math.round((innerWidth <= 700 ? 110 : 150) * k) + "px");
  $("vFont").value = i;
}
function setFont(i) {
  S.font = Math.min(FONTS.length - 1, Math.max(0, i)); saveView(); applyFont();
  if (S.tab === "chart") renderChart();
}
const RH = () => parseFloat(getComputedStyle(document.documentElement).getPropertyValue("--rh")) || 22;

/* ---------- 稼働表 ---------- */
function laneRows(list) {
  /* 同じ行で期間が重なる予約は下の行へ（二重の予約が見えるように） */
  const rows = [], at = {};
  list.slice().sort((a, b) => a.開始 < b.開始 ? -1 : a.開始 > b.開始 ? 1 : a.終了 < b.終了 ? 1 : -1).forEach(r => {
    let i = 0; while (rows[i] && rows[i] >= r.開始) i++;
    rows[i] = r.終了; at[r.id] = i;
  });
  return { n: Math.max(1, rows.length), at };
}

/* メモを稼働表にいつも出す（2026-12-28 ユーザー：予約の小窓の「稼働表に常に表示する」）。線のすぐ上に空けた段に、濃い桃色の札で出す。押すと予約の小窓 */
const memoOn = r => !!(r.メモ表示 && r.メモ);
let memoCx = null;
function memoWidth(t) {   // 札の幅（字の幅＋余白）
  memoCx = memoCx || document.createElement("canvas").getContext("2d");
  memoCx.font = `700 ${11.5 * (FONTS[S.font]?.k || 1)}px ${getComputedStyle(document.body).fontFamily}`;
  return Math.ceil(Math.max(...t.split("\n").map(x => memoCx.measureText(x).width))) + 18;   // 改行があれば、いちばん長い行
}
function memoHtml(r, mark, tsu = false) {
  if (!mark) return "";
  return `<div class="mmo${S.focus && (tsu ? tsumiAt(r) : r.現場) !== S.focus ? " dim" : ""}" data-memo="${r.id}" data-l="${mark.left}" data-max="${mark.max}" style="left:${mark.left}px;top:${mark.top}px;width:${mark.width}px;--ln:${mark.lines};--ax:${mark.x - mark.left}px"><span>${esc(mark.label)}</span></div>`;
}
/* 予約の各段の上に、警告（工程外）と いつも出すメモ の専用の場所を確保する。横に重なるものは別の段へ置く。 */
function nkLayout(list, layout, from, to, dw, rh, wishGap) {
  const rows = Array.from({ length: layout.n }, () => []);
  const marks = new Map(), memos = new Map(), top = [], chartWidth = (dayDiff(from, to) + 1) * dw;
  for (const r of list) {
    if (memoOn(r)) {
      const s = Math.max(0, dayDiff(from, r.開始)) * dw, end = Math.min(chartWidth, (dayDiff(from, r.終了) + 1) * dw);
      const label = "メモ：" + r.メモ, width = Math.min(chartWidth, memoWidth(label));
      rows[layout.at[r.id]].push({ id: r.id, memo: true, x: s + dw / 2, label, left: Math.max(0, Math.min(s, chartWidth - width)), width, end, lines: label.split("\n").length });
    }
    const days = [...(NKD[r.id] || [])].filter(k => k >= from && k <= to);
    if (!days.length) continue;
    const x = (dayDiff(from, days[0]) + .5) * dw;
    const other = r.区分 === "夜" ? "昼" : "夜";
    const label = days.every(k => ktWorks(r.現場, other, k))
      ? `⚠ ${other}の工程あり ${spanText(days)}`
      : `⚠ 工程外 ${spanText(days)}`;
    const width = Math.min(chartWidth, Math.ceil((label.length * 12 + 16) * rh / 22));
    const left = Math.max(0, Math.min(x - 12, chartWidth - width));
    rows[layout.at[r.id]].push({ id: r.id, x, label, left, width, last: dayDiff(from, days[days.length - 1]) * dw });
  }
  let H = 0;
  rows.forEach((items, i) => {
    H += wishGap[i] || 0;
    const ends = [], prev = [], lines = [];   // lines＝段ごとの、いちばん多い行数（メモは改行できる。2026-12-28 ユーザー）
    items.sort((a, b) => a.left - b.left).forEach(mark => {
      let j = ends.findIndex(end => end + 4 <= mark.left);
      if (j === -1) j = ends.length;
      ends[j] = mark.left + mark.width;
      mark.j = j; lines[j] = Math.max(lines[j] || 1, mark.lines || 1);
      /* 横に流したとき、札を右へ逃がせる所（メモ＝線の終わりまで、工程外＝最後の工程外の日まで。どちらも同じ段の次の札の手前まで） */
      mark.max = Math.max(mark.left, mark.memo ? mark.end - mark.width : mark.last);
      if (prev[j]) prev[j].max = Math.max(prev[j].left, Math.min(prev[j].max, mark.left - 4 - prev[j].width));
      prev[j] = mark;
      (mark.memo ? memos : marks).set(mark.id, mark);
    });
    /* 段の高さ＝1行分＋増えた行（1行＝rh-7。app.css の .mmo と同じ）。札は段の下にそろえて、すぐ下の線を指す */
    const lh = rh - 7, bottom = []; lines.forEach((n, j) => { H += rh + (n - 1) * lh; bottom[j] = H; });
    items.forEach(mark => { mark.top = bottom[mark.j] - rh - ((mark.lines || 1) - 1) * lh + 1; });
    top.push(H);
    H += rh;
  });
  return { top, marks, memos, H };
}

/* 行＝現場（2026-11-30 ユーザー：機械が行で現場の棒 ⇔ 現場が行で、その現場で使う機械名が棒。上の帯の「行」で切り替え）
   表示の期間に予約のある現場だけ出す。種類（現場・置場・整備）ごとにまとめ、見出しでたためる（S.fold の "§現場" など）。現場の中はコード順。
   分類・機械名で絞る・使わない機械も は、ここでも機械の絞りとして効く。同じ時期に使う機械は下の段へ（昼・夜も別の段）。
   線は左右に動かす・端で伸ばすだけ（機械・昼夜は小窓で直す）。空いている所をなぞる・ダブルクリック＝その現場の予約の小窓（機械を選ぶ） */
const SITE_KINDS = ["現場", "置場", "整備"];
function siteRows(h, N, from, dw, rh, ms, inRange, bad) {
  const mset = new Set(ms.map(m => m.id)), by = {};
  /* 積置き（2026-12-28 ユーザー：どこの現場の積置きか を書いたら、その現場の行にも出す）。同じ予約を 積置き の行と その現場の行 の両方に出す（予約は1つ） */
  inRange.filter(r => mset.has(r.機械)).forEach(r => { (by[r.現場] ||= []).push(r); const t = tsumiAt(r); if (t) (by[t] ||= []).push(r); });
  const kindOf = n => SITE_KINDS.includes(siteOf(n).種類) ? siteOf(n).種類 : "現場";
  const code = n => siteOf(n).コード || "999999";
  const names = Object.keys(by).sort((a, b) => SITE_KINDS.indexOf(kindOf(a)) - SITE_KINDS.indexOf(kindOf(b)) || (code(a) < code(b) ? -1 : code(a) > code(b) ? 1 : a.localeCompare(b, "ja")));
  if (!names.length) { h.push(`<div class="empty">この期間に予約はありません。</div>`); return; }
  const canFold = !S.cat && !S.mid, fold = S.fold || {};
  /* 使いたい（申し入れ）：その機械をいま使っている現場の行に出す（相談中は今の予約の現場、決着したものは申し入れたときの現場「もと」）（2026-11-30 ユーザー） */
  const to = dayAdd(from, N - 1), wishBy = {};
  (D.使いたい || []).filter(w => w.開始 <= to && w.終了 >= from && mset.has(w.機械)).sort((a, b) => a.開始 < b.開始 ? -1 : 1).forEach(w => {
    const now = [...new Set(wishRes(w).map(r => r.現場))], at = (now.length ? now : w.もと || []).filter(s => by[s]);
    at.forEach(s => (wishBy[s] ||= []).push(w));
  });
  let last = null;
  names.forEach(n => {
    const kd = kindOf(n), key = "§" + kd, shut = canFold && fold[key];
    if (kd !== last) {
      const inK = names.filter(x => kindOf(x) === kd), nBad = inK.some(x => by[x].some(r => bad.has(r.id)));
      h.push(`<div class="grp${shut ? " shut" : ""}" data-cat="${esc(key)}"><div class="gh"${canFold ? ` title="${shut ? "押すと開きます" : "押すとたたみます"}"` : ""}>` +
        `${canFold ? `<span class="tw">${shut ? "▶" : "▼"}</span>` : ""}${esc(kd)}` +
        `${shut ? `<span class="gn">${inK.length}か所${nBad ? `<span class="gw">⚠ 二重の予約</span>` : ""}</span>` : ""}</div></div>`);
      last = kd;
    }
    if (shut) return;
    const list = by[n], st = siteOf(n), L = laneRows(list), use = list.filter(r => r.現場 === n), nM = new Set(use.map(r => r.機械)).size, nT = new Set(list.filter(r => r.現場 !== n).map(r => r.機械)).size;   // nT＝積置きの機械
    /* 使いたいの印は、申し入れのあった機械の棒のすぐ上に出す（2026-11-30 ユーザー）。その棒の段の上だけ、印の段の分を空ける */
    const ws = wishBy[n] || [], wRes = w => list.find(x => x.機械 === w.機械 && x.区分 === w.区分 && overlap(x, w)) || list.find(x => x.機械 === w.機械 && x.区分 === w.区分);
    const byLn = {}, lv = {}, gap = {};
    ws.forEach(w => { const r = wRes(w); (byLn[r ? L.at[r.id] : 0] ||= []).push(w); });
    Object.entries(byLn).forEach(([i, a]) => { const W = wishLevels(a, from, dw, true); Object.assign(lv, W.lv); gap[i] = W.n * WO(); });
    const K = nkLayout(list, L, from, to, dw, rh, gap);
    const lnTop = K.top, addTop = K.H, H = addTop + rh;   // いちばん下の空き行
    const sub = [st.コード, st.元請].filter(Boolean).join("　");
    h.push(`<div class="mach site" data-site="${esc(n)}"><div class="mh">
      <div class="mname" title="${esc(n + (sub ? "\n" + sub : "") + "\nこの期間の機械 " + nM + "台" + (nT ? "　積置き " + nT + "台" : ""))}"><b><i class="sw" style="background:${st.色 || "#8a96a3"}"></i>${esc(n)}</b><span class="sp2">${esc(sub)}</span>${st.既定区分 ? `<span class="sp2 dk${st.既定区分 === "夜" ? " n" : ""}" title="予約を入れるとき最初に押されている昼・夜（右クリックで変えられます）">既定 ${st.既定区分 === "夜" ? "☾夜" : "☀昼"}</span>` : ""}</div>
      <div class="lks"><div class="lk" style="height:${H}px" title="この期間に使う機械の数${nT ? "（積＝積置きの数）" : ""}">${nM || !nT ? `<span>${nM}台</span>` : ""}${nT ? `<span>積${nT}</span>` : ""}</div></div>
    </div><div class="lanes"><div class="cells scells" data-site="${esc(n)}" data-row-tops="${[...lnTop, addTop].join(",")}" style="width:${N * dw}px;height:${H}px">` +
      /* いちばん下に空き行を1つ（2026-11-30 ユーザー：機械の入っている日には線を引けない → 下の空き行をなぞって機械を足す。足すと、またその下に空き行） */
      `<div class="addrow" style="top:${addTop}px;height:${rh}px"><span>＋ なぞる・ダブルクリックで機械を追加</span></div>`);
    /* 昼夜（2026-11-30 ユーザー：同じ機械を昼も夜も使う現場は、持ち帰りを忘れないように印）＝同じ現場・同じ機械の、もう一方の区分の予約と同じ日に使う */
    const dnSet = new Set();
    list.forEach(r => list.forEach(o => { if (o.機械 === r.機械 && o.区分 !== r.区分 && overlap(o, r)) {
      for (let k = (r.開始 > o.開始 ? r.開始 : o.開始), e = (r.終了 < o.終了 ? r.終了 : o.終了); k <= e; k = dayAdd(k, 1)) if (works(r, k) && works(o, k)) { dnSet.add(r.id); break; } } }));
    list.forEach(r => {
      const mark = K.marks.get(r.id);
      h.push(barHtml(r, from, N, dw, lnTop[L.at[r.id]], bad.has(r.id), true, dnSet.has(r.id), r.現場 !== n), nkCallout(r, mark), memoHtml(r, K.memos.get(r.id), r.現場 !== n));
    });
    cmtsOf(null, null, n, from, N).forEach(c => { const r = cmtRes(c, list); if (r) h.push(cmtHtml(c, from, dw, lnTop[L.at[r.id]] + 2)); });
    /* 点線の帯はその機械の棒の段、印はそのすぐ上（空けた所） */
    ws.forEach(w => { const r = wRes(w), i = r ? L.at[r.id] : 0;
      h.push(wishHtml(w, from, N, dw, 0, { top: lnTop[i], who: true, lv: lv[w.id], pt: (i ? lnTop[i - 1] + rh : 0) })); });
    h.push(`</div></div></div>`);
  });
}
/* 機械の流れ（2026-11-30 ユーザー：機械名で1台に絞ったら、その機械の流れを線でつないで追えるように）。
   行＝現場で1台に絞っているとき、昼・夜の順（その日の昼 → その日の夜 → 次の日の昼…）に、その機械がいる棒をたどり、居場所が変わる所を矢印の線でつなぐ。
   同日 ユーザー：桜森で昼に使って同じ日の夜に大塚配水で使うときは、14日の右側 → 14日の夜の棒の右側 → そこから 15日の昼（14日と15日の間）へ。
   → 同日（エクセルの絵）：かぎ形（直角に曲がる）の線にする。棒の日の左＝入る所、右＝出る所。
     ・同じ日の昼 → 夜：昼の棒のその日の右寄りから上（下）へ縦に出て、行の外で横に曲がり、夜の棒の左より手前まで戻って、左から入る
     ・次の日へすぐ（夜 → 翌朝の昼・次の日に別の現場）：右から出て、次の日に少し入った所で縦に曲がり、行き先の棒の上（下）から入る
     ・日が空く：右から出て、すぐ縦に曲がり、行き先の棒の左から入る。線の色は行き先の昼＝オレンジ・夜＝紺 */
function drawFlow() {
  const ch = $("chart"); ch.querySelector("svg.flow")?.remove();
  if (S.rows !== "site" || !S.mid) return;
  const base = ch.getBoundingClientRect(), W = ch.scrollWidth, H = ch.scrollHeight, days = rangeDays(), dw = DW();
  const bars = [...ch.querySelectorAll(".scells .bar:not(.tsu)")].map(b => ({ b, r: D.予約.find(x => x.id === b.dataset.id) })).filter(o => o.r && o.r.機械 === S.mid);
  /* 昼・夜の枠ごとに、その機械がいる棒（無ければ飛ばす） */
  const slots = [];
  days.forEach((k, i) => ["昼", "夜"].forEach(kb => {
    /* 置場（積置き・機材センターなど）は使う日でなくても、期間中ずっとそこにある（2026-11-30 ユーザー：11日金曜の夜勤のあと、土日の積置きへ線が行かなかった） */
    const o = bars.find(o => o.r.区分 === kb && o.r.開始 <= k && k <= o.r.終了 && (works(o.r, k) || siteOf(o.r.現場).種類 === "置場")); if (!o) return;
    const cr = o.b.parentNode.getBoundingClientRect(), br = o.b.getBoundingClientRect();
    const xl = cr.left - base.left + i * dw;
    slots.push({ o, kb, xl, xr: xl + dw, y: br.top + br.height / 2 - base.top, top: br.top - base.top, bot: br.bottom - base.top });
  }));
  const g = Math.max(6, Math.min(12, dw * 0.35)), q = Math.max(6, dw * 0.3);
  let p = "";
  for (let i = 1; i < slots.length; i++) {
    const a = slots[i - 1], c = slots[i];
    if (a.o.b === c.o.b) continue;   // 同じ棒の中で続いている
    if (a.o.b.closest(".mach") === c.o.b.closest(".mach") && Math.abs(a.y - c.y) < 2 && c.xl - a.xr >= -1) continue;   // 同じ現場の同じ段で続く別の予約
    const x1 = a.xr, x2 = c.xl, up = c.y < a.y;
    let P;   // 曲がり角の点
    if (x2 < x1 - 1) {   // 同じ日の昼 → 夜：上（下）へ出て、行の外を回って左から入る
      const xs = x1 - q, ys = up ? a.top : a.bot, ym = up ? a.top - 5 : a.bot + 5;
      P = [[xs, ys], [xs, ym], [x2 - g, ym], [x2 - g, c.y], [x2, c.y]];
    } else if (x2 - x1 < 2 * g) {   // 次の日へすぐ：右から出て、次の日に入った所で縦に曲がり、上（下）から入る
      const xt = x2 + q, ye = up ? c.bot : c.top;
      P = Math.abs(a.y - c.y) < 2 ? [[x1, a.y], [x2, a.y]] : [[x1, a.y], [xt, a.y], [xt, ye]];
    } else {   // 日が空く：右から出て、すぐ縦に曲がり、左から入る
      P = [[x1, a.y], [x1 + g, a.y], [x1 + g, c.y], [x2, c.y]];
    }
    const col = c.kb === "夜" ? NIGHT_C : DAY_C;
    p += `<path d="M${P.map(v => v.join(",")).join(" L")}" stroke="${col}" marker-end="url(#fa${c.kb === "夜" ? "n" : "d"})"/>`;
    /* 途中の向きの矢印（2026-11-30 ユーザー：かぎ線に方向の矢印）：まっすぐな所の真ん中に小さな三角（短い所と、終わりの矢印に近い最後の短い所は付けない） */
    for (let j = 1; j < P.length; j++) {
      const [ax, ay] = P[j - 1], [bx, by] = P[j], len = Math.hypot(bx - ax, by - ay);
      if (len < 26) continue;
      const ux = (bx - ax) / len, uy = (by - ay) / len, mx = (ax + bx) / 2, my = (ay + by) / 2, h = 4;
      p += `<polygon class="fa" points="${mx + ux * h},${my + uy * h} ${mx - ux * h - uy * h},${my - uy * h + ux * h} ${mx - ux * h + uy * h},${my - uy * h - ux * h}" fill="${col}"/>`;
    }
  }
  if (!p) return;
  ch.insertAdjacentHTML("beforeend", `<svg class="flow" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}"><defs>
    <marker id="fad" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto"><path d="M0,0L10,5L0,10z" fill="${DAY_C}"/></marker>
    <marker id="fan" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto"><path d="M0,0L10,5L0,10z" fill="${NIGHT_C}"/></marker></defs>${p}</svg>`);
}
/* 空いている所から予約を入れる（行＝機械：その機械・昼夜。線を引く現場があればそのまま線／行＝現場：その現場で小窓） */
function emptyAdd(cells, a, b) {
  if (cells.dataset.site != null) { const k = siteOf(cells.dataset.site).既定区分; openRes(null, { 現場: cells.dataset.site, 機械: "", 区分: k === "夜" ? "夜" : "昼", 開始: a, 終了: b }); return; }
  if (S.paint) quickAdd(cells.dataset.m, cells.dataset.k, a, b);
  else openRes(null, { 機械: cells.dataset.m, 区分: cells.dataset.k, 開始: a, 終了: b });
}

function renderChart() {
  const el = $("chart");
  if (!D.機械.length) {
    el.innerHTML = `<div class="empty">まだ機械がありません。<br>
      ${window.KIKAI_IMPORT ? `<button id="eImport">Excel から取り込んだデータを読む</button>` : `<button id="eImport">ファイルから読み込む（取り込み_自社機械予定表.json）</button>`}　<button class="sub" id="eMaster">機械を1台ずつ足す</button></div>`;
    $("eImport").onclick = () => window.KIKAI_IMPORT ? importBundled() : $("ioFile").click();   // 公開した画面には取り込みデータが無い
    $("eMaster").onclick = () => setTab("master");
    $("warn").textContent = ""; return;
  }
  const days = rangeDays(), N = days.length, from = S.from, to = days[N - 1], rh = RH(), today = todayKey();
  const avail = $("wrap").clientWidth - cssPx("--nw") - cssPx("--kw") - 2;
  const dw = curDW = Math.max(24, Math.floor(avail / N * 10) / 10);
  el.style.setProperty("--dw", dw + "px");
  const ms = shownMachines();
  const inRange = D.予約.filter(r => r.開始 <= to && r.終了 >= from);
  const bad = conflictSet(inRange);
  showNk();   // 工程に無い日の機械（線の「工程外」の札と上の帯）
  const byLane = {};
  inRange.forEach(r => (byLane[r.機械 + "|" + r.区分] ||= []).push(r));
  const wishByLane = {};
  D.使いたい.filter(w => w.開始 <= to && w.終了 >= from).sort((a, b) => a.開始 < b.開始 ? -1 : 1)
    .forEach(w => (wishByLane[w.機械 + "|" + w.区分] ||= []).push(w));

  const h = [];
  /* 見出し：月・日・曜 */
  const mo = []; days.forEach((k, i) => { if (i === 0 || k.endsWith("-01")) mo.push({ i, k }); });
  h.push(`<div class="hdr"><div class="corner">${S.rows === "site" ? "現場 ／ 台数" : "機械 ／ 昼・夜"}</div><div class="days">
    <div class="mo">${mo.map((m, j) => `<div style="width:${((mo[j + 1]?.i ?? N) - m.i) * dw}px">${m.k.slice(0, 4)}年${+m.k.slice(5, 7)}月</div>`).join("")}</div>
    <div class="dn">${days.map(k => `<div class="${dayClass(k)} ${k === today ? "today" : ""}" title="${esc(holidayOf(k))}">${+k.slice(8)}</div>`).join("")}</div>
    <div class="dw">${days.map(k => `<div class="${dayClass(k)} ${k === today ? "today" : ""}">${WD[dayDow(k)]}</div>`).join("")}</div>
  </div></div>`);
  /* 土日祝・今日の列 */
  h.push(`<div id="cols" style="left:calc(var(--nw) + var(--kw))">${days.map((k, i) => {
    const c = k === today ? "today" : dayClass(k); return c ? `<div class="${c}" style="left:${i * dw}px"></div>` : ""; }).join("")}</div>`);

  if (S.rows === "site") siteRows(h, N, from, dw, rh, ms, inRange, bad);   // 行＝現場（2026-11-30 ユーザー）
  else {
  /* 分類ごとにたたむ（2026-11-19 ユーザー）。分類で絞った・機械名で絞ったときはたためない（全部出す） */
  const canFold = !S.cat && !S.mid, fold = S.fold || {};
  const nIn = {}, badIn = {};
  ms.forEach(m => { const c = catOf(m); nIn[c] = (nIn[c] || 0) + 1; });
  inRange.forEach(r => { if (bad.has(r.id)) { const m = D.機械.find(x => x.id === r.機械); if (m) badIn[catOf(m)] = true; } });
  const wishIn = {};   // たたんだ分類にも、相談中の「使いたい」の数を出す
  Object.values(wishByLane).flat().forEach(w => { if (w.状態 !== "相談中") return; const m = machine(w.機械); if (m) wishIn[catOf(m)] = (wishIn[catOf(m)] || 0) + 1; });
  let lastCat = null;
  ms.forEach(m => {
    const cat = catOf(m), shut = canFold && fold[cat];
    if (!S.cat && cat !== lastCat) {
      h.push(`<div class="grp${shut ? " shut" : ""}" data-cat="${esc(cat)}"><div class="gh"${canFold ? ` title="${shut ? "押すと開きます" : "押すとたたみます"}"` : ""}>` +
        `${canFold ? `<span class="tw">${shut ? "▶" : "▼"}</span>` : ""}${esc(cat)}` +
        `${shut ? `<span class="gn">${nIn[cat]}台${badIn[cat] ? `<span class="gw">⚠ 二重の予約</span>` : ""}${wishIn[cat] ? `<span class="gwish">💬 使いたい ${wishIn[cat]}件</span>` : ""}</span>` : ""}</div></div>`);
      lastCat = cat;
    }
    if (shut) return;
    /* 使いたい（申し入れ）のある行は、上に吹き出しの印の分だけ高くする（WO） */
    const lanes = ["昼", "夜"].map(k => { const list = byLane[m.id + "|" + k] || [], ws = wishByLane[m.id + "|" + k] || [];
      const W = wishLevels(ws, from, dw, false);
      const off = W.n * WO(), layout = laneRows(list);
      return { k, list, ws, off, lv: W.lv, ...layout, ...nkLayout(list, layout, from, to, dw, rh, [off]) }; });
    /* 稼働率（表示の期間の平日のうち、どちらかの区分で現場にいる日） */
    let wd = 0, used = 0; const idle = [];
    const mine = lanes[0].list.concat(lanes[1].list);
    days.forEach(k => {
      if (!isWeekday(k)) return;
      wd++;
      const on = mine.filter(r => works(r, k));
      if (on.some(isBill)) used++;
      else if (!on.some(r => siteOf(r.現場).種類 === "整備")) idle.push(k);
    });
    const rate = wd ? Math.round(used / wd * 100) : 0;
    h.push(`<div class="mach${m.使わない ? " unused" : ""}" data-m="${m.id}"><div class="mh">
      <div class="mname" title="${esc(mLabel(m) + (m.メモ ? "\n" + m.メモ : "") + "\n稼働 " + used + "日／平日 " + wd + "日")}">
        <b>${esc(m.名前)}</b>${(m.台数 || 1) > 1 ? `<span class="cnt">在庫 ${m.台数}台</span>` : ""}<span class="sp2">${esc(m.規格 || "")}${m.メモ ? "　" + esc(m.メモ) : ""}</span>
        <span class="rate${rate < 50 ? " low" : ""}"><i><s style="width:${rate}%"></s></i>${rate}%</span></div>
      <div class="lks">${lanes.map(l => `<div class="lk${l.k === "夜" ? " n" : " d"}" style="height:${l.H}px;padding-top:${l.off}px" title="${l.k === "夜" ? "夜の行" : "昼の行"}"><i>${l.k === "夜" ? "☾" : "☀"}</i>${l.k}</div>`).join("")}</div>
    </div><div class="lanes">`);
    lanes.forEach(l => {
      h.push(`<div class="cells${l.k === "夜" ? " n" : ""}${l.off || l.marks.size || l.memos.size ? " hw" : ""}" data-m="${m.id}" data-k="${l.k}" style="width:${N * dw}px;height:${l.H}px">`);
      if (l.k === "昼" && S.idle) {
        /* 遊んでいる平日（続いた日はまとめて1つ） */
        const set = new Set(idle);
        for (let i = 0; i < N; i++) {
          if (!set.has(days[i])) continue;
          let e = i; while (e + 1 < N && set.has(days[e + 1])) e++;
          h.push(`<div class="idle${days[e] < today ? " past" : ""}" style="left:${i * dw}px;width:${(e - i + 1) * dw}px;top:${l.off + 1}px;height:${l.H - l.off - 2}px"></div>`);
          i = e;
        }
      }
      l.list.forEach(r => {
        const mark = l.marks.get(r.id);
        h.push(barHtml(r, from, N, dw, l.top[l.at[r.id]], bad.has(r.id)), nkCallout(r, mark), memoHtml(r, l.memos.get(r.id)));
      });
      cmtsOf(m.id, l.k, null, from, N).forEach(c => { const r = cmtRes(c, l.list); h.push(cmtHtml(c, from, dw, l.top[r ? l.at[r.id] : 0] + 2)); });
      l.ws.forEach(w => h.push(wishHtml(w, from, N, dw, l.off, { lv: l.lv[w.id] })));
      h.push(`</div>`);
    });
    h.push(`</div></div>`);
  });
  }
  el.innerHTML = h.join("");
  el.style.width = `calc(var(--nw) + var(--kw) + ${N * dw}px)`;
  labelFit();
  drawFlow();
  showWishCount(); showCmtCount();
  const nBad = bad.size;
  $("warn").textContent = nBad ? `⚠ 二重の予約（台数を超える予約） ${nBad}本` : "";
  $("warn").title = nBad ? "押すと最初の場所へ" : "";
}

const DAY_C = "#ef7d1a", NIGHT_C = "#2b3f86";
function barHtml(r, from, N, dw, top, conf, bySite = false, dn = false, tsu = false) {   // tsu＝積置きの予約を、その現場の行に出したもの（白地に昼夜の色の枠・「積置き」の札）
    // dn＝同じ現場で同じ機械を昼も夜も使う（行＝現場）
  const s = Math.max(0, dayDiff(from, r.開始)), e = Math.min(N - 1, dayDiff(from, r.終了));
  const st = siteOf(r.現場), edge = r.区分 === "夜" ? NIGHT_C : DAY_C, color = tsu ? "#ffffff" : bySite ? (r.区分 === "夜" ? NIGHT_C : DAY_C) : st.色 || "#8a96a3";   // 行＝機械は現場の色、行＝現場は 昼＝オレンジ・夜＝紺（2026-11-30 ユーザー）
  const gaps = [], g = [];
  for (let i = s; i <= e; i++) {
    const k = dayAdd(from, i);
    if (!planned(r, k)) gaps.push(i);
    else if (r.未使用.includes(k)) g.push(`<i class="nu" style="left:${(i - s) * dw}px;width:${dw}px"></i>`);   // あとから「使わなかった」と申告した日
    else if (NKD[r.id]?.has(k)) g.push(`<i class="nkd" style="left:${(i - s) * dw}px;width:${dw}px" title="${md(k)} は工程表で工程が無い日"></i>`);   // 工程外の日
  }
  let gs = -1;
  for (let j = 0; j <= gaps.length; j++) {
    if (gs < 0 && j < gaps.length) gs = j;
    else if (gs >= 0 && (j === gaps.length || gaps[j] !== gaps[j - 1] + 1)) {
      g.push(`<i class="gap" style="left:${(gaps[gs] - s) * dw}px;width:${(gaps[j - 1] - gaps[gs] + 1) * dw}px"></i>`);
      gs = j < gaps.length ? j : -1;
    }
  }
  const cls = ["bar"];
  if (isLightColor(color)) cls.push("lt");
  if (r.状態 === "仮") cls.push("kari");
  if (conf) cls.push("conf");
  if (S.sel === r.id) cls.push("sel");
  if (tsu) cls.push("tsu");
  if (S.focus && (tsu ? tsumiAt(r) : r.現場) !== S.focus) cls.push("dim");
  const what = bySite ? (r.区分 === "夜" ? "☾" : "") + esc(mLabel(machine(r.機械))) : esc(r.現場);   // 行＝現場のときは棒に機械名（夜は ☾）
  return `<div class="${cls.join(" ")}" data-id="${r.id}" style="left:${s * dw}px;width:${(e - s + 1) * dw}px;top:${top + 2}px;background-color:${color};--c:${tsu ? edge : color}">` +
    g.join("") + `<span class="lbl">${tsu ? `<b class="tk ts">積置き${r.積置き.請求 ? "・請求" : ""}</b>` : ""}${conf ? `<b class="tk dup">重複</b>` : ""}${dn ? `<b class="tk dn">昼夜</b>` : ""}${(r.台数 || 1) > 1 ? `<b class="tk n">${r.台数}台</b>` : ""}${r.交渉 ? `<b class="tk${special(r) ? "" : " ing"}">${special(r) ? "特" : "交渉中"}</b>` : ""}${what}${r.積置き?.現場 && !tsu ? `（${esc(r.積置き.現場)}${r.積置き.請求 ? "・請求" : ""}）` : ""}</span><i class="eg l"></i><i class="eg r"></i></div>`;
}
/* 線の字（2026-10-28 ユーザー）
   ①線の開始日が画面の左（機械名の列の下）に隠れているときは、字を見えている所まで右へ逃がす（スクロールのたびに labelShift）。
   ②字が線に収まらないとき：同じ行で右が空いていれば線の右に、だめなら左が空いていれば線の左に、字だけを出す（.out.outR／.outL）。
     外に出した字は塗りなし・現場の色の太字＋白い縁取り（線と見分ける）。両側ともふさがっていれば線の中で切る（マウス・押すと全部出る）。
     はじめは下の空いた行へ折り返していたが、昼と夜の両方で使うように見えるのでやめた（同日 ユーザー）。 */
let LBL = [];
/* 2026-11-13 ユーザー：休み（28・29）で線の頭が短いと字が見えない。下（夜）の行が空いていればそこへ、または後の空いている日（30〜4）へ逃がす。矢印付きの吹き出しでもよい。
   字の置き方（この順）：①線の頭の使う日に収まる → そのまま ②後ろの使う日のかたまりに収まる → そこへ ③昼の線は夜の行、夜の線は昼の行が空いていれば、矢印付きの吹き出し（.outD／.outU）
   ④同じ行で右が空いていれば右、左が空いていれば左（.outR／.outL） ⑤だめなら線の中で切る */
function barSegs(o) {   // 線の中の「使う日」のかたまり [左, 幅]（休みの .gap を除く）
  const gaps = [...o.b.querySelectorAll(".gap")].map(g => [g.offsetLeft, g.offsetLeft + g.offsetWidth]).sort((a, b) => a[0] - b[0]);
  const out = []; let x = 0;
  gaps.forEach(([a, b]) => { if (a > x) out.push([x, a - x]); x = Math.max(x, b); });
  if (o.W > x) out.push([x, o.W - x]);
  return out;
}
function labelFit() {
  const rows = new Map();
  LBL = [...$("chart").querySelectorAll(".bar")].map(b => {
    const o = { b, l: b.querySelector(".lbl"), L: b.offsetLeft, W: b.offsetWidth, T: b.offsetTop };
    const key = b.parentNode; (rows.get(key) || rows.set(key, []).get(key)).push(o);
    return o;
  });
  /* 吹き出しを出せるか：相手の行（昼⇔夜）の、その横の範囲に線も吹き出しも無い */
  const taken = new Map();   // cells → [[左, 右]]
  rows.forEach((list, cells) => {
    const byTop = {}; list.forEach(o => (byTop[o.b.style.top] ||= []).push(o));
    const tops = Object.keys(byTop).map(parseFloat).sort((a, b) => a - b);
    Object.entries(byTop).forEach(([top, row]) => {
      row.sort((a, b) => a.L - b.L);
      let used = 0;   // この行で、線と外に出した字が使っている右の端
      row.forEach((o, i) => {
        const tw = o.l.getBoundingClientRect().width, next = row[i + 1]?.L ?? cells.offsetWidth;
        const segs = barSegs(o);
        if (!segs.length) { used = o.L + o.W; return; }
        /* 線の頭が使わない日のときは、字を最初の使う日から始める（2026-11-30 ユーザー：頭の日のチェックを外すと、字が白抜きに重なって見えない） */
        if (tw <= segs[0][1] - 6) { if (segs[0][0] > 0) { o.fix = segs[0][0]; o.l.style.left = segs[0][0] + "px"; } used = o.L + o.W; return; }
        const seg = segs.find(([x, w]) => tw <= w - 6);
        if (seg) { o.fix = seg[0]; o.l.style.left = seg[0] + "px"; used = o.L + o.W; return; }
        /* 相手の行：昼の線（いちばん下の段）→ すぐ下の夜の行、夜の線（いちばん上の段）→ すぐ上の昼の行 */
        const k = cells.dataset.k, other = k === "昼" ? cells.nextElementSibling : cells.previousElementSibling;
        const edge = k === "昼" ? parseFloat(top) === tops[tops.length - 1] : parseFloat(top) === tops[0];
        if (edge && cells.dataset.site == null && other?.matches?.(".cells") && other.dataset.m === cells.dataset.m && !cells.classList.contains("hw") && !other.classList.contains("hw")) {   // 吹き出しの印がある行には出さない
          const a = o.L, b = o.L + tw + 14;
          const rowsO = [...(rows.get(other) || [])], nearTop = k === "昼" ? Math.min(...rowsO.map(x => x.T), Infinity) : Math.max(...rowsO.map(x => x.T), -Infinity);
          const sameRow = rowsO.filter(x => x.T === nearTop);
          if (!sameRow.some(x => x.L < b && x.L + x.W > a) && !(taken.get(other) || []).some(([x, y]) => x < b && y > a)) {
            o.b.classList.add("out", k === "昼" ? "outD" : "outU"); o.out = true;
            (taken.get(other) || taken.set(other, []).get(other)).push([a, b]);
            used = o.L + o.W; return;
          }
        }
        if (o.L + o.W + tw + 6 <= next) { o.b.classList.add("out", "outR"); o.out = true; used = o.L + o.W + tw + 6; return; }
        if (o.L - tw - 6 >= used) { o.b.classList.add("out", "outL"); o.out = true; }
        used = o.L + o.W;
      });
    });
  });
  labelShift();
}
function labelShift() {
  const x0 = $("wrap").scrollLeft, dw = DW();
  for (const o of LBL) {
    if (o.out || o.fix != null) continue;
    const v = x0 > o.L && x0 < o.L + o.W ? Math.min(x0 - o.L, Math.max(0, o.W - dw)) : 0;
    if ((o.v || 0) !== v) { o.v = v; o.l.style.left = v ? v + "px" : ""; }
  }
  for (const m of $("chart").querySelectorAll(".mmo, .nkc")) {   // いつも出すメモ・工程外の吹き出しも、線の頭が隠れたら見える所へ
    const l = +m.dataset.l, v = Math.max(l, Math.min(x0, +m.dataset.max));
    if (parseFloat(m.style.left) !== v) { m.style.left = v + "px"; m.classList.toggle("sh", v > l); }
  }
}
$("wrap").addEventListener("scroll", labelShift, { passive: true });
const ngText = x => x ? (x.結果 === "決まった" && x.単価 != null ? `特別単価 ${yen(x.単価)}円／日` : "特別単価 交渉中") +
  `（${[x.日 ? md(x.日) : "", x.相手, x.方法].filter(Boolean).join("・")}）${x.メモ ? "　" + x.メモ : ""}` : "";
const barTip = r => {
  const m = machine(r.機械), n = workDays(r);
  const c = isBill(r) ? costOf(r) : null;
  const cf = overOf(r), oth = D.予約.filter(o => o.機械 === r.機械 && o.区分 !== r.区分 && o.現場 === r.現場 && overlap(o, r));
  const nk = noKotei(r, todayKey());
  return (cf.length ? `⚠ 重複：同じ日に ${cf.join("、")}\n` : "") + (nk.length ? `⚠ 工程外：工程表で工程が無い日 ${spanText(nk.slice())}\n` : "") + (oth.length ? `昼夜：この現場で${r.区分 === "昼" ? "夜" : "昼"}も使う（${oth.map(o => md(o.開始) + "〜" + md(o.終了)).join("、")}）持ち帰りに注意\n` : "") +
    `${r.現場}（${siteOf(r.現場).種類}）${r.積置き?.現場 ? `\n積置き：${r.積置き.現場}（積置き中の請求 ${r.積置き.請求 ? "する" : "しない"}）` : ""}${r.状態 === "仮" ? "　仮" : ""}\n${mLabel(m)}　${r.区分}${(r.台数 || 1) > 1 ? "　" + r.台数 + "台" : ""}\n${md(r.開始)}〜${md(r.終了)}　使う日 ${n}日` +
    (c ? `\n${METHODS[c.meth]}　${costText(c)}${c.amt != null ? "＝" + yen(c.amt) + "円" : ""}${variantsOf(m).length ? "　単価表：" + noteLabel(resItem(r, m)) : ""}` : "") +
    `（平日${r.土 ? "・土" : ""}${useSun(r) ? "・日" : ""}${useHol(r) ? "・祝" : ""}）${r.休み.length ? `\n使わない日：${spanText(r.休み.slice())}` : ""}${r.未使用.length ? `\n使わなかった（申告）：${spanText(r.未使用.slice())}` : ""}${r.メモ ? "\n" + r.メモ : ""}` +
    (r.交渉 ? "\n" + ngText(r.交渉) : "");
};

/* ---------- 稼働表の操作 ----------
   マウス・ペン：なぞる＝線を引く・線をつかんで動かす・端で伸ばす・ダブルクリック＝直す（pointer の処理）。
   指（2026-10-28 ユーザーと決めた。下の touch の処理）：
     何もない所 … ダブルタップ＝小窓（線を引く現場を選んでいればその日1日の線）／長押し→そのままなぞる＝新しい線（長さで期間）／1回タップ＝選択を外す
     線 … タップ＝選ぶ／ダブルタップ＝直す（小窓）／長押し＝浮いて動かせる（左右と、同じ機械の昼⇔夜だけ）／端を長押し＝伸ばす・縮める
     1本指で動かす＝スクロール（長押しの前に動いたらスクロール） */
let drag = null;
let lastTap = null;   // 指で線を押した直前の1回（ダブルタップを見分ける）
function laneAt(x, y) { const c = document.elementFromPoint(x, y)?.closest?.(".cells"); return c ? { m: c.dataset.m, k: c.dataset.k, el: c } : null; }
function dayIndexAt(cells, x) {   // 拡大・縮小していても合うように、画面の上の幅÷日数で取る
  const r = cells.getBoundingClientRect(), N = rangeDays().length;
  return Math.max(0, Math.min(N - 1, Math.floor((x - r.left) / (r.width / N))));
}

$("chart").addEventListener("pointerdown", e => {
  hideCtx();
  if (e.target.closest(".wpin, .cmt, .nkc, .mmo")) return;   // 吹き出し・コメントの印は下の click で開く
  const cells = e.target.closest(".cells");
  if (!cells || e.button !== 0) return;
  const barEl = e.target.closest(".bar");
  const r = barEl && D.予約.find(x => x.id === barEl.dataset.id);
  const d0 = dayIndexAt(cells, e.clientX);
  if (e.pointerType === "touch") return;   // 指は下の touch の処理
  e.preventDefault();
  if (r) {
    const mode = e.target.classList.contains("eg") ? (e.target.classList.contains("l") ? "l" : "r") : "move";
    drag = { mode, r, el: barEl, cells, d0, dd: 0, lane: { m: r.機械, k: r.区分, el: cells }, moved: false, x0: e.clientX, y0: e.clientY,
      left: parseFloat(barEl.style.left), width: parseFloat(barEl.style.width), top: barEl.style.top };
  } else {
    drag = { mode: "new", cells, d0, d1: d0, lane: { m: cells.dataset.m, k: cells.dataset.k }, moved: false, x0: e.clientX, y0: e.clientY };
  }
  $("chart").setPointerCapture(e.pointerId);
});
$("chart").addEventListener("pointermove", e => {
  if (!drag) { if (e.pointerType !== "touch") tipMove(e); return; }
  if (T) return;   // 指で動かしている
  if (!drag.moved && Math.abs(e.clientX - drag.x0) < 4 && Math.abs(e.clientY - drag.y0) < 4) return;
  dragMove(e.clientX, e.clientY);
});
/* つかんでいる線・引いている線を (x, y) へ（マウスと指で同じ）。sameM＝同じ機械の中だけ（指） */
function dragMove(x, y, sameM = false) {
  drag.moved = true; hideTip();
  const e = { clientX: x, clientY: y };
  const dw = DW(), di = dayIndexAt(drag.cells, e.clientX);
  if (drag.mode === "new") {
    drag.d1 = di;
    let g = drag.cells.querySelector(".ghost");
    if (!g) { g = document.createElement("div"); g.className = "ghost"; drag.cells.appendChild(g); }
    const a = Math.min(drag.d0, di), b = Math.max(drag.d0, di), days = rangeDays();
    const tops = drag.cells.dataset.rowTops?.split(",").map(Number);
    const y = drag.y0 - drag.cells.getBoundingClientRect().top;
    const gt = tops ? (tops.find(top => y < top + RH()) ?? tops[tops.length - 1]) + 2 : 2;
    g.style.left = a * dw + "px"; g.style.width = (b - a + 1) * dw + "px"; g.style.top = gt + "px";
    g.textContent = (drag.cells.dataset.site != null ? drag.cells.dataset.site : (drag.lane.k === "夜" ? "☾夜 " : "☀昼 ") + (S.paint || "")) + " " + md(days[a]) + "〜" + md(days[b]);
    g.classList.toggle("n", drag.lane.k === "夜");
    return;
  }
  const dd = di - drag.d0; drag.dd = dd;
  const el = drag.el; el.classList.add("drag");
  if (drag.mode === "move") {
    el.style.left = drag.left + dd * dw + "px";
    let ln = laneAt(e.clientX, e.clientY);
    if (ln && sameM && ln.m !== drag.r.機械) ln = null;   // 指：ほかの機械へは動かさない
    if (ln && (ln.el.dataset.site != null || drag.cells.dataset.site != null)) ln = null;   // 行＝現場：左右だけ（機械・昼夜は変えない）
    if (ln && ln.el !== el.parentNode) { ln.el.appendChild(el); el.style.top = "2px"; }
    if (ln) drag.lane = ln;
  } else if (drag.mode === "l") {
    const w = Math.max(dw, drag.width - dd * dw); el.style.left = drag.left + drag.width - w + "px"; el.style.width = w + "px";
  } else {
    el.style.width = Math.max(dw, drag.width + dd * dw) + "px";
  }
}
$("chart").addEventListener("pointerup", () => { if (T) return; const g = drag; drag = null; if (g) dragEnd(g); });
/* 離したとき（マウスと指で同じ） */
function dragEnd(g) {
  const days = rangeDays();
  if (g.mode === "new") {
    g.cells.querySelector(".ghost")?.remove();
    const a = days[Math.min(g.d0, g.d1)], b = days[Math.max(g.d0, g.d1)];
    if (!g.moved) {   // 押しただけ：選択を外す（ダブルクリックは下の dblclick）
      setSel(null);
      return;
    }
    emptyAdd(g.cells, a, b);
    return;
  }
  const r = g.r;
  if (!g.moved) {
    setSel(r.id);   // 描き直さない（ダブルクリックが同じ要素に届くように）
    return;
  }
  const dd = g.dd;
  if (g.mode === "move" && !dd && g.lane.m === r.機械 && g.lane.k === r.区分) { renderChart(); return; }
  const chg = x => {
    if (g.mode === "move") {
      x.開始 = dayAdd(x.開始, dd); x.終了 = dayAdd(x.終了, dd);
      x.休み = x.休み.map(k => dayAdd(k, dd)); x.出勤 = x.出勤.map(k => dayAdd(k, dd)); x.未使用 = x.未使用.map(k => dayAdd(k, dd));
      x.機械 = g.lane.m; x.区分 = g.lane.k;
    } else if (g.mode === "l") {
      x.開始 = dayAdd(x.開始, dd); if (x.開始 > x.終了) x.開始 = x.終了;
    } else {
      x.終了 = dayAdd(x.終了, dd); if (x.終了 < x.開始) x.終了 = x.開始;
    }
    trimDays(x);
  };
  const after = JSON.parse(JSON.stringify(r)); chg(after);
  if (!dupOk(after, r) || !koteiOk(after, r)) { renderChart(); return; }   // やめたら元の場所に戻す
  commit(d => {
    const x = d.予約.find(y => y.id === r.id);
    chg(x); stamp(x);
    S.sel = x.id;
  });
}
/* ---------- 指の操作（上の決まり。長押し 450ms。長押しの前に 8px 動いたらスクロール） ---------- */
const HOLD_MS = 450;
let T = null, lastTouch = 0, lastEmptyTap = null, menuT = 0;
function barOf(el) { const b = el?.closest?.(".bar"); return b ? { el: b, r: D.予約.find(x => x.id === b.dataset.id) } : null; }
function touchCancel() { if (!T) return; clearTimeout(T.timer); if (T.mode) { drag = null; renderChart(); } T = null; }
$("chart").addEventListener("touchstart", e => {
  lastTouch = Date.now();
  if (e.touches.length !== 1) { touchCancel(); return; }
  const t = e.touches[0], cells = e.target.closest?.(".cells");
  if (!cells || e.target.closest?.(".wpin, .cmt, .nkc, .mmo")) { T = null; return; }
  hideCtx(); hideTip();
  const b = barOf(e.target), x = t.clientX, y = t.clientY;
  T = { x0: x, y0: y, x, y, cells, b, d0: dayIndexAt(cells, x), mode: null };
  if (b) {   // 端（線の両端。指なので幅の 1/3 か 16px まで）を押したか
    const rc = b.el.getBoundingClientRect(), zone = Math.min(16, rc.width / 3), lx = x - rc.left;
    T.part = lx < zone ? "l" : lx > rc.width - zone ? "r" : "move";
  }
  T.timer = setTimeout(holdStart, HOLD_MS);
}, { passive: true });
function holdStart() {
  if (!T || T.mode) return;
  const { b, cells, d0 } = T;
  if (b && b.r) {   // 線を浮かせる（動かす・伸ばす）
    T.mode = "bar";
    drag = { mode: T.part, r: b.r, el: b.el, cells, d0, dd: 0, lane: { m: b.r.機械, k: b.r.区分, el: cells }, moved: false, x0: T.x0, y0: T.y0,
      left: parseFloat(b.el.style.left), width: parseFloat(b.el.style.width), top: b.el.style.top };
    setSel(b.r.id); b.el.classList.add("lift", T.part === "move" ? "lift-m" : "lift-e");
  } else {   // 何もない所：新しい線を引きはじめる
    T.mode = "new";
    drag = { mode: "new", cells, d0, d1: d0, lane: { m: cells.dataset.m, k: cells.dataset.k }, moved: false, x0: T.x0, y0: T.y0 };
    dragMove(T.x0, T.y0);
  }
}
$("chart").addEventListener("touchmove", e => {
  if (!T || e.touches.length !== 1) return;
  const t = e.touches[0]; T.x = t.clientX; T.y = t.clientY;
  if (!T.mode) {   // 長押しの前に動いた＝スクロール
    if (Math.abs(T.x - T.x0) > 8 || Math.abs(T.y - T.y0) > 8) { clearTimeout(T.timer); T = null; }
    return;
  }
  if (e.cancelable) e.preventDefault();   // 浮かせている間は画面を流さない
  dragMove(T.x, T.y, true);
}, { passive: false });
$("chart").addEventListener("touchend", e => {
  if (!T) return;
  const g = T; T = null; clearTimeout(g.timer); lastTouch = Date.now();
  if (e.cancelable) e.preventDefault();   // あとから来るマウスの合図（click・dblclick）を出さない
  if (g.mode) {   // 長押しのあと離した
    const d = drag; drag = null; if (!d) return;
    if (d.mode === "new") { d.moved = true; dragEnd(d); return; }   // 長押しだけでも、その1日の線
    if (!d.dd && d.lane.m === d.r.機械 && d.lane.k === d.r.区分) { renderChart(); return; }   // 動かさなかった
    d.moved = true; dragEnd(d);
    return;
  }
  const now = Date.now();
  if (g.b && g.b.r) {   // 線：1回で選ぶ。続けてもう1回（ダブルタップ）で直す。選んである線を1回タップ＝メニュー（右クリックと同じ）
    const t = lastTap, was = S.sel === g.b.r.id; lastTap = { id: g.b.r.id, at: now };
    clearTimeout(menuT);
    if (t && t.id === g.b.r.id && now - t.at < HOLD_MS) { lastTap = null; openRes(g.b.r); }
    else if (was) {   // ダブルタップの1回目かもしれないので、少し待ってからメニュー
      const el = document.elementFromPoint(g.x0, g.y0) || g.b.el, x = g.x0, y = g.y0;
      menuT = setTimeout(() => { if (lastTap && lastTap.at === now && !$("dRes").open) chartMenu({ target: el, clientX: x, clientY: y, preventDefault() { } }); }, HOLD_MS);
    }
    else setSel(g.b.r.id);
    return;
  }
  /* 何もない所：1回＝選択を外す。ダブルタップ＝マウスのダブルクリックと同じ */
  const key = g.cells.dataset.m + "|" + g.cells.dataset.k + "|" + g.d0, t = lastEmptyTap;
  lastEmptyTap = { key, at: now };
  if (t && t.key === key && now - t.at < HOLD_MS) {
    lastEmptyTap = null;
    const k = rangeDays()[g.d0];
    emptyAdd(g.cells, k, k);
  } else setSel(null);
}, { passive: false });
$("chart").addEventListener("touchcancel", touchCancel);
/* ダブルクリック：バー＝直す／空いている所＝線を引く現場を選んでいればその日1日、なければ小窓 */
$("chart").addEventListener("dblclick", e => {
  if ($("dRes").open || Date.now() - lastTouch < 800) return;   // 指のダブルタップは上の touch で済んでいる
  const t = document.elementFromPoint(e.clientX, e.clientY);   // 押している間は #chart に捕まえているので、下の要素を取り直す
  const cells = t?.closest(".cells"); if (!cells || t.closest(".wpin, .cmt, .nkc, .mmo")) return;
  const barEl = t.closest(".bar"), r = barEl && D.予約.find(x => x.id === barEl.dataset.id);
  if (r) { openRes(r); return; }
  const k = rangeDays()[dayIndexAt(cells, e.clientX)];
  emptyAdd(cells, k, k);
});
$("chart").addEventListener("pointercancel", () => { if (T) return; if (drag) { drag = null; renderChart(); } });
$("chart").addEventListener("pointerleave", () => hideTip());
function setSel(id) {
  S.sel = id;
  document.querySelectorAll("#chart .bar.sel").forEach(b => b.classList.remove("sel"));
  if (id) document.querySelector(`#chart .bar[data-id="${id}"]`)?.classList.add("sel");
}
const trimDays = x => { const inR = k => k >= x.開始 && k <= x.終了;
  x.休み = x.休み.filter(inR); x.出勤 = x.出勤.filter(inR); x.未使用 = x.未使用.filter(k => inR(k) && planned(x, k)); };
const stamp = x => { x.更新 = new Date().toLocaleString("ja-JP") + " " + me.name; };

function quickAdd(m, k, a, b) {
  const site = S.paint.trim();
  const id = newId("r");
  const t = { id, 機械: m, 区分: k, 開始: a, 終了: b, 土: a === b && isSat(a), 日: a === b && isSun(a), 祝: a === b && isHol(a), 日祝: false, 休み: [], 出勤: [], 未使用: [] };
  if (!dupOk(t) || !koteiOk({ ...t, 現場: site })) return;
  commit(d => {
    ensureSite(d, site);
    const r = { id, 機械: m, 区分: k, 現場: site, 開始: a, 終了: b, 土: false, 日: false, 祝: false, 日祝: false, 休み: [], 出勤: [], 未使用: [], 状態: "確定", メモ: "" };
    if (a === b) { if (isSat(a)) r.土 = true; setSunHol(r, isSun(a), isHol(a)); }   // 1日だけなら、その曜日でも使う
    stamp(r); d.予約.push(r); S.sel = r.id;
  });
}

/* マウスを載せると中身 */
function tipMove(e) {
  const b = e.target.closest?.(".bar"), mm = e.target.closest?.(".mmo");
  const t = $("tip");
  t.classList.toggle("memo", !!mm);
  if (mm) {   // いつも出すメモ：大きな字で全部出す（2026-12-28 ユーザー）
    const r = D.予約.find(x => x.id === mm.dataset.memo); if (!r) return;
    t.innerHTML = `<b>${esc(r.メモ)}</b><small>${esc(`${r.現場}　${mLabel(machine(r.機械))}（${r.区分}）　${md(r.開始)}〜${md(r.終了)}`)}<br>押すと予約を直す小窓が開きます</small>`; t.hidden = false;
    const q = mm.getBoundingClientRect(), H = t.offsetHeight;
    t.style.left = Math.max(8, Math.min(e.clientX - 20, innerWidth - t.offsetWidth - 8)) + "px";
    t.style.top = (q.bottom + 8 + H <= innerHeight ? q.bottom + 8 : Math.max(8, q.top - H - 8)) + "px";
    return;
  }
  if (!b) { hideTip(); return; }
  const r = D.予約.find(x => x.id === b.dataset.id); if (!r) return;
  t.textContent = barTip(r); t.hidden = false;
  const x = Math.min(e.clientX + 14, innerWidth - t.offsetWidth - 8), y = Math.min(e.clientY + 16, innerHeight - t.offsetHeight - 8);
  t.style.left = x + "px"; t.style.top = y + "px";
}
const hideTip = () => { $("tip").hidden = true; };

/* 右クリックのメニュー */
$("chart").addEventListener("contextmenu", e => {
  if (Date.now() - lastTouch < 800) { e.preventDefault(); return; }   // 指の長押し（Android）は上の touch の処理
  if (e.target.closest(".wpin, .cmt, .nkc, .mmo")) { e.preventDefault(); return; }
  chartMenu(e);
});
$("chart").addEventListener("click", e => { const p = e.target.closest(".wpin"); if (p) { e.stopPropagation(); openWish(p.dataset.w, p); return; }
  const c = e.target.closest(".cmt"); if (c) { e.stopPropagation(); openCmt(c.dataset.c, c); return; }
  const mm = e.target.closest(".mmo"); if (mm) { e.stopPropagation(); const r = D.予約.find(x => x.id === mm.dataset.memo); if (r) openRes(r); return; }
  if (e.target.closest(".nkc")) { e.stopPropagation(); openNk(); } });
/* 指：選んである線をもう1回タップしたときも、このメニュー（2026-10-28 ユーザー） */
function chartMenu(e) {
  const cells = e.target.closest(".cells"); if (!cells) return;
  e.preventDefault(); hideTip();
  const k = rangeDays()[dayIndexAt(cells, e.clientX)];
  const barEl = e.target.closest(".bar"), r = barEl && D.予約.find(x => x.id === barEl.dataset.id);
  const items = [];
  if (r) {
    S.sel = r.id;
    if (cells.dataset.site != null) items.push([md(k) + " に「" + cells.dataset.site + "」へ機械を追加…", () => emptyAdd(cells, k, k)]);   // 行＝現場：機械の入っている日でも足せる（2026-11-30 ユーザー）
    items.push(["「" + r.現場 + "」を直す…", () => openRes(r)]);
    const ch = fn => () => commit(d => { const x = d.予約.find(y => y.id === r.id); fn(x); trimDays(x); stamp(x); });
    if (planned(r, k)) {
      items.push([md(k) + " は使わない予定にする（休み）", ch(x => togglePlan(x, k))]);
      items.push(r.未使用.includes(k) ? [md(k) + " の「使わなかった」を取り消す", ch(x => { x.未使用 = x.未使用.filter(y => y !== k); })]
        : [md(k) + " は使わなかった（あとから申告）", ch(x => { x.未使用.push(k); })]);
    } else items.push([md(k) + " も使う予定にする", ch(x => togglePlan(x, k))]);
    items.push(["使う日をカレンダーで選ぶ…", () => openRes(r)]);
    items.push([r.交渉 ? "特別単価（交渉の結果）を直す…" : "特別単価（交渉の結果）を入れる…", () => openRes(r, {}, true)]);
    items.push(["📝 " + md(k) + " にコメントを付ける…", () => openCmtNew(r, k)]);
    if (siteOf(r.現場).種類 !== "置場") items.push(["💬 この機械を使いたい（申し入れ）…", () => openWishReq(r, k), "w"]);
    const nid = newId("r");
    if (k > r.開始) items.push([md(k) + " から後を別の予約に分ける", () => commit(d => {
      const x = d.予約.find(y => y.id === r.id), y = JSON.parse(JSON.stringify(x));
      y.id = nid; y.開始 = k; x.終了 = dayAdd(k, -1); trimDays(x); trimDays(y); stamp(x); stamp(y); d.予約.push(y); S.sel = y.id; })]);
    items.push([r.状態 === "仮" ? "確定にする" : "仮（相談中）にする", () => commit(d => { const x = d.予約.find(y => y.id === r.id); x.状態 = x.状態 === "仮" ? "確定" : "仮"; stamp(x); })]);
    items.push(["この現場だけ目立たせる", () => { S.focus = S.focus === r.現場 ? "" : r.現場; saveView(); syncBar(); renderChart(); renderLegend(); }]);
    items.push(null);
    items.push(["消す", () => commit(d => { d.予約 = d.予約.filter(y => y.id !== r.id); S.sel = null; }), "d"]);
  } else if (cells.dataset.site != null) {
    items.push([md(k) + " に「" + cells.dataset.site + "」へ機械を追加…", () => emptyAdd(cells, k, k)]);
    const sn = cells.dataset.site, dk = siteOf(sn).既定区分 || "";
    items.push(null);
    [["昼", "☀ 昼"], ["夜", "☾ 夜"], ["", "なし"]].forEach(([v, t]) => items.push([(dk === v ? "✓ " : "　") + "この現場の既定を " + t + " にする（予約を入れるとき最初に押されている）", () => commit(d => { const x = d.現場.find(y => y.名前 === sn); if (x) { if (v) x.既定区分 = v; else delete x.既定区分; } })]));
  } else {
    const m = cells.dataset.m, kb = cells.dataset.k;
    items.push([md(k) + " から予約を入れる…", () => openRes(null, { 機械: m, 区分: kb, 開始: k, 終了: k })]);
    if (S.paint) items.push([md(k) + " に「" + S.paint + "」を1日", () => quickAdd(m, kb, k, k)]);
    items.push(["この機械の空きを探す", () => { FREE.m = m; setTab("free"); }]);
  }
  showCtx(e.clientX, e.clientY, items);
  renderChart();
}
function showCtx(x, y, items) {
  const c = $("ctx");
  c.innerHTML = items.map((it, i) => it ? `<div data-i="${i}" class="${it[2] || ""}">${esc(it[0])}</div>` : "<hr>").join("");
  c.hidden = false;
  c.style.left = Math.min(x, innerWidth - c.offsetWidth - 6) + "px"; c.style.top = Math.min(y, innerHeight - c.offsetHeight - 6) + "px";
  c.onclick = ev => { const i = ev.target.dataset.i; if (i == null) return; hideCtx(); items[i][1](); };
}
const hideCtx = () => { $("ctx").hidden = true; };
document.addEventListener("pointerdown", e => { if (!e.target.closest("#ctx")) hideCtx(); });

/* ---------- コメント（2026-11-30 ユーザー：使いたい とは別に、線にコメントを付けたい。例：明日の朝早く積込むので、荷物を降ろしておいてください） ----------
   D.コメント：[{ id, 機械, 区分, 現場, 日, 人, 作成, 済, やり取り:[{人, 時刻, 文}] }]。予約とは別に持つ（Excel から作り直して予約の id が変わっても残る）。Excel には書かない。
   付ける：線の右クリック（指は選んだ線をもう1回タップ）→「📝 コメントを付ける」。線のその日に 📝 の印（右上）。押すと吹き出し（返事・済にする・消す）。
   上の帯に「📝 コメント n件」＝済んでいないもの。押すと一覧 */
const cmtsOf = (mid, kb, site, from, N) => { const to = dayAdd(from, N - 1); return (D.コメント || []).filter(c => c.日 >= from && c.日 <= to && (mid == null || c.機械 === mid) && (kb == null || c.区分 === kb) && (site == null || c.現場 === site)); };
const cmtRes = (c, list) => list.find(r => r.機械 === c.機械 && r.区分 === c.区分 && r.開始 <= c.日 && c.日 <= r.終了 && (!c.現場 || r.現場 === c.現場)) || list.find(r => r.機械 === c.機械 && r.区分 === c.区分 && r.開始 <= c.日 && c.日 <= r.終了);
function cmtHtml(c, from, dw, top) {
  const i = dayDiff(from, c.日), n = c.やり取り.length, f = c.やり取り[0] || {};
  const tip = `📝 ${md(c.日)} ${c.現場}　${mLabel(machine(c.機械))}（${c.区分}）${c.済 ? "　済" : ""}\n${f.人 || ""}：${f.文 || ""}${n > 1 ? `\n（ほか返事 ${n - 1}件）` : ""}`;
  return `<div class="cmt${c.済 ? " done" : ""}${CB2.id === c.id ? " on" : ""}" data-c="${c.id}" title="${esc(tip)}" style="left:${i * dw + dw - 15}px;top:${top - 8}px">${c.済 ? "✓" : "📝"}${n > 1 ? `<s>${n}</s>` : ""}</div>`;
}
function showCmtCount() {
  const n = (D.コメント || []).filter(c => !c.済).length;
  $("cmtN").textContent = n ? `📝 コメント ${n}件` : "";
  if (!$("cList").hidden) openCmtList();
}
/* 付ける小窓 */
let cmtFor = null;
function openCmtNew(r, k) {
  hideTip(); hideCtx(); cmtFor = r;
  $("cNow").innerHTML = `機械：<b>${esc(mLabel(machine(r.機械)))}</b>（${r.区分}）<br>現場：<b>${esc(r.現場)}</b>　予約 ${md(r.開始)}〜${md(r.終了)}`;
  $("cDay").value = k && k >= r.開始 && k <= r.終了 ? k : r.開始; $("cDay").min = r.開始; $("cDay").max = r.終了;
  $("cWho").value = me.name === "試し" ? "" : me.name; $("cMsg").value = ""; $("cWarn").textContent = "";
  showDialog($("dCmt"));
  setTimeout(() => $("cMsg").focus(), 30);
}
$("cCancel").onclick = () => $("dCmt").close();
$("cSave").onclick = () => {
  const k = $("cDay").value, who = $("cWho").value.trim(), msg = $("cMsg").value.trim(), r = cmtFor;
  const warn = !k ? "日付を入れてください" : !msg ? "コメントを書いてください" : !who ? "書く人を入れてください" : "";
  if (warn) { $("cWarn").textContent = warn; return; }
  const id = newId("c"), c = { id, 機械: r.機械, 区分: r.区分, 現場: r.現場, 日: k, 人: who, 作成: new Date().toLocaleString("ja-JP"), 済: false, やり取り: [{ 人: who, 時刻: nowText(), 文: msg }] };
  $("dCmt").close();
  commit(d => { d.コメント = d.コメント || []; d.コメント.push(JSON.parse(JSON.stringify(c))); });
  requestAnimationFrame(() => openCmt(id));
};
/* 吹き出し（ハンドルで動かす・閉じるはボタンだけ） */
const CB2 = { id: null };
function openCmt(id, pin) {
  CB2.id = id; const b = $("cbub"); b.hidden = false;
  renderCmt();
  const p = pin || document.querySelector(`#chart .cmt[data-c="${id}"]`), rc = p?.getBoundingClientRect();
  const x = rc ? rc.left - 10 : (innerWidth - b.offsetWidth) / 2, y = rc ? rc.bottom + 6 : 120;
  b.style.left = Math.max(6, Math.min(x, innerWidth - b.offsetWidth - 6)) + "px";
  b.style.top = Math.max(6, Math.min(y, innerHeight - b.offsetHeight - 6)) + "px";
  document.querySelectorAll("#chart .cmt.on").forEach(x => x.classList.remove("on")); p?.classList.add("on");
}
function closeCmt() { CB2.id = null; $("cbub").hidden = true; document.querySelectorAll("#chart .cmt.on").forEach(x => x.classList.remove("on")); }
function renderCmt() {
  if (!CB2.id) return;
  const b = $("cbub"), c = (D.コメント || []).find(x => x.id === CB2.id);
  if (!c) { closeCmt(); return; }
  const typed = $("cbIn")?.value || "";
  b.innerHTML = `<div class="wbh"><b>📝 ${md(c.日)}（${WD[dayDow(c.日)]}）${esc(c.現場)}</b><button type="button" class="sub" data-a="x">閉じる</button></div>
    <div class="wbb"><div class="wreq"><span class="k">機械</span>${esc(mLabel(machine(c.機械)))}（${c.区分}）<br><span class="k">状態</span><b>${c.済 ? "済" : "まだ"}</b></div>
      ${c.やり取り.map(x => `<div class="wmsg${nm(x.人) === nm(c.人) ? " me" : ""}"><div class="who">${esc(x.人)}　${esc(x.時刻)}</div>${esc(x.文)}</div>`).join("")}</div>
    <div class="wbf"><input id="cbIn" placeholder="返事を書く（例：降ろしておきました）" value="${esc(typed)}"><button type="button" data-a="send">送る</button></div>
    <div class="wbf"><button type="button" data-a="done" class="${c.済 ? "sub" : ""}">${c.済 ? "まだに戻す" : "✓ 済にする"}</button><span style="flex:1"></span><button type="button" class="danger" data-a="del">消す</button></div>`;
  const q = a => b.querySelector(`[data-a=${a}]`), id = c.id;
  const upd = fn => commit(d => { const x = (d.コメント || []).find(y => y.id === id); if (x) fn(x); });
  q("x").onclick = closeCmt;
  q("send").onclick = () => { const v = $("cbIn").value.trim(); if (!v) return; $("cbIn").value = ""; const t = nowText(), by = me.name; upd(x => x.やり取り.push({ 人: by, 時刻: t, 文: v })); };
  $("cbIn").onkeydown = e => { if (e.key === "Enter" && !e.isComposing) { e.preventDefault(); q("send").click(); } };
  q("done").onclick = () => { const on = !c.済, t = nowText(), by = me.name; upd(x => { x.済 = on; x.やり取り.push({ 人: by, 時刻: t, 文: on ? "（済にしました）" : "（まだに戻しました）" }); }); };
  q("del").onclick = () => { if (!confirm(`このコメント（${md(c.日)} ${c.現場}）を消します。返事も消えます（元に戻すで戻せます）。よろしいですか？`)) return; closeCmt(); commit(d => { d.コメント = (d.コメント || []).filter(x => x.id !== id); }); };
  const rc = b.getBoundingClientRect(); if (rc.bottom > innerHeight - 6) b.style.top = Math.max(6, innerHeight - 6 - rc.height) + "px";
}
/* 一覧（上の帯の「📝 コメント n件」） */
function openCmtList() {
  const L = (D.コメント || []).filter(c => !c.済).sort((a, b) => a.日 < b.日 ? -1 : a.日 > b.日 ? 1 : 0), box = $("cList");
  if (!L.length) { box.hidden = true; return; }
  box.innerHTML = `<div class="mfh"><b>📝 済んでいないコメント（${L.length}件）</b><span style="flex:1"></span><button type="button" class="sub" data-x>閉じる</button></div><table class="t">` +
    L.map(c => `<tr><td class="n">${md(c.日)}（${WD[dayDow(c.日)]}）</td><td><b>${esc(c.現場)}</b><br>${esc(mLabel(machine(c.機械)))}（${c.区分}）</td>
      <td>${esc(c.やり取り[0]?.人 || "")}：${esc(c.やり取り[0]?.文 || "")}${c.やり取り.length > 1 ? `<br><small>返事 ${c.やり取り.length - 1}件</small>` : ""}</td>
      <td><button type="button" class="sub" data-see="${c.id}">表で見る</button></td></tr>`).join("") + `</table>`;
  box.hidden = false;
  const r = $("cmtN").getBoundingClientRect();
  box.style.left = Math.max(4, Math.min(r.left, innerWidth - box.offsetWidth - 4)) + "px"; box.style.top = r.bottom + 4 + "px";
}
$("cmtN").onclick = () => { if ($("cList").hidden) openCmtList(); else $("cList").hidden = true; };
$("cList").addEventListener("click", e => {
  const t = e.target.closest("button"); if (!t) return;
  if (t.dataset.x != null) { $("cList").hidden = true; return; }
  const c = (D.コメント || []).find(x => x.id === t.dataset.see); if (!c) return;
  $("cList").hidden = true;
  if (c.日 < S.from || c.日 > rangeEnd()) S.from = dayAdd(c.日, -((dayDow(c.日) + 6) % 7));
  const m = machine(c.機械); if (m && S.fold) { delete S.fold[catOf(m)]; delete S.fold["§" + (siteOf(c.現場).種類 || "現場")]; }
  if (S.mid && S.mid !== c.機械) S.mid = "";
  if (S.cat && m && catOf(m) !== S.cat) S.cat = "";
  saveView(); setTab("chart");
  requestAnimationFrame(() => { const p = document.querySelector(`#chart .cmt[data-c="${c.id}"]`); if (!p) { openCmt(c.id); return; }
    p.scrollIntoView({ block: "center", inline: "center" }); setTimeout(() => openCmt(c.id, p), 50); });
});
document.addEventListener("pointerdown", e => { if (!$("cList").hidden && !e.target.closest("#cList, #cmtN")) $("cList").hidden = true; });
document.addEventListener("keydown", e => { if (e.key === "Escape" && !$("cList").hidden) $("cList").hidden = true; });

/* ---------- 使いたい（申し入れ）（2026-11-27 ユーザー） ----------
   予定の入っている機械を、ほかの現場で使いたいとき、線の右クリック（指は選んだ線をもう1回タップ）→「この機械を使いたい（申し入れ）」。
   D.使いたい：[{ id, 機械, 区分, 開始, 終了, 現場（使いたい現場）, もと:[申し入れたときにいた現場], 人, 状態(相談中/譲る/断る/取り下げ), やり取り:[{人, 時刻, 文}], 作成 }]
   予約とは別に持つ（Excel から作り直して予約の id が変わっても残る）。Excel には書かない。
   線の上に、使いたい期間の点線の帯と 💬 の印。印を押すと吹き出し（#wbub）で、やり取り・譲る・断る・取り下げ。
   譲る＝その期間だけ、その機械・区分の予約を切って、使いたい現場の予約を入れる。
   譲る・断るを押せる人：その予約を入れた人（予約の「更新」に残っている名前）・北澤・小林茂雄・田村・小林淳（2026-11-27 ユーザー）。取り下げ＝申し入れた人と同じ4人 */
const WISH_BOSS = ["北澤", "北沢", "小林茂雄", "田村", "小林淳"];
const WO = () => Math.round(RH() * 0.8);   // 印の分だけ行を高くする
const nm = s => String(s ?? "").normalize("NFKC").replace(/\s/g, "");
const nowText = () => new Date().toLocaleString("ja-JP", { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" });
const wishColor = w => D.現場.some(s => s.名前 === w.現場) ? siteOf(w.現場).色 : "#7b3fa0";
const wishRes = (w, d = D) => d.予約.filter(r => r.機械 === w.機械 && r.区分 === w.区分 && r.開始 <= w.終了 && r.終了 >= w.開始 && r.現場 !== w.現場 && siteOf(r.現場).種類 !== "置場");
const resAuthor = r => { const m = String(r.更新 || "").match(/\d+:\d+:\d+\s+(.+)$/); return m && !/Excel から$/.test(m[1]) ? m[1] : ""; };
const isBoss = () => DEMO || WISH_BOSS.some(n => nm(me.name).includes(nm(n)));
const canGive = w => isBoss() || wishRes(w).some(r => resAuthor(r) && nm(resAuthor(r)) === nm(me.name));
const canDrop = w => isBoss() || nm(w.人) === nm(me.name);
const canDel = w => w.状態 !== "相談中" && (canDrop(w) || canGive(w));   // 決着した（譲った・断った・取り下げた）吹き出しを消す（2026-11-27 ユーザー）
function delWish(w) {
  if (!canDel(w) || !confirm(`この吹き出し（${w.現場} が使いたい ${md(w.開始)}〜${md(w.終了)}・${w.状態}）を消します。やり取りも消えます（元に戻すで戻せます）。よろしいですか？`)) return;
  const id = w.id; if (WB.id === id) closeWish();
  commit(d => { d.使いたい = (d.使いたい || []).filter(x => x.id !== id); });
}
const wishState = w => w.状態 === "相談中" ? `相談中 ${w.やり取り.length}` : w.状態 === "譲る" ? "✔譲った" : w.状態 === "断る" ? "断った" : "取り下げ";
/* 使いたいの印の段（2026-11-30 ユーザー：印が横に重なる）。始まり順に、前の印の右端より右から始まる段へ。返り値 { lv: {id: 段}, n: 段の数 } */
const pinTxt = (w, who) => "💬 " + w.現場 + (who ? "←" + mLabel(machine(w.機械)) + "・" + w.区分 : "") + " " + wishState(w);
let PIN_CTX = null;
function pinW(t) { PIN_CTX ||= document.createElement("canvas").getContext("2d"); PIN_CTX.font = `700 ${10.5 * (parseFloat(getComputedStyle(document.documentElement).getPropertyValue("--fs")) || 1)}px "BIZ UDPGothic", sans-serif`; return PIN_CTX.measureText(t).width + 18; }
function wishLevels(ws, from, dw, who) {
  const ends = [], lv = {};
  ws.forEach(w => { const x = Math.max(0, dayDiff(from, w.開始)) * dw + 2, wd = pinW(pinTxt(w, who)); let i = 0; while (ends[i] != null && ends[i] > x) i++; ends[i] = x + wd + 4; lv[w.id] = i; });
  return { lv, n: ends.length };
}
function wishHtml(w, from, N, dw, off, o = {}) {   // o.top＝点線の帯の上（行＝現場）・o.who＝印に機械名を添える（行＝現場）
  const s = Math.max(0, dayDiff(from, w.開始)), e = Math.min(N - 1, dayDiff(from, w.終了)), c = wishColor(w), fin = w.状態 !== "相談中";
  const who = mLabel(machine(w.機械)) + "・" + w.区分;
  const tip = `${w.現場} が使いたい　${md(w.開始)}〜${md(w.終了)}（${w.状態}）\n${who}\n${w.人}：${w.やり取り[0]?.文 || ""}`;
  return `<div class="wband${fin ? " fin" : ""}" style="--c:${c};left:${s * dw}px;width:${(e - s + 1) * dw}px;top:${o.top ?? off}px;height:${RH()}px"></div>` +
    `<div class="wpin${fin ? " fin" : ""}${w.状態 === "譲る" ? " ok" : ""}${WB.id === w.id ? " on" : ""}" data-w="${w.id}" title="${esc(tip)}" style="--c:${c};left:${s * dw + 2}px;top:${(o.pt || 0) + (o.lv || 0) * WO()}px">💬 ${esc(w.現場)}${o.who ? `<small>←${esc(who)}</small>` : ""}<span>${wishState(w)}</span></div>`;
}
function showWishCount() {
  const n = (D.使いたい || []).filter(w => w.状態 === "相談中").length;
  $("wishN").textContent = n ? `💬 使いたい（相談中）${n}件` : "";
}
$("wishN").onclick = () => { S.sumBy = "wish"; saveView(); setTab("sum"); };

/* 申し入れの小窓 */
let wishFor = null;
function openWishReq(r, k) {
  hideTip(); hideCtx();
  wishFor = r;
  $("wNow").innerHTML = `機械：<b>${esc(mLabel(machine(r.機械)))}</b>（${r.区分}）<br>いまの予約：<b>${esc(r.現場)}</b>　${md(r.開始)}〜${md(r.終了)}`;
  const a = k && k >= r.開始 && k <= r.終了 ? k : r.開始;
  $("wFrom").value = a; $("wTo").value = a;
  $("wSite").value = ""; $("wWho").value = me.name === "試し" ? "" : me.name; $("wMsg").value = ""; $("wWarn").textContent = "";
  showDialog($("dWish"));
}
$("wCancel").onclick = () => $("dWish").close();
$("wSave").onclick = () => {
  const a = $("wFrom").value, b = $("wTo").value, site = $("wSite").value.trim(), who = $("wWho").value.trim(), msg = $("wMsg").value.trim();
  const warn = !a || !b || b < a ? "使いたい日を確かめてください" : !site ? "使いたい現場を入れてください" : site === wishFor.現場 ? "いまの予約と同じ現場です" : !who ? "申し入れる人を入れてください" : "";
  if (warn) { $("wWarn").textContent = warn; return; }
  const id = newId("w"), r = wishFor, t = nowText();
  const w = { id, 機械: r.機械, 区分: r.区分, 開始: a, 終了: b, 現場: site, 人: who, 状態: "相談中", 作成: new Date().toLocaleString("ja-JP"), もと: [],
    やり取り: [{ 人: who, 時刻: t, 文: msg || "（ひとこと無し）" }] };
  w.もと = [...new Set(wishRes(w).map(x => x.現場))];
  $("dWish").close();
  commit(d => { d.使いたい = d.使いたい || []; d.使いたい.push(JSON.parse(JSON.stringify(w))); });
  openWish(id);
};

/* 吹き出し（ダイアログではない。後ろの表も触れる。ハンドルで動かす・閉じるはボタンだけ） */
const WB = { id: null };
function openWish(id, pin) {
  WB.id = id; const b = $("wbub");
  b.hidden = false; b.dataset.moved = "";
  renderWish();
  const p = pin || document.querySelector(`.wpin[data-w="${id}"]`), rc = p?.getBoundingClientRect();
  const x = rc ? rc.left : (innerWidth - b.offsetWidth) / 2, y = rc ? rc.bottom + 8 : 120;
  b.style.left = Math.max(6, Math.min(x, innerWidth - b.offsetWidth - 6)) + "px";
  b.style.top = Math.max(6, Math.min(y, innerHeight - b.offsetHeight - 6)) + "px";
  document.querySelectorAll(".wpin.on").forEach(x => x.classList.remove("on")); p?.classList.add("on");
}
/* 集計の一覧から：その期間を表に出し、分類を開き、吹き出しを開く */
function showWishOnChart(id) {
  const w = D.使いたい.find(x => x.id === id); if (!w) return;
  if (w.開始 > rangeEnd() || w.終了 < S.from) S.from = dayAdd(w.開始, -((dayDow(w.開始) + 6) % 7));
  const m = machine(w.機械); if (m && S.fold) delete S.fold[catOf(m)];
  S.cat = ""; S.mid = ""; if (m?.使わない) S.unused = true; saveView(); setTab("chart");
  requestAnimationFrame(() => { const p = document.querySelector(`.wpin[data-w="${id}"]`); if (!p) return;
    p.scrollIntoView({ block: "center", inline: "center" }); setTimeout(() => openWish(id, p), 50); });
}
function closeWish() { WB.id = null; $("wbub").hidden = true; document.querySelectorAll(".wpin.on").forEach(x => x.classList.remove("on")); }
function renderWish() {
  if (!WB.id) return;
  const b = $("wbub"), w = (D.使いたい || []).find(x => x.id === WB.id);
  if (!w) { closeWish(); return; }
  const typed = $("wbIn")?.value || "", c = wishColor(w), now = wishRes(w), open = w.状態 === "相談中";
  b.style.setProperty("--c", c);
  const who = WISH_BOSS.filter(n => n !== "北沢").join("・");
  b.innerHTML = `<div class="wbh"><b>💬 ${esc(w.現場)} が使いたい</b><button type="button" class="sub" data-a="x">閉じる</button></div>
    <div class="wbb">
      <div class="wreq"><span class="k">機械</span>${esc(mLabel(machine(w.機械)))}（${w.区分}）<br>
        <span class="k">期間</span>${open ? `<input type="date" id="wbFrom" value="${w.開始}"> 〜 <input type="date" id="wbTo" value="${w.終了}">` : `${md(w.開始)}〜${md(w.終了)}`}<br>
        <span class="k">${open ? "いま" : "もと"}</span>${open ? (now.length ? now.map(r => `${esc(r.現場)}（${md(r.開始)}〜${md(r.終了)}${resAuthor(r) ? "・" + esc(resAuthor(r)) : ""}）`).join("、") : "（その期間に予約は無い）") : esc(w.もと.join("、") || "―")}<br>
        <span class="k">状態</span><b>${w.状態}</b>　<span class="note">申し入れ：${esc(w.人)}</span></div>
      ${w.やり取り.map(x => `<div class="wmsg${nm(x.人) === nm(w.人) ? " me" : ""}"><div class="who">${esc(x.人)}　${esc(x.時刻)}</div>${esc(x.文)}</div>`).join("")}
    </div>
    <div class="wbf"><input id="wbIn" placeholder="返事・ひとことを書く" value="${esc(typed)}"><button type="button" data-a="send">送る</button></div>
    ${open ? `<div class="wbf">
      <button type="button" data-a="give" ${canGive(w) ? "" : "disabled"} title="譲るを押せる人：その予約を入れた人・${who}">譲る（線を付け替え）</button>
      <button type="button" class="danger" data-a="ng" ${canGive(w) ? "" : "disabled"} title="断るを押せる人：その予約を入れた人・${who}">断る</button>
      <button type="button" class="sub" data-a="drop" ${canDrop(w) ? "" : "disabled"} title="取り下げを押せる人：申し入れた人・${who}">取り下げ</button></div>
      ${canGive(w) ? "" : `<div class="note wbn">譲る・断るを押せるのは、その予約を入れた人と ${who} です</div>`}`
    : `<div class="wbf"><span class="note" style="flex:1">${w.状態 === "譲る" ? "譲りました" : w.状態 === "断る" ? "断りました" : "取り下げました"}。もう要らなければ消せます</span>
      <button type="button" class="danger" data-a="del" ${canDel(w) ? "" : "disabled"} title="消せる人：申し入れた人・その予約を入れた人・${who}">この吹き出しを消す</button></div>`}`;
  const q = a => b.querySelector(`[data-a=${a}]`);
  const say = (txt, fn) => { const t = nowText(), id = w.id, by = me.name; commit(d => { const x = d.使いたい.find(y => y.id === id); if (!x) return; if (fn) fn(x, d); x.やり取り.push({ 人: by, 時刻: t, 文: txt }); }); };
  q("x").onclick = closeWish;
  if (q("del")) q("del").onclick = () => delWish(w);
  q("send").onclick = () => { const v = $("wbIn").value.trim(); if (!v) return; $("wbIn").value = ""; say(v); };
  $("wbIn").onkeydown = e => { if (e.key === "Enter" && !e.isComposing) { e.preventDefault(); q("send").click(); } };
  if (open) {
    const setSpan = () => { const a = $("wbFrom").value, z = $("wbTo").value; if (!a || !z || z < a) { renderWish(); return; }
      const id = w.id; commit(d => { const x = d.使いたい.find(y => y.id === id); if (x) { x.開始 = a; x.終了 = z; } }); };
    $("wbFrom").onchange = setSpan; $("wbTo").onchange = setSpan;
    q("give").onclick = () => giveWish(w);
    q("ng").onclick = () => { if (confirm("この申し入れを断ります。よろしいですか？")) say("（断りました）", x => { x.状態 = "断る"; }); };
    /* 取り下げたら、続けて吹き出しを消すか聞く（2026-11-30 ユーザー：取り下げても吹き出しが残る）。消さなければ「取り下げ」で残る */
    q("drop").onclick = () => {
      if (!confirm("この申し入れを取り下げます。よろしいですか？")) return;
      say("（取り下げました）", x => { x.状態 = "取り下げ"; });
      if (confirm("取り下げました。\nこの吹き出しも消しますか？やり取りも消えます（元に戻すで戻せます）。\n\n［キャンセル］なら「取り下げ」として残します。")) {
        const id = w.id; closeWish();
        commit(d => { d.使いたい = (d.使いたい || []).filter(x => x.id !== id); });
      }
    };
  }
  const rc = b.getBoundingClientRect();   // 中身が増えて下にはみ出したら上へ
  if (rc.bottom > innerHeight - 6) b.style.top = Math.max(6, innerHeight - 6 - rc.height) + "px";
}
/* 譲る：その期間だけ、その機械・区分の予約を切り（前後は残す）、使いたい現場の予約を入れる。id は関数の外で作る（保存をかけ直しても同じ id） */
function giveWish(w) {
  const rs = wishRes(w);
  const msg = `${md(w.開始)}〜${md(w.終了)} の ${mLabel(machine(w.機械))}（${w.区分}）を「${w.現場}」に譲ります。\n` +
    (rs.length ? `いまの予約（${[...new Set(rs.map(r => r.現場))].join("、")}）はこの期間だけ切ります。` : "その期間に予約はありません。") +
    `\n\nExcel の予定表にも同じ日が書いてある場合は、Excel も直してください（Excel が優先されます）。`;
  if (!confirm(msg)) return;
  const ids = {}; rs.forEach(r => { ids[r.id] = [newId("r"), newId("r")]; });
  const nid = newId("r"), id = w.id, by = me.name, t = nowText(), base = rs[0];
  commit(d => {
    const x = d.使いたい.find(y => y.id === id); if (!x) return;
    const now = [...new Set(wishRes(x, d).map(r => r.現場))];
    if (now.length) x.もと = now;
    wishRes(x, d).forEach(r => {
      const [ia, ib] = ids[r.id] || [newId("r"), newId("r")], parts = [];
      if (r.開始 < x.開始) { const p = JSON.parse(JSON.stringify(r)); p.id = ia; p.終了 = dayAdd(x.開始, -1); trimDays(p); stamp(p); parts.push(p); }
      if (r.終了 > x.終了) { const p = JSON.parse(JSON.stringify(r)); p.id = ib; p.開始 = dayAdd(x.終了, 1); trimDays(p); stamp(p); parts.push(p); }
      d.予約 = d.予約.filter(y => y.id !== r.id).concat(parts);
    });
    ensureSite(d, x.現場);
    const n = { id: nid, 機械: x.機械, 区分: x.区分, 現場: x.現場, 開始: x.開始, 終了: x.終了, 土: !!base?.土, 日: !!base && useSun(base), 祝: !!base && useHol(base), 日祝: !!base && useSun(base) && useHol(base),
      休み: [], 出勤: [], 未使用: [], 状態: "確定", メモ: `譲ってもらった（もと：${x.もと.join("、")}）` };
    if (x.開始 === x.終了) { if (isSat(x.開始)) n.土 = true; setSunHol(n, useSun(n) || isSun(x.開始), useHol(n) || isHol(x.開始)); }
    stamp(n); d.予約.push(n);
    x.状態 = "譲る"; x.やり取り.push({ 人: by, 時刻: t, 文: `（${md(x.開始)}〜${md(x.終了)} を ${x.現場} に譲りました）` });
  });
  toast("譲りました。Excel の予定表にも書いてある日は、Excel も直してください");
}
/* 吹き出しをハンドルで動かす（マウス・指。ハンドルが画面の外へ出切らないように） */
function dragByHandle(box, handleSel, onMove) {
  box.addEventListener("pointerdown", e => {
    const h = e.target.closest(handleSel); if (!h || !box.contains(h) || e.target.closest("button,input,select,textarea")) return;
    const r = box.getBoundingClientRect(), sx = e.clientX, sy = e.clientY;
    if (onMove) onMove(r);
    e.preventDefault(); h.setPointerCapture(e.pointerId);
    const mv = ev => {
      box.style.left = Math.max(60 - r.width, Math.min(innerWidth - 60, r.left + ev.clientX - sx)) + "px";
      box.style.top = Math.max(0, Math.min(innerHeight - 40, r.top + ev.clientY - sy)) + "px";
    };
    const up = () => { h.removeEventListener("pointermove", mv); h.removeEventListener("pointerup", up); h.removeEventListener("pointercancel", up); };
    h.addEventListener("pointermove", mv); h.addEventListener("pointerup", up); h.addEventListener("pointercancel", up);
  });
}
dragByHandle($("wbub"), ".wbh");
dragByHandle($("cbub"), ".wbh");
$("wbub").addEventListener("wheel", e => { const s = e.target.closest(".wbb"); if (!s || s.scrollHeight <= s.clientHeight ||
  (e.deltaY < 0 && s.scrollTop <= 0) || (e.deltaY > 0 && s.scrollTop + s.clientHeight >= s.scrollHeight - 1)) e.preventDefault(); }, { passive: false });
/* 小窓（dialog）もハンドル（見出しの帯）で動かせるように（フォームの共通ルール）。動かした小窓は fitOne で位置を戻さない。閉じたら元の位置 */
document.querySelectorAll("dialog").forEach(d => dragByHandle(d, ".dhead", r => {
  d.dataset.moved = "1"; Object.assign(d.style, { margin: "0", right: "auto", bottom: "auto", left: r.left + "px", top: r.top + "px" }); }));

document.addEventListener("keydown", e => {
  if (e.target.closest("input,select,textarea") || document.querySelector("dialog[open]")) return;
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z") { e.preventDefault(); e.shiftKey ? redo() : undo(); }
  else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "y") { e.preventDefault(); redo(); }
  else if ((e.key === "Delete" || e.key === "Backspace") && S.sel && S.tab === "chart") {
    e.preventDefault(); const id = S.sel; commit(d => { d.予約 = d.予約.filter(y => y.id !== id); S.sel = null; });
  } else if (e.key === "Escape") { S.sel = null; hideCtx(); renderChart(); }
});

/* 予定で使う日 ⇔ 使わない日（休み）を切り替える */
function togglePlan(x, k) {
  if (planned(x, k)) { x.出勤 = x.出勤.filter(y => y !== k); if (planned(x, k)) x.休み.push(k); x.未使用 = x.未使用.filter(y => y !== k); }
  else { x.休み = x.休み.filter(y => y !== k); if (!planned(x, k)) x.出勤.push(k); }
}

/* 小窓の中のカレンダー（全体工程表の「休工日を設定」と同じ考え方。日曜はじまり）
   plan＝押すと 使う⇔使わない（予定）、done＝押すと「使わなかった」（あとからの申告）を付ける／外す */
const CAL = { mode: "plan" };
function renderCal() {
  const v = resValue(), el = $("rCal");
  if (!v.開始 || !v.終了 || dayDiff(v.開始, v.終了) > 186) { el.innerHTML = `<span class="note">期間が長すぎます（半年まで）</span>`; return; }
  const today = todayKey();
  let k = dayAdd(v.開始, -dayDow(v.開始));
  const end = dayAdd(v.終了, 6 - dayDow(v.終了));
  const h = [`<div class="cal">` + WD.split("").map((w, i) => `<b class="${i === 0 ? "red" : i === 6 ? "blue" : ""}">${w}</b>`).join("")];
  for (; k <= end; k = dayAdd(k, 1)) {
    if (k < v.開始 || k > v.終了) { h.push(`<span class="out"></span>`); continue; }
    const p = planned(v, k), un = v.未使用.includes(k);
    const cls = !p ? "cno" : un ? "cun" : "cyes";
    const tip = (holidayOf(k) ? holidayOf(k) + "　" : "") + (!p ? "使わない" : un ? "使わなかった（申告）" : "使う");
    h.push(`<span class="${cls} ${dayClass(k)} ${k > today ? "fut" : ""}" data-k="${k}" title="${tip}">${k.endsWith("-01") || k === v.開始 ? +k.slice(5, 7) + "/" : ""}${+k.slice(8)}</span>`);
  }
  h.push(`</div>`);
  el.innerHTML = h.join("");
  document.querySelectorAll("input[name=rCalM]").forEach(x => { x.checked = x.value === CAL.mode; });
}
$("rCal").addEventListener("click", e => {
  const k = e.target.dataset?.k; if (!k) return;
  const rest = $("dRes")._rest, v = resValue();
  if (CAL.mode === "plan") { togglePlan(v, k); rest.休み = v.休み; rest.出勤 = v.出勤; rest.未使用 = v.未使用; }
  else {
    if (!planned(v, k)) return;   // 予定で使わない日は申告しない
    rest.未使用 = rest.未使用.includes(k) ? rest.未使用.filter(y => y !== k) : rest.未使用.concat(k);
  }
  resInfo();
});
document.querySelectorAll("input[name=rCalM]").forEach(x => x.addEventListener("change", () => { CAL.mode = x.value; renderCal(); }));

/* ---------- 小窓を開いている間は後ろを動かさない（2026-10-28 iPad：小窓をなぞると後ろの表が動いていた） ----------
   body.modal で後ろのスクロールを止め、指の動きは小窓の中身（.dbody）の中だけ通す
   2026-10-28 2回目：iPad で指で拡大したままだと、小窓は拡大前の画面に合わせて置かれ、帯が見える所の外に出ていた（中身もスクロールしない）
   → 小窓の大きさと位置を いま見えている所（visualViewport）に合わせる。二本指（拡大・縮小）と拡大中の移動は止めない */
const VV = window.visualViewport;
const zoomed = () => VV && (VV.scale > 1.01 || Math.abs(VV.offsetTop) > 1 || Math.abs(VV.offsetLeft) > 1);
function fitDialog() {
  if (VV) document.querySelectorAll("dialog[open]").forEach(fitOne);
}
function fitOne(d) {
  d.style.maxHeight = Math.floor(VV.height - 20) + "px"; d.style.maxWidth = Math.floor(Math.min(d.id === "dRes" ? 780 : 640, VV.width - 20)) + "px";   // 予約の小窓は機械のボタンを並べるので広く（2026-11-30）
  if (d.dataset.moved) return;   // ハンドルで動かした小窓はそのまま
  if (zoomed()) Object.assign(d.style, { margin: "0", right: "auto", bottom: "auto", top: VV.offsetTop + 10 + "px", left: VV.offsetLeft + Math.max(10, (VV.width - d.offsetWidth) / 2) + "px" });
  else Object.assign(d.style, { margin: "", right: "", bottom: "", top: "", left: "" });
}
/* 小窓を開く・閉じるときに、上の帯の欄（現場を目立たせる などの select）に入力を戻さない（2026-10-28 iPad）。
   dialog は閉じると開く前に入力のあった欄へ戻し、iPad では select の一覧が開く → 外をタップすると表に届いて小窓が開く…の繰り返しだった
   閉じたあとは、開いている小窓の外の欄から入力を外す（close の合図は来ないことがあるので、open の出入りを見る syncModal で）。 */
function showDialog(d) { const a = document.activeElement; if (a && a !== document.body) a.blur(); d.showModal(); }
const syncModal = () => {
  const open = !!document.querySelector("dialog[open]");
  document.querySelectorAll("dialog:not([open])").forEach(d => { if (d.dataset.moved) { d.dataset.moved = ""; Object.assign(d.style, { margin: "", right: "", bottom: "", top: "", left: "" }); } });
  document.body.classList.toggle("modal", open); fitDialog();
  const a = document.activeElement; if (a && a !== document.body && !a.closest("dialog[open]")) a.blur();
};
document.querySelectorAll("dialog").forEach(d => new MutationObserver(syncModal).observe(d, { attributes: true, attributeFilter: ["open"] }));
if (VV) { VV.addEventListener("resize", fitDialog); VV.addEventListener("scroll", fitDialog); }
document.addEventListener("touchmove", e => {
  if (!document.body.classList.contains("modal") || e.touches.length > 1 || zoomed()) return;
  const b = e.target.closest?.("dialog[open] .dbody");
  if (!b || b.scrollHeight <= b.clientHeight) e.preventDefault();
}, { passive: false });

/* ---------- 予約の小窓 ---------- */
let editing = null;   // { id | null }
function openRes(r, init = {}, ng = false) {
  hideTip(); hideCtx();
  editing = r ? r.id : null;
  const v = r ? JSON.parse(JSON.stringify(r)) : Object.assign({ 機械: D.機械[0]?.id, 区分: "昼", 現場: S.paint, 開始: todayKey(), 終了: todayKey(), 土: false, 日: false, 祝: false, 日祝: false, 休み: [], 出勤: [], 未使用: [], 状態: "確定", メモ: "", 交渉: null }, init);
  /* 特別単価（交渉の結果）。相手ははじめから機材センター長 */
  const x = v.交渉 || { 結果: "決まった", 単価: null, 日: todayKey(), 相手: NG_WHO, 方法: "対面", メモ: "" };
  $("rNg").checked = !!v.交渉 || ng; $("rNgBox").hidden = !$("rNg").checked;
  document.querySelector(`input[name=rNgR][value="${x.結果}"]`).checked = true;
  $("rNgP").value = x.単価 ?? ""; $("rNgD").value = x.日 || ""; $("rNgW").value = x.相手 || ""; $("rNgH").value = x.方法 || "対面"; $("rNgM").value = x.メモ || "";
  $("rNgLog").textContent = v.交渉?.記録 ? "入れた：" + v.交渉.記録 : "";
  $("dRes")._ng = v.交渉 || null;
  $("rN").value = v.台数 || 1;
  $("dRes")._pi = v.単価品 || ""; $("rPi")._keys = null;
  $("rPm").value = v.料金?.方式 || ""; $("rPq").value = v.料金?.数量 ?? ""; $("rPa").value = v.料金?.金額 ?? "";
  if (!r && v.開始 === v.終了) { if (isSat(v.開始)) v.土 = true; setSunHol(v, useSun(v) || isSun(v.開始), useHol(v) || isHol(v.開始)); }
  $("rTitle").textContent = r ? "予約を直す" : "予約を入れる";
  $("rM").innerHTML = `<option value=""></option>` + D.機械.filter(m => !m.使わない || m.id === v.機械).map(m => `<option value="${m.id}">${esc(mLabel(m))}</option>`).join("");
  $("rM").value = v.機械 || "";
  RMP.cat = v.機械 && machine(v.機械) ? catOf(machine(v.機械)) : ""; renderRMP();
  document.querySelector(`input[name=rK][value="${v.区分}"]`).checked = true;
  document.querySelector(`input[name=rSt][value="${v.状態}"]`).checked = true;
  const svc = v.現場 && isSvc(v.現場);
  $("rSite").value = svc ? "整備" : v.現場 || ""; $("rSvc").value = svc && v.現場 !== "整備" ? v.現場 : "";
  $("rTkS").value = v.積置き?.現場 || ""; document.querySelector(`input[name=rTkB][value="${v.積置き?.請求 ? "する" : "しない"}"]`).checked = true;
  $("rFrom").value = v.開始; $("rTo").value = v.終了;
  $("rSat").checked = !!v.土; $("rSun").checked = useSun(v); $("rHol").checked = useHol(v); $("rMemo").value = v.メモ || ""; $("rMemoOn").checked = !!v.メモ表示; memoCk();
  $("rDel").hidden = !r;
  $("dRes")._rest = { 休み: v.休み.slice(), 出勤: v.出勤.slice(), 未使用: v.未使用.slice() };
  CAL.mode = r && r.開始 <= todayKey() ? CAL.mode : "plan";
  resInfo();
  showDialog($("dRes"));
  if (ng) setTimeout(() => { $("rNgBox").scrollIntoView({ block: "nearest" }); $("rNgP").focus(); }, 30);
  /* 直すときは行き先の欄に入力を移さない（2026-11-30 ユーザー：予約を直すを開くと、行き先の候補の一覧が開いていて邪魔。欄に入ると一覧が開くため） */
  else if (!r && !matchMedia("(any-pointer: coarse)").matches) setTimeout(() => ($("rSite").value ? $("rTo") : $("rSite")).focus(), 30);
}
const NG_WHO = "田村";   // 機材センター長
function ngValue() {
  if (!$("rNg").checked) return null;
  return { 結果: document.querySelector("input[name=rNgR]:checked").value, 単価: num($("rNgP").value), 日: $("rNgD").value,
    相手: $("rNgW").value.trim(), 方法: $("rNgH").value, メモ: $("rNgM").value.trim() };
}
/* メモが空のあいだは「稼働表に常に表示する」を押せない */
function memoCk() { const no = !$("rMemo").value.trim(); $("rMemoOn").disabled = no; $("rMemoOn").closest("label").classList.toggle("off", no); }
$("rMemo").addEventListener("input", memoCk);
/* 料金の決め方：空＝単価表どおり。数量を空にすると、月極は期間の月数・ほかは1 */
function payValue() {
  const meth = $("rPm").value, q = num($("rPq").value), a = num($("rPa").value);
  if (!meth) return null;
  return { 方式: meth, ...(q != null && meth !== "日" && meth !== "式" ? { 数量: q } : {}), ...(meth === "式" ? { 金額: a } : {}) };
}
$("rPm").innerHTML = `<option value="">単価表どおり</option>` + Object.entries(METHODS).map(([k, t]) => `<option value="${k}">${t}</option>`).join("");
["rN", "rPq", "rPa"].forEach(id => $(id).addEventListener("input", resInfo));
$("rPm").addEventListener("change", resInfo);
$("rPi").addEventListener("change", () => { $("dRes")._pi = $("rPi").value; resInfo(); });
$("rNg").addEventListener("change", () => { $("rNgBox").hidden = !$("rNg").checked; if ($("rNg").checked) $("rNgP").focus(); resInfo(); });
["rNgP", "rNgD", "rNgW", "rNgH", "rNgM"].forEach(id => $(id).addEventListener("input", resInfo));
document.querySelectorAll("input[name=rNgR]").forEach(x => x.addEventListener("change", resInfo));
/* 行き先が「整備」なら内容の欄、「積置き」なら どこの現場・請求 の欄を出す。整備の予約の行き先＝内容（空なら「整備」） */
function rModes() {
  const n = $("rSite").value.trim();
  $("rSvcL").hidden = $("rSvcW").hidden = !isSvc(n);
  $("rTkL").hidden = $("rTkW").hidden = !isTsumi(n);
}
const rDest = () => { const n = $("rSite").value.trim(); return isSvc(n) ? $("rSvc").value.trim() || n : n; };
function resValue() {
  const rest = $("dRes")._rest;
  const v = { id: editing || "(new)", 機械: $("rM").value, 区分: document.querySelector("input[name=rK]:checked").value,
    現場: rDest(), 開始: $("rFrom").value, 終了: $("rTo").value, 土: $("rSat").checked, 日: $("rSun").checked, 祝: $("rHol").checked, 日祝: $("rSun").checked && $("rHol").checked,
    休み: rest.休み.slice(), 出勤: rest.出勤.slice(), 未使用: rest.未使用.slice(), 状態: document.querySelector("input[name=rSt]:checked").value, メモ: $("rMemo").value.trim(),
    交渉: ngValue(), 台数: Math.max(1, Math.round(num($("rN").value) || 1)), 料金: payValue() };
  /* 単価表の行（備考）：機械の品と違う行を選んだときだけ持つ */
  const vs = variantsOf(machine(v.機械)), pi = $("dRes")._pi;
  if (pi && vs.some(i => i.key === pi) && pi !== itemKey(machine(v.機械))) v.単価品 = pi;
  if (v.メモ && $("rMemoOn").checked) v.メモ表示 = true;
  if (isTsumi(v.現場)) v.積置き = { 現場: $("rTkS").value.trim(), 請求: document.querySelector("input[name=rTkB]:checked").value === "する" };
  if (v.開始 && v.終了 && v.開始 > v.終了) [v.開始, v.終了] = [v.終了, v.開始];
  trimDays(v);
  return v;
}
function resInfo() {
  rModes();
  const v = resValue();
  renderCal();
  if (!v.開始 || !v.終了) { $("rInfo").textContent = ""; $("rWarn").innerHTML = ""; return; }
  if (!machine(v.機械)) { $("rInfo").textContent = ""; $("rWarn").innerHTML = `<div class="w">機械を選んでください（上の種別 → 機械名）</div>`; return; }
  const n = workDays(v), m = machine(v.機械), i = resItem(v, m), meth = methodOf(v, i);
  const c = costOf(v), b = costOf(v, v.開始, v.終了, true), cap = m?.台数 || 1;
  /* 料金の欄：単価表の品と、いまの決め方 */
  $("rNcap").textContent = cap > 1 ? `（在庫 ${cap}台）` : "";
  const vs = variantsOf(m), pk = vs.map(x => x.key).join("\n");
  $("rPiW").hidden = !vs.length;
  if ($("rPi")._keys !== pk) {   // 機械が変わったときだけ作り直す
    $("rPi")._keys = pk;
    const pTxt = x => [["日", "日"], ["月", "月"], ["施工", x.単位 || "施工"]].map(([f, u]) => { const p = priceAt(x, f, v.開始); return p != null ? `${yen(p)}円／${u}` : ""; }).filter(Boolean).join("・") || "単価なし";
    $("rPi").innerHTML = vs.map(x => `<option value="${esc(x.key)}">${esc(noteLabel(x))}　${pTxt(x)}${x.key === itemKey(m) ? "（機械の品）" : ""}</option>`).join("");
  }
  if (vs.length) $("rPi").value = i.key;
  $("rPm").options[0].textContent = "単価表どおり（" + METHODS[methodOf({ ...v, 料金: null }, i)] + "）";
  $("rPqW").hidden = meth === "日" || meth === "式"; $("rPaW").hidden = meth !== "式";
  $("rPu").textContent = UNIT[meth] + (meth === "月" && v.料金?.数量 == null ? `（空なら ${monthsOf(v)}か月）` : meth !== "月" && v.料金?.数量 == null ? "（空なら1）" : "");
  $("rPinfo").textContent = (i ? `単価表：${i.種別}　${itemLabel(i)}　` + [["日", "日"], ["施工", i.単位 || "施工"], ["月", "月"]]
      .map(([f, u]) => { const p = priceAt(i, f, v.開始); return p != null ? `${yen(p)}円／${u}` : ""; }).filter(Boolean).join("・") + (i.備考 ? `（${i.備考}）` : "")
    : m ? "単価表に無い機械（機械・現場 の単価" + (basePrice(m, v.区分) != null ? ` ${yen(basePrice(m, v.区分))}円／日` : "：未設定") + "）" : "");
  $("rNgBase").textContent = `円／${UNIT[meth]}` + (b.unit != null ? `（通常 ${yen(b.unit)}円）` : "（通常の単価なし）");
  $("rInfo").textContent = `${md(v.開始)}〜${md(v.終了)}　使う日 ${n}日` + (v.未使用.length ? `（使わなかった ${v.未使用.length}日を除く）` : "") +
    (isBill(v) ? `　金額の目安 ` + (c.amt != null ? `${yen(c.amt)}円（${special(v) ? "特別単価 " : ""}${costText(c)}` +
      (special(v) && b.amt != null ? `。通常なら ${yen(b.amt)}円、差 ${yen(b.amt - c.amt)}円` : "") + "）" : "—（単価なし）") : "");
  /* 在庫の台数を超える日（1台の機械なら、ほかの予約がある日） */
  const cf = overOf(v);
  /* もう一方の区分も見る（昼夜で別の現場へ行くのは運べるかどうか） */
  const other = D.予約.filter(o => o.id !== v.id && o.機械 === v.機械 && o.区分 !== v.区分 && overlap(o, v) && o.現場 !== v.現場)
    .map(o => { const ds = []; for (let k = v.開始; k <= v.終了; k = dayAdd(k, 1)) if (works(v, k) && works(o, k)) ds.push(k); return ds.length ? `${o.区分}は ${o.現場}（${spanText(ds)}）` : ""; }).filter(Boolean);
  $("rWarn").innerHTML = (cf.length ? `<div class="w">⚠ ${cap > 1 ? `在庫 ${cap}台を超えます。同じ日のこの機械の${esc(v.区分)}` : `同じ日に、この機械の${esc(v.区分)}はもう予約があります`}：${esc(cf.join("、"))}</div>`
    : `<div class="ok">✓ この期間、この機械の${esc(v.区分)}は${cap > 1 ? "在庫の台数の中に収まります" : "空いています"}</div>`) +
    (other.length ? `<div class="w" style="background:#fff7e0;color:#7a5200">参考：${esc(other.join("、"))}</div>` : "");
}
["rM", "rSite", "rSvc", "rTkS", "rFrom", "rTo", "rSat", "rSun", "rHol"].forEach(id => $(id).addEventListener("input", resInfo));
document.querySelectorAll("input[name=rTkB]").forEach(x => x.addEventListener("change", resInfo));
document.querySelectorAll("input[name=rK]").forEach(x => x.addEventListener("change", resInfo));
$("rCancel").onclick = () => $("dRes").close();
$("rDel").onclick = () => { const id = editing; $("dRes").close(); commit(d => { d.予約 = d.予約.filter(y => y.id !== id); S.sel = null; }); };
$("rSave").onclick = () => {
  const v = resValue();
  if (!v.機械) { alert("機械を選んでください"); return; }
  if (!v.現場) { alert("行き先（現場名）を入れてください"); $("rSite").focus(); return; }
  if (!v.開始 || !v.終了) { alert("期間を入れてください"); return; }
  if (v.交渉 && v.交渉.結果 === "決まった" && v.交渉.単価 == null && methodOf(v) !== "式") { alert("決まった特別単価を入れてください。まだなら「交渉中」に"); $("rNgP").focus(); return; }
  if (v.料金?.方式 === "式" && v.料金.金額 == null) { alert("一式の金額を入れてください"); $("rPa").focus(); return; }
  /* 交渉の中身が変わったときだけ、入れた時刻と人を残す */
  const old = $("dRes")._ng, strip = x => x && JSON.stringify({ ...x, 記録: undefined });
  if (v.交渉) v.交渉.記録 = old && strip(old) === strip(v.交渉) ? old.記録 : new Date().toLocaleString("ja-JP") + " " + me.name;
  if (v.積置き?.請求 && !v.積置き.現場) { alert("積置き中に請求する現場を選んでください"); $("rTkS").focus(); return; }
  if (v.積置き?.現場 && !isReal(v.積置き.現場)) { alert("「" + v.積置き.現場 + "」は登録してある現場ではありません。現場を選んでください（無ければ先に「機械・現場」で登録）"); $("rTkS").focus(); return; }
  if (!dupOk(v, editing && D.予約.find(y => y.id === editing))) return;   // 重複の確認（やめたら小窓に戻る）
  if (!koteiOk(v, editing && D.予約.find(y => y.id === editing))) return;   // 工程の無い日の確認
  if (!D.現場.some(s => s.名前 === v.現場) && !kindGuess(v.現場) && !isSvc($("rSite").value.trim())) {   // まだ無い現場 → 先に登録（登録したら予約と一緒に保存。やめたら予約の小窓に戻る）
    openSite(v.現場, x => { v.現場 = x.名前; saveRes(v, x); }, null, "行き先の「" + v.現場 + "」はまだ登録されていない現場です。わかる所を入れて登録してください（あとから「機械・現場」でも直せます）。");
    return;
  }
  saveRes(v);
};
function saveRes(v, site) {
  const kind = isSvc($("rSite").value.trim()) ? "整備" : kindGuess(v.現場) || "現場";   // 整備の内容は自由に書いた名前でも整備
  $("dRes").close();
  const nid = newId("r");
  commit(d => {
    if (site) addSite(d, site); else ensureSite(d, v.現場, kind);
    if (editing) { const x = d.予約.find(y => y.id === editing); Object.assign(x, v, { id: editing }); if (!v.単価品) delete x.単価品; if (!v.積置き) delete x.積置き; if (!v.メモ表示) delete x.メモ表示; stamp(x); S.sel = x.id; }
    else { v.id = nid; stamp(v); d.予約.push(v); S.sel = v.id; }
  });
}
/* 予約の小窓の機械（2026-11-30 ユーザー）：種別のボタン → 下に機械名のボタン。選んだ機械は select#rM（隠してある）に入れる */
const RMP = { cat: "" };
function renderRMP() {
  const list = D.機械.filter(m => !m.使わない || m.id === $("rM").value), cur = machine($("rM").value);
  $("rMPick").innerHTML = `<div class="mpsel">${cur ? `選んだ機械：<b>${esc(mLabel(cur))}</b>（${esc(catOf(cur))}）` : `<span class="w">機械を選んでください</span>`}</div>` + mpickHtml(RMP.cat, $("rM").value, list);
}
$("rMPick").addEventListener("click", e => {
  const t = e.target.closest("button"); if (!t) return;
  if (t.dataset.c != null) { RMP.cat = t.dataset.c; renderRMP(); return; }
  if (t.dataset.m) { $("rM").value = t.dataset.m; renderRMP(); $("rM").dispatchEvent(new Event("input", { bubbles: true })); }
});
/* 新しい予約で行き先を選んだら、その現場の既定の昼・夜にする（現場の「既定」。2026-11-30 ユーザー） */
$("rSite").addEventListener("change", () => {
  if (editing) return;
  const k = D.現場.find(s => s.名前 === $("rSite").value.trim())?.既定区分;
  if (k === "昼" || k === "夜") { document.querySelector(`input[name=rK][value="${k}"]`).checked = true; resInfo(); }
});
/* 小窓の Enter は次の欄へ（閉じない） */
["dRes", "dSite"].forEach(id => $(id).addEventListener("keydown", e => {
  if (e.key !== "Enter" || e.isComposing || e.target.tagName === "TEXTAREA") return;   // メモの欄は改行
  e.preventDefault();
  const f = [...$(id).querySelectorAll("input:not([type=radio]):not([type=checkbox]),select")].filter(x => x.offsetParent);
  const i = f.indexOf(e.target); if (i >= 0 && i < f.length - 1) f[i + 1].focus(); else e.target.blur();
}));

/* ---------- 現場を登録する小窓（2026-10-31 ユーザー：予約を入れるとき、まだ無い現場ならその場で登録。工期は始まり・終わりともカレンダーで） ----------
   開くのは：予約の小窓でまだ無い行き先を保存したとき・「線を引く現場」に新しい名前を入れたとき・機械・現場 の「＋ 現場を足す」。
   登録を押すと done(中身) を呼ぶ（呼んだ側が予約と一緒に commit する＝「↶ 戻す」1回で両方戻る）。やめる・Esc は cancel() */
let SG = null;
const SG_F = { sgName: "名前", sgCode: "コード", sgFull: "正式名", sgPrime: "元請", sgOrd: "発注者", sgArea: "地域", sgFrom: "工期自", sgTo: "工期至", sgWho: "担当", sgPlace: "場所" };
$("sgKind").innerHTML = KINDS.map(k => `<option>${k}</option>`).join("");
function openSite(name, done, cancel, why) {
  hideTip(); hideCtx();
  SG = { done, cancel };
  Object.keys(SG_F).forEach(id => { $(id).value = ""; });
  $("sgName").value = name || ""; $("sgKind").value = "現場";
  $("sgNote").textContent = why || "社内現場名は全体工程表の「社内工事名」とそろえておくと、あとでつなげられます。わからない欄は空のままで構いません。";
  const 出す = (隠 => GENBA.filter(x => !隠(x)))(gHide());
  $("sgNames").innerHTML = 出す.map(g => `<option value="${esc(g.名前)}" label="${esc(g.コード + "　" + g.元請)}">`).join("");
  $("sgCodes").innerHTML = 出す.map(g => `<option value="${esc(g.コード)}" label="${esc(g.名前)}">`).join("");
  sgFill(); sgCheck();
  showDialog($("dSite"));
}
/* 名前かコードが受注台帳等の一覧と合えば、空いている欄に入れる */
function sgFill() {
  const g = genbaOf({ 名前: $("sgName").value.trim(), コード: half($("sgCode").value) }); if (!g) return;
  Object.entries(SG_F).forEach(([id, f]) => { if (!$(id).value && g[f]) $(id).value = g[f]; });
}
function sgCheck() {
  const n = $("sgName").value.trim(), a = $("sgFrom").value, b = $("sgTo").value;
  $("sgWarn").innerHTML = (n && D.現場.some(s => s.名前 === n) ? `<div class="w">「${esc(n)}」はもう登録されています（登録を押すと、その現場を使います。中身は変えません）</div>` : "") +
    (a && b && a > b ? `<div class="w">工期の終わりが始まりより前になっています</div>` : "");
}
["sgName", "sgFrom", "sgTo"].forEach(id => $(id).addEventListener("input", sgCheck));
["sgName", "sgCode"].forEach(id => $(id).addEventListener("change", () => { sgFill(); sgCheck(); }));
$("sgFrom").addEventListener("change", () => { if ($("sgFrom").value && !$("sgTo").value) $("sgTo").min = $("sgFrom").value; });
$("sgSave").onclick = () => {
  const x = {};
  Object.entries(SG_F).forEach(([id, f]) => { x[f] = f === "コード" ? half($(id).value) : $(id).value.trim(); });
  x.種類 = $("sgKind").value;
  if (!x.名前) { alert("社内現場名を入れてください"); $("sgName").focus(); return; }
  if (x.工期自 && x.工期至 && x.工期自 > x.工期至) { alert("工期の終わりが始まりより前になっています"); $("sgTo").focus(); return; }
  const done = SG.done; SG = null;
  $("dSite").close();
  done(x);
};
/* やめる・Esc（close の合図は来ないことがあるので、ここで直に戻す） */
function sgQuit() { const c = SG?.cancel; SG = null; $("dSite").close(); if (c) c(); }
$("sgCancel").onclick = sgQuit;
$("dSite").addEventListener("cancel", e => { e.preventDefault(); sgQuit(); });

/* ---------- 空き探し ---------- */
const FREE = { from: "", to: "", k: "昼", cat: "", m: "" };
function renderFree() {
  if (!FREE.from) { FREE.from = todayKey(); FREE.to = dayAdd(todayKey(), 6); }
  const el = $("pFree");
  const cats = catList().filter(c => D.機械.some(m => catOf(m) === c));
  const head = `<h2>空いている機械を探す</h2>
  <div class="form">
    <label>期間 <input type="date" id="fFrom" value="${FREE.from}"> 〜 <input type="date" id="fTo" value="${FREE.to}"></label>
    <label>区分 <select id="fK">${["昼", "夜", "昼夜とも"].map(x => `<option ${FREE.k === x ? "selected" : ""}>${x}</option>`).join("")}</select></label>
    <label>分類 <select id="fCat"><option value="">全部</option>${cats.map(c => `<option ${FREE.cat === c ? "selected" : ""}>${esc(c)}</option>`).join("")}</select></label>
    <label>機械 <select id="fM"><option value="">全部</option>${D.機械.filter(m => !m.使わない).map(m => `<option value="${m.id}" ${FREE.m === m.id ? "selected" : ""}>${esc(mLabel(m))}</option>`).join("")}</select></label>
    <label class="ck"><input type="checkbox" id="fSat"> 土曜も使う</label>
    <span class="note">平日に使う前提で見ます。左の色：緑＝全部空き・黄＝一部空き・赤＝ふさがり</span>
  </div>`;
  const days = []; if (FREE.from && FREE.to && FREE.from <= FREE.to && dayDiff(FREE.from, FREE.to) <= 366)
    for (let k = FREE.from; k <= FREE.to; k = dayAdd(k, 1)) if (isWeekday(k) || (FREE.sat && isSat(k))) days.push(k);
  const ks = FREE.k === "昼夜とも" ? ["昼", "夜"] : [FREE.k];
  const rows = D.機械.filter(m => !m.使わない && (!FREE.cat || catOf(m) === FREE.cat) && (!FREE.m || m.id === FREE.m)).map(m => {
    const mine = D.予約.filter(r => r.機械 === m.id && ks.includes(r.区分)), cap = m.台数 || 1;
    const busy = {}; let nb = 0;
    /* ふさがり＝在庫の台数を全部使っている日（昼夜ともなら、どちらかで） */
    days.forEach(k => { const on = mine.filter(r => works(r, k));
      if (ks.some(kb => on.filter(r => r.区分 === kb).reduce((s, r) => s + (r.台数 || 1), 0) >= cap)) nb++;
      on.forEach(r => (busy[r.現場] ||= []).push(k)); });
    const all = D.予約.filter(r => r.機械 === m.id);
    const before = all.filter(r => r.終了 < FREE.from).sort((a, b) => a.終了 < b.終了 ? 1 : -1)[0];
    const after = all.filter(r => r.開始 > FREE.to).sort((a, b) => a.開始 < b.開始 ? -1 : 1)[0];
    return { m, nb, free: days.length - nb, busy, before, after };
  }).sort((a, b) => a.nb - b.nb || D.機械.indexOf(a.m) - D.機械.indexOf(b.m));
  const tag = n => { const s = siteOf(n); return `<span class="tag${isLightColor(s.色) ? " lt" : ""}" style="background:${s.色}">${esc(n)}</span>`; };
  el.innerHTML = head + (days.length ? `<table class="t"><tr><th>機械</th><th>規格</th><th>空き</th><th>ふさがっている日</th><th>前の予定</th><th>次の予定</th><th></th></tr>` +
    rows.map(x => `<tr class="${x.nb === 0 ? "free" : x.free ? "part" : "busy"}">
      <td>${esc(x.m.名前)}${(x.m.台数 || 1) > 1 ? `<span class="small">（在庫 ${x.m.台数}台）</span>` : ""}</td><td>${esc(x.m.規格 || "")}</td>
      <td class="n">${x.nb === 0 ? "<b>全部空き</b>" : x.free + "／" + days.length + "日"}</td>
      <td>${Object.entries(x.busy).map(([s, ks2]) => tag(s) + `<span class="small">${spanText(ks2)}</span>`).join(" ")}</td>
      <td class="small">${x.before ? esc(x.before.現場) + "（〜" + md(x.before.終了) + "）" : ""}</td>
      <td class="small">${x.after ? esc(x.after.現場) + "（" + md(x.after.開始) + "〜）" : ""}</td>
      <td>${x.free ? `<button class="sub" data-book="${x.m.id}">予約する</button>` : ""}</td></tr>`).join("") + `</table>`
    : `<p class="note">期間を入れてください（1年まで）。</p>`);
  const upd = () => { FREE.from = $("fFrom").value; FREE.to = $("fTo").value; FREE.k = $("fK").value; FREE.cat = $("fCat").value; FREE.m = $("fM").value; FREE.sat = $("fSat").checked; renderFree(); };
  ["fFrom", "fTo", "fK", "fCat", "fM", "fSat"].forEach(id => $(id).onchange = upd);
  $("fSat").checked = !!FREE.sat;
  el.querySelectorAll("[data-book]").forEach(b => b.onclick = () =>
    openRes(null, { 機械: b.dataset.book, 区分: FREE.k === "夜" ? "夜" : "昼", 開始: FREE.from, 終了: FREE.to, 土: !!FREE.sat }));
}

/* ---------- 集計 ---------- */
function renderSum() {
  const el = $("pSum"), days = rangeDays(), from = S.from, to = days[days.length - 1];
  const wd = days.filter(isWeekday).length;
  const list = D.予約.filter(r => r.開始 <= to && r.終了 >= from);
  const ms = shownMachines();
  const head = `<div class="tabs2"><button data-by="machine" class="${S.sumBy === "machine" ? "on" : ""}">機械ごと</button><button data-by="site" class="${S.sumBy === "site" ? "on" : ""}">現場ごと</button><button data-by="nego" class="${S.sumBy === "nego" ? "on" : ""}">特別単価</button><button data-by="wish" class="${S.sumBy === "wish" ? "on" : ""}">使いたい</button>
    <span class="note" style="align-self:center">期間：${from.replace(/-/g, "/")} 〜 ${to.replace(/-/g, "/")}（上の「開始」と長さ）　平日 ${wd}日　金額は単価表（その日の単価）×使った日・台数の目安。月極・施工・一式は開始日の期間に数える。特別単価が決まった予約はその単価</span>
    <span class="sp"></span><button class="sub" id="sCsv">CSV に書き出す</button></div>`;
  let body = "", csv = [];
  if (S.sumBy === "machine") {
    /* 機械ごと（2026-10-28 ユーザー）：1台の中で、使った単価表の行（備考。例：8tセルフダンプ「セルフ使わない」）ごと・特別単価（交渉）の予約ごとに行を分ける。
       稼働率などは機械の最初の行に。金額は 単価表どおり（元）／交渉の単価（特別単価の行だけ）／金額の目安（実際に数える方） */
    const rows = ms.map(m => {
      const mine = list.filter(r => r.機械 === m.id);
      let dn = 0, nn = 0, used = 0, idle = 0, rep = 0;
      days.forEach(k => {
        const on = mine.filter(r => works(r, k));
        const real = on.filter(isBill);
        if (real.some(r => r.区分 === "昼")) dn++;
        if (real.some(r => r.区分 === "夜")) nn++;
        if (!isWeekday(k)) return;
        if (real.length) used++;
        else if (on.some(r => siteOf(r.現場).種類 === "整備")) rep++;
        else idle++;
      });
      const vs = variantsOf(m), subs = {};
      mine.filter(isBill).forEach(r => {
        const c = costOf(r, from, to, false, m), bc = costOf(r, from, to, true, m);
        if (!c.days && !c.amt) return;
        const i = resItem(r, m), sp = special(r);
        const x = (subs[(i?.key || "") + "|" + (sp ? "sp" : "")] ||= { i, sp, days: 0, base: 0, amt: 0, spU: new Set(), meth: c.meth });
        x.days += c.days; x.base += bc.amt || 0; x.amt += c.amt || 0;
        if (sp) x.spU.add(`${yen(r.交渉.単価)}／${UNIT[c.meth]}`);
      });
      const order = x => (vs.indexOf(x.i) + 1) * 2 + (x.sp ? 1 : 0);
      const sub = Object.values(subs).sort((p, q) => order(p) - order(q));
      return { m, dn, nn, used, idle, rep, sub, vs, amt: sub.reduce((t, x) => t + x.amt, 0), rate: wd ? used / wd : 0 };
    });
    if (S.sumSort === "rate") rows.sort((a, b) => a.rate - b.rate);
    const all = rows.flatMap(x => x.sub);
    const tot = rows.reduce((a, x) => ({ dn: a.dn + x.dn, nn: a.nn + x.nn, idle: a.idle + x.idle }), { dn: 0, nn: 0, idle: 0 });
    const tBase = all.reduce((t, x) => t + x.base, 0), tSp = all.filter(x => x.sp).reduce((t, x) => t + x.amt, 0), tAmt = all.reduce((t, x) => t + x.amt, 0);
    /* 単価の欄：単価表の行ならその日極・月極・施工（期間の終わりの日の単価）、無ければ機械の単価 */
    const pText = (m, i = itemOf(m)) => {
      if (!i) return yen(m.単価昼) + (m.単価夜 !== m.単価昼 ? "／" + yen(m.単価夜) : "");
      const d = priceAt(i, "日", to), mo = priceAt(i, "月", to), s = priceAt(i, "施工", to);
      return [d != null ? yen(d) + "／日" : "", mo != null ? yen(mo) + "／月" : "", s != null ? yen(s) + "／" + (i.単位 || "施工") : ""].filter(Boolean).join(" ") || "—"; };
    /* 備考の欄：単価表の行（備考で単価が分かれる機械は「8t セルフ使わない」）＋特別単価 */
    const note = (x, vs) => [x.i ? (vs.length ? noteLabel(x.i) : x.i.備考 || "") : "", x.sp ? `特別単価 ${[...x.spU].join("・")}（交渉）` : ""].filter(Boolean).join("　");
    body = `<div class="form"><label>並び <select id="sSort"><option value="order" ${S.sumSort === "order" ? "selected" : ""}>機械の並び</option><option value="rate" ${S.sumSort === "rate" ? "selected" : ""}>稼働率の低い順（遊んでいる順）</option></select></label></div>
    <table class="t sumM"><tr><th>分類</th><th>機械</th><th>規格</th><th>在庫</th><th>昼 使った日</th><th>夜 使った日</th><th>稼働率（平日）</th><th>遊び（平日）</th><th>修理・検査</th>
      <th>備考（単価表の行・特別単価）</th><th>使った日</th><th>単価（単価表）</th><th>単価表どおりの金額</th><th>交渉の単価の金額</th><th>金額の目安</th></tr>` +
      rows.map(x => {
        const n = Math.max(1, x.sub.length), rs = n > 1 ? ` rowspan="${n}"` : "";
        const left = `<td class="small"${rs} style="white-space:nowrap">${esc(catOf(x.m))}</td><td${rs}>${esc(x.m.名前)}</td><td${rs}>${esc(x.m.規格 || "")}</td><td class="n"${rs}>${x.m.台数 || 1}</td>
          <td class="n"${rs}>${x.dn || ""}</td><td class="n"${rs}>${x.nn || ""}</td>
          <td class="n"${rs}><span class="meter${x.rate < .5 ? " low" : ""}"><s style="width:${Math.round(x.rate * 100)}%"></s></span>${Math.round(x.rate * 100)}%</td>
          <td class="n"${rs}>${x.idle ? x.idle + "日" : ""}</td><td class="n"${rs}>${x.rep ? x.rep + "日" : ""}</td>`;
        if (!x.sub.length) return `<tr>${left}<td></td><td></td><td class="n small">${pText(x.m)}</td><td></td><td></td><td></td></tr>`;
        return x.sub.map((s, j) => `<tr class="${j ? "subr" : ""}">${j ? "" : left}<td class="small${s.sp ? " spn" : ""}">${esc(note(s, x.vs))}</td><td class="n">${s.days || ""}</td>
          <td class="n small">${pText(x.m, s.i)}</td><td class="n${s.sp ? " notad" : ""}">${yen(s.base || null)}</td><td class="n${s.sp ? " adopt" : ""}">${s.sp ? yen(s.amt) : ""}</td><td class="n">${yen(s.amt || null)}</td></tr>`).join("");
      }).join("") +
      `<tr class="tot"><td colspan="4">計</td><td class="n">${tot.dn}</td><td class="n">${tot.nn}</td><td></td><td class="n">${tot.idle}日</td><td></td><td></td><td></td><td></td>
        <td class="n">${yen(tBase)}</td><td class="n">${tSp ? yen(tSp) : ""}</td><td class="n">${yen(tAmt)}</td></tr></table>
      <p class="note">同じ機械でも、単価表の備考で単価が違う行（例：セルフダンプ「セルフ使わない」）や、特別単価（交渉）の予約は、行を分けて出します。
        「単価表どおりの金額」＝交渉しなかったときの金額。「交渉の単価の金額」＝特別単価で数えた金額（その行だけ）。「金額の目安」＝実際に数える方。特別単価の行は、採用した交渉の単価の金額に<b style="outline:2px solid #d50000;outline-offset:1px;padding:0 3px">赤い枠</b>（単価表どおりの金額は薄い字）。</p>`;
    csv = [["分類", "機械", "規格", "在庫", "昼 使った日", "夜 使った日", "稼働率", "遊び", "修理・検査", "備考（単価表の行・特別単価）", "使った日", "単価", "単価表どおりの金額", "交渉の単価の金額", "金額の目安"]];
    rows.forEach(x => {
      const left = [catOf(x.m), x.m.名前, x.m.規格, x.m.台数 || 1, x.dn, x.nn, Math.round(x.rate * 100) + "%", x.idle, x.rep];
      if (!x.sub.length) csv.push([...left, "", "", pText(x.m).replace(/,/g, ""), "", "", ""]);
      x.sub.forEach(s => csv.push([...left, note(s, x.vs).replace(/,/g, ""), s.days, pText(x.m, s.i).replace(/,/g, ""), Math.round(s.base), s.sp ? Math.round(s.amt) : "", Math.round(s.amt)]));
    });
  } else if (S.sumBy === "wish") {
    /* 使いたい（申し入れ）：相談中は全部・決着したものは期間にかかるもの。相談中を先に、新しい順 */
    const ws = D.使いたい.filter(w => w.状態 === "相談中" || (w.開始 <= to && w.終了 >= from))
      .sort((a, b) => ((a.状態 !== "相談中") - (b.状態 !== "相談中")) || (a.作成 < b.作成 ? 1 : -1));
    const nowOf = w => w.状態 === "相談中" ? [...new Set(wishRes(w).map(r => r.現場))].join("、") : w.もと.join("、");
    body = ws.length ? `<table class="t"><tr><th>状態</th><th>機械</th><th>区分</th><th>期間</th><th>いま（もと）の現場</th><th>使いたい現場</th><th>申し入れ</th><th>やり取り</th><th>最後のやり取り</th><th></th></tr>` +
      ws.map(w => { const l = w.やり取り[w.やり取り.length - 1] || {};
        return `<tr><td>${w.状態 === "相談中" ? "<b>相談中</b>" : w.状態}</td><td>${esc(mLabel(machine(w.機械)))}</td><td>${w.区分}</td><td class="small">${md(w.開始)}〜${md(w.終了)}</td>
        <td>${esc(nowOf(w))}</td><td>${esc(w.現場)}</td><td class="small">${esc(w.人)}<br>${esc(w.作成 || "")}</td><td class="n">${w.やり取り.length}</td>
        <td class="small">${esc(l.人 || "")}：${esc(l.文 || "")}</td><td><button class="sub" data-wish="${w.id}">表で開く</button>${canDel(w) ? ` <button class="danger" data-wdel="${w.id}">消す</button>` : ""}</td></tr>`; }).join("") + `</table>`
      : `<p class="note">使いたい（申し入れ）はありません。稼働表で予定の入っている線を右クリック（指は線を選んでもう1回タップ）→「この機械を使いたい（申し入れ）」で入れます。</p>`;
    csv = [["状態", "機械", "区分", "開始", "終了", "いま（もと）の現場", "使いたい現場", "申し入れた人", "申し入れた日時", "やり取り"],
      ...ws.map(w => [w.状態, mLabel(machine(w.機械)), w.区分, w.開始, w.終了, nowOf(w), w.現場, w.人, w.作成 || "", w.やり取り.map(x => `${x.人}（${x.時刻}）${x.文}`).join(" ／ ")])];
  } else if (S.sumBy === "nego") {
    /* 特別単価：機材センター長と交渉した予約の一覧（期間にかかるもの） */
    const ng = list.filter(r => r.交渉).map(r => {
      const m = machine(r.機械), n = workDays(r, from, to), c = costOf(r, from, to), b = costOf(r, from, to, true);
      return { r, m, n, c, base: b.unit, unit: UNIT[c.meth], diff: special(r) && b.amt != null && c.amt != null ? b.amt - c.amt : null };
    }).sort((a, b) => (a.r.交渉.日 || "") < (b.r.交渉.日 || "") ? 1 : -1);
    const tot = ng.reduce((a, x) => a + (x.diff || 0), 0);
    body = ng.length ? `<table class="t"><tr><th>結果</th><th>現場</th><th>機械</th><th>区分</th><th>予約の期間</th><th>使った日</th><th>通常単価</th><th>特別単価</th><th>差額（期間内）</th><th>交渉した日</th><th>相手</th><th>方法</th><th>交渉の中身</th><th>入れた</th><th></th></tr>` +
      ng.map(x => `<tr><td>${x.r.交渉.結果 === "決まった" ? "<b>決まった</b>" : "交渉中"}</td><td>${esc(x.r.現場)}</td><td>${esc(mLabel(x.m))}</td><td>${x.r.区分}</td>
        <td class="small">${md(x.r.開始)}〜${md(x.r.終了)}</td><td class="n">${x.n}</td><td class="n">${x.base != null ? yen(x.base) + "／" + x.unit : ""}</td><td class="n">${special(x.r) ? yen(x.r.交渉.単価) + "／" + x.unit : ""}</td><td class="n">${yen(x.diff)}</td>
        <td class="small">${x.r.交渉.日 ? x.r.交渉.日.replace(/-/g, "/") : ""}</td><td>${esc(x.r.交渉.相手 || "")}</td><td>${esc(x.r.交渉.方法 || "")}</td><td class="small">${esc(x.r.交渉.メモ || "")}</td>
        <td class="small">${esc(x.r.交渉.記録 || "")}</td><td><button class="sub" data-ng="${x.r.id}">直す</button></td></tr>`).join("") +
      `<tr class="tot"><td colspan="8">差額の計（通常の単価との差。期間内の分）</td><td class="n">${yen(tot)}</td><td colspan="6"></td></tr></table>`
      : `<p class="note">この期間に特別単価（交渉）の予約はありません。稼働表の線を右クリック（指は線をダブルタップ）して、予約の小窓の「特別単価」に入れます。</p>`;
    csv = [["結果", "現場", "機械", "区分", "開始", "終了", "使った日", "通常単価", "特別単価", "差額", "交渉した日", "相手", "方法", "交渉の中身", "入れた"],
      ...ng.map(x => [x.r.交渉.結果, x.r.現場, mLabel(x.m), x.r.区分, x.r.開始, x.r.終了, x.n, x.base ?? "", special(x.r) ? x.r.交渉.単価 : "", x.diff ?? "",
        x.r.交渉.日 || "", x.r.交渉.相手 || "", x.r.交渉.方法 || "", x.r.交渉.メモ || "", x.r.交渉.記録 || ""])];
  } else {
    /* 現場ごと：その現場で使った機械と日数（Excel の右の「現場名を選ぶ」の代わり）。決め方・単価・台数・特別単価が違う予約は別の行 */
    const by = {};
    list.forEach(r => {
      const m = machine(r.機械); if (!m) return;
      const c = costOf(r, from, to, false, m), sp = special(r);
      if (!c.days && !c.amt) return;
      const site = billTo(r) || r.現場, tk = !isReal(r.現場) && !!billTo(r);   // 積置き（請求する）は積置きした現場の下に
      const x = (by[site] ||= { site, items: {}, days: 0, amt: 0 });
      const it = (x.items[[m.id, r.区分, c.meth, c.unit, c.n, sp, tk].join("|")] ||= { m, k: r.区分 + (tk ? "・積置き" : ""), meth: c.meth, unit: c.unit, n: c.n, sp, days: 0, qty: 0, amt: 0 });
      it.days += c.days; x.days += c.days;
      if (c.meth === "日" ? c.days : c.amt) it.qty += c.meth === "日" ? c.days : c.qty;
      if (isBill(r) && c.amt) { it.amt += c.amt; x.amt += c.amt; }
    });
    const sites = Object.values(by).sort((a, b) => (isReal(b.site) - isReal(a.site)) || b.amt - a.amt);
    const itText = it => (it.sp ? "<b>特</b> " : "") + (it.meth === "式" ? "一式" : it.unit == null ? "単価なし" : `${yen(it.unit)}円／${UNIT[it.meth]}`) + (it.meth !== "日" && it.meth !== "式" ? `×${it.qty}` : "") + (it.n > 1 ? `×${it.n}台` : "");
    body = `<table class="t"><tr><th>現場</th><th>機械</th><th>区分</th><th>使った日</th><th>単価（決め方）</th><th>金額の目安</th></tr>` +
      sites.map(x => {
        const its = Object.values(x.items).sort((a, b) => D.機械.indexOf(a.m) - D.機械.indexOf(b.m));
        const s = siteOf(x.site);
        return its.map((it, i) => `<tr>${i === 0 ? `<td rowspan="${its.length + 1}"><span class="tag${isLightColor(s.色) ? " lt" : ""}" style="background:${s.色}">${esc(x.site)}</span><div class="small">${esc(s.種類)}</div></td>` : ""}
          <td>${esc(mLabel(it.m))}</td><td>${it.k}</td><td class="n">${it.days}</td><td class="n small">${isReal(x.site) ? itText(it) : ""}</td><td class="n">${isReal(x.site) ? yen(it.amt) : ""}</td></tr>`).join("") +
          `<tr class="tot"><td colspan="2">計</td><td class="n">${x.days}</td><td></td><td class="n">${isReal(x.site) ? yen(x.amt) : ""}</td></tr>`;
      }).join("") + `</table>`;
    csv = [["現場", "種類", "機械", "区分", "使った日", "決め方", "単価", "数量", "台数", "特別単価", "金額の目安"]];
    sites.forEach(x => Object.values(x.items).forEach(it => csv.push([x.site, siteOf(x.site).種類, mLabel(it.m), it.k, it.days, METHODS[it.meth],
      isReal(x.site) ? it.unit ?? "" : "", it.qty, it.n, it.sp ? "特" : "", isReal(x.site) ? Math.round(it.amt) : ""])));
  }
  el.innerHTML = head + body;
  el.querySelectorAll("[data-by]").forEach(b => b.onclick = () => { S.sumBy = b.dataset.by; saveView(); renderSum(); });
  el.querySelectorAll("[data-wish]").forEach(b => b.onclick = () => showWishOnChart(b.dataset.wish));
  el.querySelectorAll("[data-wdel]").forEach(b => b.onclick = () => { const w = D.使いたい.find(x => x.id === b.dataset.wdel); if (w) delWish(w); });
  el.querySelectorAll("[data-ng]").forEach(b => b.onclick = () => { const r = D.予約.find(x => x.id === b.dataset.ng); if (r) openRes(r, {}, true); });
  if ($("sSort")) $("sSort").onchange = () => { S.sumSort = $("sSort").value; saveView(); renderSum(); };
  $("sCsv").onclick = () => download(`自社機械_${{ machine: "機械ごと", site: "現場ごと", nego: "特別単価", wish: "使いたい" }[S.sumBy]}_${from}_${to}.csv`,
    "﻿" + csv.map(r => r.map(v => /[",\n]/.test(String(v ?? "")) ? `"${String(v).replace(/"/g, '""')}"` : (v ?? "")).join(",")).join("\r\n"), "text/csv");
}

/* ---------- 機械・現場（マスタ） ---------- */
/* 期（9月はじまり。2026-09〜2027-08＝52期）。工事コード 510012 なら頭の 51 */
const kiOf = k => +k.slice(0, 4) - (+k.slice(5, 7) >= 9 ? 1974 : 1975);
const siteKi = (s, firstDay) => (s.種類 || "現場") !== "現場" ? 0 : /^\d{6}$/.test(s.コード || "") ? +s.コード.slice(0, 2) : firstDay ? kiOf(firstDay) : 0;   // 置場（積置き・機材センター・車両ヤード など）は期の対象外（2026-11-13 ユーザー）
let MTAB = "machine";
function renderMaster() {
  const el = $("pMaster");
  const keep = cellWant || cellAt(document.activeElement);   // 描き直しても、いた欄（または移る先の欄）へ戻る
  const head = `<div class="tabs2"><button data-mt="machine" class="${MTAB === "machine" ? "on" : ""}">機械</button><button data-mt="site" class="${MTAB === "site" ? "on" : ""}">現場・行き先</button><button data-mt="svc" class="${MTAB === "svc" ? "on" : ""}">整備</button></div>`;
  if (MTAB === "machine") {
    /* 単価表の品を選ぶ欄（種別ごと）。空＝単価表を使わない（機械の単価）。自動＝道具が名前で決めた品 */
    const auto = m => PR?.対応?.[mKey(m)] || "";
    const itemSel = m => `<select data-f="単価品" class="isel"><option value="*" ${m.単価品 === undefined ? "selected" : ""}>自動${auto(m) ? "：" + esc(itemLabel(PRI[auto(m)])) : "（無し）"}</option>
      <option value="" ${m.単価品 === "" ? "selected" : ""}>使わない（右の単価）</option>` +
      (PR?.種別 || []).map(c => `<optgroup label="${esc(c)}">` + PR.品.filter(i => i.種別 === c && !i.無し).map(i =>
        `<option value="${esc(i.key)}" ${m.単価品 === i.key ? "selected" : ""}>${esc(itemLabel(i))}</option>`).join("") + `</optgroup>`).join("") + `</select>`;
    const cats = catList();
    el.innerHTML = head + `<p class="note">変えたら欄を離れたときに保存します。「使わない」にすると稼働表に出ません（予約は残ります）。
      ${PR ? `単価・分類は単価表（実行予算単価「機材センター」、${esc(PR.元の更新 || "")} 更新の版）の品から。単価表に無い機械だけ右の 単価昼・単価夜（1日あたり）を使います。` : "単価表（単価表.json）を読めていません。単価は右の 単価昼・単価夜（1日あたり）。"}
      在庫が何台もある機械（送風機など）は 台数 に台数を入れると、予約ごとに使う台数を入れられ、台数を超えたときだけ二重の予約になります。</p>
    <table class="t grid" id="mt"><tr><th></th><th>分類</th><th>機械名</th><th>規格</th><th>台数</th><th>単価表の品</th><th>単価 昼</th><th>単価 夜</th><th>メモ</th><th>使わない</th><th>予約</th><th></th></tr>` +
      D.機械.map((m, i) => `<tr data-id="${m.id}"><td><button class="sub" tabindex="-1" data-up="${i}" ${i ? "" : "disabled"}>▲</button><button class="sub" tabindex="-1" data-dn="${i}" ${i < D.機械.length - 1 ? "" : "disabled"}>▼</button></td>
        <td>${itemOf(m) ? `<span class="small" title="単価表の種別">${esc(catOf(m))}</span>` : `<select data-f="分類">${cats.map(c => `<option ${(m.分類 || "その他") === c ? "selected" : ""}>${esc(c)}</option>`).join("")}</select>`}</td>
        <td><input data-f="名前" value="${esc(m.名前)}" size="16"></td><td><input data-f="規格" value="${esc(m.規格 || "")}" size="10"></td>
        <td><input data-f="台数" class="num" inputmode="numeric" value="${m.台数 || 1}" size="3"></td><td>${itemSel(m)}</td>
        <td><input data-f="単価昼" class="num" inputmode="numeric" value="${m.単価昼 ?? ""}" ${itemOf(m) ? 'disabled title="単価表の品を使っています"' : ""}></td><td><input data-f="単価夜" class="num" inputmode="numeric" value="${m.単価夜 ?? ""}" ${itemOf(m) ? 'disabled title="単価表の品を使っています"' : ""}></td>
        <td><input data-f="メモ" value="${esc(m.メモ || "")}" size="16"></td>
        <td style="text-align:center"><input type="checkbox" data-f="使わない" ${m.使わない ? "checked" : ""}></td>
        <td class="n small">${D.予約.filter(r => r.機械 === m.id).length}</td>
        <td><button class="danger" tabindex="-1" data-del="${m.id}">消す</button></td></tr>`).join("") + `</table>
    <p><button id="mAdd">＋ 機械を足す</button></p>`;
    el.querySelectorAll("#mt [data-f]").forEach(inp => inp.onchange = () => {
      const id = inp.closest("tr").dataset.id, f = inp.dataset.f;
      commit(d => { const m = d.機械.find(x => x.id === id);
        if (f === "単価品") { if (inp.value === "*") delete m.単価品; else m.単価品 = inp.value; return; }
        if (f === "台数") { m.台数 = Math.max(1, Math.round(num(inp.value) || 1)); return; }
        m[f] = inp.type === "checkbox" ? inp.checked : f.startsWith("単価") ? num(inp.value) : inp.value.trim(); });
    });
    el.querySelectorAll("[data-up],[data-dn]").forEach(b => b.onclick = () => {
      const i = +(b.dataset.up ?? b.dataset.dn), j = b.dataset.up != null ? i - 1 : i + 1;
      const a = D.機械[i].id, b2 = D.機械[j].id;   // 番号でなく id で入れ替える（ほかの人が足した機械があってもずれない）
      commit(d => { const x = d.機械.findIndex(m => m.id === a), y = d.機械.findIndex(m => m.id === b2); if (x >= 0 && y >= 0) [d.機械[x], d.機械[y]] = [d.機械[y], d.機械[x]]; });
    });
    el.querySelectorAll("[data-del]").forEach(b => b.onclick = () => {
      const id = b.dataset.del, n = D.予約.filter(r => r.機械 === id).length, m = machine(id);
      if (!confirm(`「${mLabel(m)}」を消しますか？` + (n ? `\nこの機械の予約 ${n}本も消えます。\n（残したいときは「使わない」にしてください）` : ""))) return;
      commit(d => { d.機械 = d.機械.filter(x => x.id !== id); d.予約 = d.予約.filter(r => r.機械 !== id); });
    });
    $("mAdd").onclick = () => { const id = newId("m"); commit(d => { d.機械.push({ id, 名前: "新しい機械", 規格: "", 分類: S.cat || "小型機械", 単価昼: null, 単価夜: null, メモ: "", 使わない: false }); }); };
  } else if (MTAB === "svc") {
    /* 整備（2026-10-31 ユーザー：現場とは分ける）。名前＝予約の小窓の「整備の内容」に出る選択肢。稼働率・金額には数えない */
    const cnt = {}, last = {};
    D.予約.forEach(r => { cnt[r.現場] = (cnt[r.現場] || 0) + 1; if (!last[r.現場] || r.終了 > last[r.現場]) last[r.現場] = r.終了; });
    const list = D.現場.filter(s => s.種類 === "整備").sort((a, b) => (last[b.名前] || "") > (last[a.名前] || "") ? 1 : -1);
    el.innerHTML = head + `<p class="note">点検・整備・クレーン検査・車検 などの行き先です（現場扱いしない＝稼働率・金額に数えない）。稼働表の予約で行き先を「整備」にすると、ここの名前が「内容」の選択肢に出ます（自由にも書けます。書いた内容はここに足されます）。
      名前を変えると、その予約も全部変わります（同じ名前にすると1つにまとまります）。</p>
    <table class="t grid" id="vt"><tr><th>内容</th><th>色</th><th>使わない</th><th>予約</th><th>最後の日</th><th></th></tr>` +
      list.map(s => `<tr data-n="${esc(s.名前)}"${s.完了 ? ' style="color:#888"' : ""}>
        <td><input data-f="名前" value="${esc(s.名前)}" size="18"></td>
        <td><input type="color" data-f="色" value="${esc(s.色 || KIND_COLOR.整備)}"></td>
        <td style="text-align:center"><input type="checkbox" data-f="完了" ${s.完了 ? "checked" : ""} title="内容の選択肢に出さない"></td>
        <td class="n small">${cnt[s.名前] || 0}</td><td class="small">${last[s.名前] ? last[s.名前].replace(/-/g, "/") : ""}</td>
        <td>${cnt[s.名前] ? `<button class="sub" tabindex="-1" data-site="${esc(s.名前)}" title="現場・行き先 へ戻す">現場にする</button>` : `<button class="danger" tabindex="-1" data-del="${esc(s.名前)}">消す</button>`}</td></tr>`).join("") + `</table>
    <p class="form"><input id="vAddN" list="svcList" placeholder="点検・車検 など"> <button id="vAdd">＋ 整備の内容を足す</button></p>`;
    el.querySelectorAll("#vt [data-f]").forEach(inp => inp.onchange = () => {
      const n = inp.closest("tr").dataset.n, f = inp.dataset.f, val = inp.type === "checkbox" ? inp.checked : inp.value.trim();
      if (f === "名前") {
        if (!val) { renderMaster(); return; }
        const merge = D.現場.some(s => s.名前 === val);
        if (merge && !confirm(`「${val}」はもうあります。「${n}」の予約を「${val}」にまとめますか？`)) { renderMaster(); return; }
        commit(d => { d.予約.forEach(r => { if (r.現場 === n) r.現場 = val; });
          if (merge) d.現場 = d.現場.filter(s => s.名前 !== n); else d.現場.find(s => s.名前 === n).名前 = val;
          if (S.paint === n) S.paint = val; if (S.focus === n) S.focus = val; });
        return;
      }
      commit(d => { d.現場.find(x => x.名前 === n)[f] = val; });
    });
    el.querySelectorAll("[data-del]").forEach(b => b.onclick = () => commit(d => { d.現場 = d.現場.filter(s => s.名前 !== b.dataset.del); }));
    el.querySelectorAll("[data-site]").forEach(b => b.onclick = () => commit(d => { const s = d.現場.find(x => x.名前 === b.dataset.site); s.種類 = "現場"; s.色 = PALETTE[d.現場.length % PALETTE.length]; }));
    $("vAdd").onclick = () => { const n = $("vAddN").value.trim(); if (!n) return;
      const s = D.現場.find(x => x.名前 === n);
      if (s && s.種類 !== "整備" && !confirm(`「${n}」は ${s.種類} として登録してあります。整備に移しますか？`)) return;
      commit(d => { const x = d.現場.find(y => y.名前 === n); if (x) { x.種類 = "整備"; x.色 = KIND_COLOR.整備; } else ensureSite(d, n, "整備"); }); };
  } else {
    const cnt = {}, first = {}, last = {};
    D.予約.forEach(r => { cnt[r.現場] = (cnt[r.現場] || 0) + 1;
      if (!first[r.現場] || r.開始 < first[r.現場]) first[r.現場] = r.開始;
      if (!last[r.現場] || r.終了 > last[r.現場]) last[r.現場] = r.終了; });
    const nDone = D.現場.filter(s => s.完了 && s.種類 !== "整備").length;
    const list = D.現場.filter(s => s.種類 !== "整備" && (S.showDone || !s.完了)).sort((a, b) => (a.完了 - b.完了) || (siteKi(b, first[b.名前]) - siteKi(a, first[a.名前])) ||
      ((last[b.名前] || "") > (last[a.名前] || "") ? 1 : -1));
    el.innerHTML = head + `<p class="note">現場名は全体工程表の「社内工事名」とそろえておくと、あとでつなげられます。種類が「現場」以外（置場）は稼働率・金額に数えません。点検・車検 などは「整備」のタブにあります（種類を「整備」にするとそちらへ移ります）。
      「完了」にすると、現場を選ぶ欄（線を引く現場・小窓の行き先）に出なくなります。名前を変えると、その現場の予約も全部変わります（同じ名前にすると1つにまとまります）。<br>
      期＝工事コードの頭2けた（無ければ最初に使った日の期。9月はじまり）。</p>
    <div class="form"><label class="ck"><input type="checkbox" id="sDone" ${S.showDone ? "checked" : ""}> 完了した現場も表示（${nDone}件）</label>
      <button class="sub" id="sFill" title="受注台帳等・配置表の名簿と照合した結果（取り込み_自社機械予定表.json）から、現場の情報だけを入れる。予約は変えません">${window.KIKAI_IMPORT ? "取り込みデータ" : "ファイル（取り込み_自社機械予定表.json）"}から 工事コード・元請・地域・工期・完了 を入れる</button>
      <input type="file" id="sFile" accept=".json,application/json" hidden></div>
    <table class="t grid" id="st"><tr><th>期</th><th>現場名・行き先</th><th>工事コード</th><th>元請</th><th>地域</th><th>工期</th><th>種類</th><th title="予約を入れるとき、最初に押されている昼・夜">既定</th><th>色</th><th>完了</th><th>予約</th><th>最後に使う日</th><th></th></tr>` +
      list.map(s => `<tr data-n="${esc(s.名前)}"${s.完了 ? ' style="color:#888"' : ""}>
        <td class="n">${siteKi(s, first[s.名前]) || ""}</td>
        <td title="${esc([s.正式名, s.発注者 && "発注者 " + s.発注者, s.担当 && "担当 " + s.担当, s.場所].filter(Boolean).join("\n"))}"><input data-f="名前" value="${esc(s.名前)}" size="18"></td>
        <td><input data-f="コード" value="${esc(s.コード || "")}" size="7" inputmode="numeric"></td>
        <td><input data-f="元請" value="${esc(s.元請 || "")}" size="12"></td>
        <td><input data-f="地域" value="${esc(s.地域 || "")}" size="8"></td>
        <td style="white-space:nowrap"><input type="date" data-f="工期自" value="${esc(s.工期自 || "")}">〜<input type="date" data-f="工期至" value="${esc(s.工期至 || "")}"></td>
        <td><select data-f="種類">${KINDS.map(k => `<option ${s.種類 === k ? "selected" : ""}>${k}</option>`).join("")}</select></td>
        <td><select data-f="既定区分" title="予約を入れるとき、最初に押されている昼・夜"><option value="">―</option>${["昼", "夜"].map(k => `<option ${s.既定区分 === k ? "selected" : ""}>${k}</option>`).join("")}</select></td>
        <td><input type="color" data-f="色" value="${esc(s.色 || "#8a96a3")}"></td>
        <td style="text-align:center"><input type="checkbox" data-f="完了" ${s.完了 ? "checked" : ""}></td>
        <td class="n small">${cnt[s.名前] || 0}</td><td class="small">${last[s.名前] ? last[s.名前].replace(/-/g, "/") : ""}</td>
        <td>${cnt[s.名前] ? "" : `<button class="danger" tabindex="-1" data-del="${esc(s.名前)}">消す</button>`}</td></tr>`).join("") + `</table>
    <p><button id="sAdd">＋ 現場を足す</button></p>`;
    $("sDone").onchange = () => { S.showDone = $("sDone").checked; saveView(); renderMaster(); };
    /* 現場の情報だけを入れる（空いている欄だけ。予約は変えない）。公開した画面には取り込みデータが無いので、ファイルを選ぶ */
    const fillSites = data => {
      const src = {}; (data.現場 || []).forEach(x => { src[x.名前] = x; });
      let n = 0;
      commit(d => d.現場.forEach(s => { const x = src[s.名前]; if (!x) return;
        ["コード", "元請", "地域", "正式名", "工期自", "工期至", "担当", "場所"].forEach(f => { if (!s[f] && x[f]) { s[f] = x[f]; n++; } });
        if (x.完了 && !s.完了) { s.完了 = true; n++; } }));   // しばらく使っていない現場は完了に
      alert(n ? `${n}か所に入れました（空いている欄だけ）。` : "入れる所はありませんでした。");
    };
    $("sFill").onclick = () => window.KIKAI_IMPORT ? fillSites(window.KIKAI_IMPORT) : $("sFile").click();
    $("sFile").onchange = async () => {
      const f = $("sFile").files[0]; $("sFile").value = ""; if (!f) return;
      try { fillSites(normalize(JSON.parse(await f.text()))); } catch (err) { alert("読めませんでした：" + err.message); }
    };
    el.querySelectorAll("#st [data-f]").forEach(inp => inp.onchange = () => {
      const n = inp.closest("tr").dataset.n, f = inp.dataset.f;
      const val = inp.type === "checkbox" ? inp.checked : f === "コード" ? half(inp.value) : inp.value.trim();
      if (f === "名前") {
        if (!val) { renderMaster(); return; }
        const merge = D.現場.some(s => s.名前 === val);
        if (merge && !confirm(`「${val}」はもうあります。「${n}」の予約を「${val}」にまとめますか？`)) { renderMaster(); return; }
        commit(d => { d.予約.forEach(r => { if (r.現場 === n) r.現場 = val; });
          if (merge) d.現場 = d.現場.filter(s => s.名前 !== n); else d.現場.find(s => s.名前 === n).名前 = val;
          if (S.paint === n) S.paint = val; if (S.focus === n) S.focus = val; });
        return;
      }
      commit(d => { const s = d.現場.find(x => x.名前 === n); s[f] = val; if (f === "種類" && val !== "現場" && KIND_COLOR[val]) s.色 = KIND_COLOR[val]; });
    });
    el.querySelectorAll("[data-del]").forEach(b => b.onclick = () => commit(d => { d.現場 = d.現場.filter(s => s.名前 !== b.dataset.del); }));
    $("sAdd").onclick = () => openSite("", x => commit(d => addSite(d, x)));
  }
  el.querySelectorAll("[data-mt]").forEach(b => b.onclick = () => { MTAB = b.dataset.mt; renderMaster(); });
  if (keep) focusCell(keep);
}

/* ---------- 表の中の移動（Excel と同じ） ----------
   Tab＝右（行の終わりは次の行の頭）・Shift＋Tab＝左・Enter＝下・Shift＋Enter＝上・↑↓＝上下・←→＝字の端にいるときは左右の欄へ。
   値を変えると保存して表を描き直すので（前は Tab で移る先の欄が消えて、フォーカスが変な所へ飛んだ）、
   移る先は「行のキー（機械の id・現場名）＋欄」で覚え、描き直した表でその欄へ移る。ボタン（▲▼・消す）は Tab で止まらない */
let cellWant = null;
const rowKeyOf = tr => tr.dataset.id || tr.dataset.n;
function cellAt(x) {
  const tbl = x?.closest?.("table.grid"), tr = x?.closest?.("tr");
  return tbl && tr && x.dataset.f ? { tbl: tbl.id, key: rowKeyOf(tr), f: x.dataset.f } : null;
}
function focusCell(w) {
  const tbl = w && document.getElementById(w.tbl); if (!tbl) return false;
  const tr = [...tbl.querySelectorAll("tr[data-id],tr[data-n]")].find(t => rowKeyOf(t) === w.key);
  const x = tr && tr.querySelector(`[data-f="${w.f}"]`); if (!x) return false;
  x.focus();
  if (x.select && x.tagName === "INPUT" && !["checkbox", "color"].includes(x.type)) x.select();
  return true;
}
document.addEventListener("keydown", e => {
  const x = e.target, tbl = x.closest?.("table.grid");
  if (!tbl || !x.dataset.f || e.isComposing || e.altKey || e.ctrlKey) return;
  const text = x.tagName === "INPUT" && !["checkbox", "color"].includes(x.type);
  const all = text && x.selectionStart === 0 && x.selectionEnd === x.value.length;   // 入ったばかり（全部選んである）
  let dr = 0, dc = 0;
  if (e.key === "Tab") dc = e.shiftKey ? -1 : 1;
  else if (e.key === "Enter") dr = e.shiftKey ? -1 : 1;
  else if (e.key === "ArrowDown" && x.tagName !== "SELECT") dr = 1;
  else if (e.key === "ArrowUp" && x.tagName !== "SELECT") dr = -1;
  else if (e.key === "ArrowRight" && x.tagName !== "SELECT" && (!text || all || (x.selectionStart === x.value.length && x.selectionEnd === x.value.length))) dc = 1;
  else if (e.key === "ArrowLeft" && x.tagName !== "SELECT" && (!text || all || (x.selectionStart === 0 && x.selectionEnd === 0))) dc = -1;
  else return;
  e.preventDefault();
  const rows = [...tbl.querySelectorAll("tr[data-id],tr[data-n]")], tr = x.closest("tr");
  let ri = rows.indexOf(tr), ci = [...tr.querySelectorAll("[data-f]")].indexOf(x);
  const cols = r => [...rows[r].querySelectorAll("[data-f]")];
  ri += dr; ci += dc;
  if (e.key === "Tab") {   // 行の端で次（前）の行へ
    if (ci >= cols(ri).length && ri + 1 < rows.length) { ri++; ci = 0; }
    if (ci < 0 && ri > 0) { ri--; ci = cols(ri).length - 1; }
  }
  if (ri < 0 || ri >= rows.length) return;
  const t = cols(ri)[Math.max(0, Math.min(ci, cols(ri).length - 1))];
  let key = rowKeyOf(rows[ri]);
  if (rows[ri] === tr && tbl.id === "st" && x.dataset.f === "名前" && x.value.trim()) key = x.value.trim();   // 現場名を直した行は新しい名前がキー
  cellWant = { tbl: tbl.id, key, f: t.dataset.f };
  x.blur();   // 値が変わっていれば、ここで保存・描き直し（renderMaster が cellWant の欄へ戻す）
  focusCell(cellWant);
  cellWant = null;
});
/* マウスで別の欄を押したときも、描き直しで押した欄が消えないように */
document.addEventListener("pointerdown", e => {
  const w = cellAt(e.target); if (!w) return;
  cellWant = w; setTimeout(() => { cellWant = null; }, 400);
});

/* ---------- 上の帯・凡例 ---------- */
function syncBar() {
  $("vFrom").value = S.from; $("vMonths").value = S.span; showFilt(); $("vUnused").checked = S.unused;
  $("vPaint").value = S.paint; $("vIdle").checked = S.idle; $("vRows").value = S.rows === "site" ? "site" : "machine";
  const cats = catList().filter(c => D.機械.some(m => catOf(m) === c));
  $("vCat").innerHTML = `<option value="">分類：全部</option>` + cats.map(c => `<option ${S.cat === c ? "selected" : ""}>${esc(c)}</option>`).join("");
  const 隠 = gHide(), active = D.現場.filter(s => !s.完了 && !(s.種類 === "現場" && 隠(s)));
  const known = new Set(D.現場.map(s => gKey(s.名前)));
  $("svcList").innerHTML = [...new Set(SVC_CHOICES.concat(D.現場.filter(s => s.種類 === "整備" && s.名前 !== "整備" && !s.完了).map(s => s.名前)))].map(n => `<option value="${esc(n)}">`).join("");
  $("realList").innerHTML = active.filter(s => s.種類 === "現場").map(s => `<option value="${esc(s.名前)}">`).join("");
  $("siteList").innerHTML = `<option value="整備" label="点検・車検・クレーン検査 など（内容を選ぶ）">` + active.filter(s => s.種類 !== "整備").map(s => `<option value="${esc(s.名前)}">`).join("") +
    GENBA.filter(g => !隠(g) && !known.has(gKey(g.名前)) && !D.現場.some(s => s.コード && s.コード === g.コード) && (!g.工期至 || g.工期至 >= dayAdd(todayKey(), -60)))   // 終わった現場は出さない
      .map(g => `<option value="${esc(g.名前)}" label="${esc(g.コード + "　" + g.元請 + "（未登録・受注台帳等）")}">`).join("");
  const from = S.from, to = rangeEnd();
  const inView = [...new Set(D.予約.filter(r => r.開始 <= to && r.終了 >= from).map(r => r.現場))];
  $("vFocus").innerHTML = `<option value="">―</option>` + inView.map(n => `<option ${S.focus === n ? "selected" : ""}>${esc(n)}</option>`).join("");
}
function renderLegend() {
  const from = S.from, to = rangeEnd();
  const n = {}; D.予約.filter(r => r.開始 <= to && r.終了 >= from).forEach(r => { n[r.現場] = (n[r.現場] || 0) + workDays(r, from, to); });
  const list = Object.keys(n).sort((a, b) => (isReal(b) - isReal(a)) || n[b] - n[a]);
  $("legend").innerHTML = (S.rows === "site" ? `<b>棒の色：</b><span><i style="background:${DAY_C}"></i>☀昼</span><span><i style="background:${NIGHT_C}"></i>☾夜</span>　` : "") +
    (list.length ? `<b>この期間の行き先：</b>` : "") + list.map(s => `<span data-s="${esc(s)}" class="${S.focus === s ? "on" : ""}" title="押すとこの現場だけ目立たせる／もう一度で戻す。ダブルクリックで「線を引く現場」にする">
    <i style="background:${siteOf(s).色}"></i>${esc(s)} <small>${n[s]}日</small></span>`).join("") +
    `<span class="note">　空いている所：なぞる＝予約の線を引く（線を引く現場を選んでいればその現場、無ければ小窓で選ぶ）・ダブルクリック＝その日1日　バー：動かす・端で延ばす・ダブルクリック＝直す・右クリック＝メニュー　<i style="background:var(--idle)"></i>＝遊んでいる平日　機械名の下の %＝表示している期間の稼働率（平日のうち現場にいた日）</span>`;
  $("legend").querySelectorAll("[data-s]").forEach(x => {
    x.onclick = () => { S.focus = S.focus === x.dataset.s ? "" : x.dataset.s; saveView(); syncBar(); renderChart(); renderLegend(); };
    x.ondblclick = () => { S.paint = x.dataset.s; saveView(); syncBar(); };
  });
}

function setTab(t) {
  S.tab = t; saveView();
  document.body.dataset.tab = t;
  document.querySelectorAll("#tabs button").forEach(b => b.classList.toggle("on", b.dataset.tab === t));
  document.querySelectorAll(".page").forEach(p => p.classList.toggle("on", p.id === "p" + t[0].toUpperCase() + t.slice(1)));
  renderAll();
}
function renderAll() {
  syncBar();
  $("bUndo").disabled = !hist.length; $("bRedo").disabled = !fut.length;
  if (S.tab === "chart") { renderChart(); renderLegend(); }
  else if (S.tab === "free") renderFree();
  else if (S.tab === "sum") renderSum();
  else if (S.tab === "bill") { if (window.renderBill) renderBill(); }   // 請求書（bill.js。2026-11-13）
  else renderMaster();
  renderWish(); renderCmt();
}

document.querySelectorAll("#tabs button").forEach(b => b.onclick = () => setTab(b.dataset.tab));
$("vFrom").onchange = () => { if ($("vFrom").value) { S.from = $("vFrom").value; saveView(); renderAll(); } };
$("vMonths").onchange = () => { S.span = $("vMonths").value; saveView(); renderAll(); };
$("vPrev").onclick = () => { S.from = spanMove(S.from, -1); saveView(); renderAll(); };
$("vNext").onclick = () => { S.from = spanMove(S.from, 1); saveView(); renderAll(); };
$("vToday").onclick = () => { S.from = dayAdd(todayKey(), -((dayDow(todayKey()) + 6) % 7)); saveView(); renderAll();   // 今週の月曜から
  requestAnimationFrame(() => { $("wrap").scrollLeft = 0; }); };
$("vCat").onchange = () => { S.cat = $("vCat").value; saveView(); renderAll(); };
/* 機械名で絞る（2026-11-30 ユーザー）：押す＝種別のボタン → 種別を選ぶとその種別で絞り、下に機械名のボタン → 機械を選ぶとその1台。
   種別だけでもよい（外を押すと閉じて、種別の絞りのまま）。絞っているときにもう一度押す＝絞りを外す */
function showFilt() {
  const m = S.mid && machine(S.mid), on = !!(S.cat || m);
  $("vQ").classList.toggle("on", on);
  $("vQ").textContent = on ? `絞り：${S.cat || catOf(m)}${m ? " ＞ " + mLabel(m) : ""}　✕` : "機械名で絞る";
  $("vQ").title = on ? "押すと絞りを外します" : "押すと 種別 → 機械名 のボタンで絞れます";
}
const FP = { cat: "" };
function openFilt() {
  const b = $("vQ"), box = $("mfilt"), list = D.機械.filter(m => S.unused || !m.使わない);
  box.innerHTML = `<div class="mfh"><b>機械の種別を選ぶ</b><span class="note">種別だけでも絞れます。続けて機械名を選ぶと1台に</span><button type="button" class="sub" data-x>閉じる</button></div>` + mpickHtml(FP.cat, S.mid, list);
  box.hidden = false;
  const r = b.getBoundingClientRect();
  box.style.left = Math.max(4, Math.min(r.left, innerWidth - box.offsetWidth - 4)) + "px"; box.style.top = r.bottom + 4 + "px";
}
const closeFilt = () => { $("mfilt").hidden = true; };
$("vQ").onclick = () => {
  if (!$("mfilt").hidden) { closeFilt(); return; }
  if (S.cat || S.mid) { S.cat = ""; S.mid = ""; FP.cat = ""; saveView(); renderAll(); return; }   // 絞りを外す
  FP.cat = ""; openFilt();
};
$("mfilt").addEventListener("click", e => {
  const t = e.target.closest("button"); if (!t) return;
  if (t.dataset.x != null) { closeFilt(); return; }
  if (t.dataset.c != null) { FP.cat = t.dataset.c; S.cat = t.dataset.c; S.mid = ""; saveView(); renderAll(); openFilt(); return; }
  if (t.dataset.m) { S.mid = t.dataset.m; S.cat = FP.cat; saveView(); closeFilt(); renderAll(); }
});
document.addEventListener("pointerdown", e => { if (!$("mfilt").hidden && !e.target.closest("#mfilt, #vQ")) closeFilt(); });
document.addEventListener("keydown", e => { if (e.key === "Escape" && !$("mfilt").hidden) closeFilt(); });
addEventListener("blur", closeFilt);
/* 種別 → 機械名 のボタン（予約の小窓と、機械名で絞る で同じもの）。cat＝選んでいる種別、mid＝選んでいる機械 */
function mpickHtml(cat, mid, list) {
  const cats = catList().filter(c => list.some(m => catOf(m) === c));
  let h = `<div class="mpc">${cats.map(c => `<button type="button" data-c="${esc(c)}" class="${c === cat ? "on" : ""}">${esc(c)}<small>${list.filter(m => catOf(m) === c).length}</small></button>`).join("")}</div>`;
  if (cat) h += `<div class="mpm">${list.filter(m => catOf(m) === cat).map(m => `<button type="button" data-m="${m.id}" class="${m.id === mid ? "on" : ""}">${esc(m.名前)}${m.規格 ? `<small>${esc(m.規格)}</small>` : ""}</button>`).join("") || `<span class="note">この種別の機械はありません</span>`}</div>`;
  else h += `<div class="mpm note">↑ 種別を押すと、機械名が出ます</div>`;
  return h;
}
/* 分類をぜんぶたたむ／ぜんぶ開く（分類や機械名で絞っているときは絞りを外してから） */
function foldAll(on) {
  S.fold = {};
  if (on) { D.機械.forEach(m => { S.fold[catOf(m)] = true; }); SITE_KINDS.forEach(k => { S.fold["§" + k] = true; }); }
  if (S.cat || S.mid) { S.cat = ""; S.mid = ""; saveView(); renderAll(); return; }
  saveView(); if (S.tab === "chart") renderChart();
}
$("vFoldAll").onclick = () => foldAll(true);
$("vOpenAll").onclick = () => foldAll(false);
$("vUnused").onchange = () => { S.unused = $("vUnused").checked; saveView(); renderAll(); };
$("vPaint").onchange = () => {
  const n = $("vPaint").value.trim();
  if (n && !D.現場.some(s => s.名前 === n) && kindGuess(n)) { S.paint = n; saveView(); commit(d => ensureSite(d, n, kindGuess(n))); return; }   // 整備・置場は登録の小窓なし
  if (n && !D.現場.some(s => s.名前 === n)) {   // まだ無い現場 → 登録してから線を引く（やめたら前の現場に戻す）
    openSite(n, x => { S.paint = x.名前; saveView(); commit(d => addSite(d, x)); syncBar(); }, () => { $("vPaint").value = S.paint; },
      "「" + n + "」はまだ登録されていない現場です。登録すると、なぞるだけでこの現場の予約が入ります。");
    return;
  }
  S.paint = n; saveView();
};
$("vRows").onchange = () => { S.rows = $("vRows").value; saveView(); renderChart(); renderLegend(); requestAnimationFrame(() => { $("wrap").scrollTop = 0; }); };
$("vIdle").onchange = () => { S.idle = $("vIdle").checked; saveView(); renderChart(); };
$("vFocus").onchange = () => { S.focus = $("vFocus").value; saveView(); renderChart(); renderLegend(); };
$("bUndo").onclick = undo; $("bRedo").onclick = redo;
/* 文字の大きさ（2026-10-28 ユーザー：稼働表は拡大縮小しないほうが良い。文字の大きさを5段階で選べるように）
   表の拡大縮小（CSS zoom・ピンチ）はやめた。上の「文字」で 小・やや小・標準・やや大・大。行の高さと機械名の幅も一緒に変える。その人のブラウザに覚える（S.font） */
$("vFont").innerHTML = FONTS.map((f, i) => `<option value="${i}">${f.名}（${Math.round(f.k * 100)}%）</option>`).join("");
$("vFont").onchange = () => setFont(+$("vFont").value);
applyFont();

/* ---------- ブラウザの拡大を止める（2026-10-28 ユーザー：iPad で画面ごと拡大されて小窓の帯が隠れた。全体工程表と同じに）
   Ctrl＋ホイールと Ctrl＋＋／－／0 は稼働表の文字の大きさを変える。2本指のピンチ・ダブルタップはブラウザの拡大にしない。
   iPad の Safari：viewport の maximum-scale=1（入力欄を押したときの自動の拡大も止まる）＋ gesturestart を止める＋ 2本指の touchstart／touchmove を止める＋ touch-action（app.css） */
window.addEventListener("wheel", e => {
  if (!e.ctrlKey) return;
  e.preventDefault();
  if (!e.deltaY || S.tab !== "chart" || document.querySelector("dialog[open]")) return;
  setFont((S.font ?? FONT_STD) + (e.deltaY < 0 ? 1 : -1));
}, { passive: false });
document.addEventListener("keydown", e => {
  if (!(e.ctrlKey || e.metaKey) || e.altKey || !["+", ";", "=", "-", "_", "0"].includes(e.key)) return;
  e.preventDefault();
  if (S.tab !== "chart" || document.querySelector("dialog[open]")) return;
  setFont(e.key === "0" ? FONT_STD : (S.font ?? FONT_STD) + (e.key === "-" || e.key === "_" ? -1 : 1));
});
["gesturestart", "gesturechange", "gestureend"].forEach(t => document.addEventListener(t, e => e.preventDefault(), { passive: false }));
document.addEventListener("touchstart", e => {
  if (e.touches.length < 2) return;
  if (e.cancelable) e.preventDefault();   // 2本目の指が付いたところでブラウザの拡大を止める
  drag = null; lastTap = null; hideTip(); hideCtx();   // 1本目の指で予約の小窓を開かない
}, { passive: false });
document.addEventListener("touchmove", e => { if (e.touches.length >= 2 && e.cancelable) e.preventDefault(); }, { passive: false });
let resizeT = 0;
addEventListener("resize", () => { clearTimeout(resizeT); resizeT = setTimeout(() => { applyFont(); if (S.tab === "chart") renderChart(); }, 150); });
$("warn").onclick = () => {
  if (!document.querySelector(".bar.conf") && document.querySelector(".grp.shut .gw")) {   // 二重の予約がたたんだ分類の中だけ → その分類を開く
    document.querySelectorAll(".grp.shut").forEach(g => { if (g.querySelector(".gw")) delete S.fold[g.dataset.cat]; });
    saveView(); renderChart();
  }
  const b = document.querySelector(".bar.conf"); if (b) b.scrollIntoView({ block: "center", inline: "center" });
};
/* 分類の見出しを押すと、その分類をたたむ／開く */
$("chart").addEventListener("click", e => {
  const g = e.target.closest(".grp");
  if (!g || S.cat || S.mid) return;
  S.fold = S.fold || {};
  if (S.fold[g.dataset.cat]) delete S.fold[g.dataset.cat]; else S.fold[g.dataset.cat] = true;
  saveView(); renderChart();
});

/* ---------- データの読み書き ---------- */
function download(name, text, type = "application/json") {
  const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([text], { type })); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}
function loadData(d, how) {
  d = normalize(d);
  const had = D.予約.length || D.機械.length;
  if (!DEMO && had && !confirm("会社の OneDrive の稼働データを、全員分まとめて置き換えます。ほかの人が入れた予約も置き換わります。本当によろしいですか？")) return false;
  if (had && !confirm(`いまのデータ（機械 ${D.機械.length}台・予約 ${D.予約.length}本）を、読み込むデータ（機械 ${d.機械.length}台・予約 ${d.予約.length}本）に置き換えます。よろしいですか？\n（「↶ 戻す」で元に戻せます）`)) return false;
  commit(replaceAll(d));   // 差し替える前を控えに持つので「↶ 戻す」で前のデータに戻る
  $("ioMsg").textContent = `${how}：機械 ${d.機械.length}台・現場 ${d.現場.length}・予約 ${d.予約.length}本を読みました。`;
  return true;
}
async function importBundled() {
  try {
    /* index.html の隣の ../data/取り込み_自社機械予定表.js（ダブルクリックで開いても読める） */
    if (!window.KIKAI_IMPORT) throw new Error("no data");
    if (loadData(JSON.parse(JSON.stringify(window.KIKAI_IMPORT)), "Excel から取り込んだデータ")) {
      S.from = dayAdd(todayKey(), -((dayDow(todayKey()) + 6) % 7) - 7); saveView(); renderAll();
    }
  } catch (err) {
    openDataDlg();
    $("ioMsg").textContent = "data\\取り込み_自社機械予定表.js がありません。tools\\Excelから取り込む.py で作るか、「ファイルから読み込む」で .json を選んでください。";
  }
}
$("bData").onclick = () => openDataDlg();
/* 使い方（2026-10-28）：help.html を別の窓で（iPad は新しいタブで画面いっぱい）。指で操作する端末なら #sp（指の操作）、ほかは #pc */
$("bHelp").onclick = () => {
  const touch = matchMedia("(pointer: coarse)").matches;
  const w = window.open("help.html?v=" + encodeURIComponent($("ver").textContent) + (touch ? "#sp" : "#pc"), "kikai_help", touch ? "" : "width=900,height=900");
  if (w) w.focus();
};
function openDataDlg() {
  $("ioWhere").innerHTML = DEMO ? "いまは<b>このブラウザの中だけ</b>に覚えています（試し。ほかの人とは共有しません）。"
    : "データは会社の OneDrive（社内共有フォルダ\\03_自社機械稼働表\\稼働データ\\稼働データ.json）に保存し、全員で共有しています。" +
      (window.FOLDER_ITEM_ID ? `<br>稼働データ フォルダの itemId：<b>${esc(window.FOLDER_ITEM_ID)}</b>（config.js に入れて公開し直す）` : "") +
      "<br>" + xlNote();
  $("ioImport").hidden = !window.KIKAI_IMPORT;
  $("ioClear").hidden = !DEMO;   // 共有しているときは全部消すを出さない
  $("ioMsg").textContent = `いま：機械 ${D.機械.length}台・現場 ${D.現場.length}・予約 ${D.予約.length}本` + (D.更新 ? `　最後の変更：${D.更新.いつ} ${D.更新.だれ}` : "");
  showDialog($("dData"));
};
$("ioClose").onclick = () => $("dData").close();
$("ioImport").onclick = importBundled;
$("ioOpen").onclick = () => $("ioFile").click();
$("ioFile").onchange = async () => {
  const f = $("ioFile").files[0]; $("ioFile").value = ""; if (!f) return;
  try { loadData(JSON.parse(await f.text()), f.name); } catch (err) { $("ioMsg").textContent = "読めませんでした：" + err.message; }
};
$("ioSave").onclick = () => download(`自社機械稼働表_${todayKey()}.json`, JSON.stringify(D, null, 1));
$("ioPrint").onclick = () => { $("dData").close(); if (S.tab !== "chart") setTab("chart"); setTimeout(() => print(), 50); };
$("ioClear").onclick = () => { if (confirm("データを全部消します（「↶ 戻す」で戻せます）。よろしいですか？")) { commit(replaceAll(emptyData())); $("ioMsg").textContent = "消しました。"; } };

/* 印刷：表の幅を用紙（A3 横）に合わせて縮める */
addEventListener("beforeprint", () => {
  const c = $("chart"); const w = c.scrollWidth, pageW = 1520;   // A3 横の印刷幅（96dpi で約 1530px）
  c.style.setProperty("--pz", Math.min(1, pageW / w).toFixed(3));
});

/* 版の表示（公開するとき tools\公開する.py が __VER__ を「Vr001 10/24 19:15」のように書き換える） */
if ($("ver").textContent === "__VER__") $("ver").textContent = "開発中";
const MY_VER = $("ver").textContent;
async function checkVersion(say) {   // 公開中の index.html の版と比べ、違えば下に「更新する」の帯（全体工程表と同じ）
  if (!/^Vr/.test(MY_VER)) return;
  try {
    const t = await (await fetch("index.html?check=" + Date.now(), { cache: "no-store" })).text();
    const m = t.match(/id="ver"[^>]*>([^<]+)</), v = m && m[1].trim();
    if (v && v !== MY_VER && /^Vr/.test(v)) { $("updVer").textContent = v; $("updBar").hidden = false; }
    else if (say) toast("いまの画面が最新の版です（" + MY_VER + "）");
  } catch (e) { console.warn("版の確認に失敗", e); }
}
$("bUpd").onclick = () => { const q = new URLSearchParams(location.search); q.set("r", Date.now()); location.replace(location.pathname + "?" + q.toString()); };
$("ver").onclick = () => checkVersion(true);
setInterval(checkVersion, 5 * 60 * 1000);
setTimeout(checkVersion, 3000);

async function start() {
  document.body.dataset.tab = S.tab;
  if (DEMO) {
    $("who").textContent = location.protocol === "file:" ? "このパソコンの中だけ（試し）" : "試し（このブラウザの中だけ。OneDrive には書きません）";
  } else {
    msalApp = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/" + CFG.tenantId, redirectUri: new URL("./", location.href).href },
      cache: { cacheLocation: "localStorage" }
    });
    await msalApp.initialize();
    try { const r = await msalApp.handleRedirectPromise(); if (r) msalApp.setActiveAccount(r.account); }
    catch (e) { $("signinMsg").textContent = "サインインできませんでした：" + e.message; }
    const acc = msalApp.getActiveAccount() || msalApp.getAllAccounts()[0];
    if (!acc) { $("signin").hidden = false; $("bSignIn").onclick = () => msalApp.loginRedirect({ scopes: SCOPES }); return; }
    msalApp.setActiveAccount(acc);
    me.name = acc.name || acc.username;
    $("who").textContent = me.name;
  }
  $("loading").hidden = false;
  try {
    if (!DEMO) { await resolveFolder(); await loadPrices(); }
    const r = await store.get();
    if (r) { D = normalize(r.data); docTag = r.eTag; }
  } catch (e) {
    console.error(e);
    $("loading").hidden = true;
    $("signin").hidden = false; $("bSignIn").hidden = true;
    $("signinHead").textContent = "サインインは済んでいます（" + me.name + "）。";
    $("signinMsg").textContent = (e.status === 404 || e.status === 403) ? `稼働データ フォルダを開けません（${me.name}）。管理者に 03_自社機械稼働表 フォルダの共有（編集可）を頼んでください。` : "読み込めませんでした：" + e.message;
    return;
  }
  $("loading").hidden = true;
  ready = true; showSync();
  loadGenba(); loadGenbaMark(); loadKotei();
  setTab(S.tab);
  setInterval(() => { if (!document.hidden) pull(); }, POLL_MS);
  setInterval(() => { if (!document.hidden) { loadPrices(); loadGenba(); loadGenbaMark(); } }, 5 * 60 * 1000);
  setInterval(() => { if (!document.hidden) loadKotei(); }, 2 * 60 * 1000);   // 工程表の変更を2分ごとに見る
  document.addEventListener("visibilitychange", () => { if (!document.hidden) { pull(); checkVersion(); loadKotei(); } });
}
start();

/* ---------- 候補から選ぶ欄（2026-11-27 ユーザー：線を引く現場・行き先など、字が入っているとプルダウンが出ず、押して選べない） ----------
   ブラウザの datalist は、入っている字で候補を絞るので、字があると一覧が出ない（同じ名前だけ・何も出ない）。
   → list の付いた欄は datalist を使わず（list を data-list に移す）、押す・入る＝候補を全部出す（いまの名前に ✓）。打つと、その字を含む候補に絞る。
   選ぶと input と change の合図を出す（今までの処理がそのまま動く）。外を押す・窓を移る・Esc・Tab で閉じる（ドロップダウンの共通ルール）。
   小窓（dialog）の中の欄は、一覧を小窓の中に置く（小窓の外に置くと小窓の下に隠れて押せない）。 */
const CB = { el: null, input: null, items: [], hi: -1 };
const cbNorm = v => String(v ?? "").normalize("NFKC").toLowerCase().replace(/\s/g, "");
function cbPrep(inp) { if (inp.hasAttribute("list")) { inp.dataset.list = inp.getAttribute("list"); inp.removeAttribute("list"); inp.autocomplete = "off"; } }
function cbOptions(inp) {
  const dl = document.getElementById(inp.dataset.list); if (!dl) return [];
  const seen = new Set();
  return [...dl.options].map(o => ({ v: o.value, l: o.label && o.label !== o.value ? o.label : "" })).filter(o => o.v && !seen.has(o.v) && seen.add(o.v));
}
function cbOpen(inp, filter) {
  if (CB.input !== inp) cbClose();
  CB.input = inp;
  const host = inp.closest("dialog") || document.body;
  if (!CB.el || CB.el.parentNode !== host) {
    CB.el?.remove(); CB.el = document.createElement("div"); CB.el.id = "combo"; host.appendChild(CB.el);
    CB.el.addEventListener("pointerdown", e => e.preventDefault());   // 欄から入力を外さない
    CB.el.addEventListener("click", e => { const it = e.target.closest("[data-i]"); if (it) cbPick(+it.dataset.i); });
    CB.el.addEventListener("wheel", e => { const c = CB.el; if ((e.deltaY < 0 && c.scrollTop <= 0) || (e.deltaY > 0 && c.scrollTop + c.clientHeight >= c.scrollHeight - 1)) e.preventDefault(); }, { passive: false });
  }
  const all = cbOptions(inp), q = filter ? cbNorm(inp.value) : "", cur = inp.value.trim();
  CB.items = q ? all.filter(o => cbNorm(o.v + " " + o.l).includes(q)) : all;
  CB.hi = CB.items.findIndex(o => o.v === cur);
  CB.el.innerHTML = CB.items.length ? CB.items.map((o, i) => `<div data-i="${i}" class="${o.v === cur ? "cur" : ""}${i === CB.hi ? " hi" : ""}">${esc(o.v)}${o.l ? `<small>${esc(o.l)}</small>` : ""}</div>`).join("")
    : `<p class="note">${all.length ? "合う候補がありません（このまま入れられます）" : "候補がありません"}</p>`;
  CB.el.hidden = false;
  const r = inp.getBoundingClientRect(), below = innerHeight - r.bottom - 8, h = Math.min(320, Math.max(below, r.top - 8));
  CB.el.style.minWidth = Math.max(r.width, 220) + "px"; CB.el.style.maxHeight = h + "px";
  CB.el.style.left = Math.max(4, Math.min(r.left, innerWidth - CB.el.offsetWidth - 4)) + "px";
  CB.el.style.top = (below >= Math.min(200, CB.el.offsetHeight) ? r.bottom + 2 : Math.max(4, r.top - 2 - CB.el.offsetHeight)) + "px";
  CB.el.querySelector(".hi")?.scrollIntoView({ block: "nearest" });
}
function cbClose() { if (CB.el) CB.el.hidden = true; CB.input = null; CB.items = []; CB.hi = -1; }
function cbPick(i) {
  const inp = CB.input, o = CB.items[i]; if (!inp || !o) return;
  inp.value = o.v; cbClose();
  inp.dispatchEvent(new Event("input", { bubbles: true })); inp.dispatchEvent(new Event("change", { bubbles: true }));
}
function cbMove(d) {
  if (!CB.items.length) return;
  CB.hi = (CB.hi + d + CB.items.length) % CB.items.length;
  CB.el.querySelectorAll("[data-i]").forEach((x, i) => x.classList.toggle("hi", i === CB.hi));
  CB.el.querySelector(".hi")?.scrollIntoView({ block: "nearest" });
}
document.querySelectorAll("input[list]").forEach(cbPrep);
new MutationObserver(ms => ms.forEach(m => m.addedNodes.forEach(n => {
  if (n.nodeType !== 1 || n.id === "combo") return;
  if (n.matches("input[list]")) cbPrep(n); n.querySelectorAll?.("input[list]").forEach(cbPrep);
}))).observe(document.body, { childList: true, subtree: true });
document.addEventListener("pointerdown", e => {
  const inp = e.target.closest?.("input[data-list]");
  if (inp) { setTimeout(() => { if (document.activeElement === inp) cbOpen(inp, false); }, 0); return; }   // 押すたびに全部出す
  if (CB.el && !CB.el.hidden && !CB.el.contains(e.target)) cbClose();
});
document.addEventListener("focusin", e => {
  const inp = e.target.closest?.("input[data-list]");
  if (inp && CB.input !== inp && e.isTrusted && inp.matches(":focus-visible, :hover")) cbOpen(inp, false);
  else if (!inp && CB.el && !CB.el.contains(e.target)) cbClose();
});
document.addEventListener("input", e => { if (e.isTrusted && e.target.matches?.("input[data-list]")) cbOpen(e.target, true); });
document.addEventListener("keydown", e => {
  if (!CB.input || e.target !== CB.input) {
    if (e.target.matches?.("input[data-list]") && (e.key === "ArrowDown" || e.key === "ArrowUp")) { e.preventDefault(); cbOpen(e.target, false); }
    return;
  }
  if (e.key === "ArrowDown" || e.key === "ArrowUp") { e.preventDefault(); if (CB.el.hidden) cbOpen(CB.input, false); else cbMove(e.key === "ArrowDown" ? 1 : -1); }
  else if (e.key === "Enter" && !e.isComposing && !CB.el.hidden && CB.hi >= 0) { e.preventDefault(); cbPick(CB.hi); }
  else if (e.key === "Escape" && !CB.el.hidden) { e.preventDefault(); e.stopPropagation(); cbClose(); }
  else if (e.key === "Tab") cbClose();
}, true);
addEventListener("blur", cbClose);
addEventListener("resize", cbClose);
document.addEventListener("scroll", e => { if (CB.el && !CB.el.hidden && !CB.el.contains(e.target)) cbClose(); }, true);
new MutationObserver(() => { if (CB.input && (!CB.input.isConnected || (CB.input.closest("dialog") && !CB.input.closest("dialog[open]")))) cbClose(); })
  .observe(document.body, { attributes: true, subtree: true, attributeFilter: ["open"] });
