/* 全体工程表（2026-10-07）
   画面は GitHub Pages、データは会社の OneDrive「工程データ」フォルダ（Microsoft Graph）。
   現場ごとに1ファイル（現場_<id>.json）。同時に書いたときは eTag で止め、読み直して自分の変更を重ねて保存する。
   ?demo を付けて開くと、サインインせずこのブラウザの中だけで試せる（OneDrive には書かない）。 */
"use strict";

const CFG = window.KOTEI_CONFIG;
const SCOPES = ["User.Read", "Files.ReadWrite.All"];
const GRAPH = "https://graph.microsoft.com/v1.0";
const DEMO = new URLSearchParams(location.search).has("demo");
const POLL_MS = 30000;
const SHOW_EMP = false;   // 従業員の名前を入れる（将来の仕様。いまは作業員は人数だけ）
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

/* ---------- 日付（"YYYY-MM-DD" の文字列で持つ。時差の狂いを避ける） ---------- */
const pad2 = n => String(n).padStart(2, "0");
const keyOf = d => d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
const dateOf = k => { const [y, m, d] = k.split("-").map(Number); return new Date(y, m - 1, d); };
const dayAdd = (k, n) => { const d = dateOf(k); d.setDate(d.getDate() + n); return keyOf(d); };
const dayDow = k => dateOf(k).getDay();
const dayDiff = (a, b) => Math.round((dateOf(b) - dateOf(a)) / 86400000);
const todayKey = () => keyOf(new Date());
const md = k => { const d = dateOf(k); return (d.getMonth() + 1) + "/" + d.getDate(); };
const WD = "日月火水木金土";

/* 日本の祝日（原価管理 Vr013 の jpHolidays と同じ決まり） */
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
// 日付＋祝日の名前（ヒント用。2026-11-18 ユーザー：祝日の名前が出なくなった）
const hmd = k => md(k) + (holidayOf(k) ? "（" + holidayOf(k) + "）" : "");

/* ---------- 色 ---------- */
const COLORS = [
  ["青", "#3d7cc9"], ["緑", "#3f9a45"], ["黄", "#f2c230"], ["橙", "#ef7d1a"],
  ["赤", "#d93a36"], ["紫", "#8a4fb0"], ["茶", "#8d6e63"], ["灰", "#8a96a3"], ["黒", "#37414b"]
];
const colorOf = n => (COLORS.find(c => c[0] === n) || COLORS[0])[1];
/* 2026-11-30 ユーザー：工程線の色は各自で選ばず、昼＝オレンジ・夜＝紺に統一（機械予定の行＝現場と同じ色）。
   色は工種（段）の区分で決まる。バー.色 は前のデータに残っていても使わない */
const DAY_C = "#ef7d1a", NIGHT_C = "#2b3f86";
const laneCol = ln => laneKubun(ln) === "夜" ? NIGHT_C : DAY_C;
const isLight = () => false;

/* ---------- 保存先：OneDrive（Graph）／試し（このブラウザの中） ---------- */
let msalApp = null, me = { name: "" };

async function token() {
  try {
    return (await msalApp.acquireTokenSilent({ scopes: SCOPES })).accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError) await msalApp.acquireTokenRedirect({ scopes: SCOPES });
    throw e;
  }
}
async function g(path, opt = {}) {
  return fetch(GRAPH + path, { ...opt, headers: { Authorization: "Bearer " + await token(), ...(opt.headers || {}) } });
}
function httpErr(res, what) { const e = new Error(what + " " + res.status); e.status = res.status; return e; }

const GraphStore = {
  base: () => `/drives/${CFG.folder.driveId}/items/${CFG.folder.itemId}`,
  async list() {
    const out = [];
    let url = this.base() + "/children?$top=999";
    while (url) {
      const res = await g(url);
      if (!res.ok) throw httpErr(res, "一覧");
      const j = await res.json();
      j.value.forEach(x => out.push({ name: x.name, eTag: x.eTag, url: x["@microsoft.graph.downloadUrl"] }));
      url = j["@odata.nextLink"] ? j["@odata.nextLink"].replace(GRAPH, "") : null;
    }
    return out;
  },
  async get(name) {
    // "マスタ/人.json" のように下のフォルダも読める（区切りの / はそのまま）
    const p = this.base() + ":/" + name.split("/").map(encodeURIComponent).join("/");
    const res = await g(p);
    if (res.status === 404) return null;
    if (!res.ok) throw httpErr(res, "読み込み");
    const meta = await res.json();
    const dl = meta["@microsoft.graph.downloadUrl"];
    const body = dl ? await fetch(dl, { cache: "no-store" }) : await g(p + ":/content");
    if (!body.ok) throw httpErr(body, "中身の読み込み");
    return { data: await body.json(), eTag: meta.eTag };
  },
  // eTag があれば If-Match（違えば 412）。無ければ新規（あれば 409）
  async put(name, data, eTag) {
    const p = this.base() + ":/" + encodeURIComponent(name) + ":/content" + (eTag ? "" : "?@microsoft.graph.conflictBehavior=fail");
    const res = await g(p, { method: "PUT", headers: { "Content-Type": "application/json", ...(eTag ? { "If-Match": eTag } : {}) }, body: JSON.stringify(data, null, 1) });
    if (!res.ok) throw httpErr(res, "保存");
    return { eTag: (await res.json()).eTag };
  },
  // 画像（現場の地図）。上書きでよい（同時に直すことはまず無い）。読むときは data URL で返す
  async putRaw(name, blob) {
    const res = await g(this.base() + ":/" + encodeURIComponent(name) + ":/content", { method: "PUT", headers: { "Content-Type": blob.type || "application/octet-stream" }, body: blob });
    if (!res.ok) throw httpErr(res, "画像の保存");
  },
  async getRaw(name) {
    const res = await g(this.base() + ":/" + encodeURIComponent(name));
    if (res.status === 404) return null;
    if (!res.ok) throw httpErr(res, "画像の読み込み");
    const dl = (await res.json())["@microsoft.graph.downloadUrl"];
    const body = await fetch(dl, { cache: "no-store" });
    if (!body.ok) throw httpErr(body, "画像の読み込み");
    return blobToUrl(await body.blob());
  }
};
const blobToUrl = b => new Promise((ok, ng) => { const r = new FileReader(); r.onload = () => ok(r.result); r.onerror = ng; r.readAsDataURL(b); });

const DemoStore = {
  key: "kotei_demo_v1",
  all() { try { return JSON.parse(localStorage.getItem(this.key)) || {}; } catch (e) { return {}; } },
  save(a) { try { localStorage.setItem(this.key, JSON.stringify(a)); } catch (e) { } },
  async list() { const a = this.all(); return Object.keys(a).map(n => ({ name: n, eTag: a[n].eTag })); },
  async get(name) { const a = this.all(); return a[name] ? { data: JSON.parse(JSON.stringify(a[name].data)), eTag: a[name].eTag } : null; },
  async put(name, data, eTag) {
    const a = this.all(), cur = a[name];
    if (eTag ? (!cur || cur.eTag !== eTag) : cur) { const e = new Error("保存 " + (eTag ? 412 : 409)); e.status = eTag ? 412 : 409; throw e; }
    const t = "d" + Date.now() + Math.random().toString(36).slice(2, 6);
    a[name] = { data: JSON.parse(JSON.stringify(data)), eTag: t }; this.save(a);
    return { eTag: t };
  },
  async putRaw(name, blob) { try { localStorage.setItem(this.key + ":" + name, await blobToUrl(blob)); } catch (e) { throw new Error("画像が大きすぎます（試しの画面）"); } },
  async getRaw(name) { try { return localStorage.getItem(this.key + ":" + name); } catch (e) { return null; } }
};
let store = DEMO ? DemoStore : GraphStore;

/* ---------- 状態 ---------- */
// S.files[name] = { doc, eTag, pending:[fn], saving, timer, err }
const S = { files: {}, view: { from: "", months: 2 }, tab: "chart" };
const newId = p => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
// 同期で増えた「現場_<id>-PC名.json」等は別の現場ではない。
// 編集・保存先と同じ「現場_<中身のid>.json」だけを表示・人数集計に使う。
const isSiteFile = (name, doc) => !!doc && typeof doc.id === "string" && !!doc.id && name === fileOfSite(doc.id);
const siteFiles = () => Object.keys(S.files).filter(n => isSiteFile(n, S.files[n].doc) && !S.files[n].doc.消した);
/* 現場名＝社内の工事名＝略称（2026-10-14 ユーザー指定：略称の欄は現場名にまとめる。正式な名前は「正式工事名」）。
   前のデータで 略称 と 名前 が違う現場は、略称を現場名、名前を正式工事名とみなす（現場の設定を保存し直すと そのように入る） */
const nm = s => s.略称 || s.名前;
const officialOf = s => s.工事名 || (s.略称 && s.略称 !== s.名前 ? s.名前 : "");
const sites = () => siteFiles().map(n => S.files[n].doc).sort((a, b) => (a.並び ?? 0) - (b.並び ?? 0) || String(nm(a)).localeCompare(nm(b), "ja"));
// 終わった現場（完了）は、上の「完了も出す」にチェックしたときだけ出す（その人のブラウザに覚える）
let showDone = false;
try { showDone = localStorage.getItem("kotei_showDone") === "1"; } catch (e) { }
/* 現場の並び（2026-10-13 ユーザー指定：現場名・工事コード・工程の最初の日付でも並べたい）。
   画面の並びだけ変える（その人のブラウザに覚える kotei_sort）。「設定順」は現場の設定の ▲▼ で決めた並び（全員共通） */
let sortBy = "manual";
try { sortBy = localStorage.getItem("kotei_sort") || "manual"; } catch (e) { }
const firstDay = s => s.バー.reduce((m, b) => !m || b.開始 < m ? b.開始 : m, "");
function sortSites(list) {
  const byName = (a, b) => String(nm(a)).localeCompare(String(nm(b)), "ja");
  const last = (x, y, f) => (!x && y) ? 1 : (x && !y) ? -1 : f();   // 空は後ろ
  if (sortBy === "name") return [...list].sort(byName);
  if (sortBy === "code") return [...list].sort((a, b) => { const x = String(a.コード || ""), y = String(b.コード || ""); return last(x, y, () => x.localeCompare(y, "ja", { numeric: true })) || byName(a, b); });
  if (sortBy === "start") return [...list].sort((a, b) => { const x = firstDay(a), y = firstDay(b); return last(x, y, () => x.localeCompare(y)) || byName(a, b); });
  return list;
}
// 表示する現場を選んでいるとき（上の「現場：」ボタン）はその現場だけ。選んだ現場は完了でも出す
let onlyIds = null;
try { onlyIds = JSON.parse(localStorage.getItem("kotei_only")); } catch (e) { }
const onlySet = () => Array.isArray(onlyIds) ? new Set(onlyIds) : null;
function setOnly(ids) {
  onlyIds = ids;
  try { localStorage.setItem("kotei_only", JSON.stringify(ids)); } catch (e) { }
  showOnly(); render();
}
function showOnly() {
  const on = onlySet(), b = $("bOnly");
  if (!b) return;
  b.classList.toggle("on", !!on);
  b.textContent = !on ? "現場：すべて" : on.size === 1 ? "現場：" + (sites().find(s => on.has(s.id)) ? nm(sites().find(s => on.has(s.id))) : "1件") : `現場：${on.size}件`;
}
const shownSites = () => { const on = onlySet(); return sortSites(sites().filter(s => S.print ? S.print.sites.includes(s.id) : on ? on.has(s.id) : (showDone || !s.完了))); };
const fileOfSite = id => "現場_" + id + ".json";
const stamp = d => { d.更新 = { だれ: me.name, いつ: new Date().toLocaleString("ja-JP") }; };

// 変更は「関数」で持つ。保存がぶつかったら、読み直した最新の中身に同じ関数をもう一度かける
function mutate(name, fn) {
  const f = S.files[name];
  const km = typeof kmSnap === "function" ? kmSnap(f.doc) : null;   // 機械予定との連動（kikailink.js）：直す前の工程外の日
  fn(f.doc); stamp(f.doc);
  f.pending.push(fn);
  scheduleSave(name);
  render();
  if (km) kmCheck(f.doc, km);   // 直したことで機械の予定が工程の無い日に残ったら警告（2026-11-30 ユーザー）
}
function scheduleSave(name, ms = 700) {
  const f = S.files[name];
  clearTimeout(f.timer);
  f.timer = setTimeout(() => saveFile(name), ms);
  showSync();
}
async function saveFile(name) {
  const f = S.files[name];
  if (f.saving) { scheduleSave(name, 500); return; }
  if (!f.pending.length) return;
  f.saving = true; showSync();
  try {
    for (let tries = 0; tries < 5; tries++) {
      const n = f.pending.length;
      try {
        const r = await store.put(name, f.doc, f.eTag);
        f.eTag = r.eTag; f.pending.splice(0, n); f.err = null;
        break;
      } catch (e) {
        if (e.status !== 412 && e.status !== 409) throw e;
        // ほかの人が先に保存した → 最新を読んで、自分の変更を重ね直す
        const fresh = await store.get(name);
        const d = fresh ? fresh.data : f.doc;
        f.pending.forEach(fn => fn(d)); stamp(d);
        f.doc = d; f.eTag = fresh ? fresh.eTag : null;
        toast("ほかの人の変更を読み込んで、重ねて保存しました");
        render();
      }
    }
  } catch (e) {
    f.err = e.message; console.error(e);
    toast("保存できませんでした：" + e.message + "（自動でやり直します）");
    setTimeout(() => scheduleSave(name, 0), 10000);
  } finally {
    f.saving = false; showSync();
    if (f.pending.length && !f.err) scheduleSave(name, 300);
  }
}
function showSync() {
  const files = Object.values(S.files);
  const busy = files.some(f => f.pending.length || f.saving), err = files.some(f => f.err);
  const el = $("sync");
  el.className = "sync " + (err ? "err" : busy ? "busy" : "ok");
  el.textContent = err ? "保存できていません" : busy ? "保存中…" : "保存済み";
}

// ほかの人の書き込みを取り込む（自分の未保存の変更があるファイルは、保存のときに重ねるので飛ばす）
let pulling = false, ready = false;   // ready：サインインが済んで読み込みを始めてよい
async function pull() {
  if (pulling || !ready) return;
  pulling = true;
  try {
    const items = await store.list();
    let changed = false;
    for (const it of items) {
      if (!it.name.endsWith(".json") || it.name === "接続テスト.json") continue;
      const f = S.files[it.name];
      if (f && (f.eTag === it.eTag || f.pending.length || f.saving)) continue;
      const r = await store.get(it.name);
      if (!r) continue;
      if (it.name.startsWith("現場_") && !isSiteFile(it.name, r.data)) continue;
      S.files[it.name] = { doc: r.data, eTag: r.eTag, pending: [], saving: false, timer: null, err: null };
      changed = true;
    }
    if (await loadPeople()) changed = true;
    if (changed) render();
    showSync();
  } catch (e) {
    console.error(e);
    if (e.status === 404 || e.status === 403) toast("工程データ フォルダを開けません。管理者に共有（編集可）を頼んでください");
    else toast("最新の読み込みに失敗：" + e.message);
  } finally { pulling = false; }
}

/* ---------- マスタ（工程データ\マスタ.json。配置表入力の名簿から tools\マスタを書き出す.py で作る） ---------- */
const M = () => (S.files["マスタ.json"] && S.files["マスタ.json"].doc) || { 社員: [], 従業員: [], 現場: [] };
const nk = n => String(n).replace(/[\s　]+/g, "");
const surname = n => String(n).split(/[\s　]+/)[0];
// 打った名前をマスタの書き方に寄せる（「山田」→「山田　太郎」。名字が同じ人が2人いるときは寄せない）
function resolveName(n, list) {
  if (!n) return n;
  const hit = list.find(x => x === n) || list.find(x => nk(x) === nk(n));
  if (hit) return hit;
  const c = list.filter(x => nk(x).startsWith(nk(n)));
  return c.length === 1 ? c[0] : n;
}
// 前の作りで「山田　太郎」が「山田」「太郎」に分かれて保存されたものを、マスタの氏名に戻す
function joinSplit(names, list) {
  const out = [];
  for (let i = 0; i < names.length; i++) {
    const two = i + 1 < names.length && list.find(x => nk(x) === nk(names[i] + names[i + 1]));
    if (two) { out.push(two); i++; } else out.push(names[i]);
  }
  return out;
}
// バーに入っている名前（マスタに無い人も出す）
function usedNames(field) {
  const set = new Set();
  sites().forEach(s => { if (field === "社員" && s.担当) set.add(s.担当); s.バー.forEach(b => (b[field] || []).forEach(n => set.add(n))); });
  return set;
}
/* 候補に出さない名前（2026-11-17 ユーザー：バーに「佐相　幸一+ハシックス１名」と書いたものが、人の名前として候補に出た）
   ・人の名前でない書き方：＋・数字を含む、「名」で終わる（人数の書き添え）
   ・退職した人：工程データ\退職者.json の最後の月を過ぎた人（工事日報・作業日報と同じ一覧。岡田さんなど）
   バーに書いてある名前そのもの（データ）は変えない。候補に出さないだけ */
const notPerson = n => !String(n || "").trim() || /[+＋0-9０-９]/.test(n) || /名\s*$/.test(n);
function goneNow(n) {
  const r = S.files["退職者.json"] && S.files["退職者.json"].doc, ym = keyOf(new Date()).slice(0, 7);
  const g = r && (r.人 || []).find(x => x && nk(x.名前) === nk(n));
  return !!g && ym > (g.最後の月 || "0000-00");
}
function namesFor(field) {
  if (field === "社員") return staffNames();
  const base = (M()[field] || []).filter(n => !notPerson(n) && !goneNow(n));
  const extra = [...usedNames(field)].filter(n => !base.includes(n) && !notPerson(n) && !goneNow(n)).sort((a, b) => a.localeCompare(b, "ja"));
  return [...base, ...extra];
}
/* 社員は名簿に載っている人だけ（2026-11-18 ユーザー：人の流れで人が足りているかを見るので、「佐相幸一＋1人」のような
   勝手な名前を入れさせない。新しい人は 名簿（meibo/）で足す）。
   名簿＝マスタ.json の社員（配置表の名簿から）＋ 工程データ\マスタ\人.json・人_手直し.json の区分「社員」（名簿の画面で足した人も入る。
   合わせ方は common/master.js の HX.people）。候補には辞めた人を出さない。前からバーにあるだけの名前は候補に出さない */
function peopleStaff() {
  const P = S.people;
  if (!P || !P.base || !window.HX || !HX.people) return [];
  return HX.people(P.base, P.fix, S.files["退職者.json"] && S.files["退職者.json"].doc).filter(p => p.区分 === "社員" && !notPerson(p.名前));
}
function staffNames() {
  const ym = keyOf(new Date()).slice(0, 7), out = [], seen = new Set();
  const add = n => { const k = nk(n); if (!seen.has(k)) { seen.add(k); out.push(n); } };
  const ppl = peopleStaff(), offK = new Set(ppl.filter(p => !HX.activeOn(p, ym)).map(p => nk(p.名前)));
  (M().社員 || []).filter(n => !notPerson(n) && !goneNow(n) && !offK.has(nk(n))).forEach(add);
  ppl.filter(p => HX.activeOn(p, ym) && !goneNow(p.名前)).forEach(p => add(p.名前));
  return out;
}
// 名簿にある社員か（辞めた人も「ある」とする：前の工程を直して保存できるように。新しく選ぶ候補には出ない）
function staffKnown(n) {
  if (!n || notPerson(n)) return false;
  const k = nk(n);
  return (M().社員 || []).some(x => nk(x) === k) || peopleStaff().some(p => nk(p.名前) === k);
}
// 名前を名簿の書き方に寄せて、名簿に無い名前を返す
function badStaff(names) { return names.map(n => resolveName(n, namesFor("社員"))).filter(n => !staffKnown(n)); }
const STAFF_NG = bad => `名簿に無い名前です：${bad.join("、")}\n\n社員は名簿の人を候補から選んでください（「＋1人」などの書き足しも入れられません。人数は作業員の欄へ）。\n新しい人は、左上のメニューの「名簿」で足してから選びます。`;
/* 工程（バー）の社員（2026-11-18 ユーザー：工種に社員を入れても、工程を直すに名前が出ず、人の流れで数えられない）
   バーに社員が無ければ工種の社員（人数と同じ考え）。バー.不在＝[{ 社員, 開始, 終了, 代わり:[名前] }]：その期間は来ない（社員が空なら全員）・代わりの人が来る */
/* 2026-11-18 夕 ユーザー：工種の社員の名前の欄は廃止。工種の行は「社員 □人＋作業員 □人」（社員が行かない工種は空）。
   段.社員数＝その工種に行く社員の人数。バーに社員の名前があれば名前で数え、無ければ工種の社員数で数える（名前は未定）。
   前に入れた工種の社員の名前（段.社員）は人数として読む（保存し直すと 段.社員数 になる） */
const staffOwn = b => !!(b && b.社員 && b.社員.length);
const staffBase = (b, ln) => staffOwn(b) ? b.社員 : [];
const laneStaffN = ln => !ln ? 0 : ln.社員数 != null ? (+ln.社員数 || 0) : ((ln.社員 || []).length);
// 名前の無い社員の人数（バーに名前が無いときの工種の社員数。「全員来ない」日は 0）
/* 社員の日ごとの人数（2026-12-19 ユーザー：作業員と同じように社員にも）。バー.社員数日＝{ "YYYY-MM-DD": "2" }（その日だけの人数。無い日はふだんの人数）。
   入れた日は、前の版の社員の名前・来ない日よりこちらを優先する */
const stfOv = (b, k) => { const t = b && b.社員数日 && b.社員数日[k]; if (t == null || t === "") return null; const p = parseHead(t); return p ? p.total : null; };
const stfDays = b => Object.keys((b && b.社員数日) || {}).sort();
function staffAnonAt(b, k, ln) {
  const ov = stfOv(b, k); if (ov != null) return ov;
  if (staffOwn(b)) return 0;
  if (((b && b.不在) || []).some(r => !r.社員 && k >= r.開始 && k <= r.終了)) return 0;
  return staffBaseN(b, ln);
}
// 工程線の文字に出す、名前の無い社員（2026-11-18 夜 ユーザー：推進工に社員1名と入れたのに線に出ない）
const staffAnonTxt = (b, ln) => !staffOwn(b) && staffBaseN(b, ln) ? "社員" + staffBaseN(b, ln) + "名" : "";
// その日の社員の人数（xs＝[{b, ln}]）：名前のある人は重ねず、名前の無い人は足す
const staffCount = (xs, k) => new Set(xs.flatMap(x => staffAt(x.b, k, x.ln).map(nk))).size + xs.reduce((a, x) => a + staffAnonAt(x.b, k, x.ln), 0);
function staffAt(b, k, ln) {
  if (stfOv(b, k) != null) return [];   // 人数で数える
  let st = [...staffBase(b, ln)];
  for (const r of (b && b.不在) || []) {
    if (!(k >= r.開始 && k <= r.終了)) continue;
    st = st.filter(n => r.社員 && nk(n) !== nk(r.社員));
    (r.代わり || []).forEach(n => { if (!st.some(x => nk(x) === nk(n))) st.push(n); });
  }
  return st;
}
const absTxt = r => `${md(r.開始)}〜${md(r.終了)} ${r.社員 || "全員"} 来ない` + ((r.代わり || []).length ? "→代わり " + r.代わり.join("・") : "");
/* 名簿（人.json・人_手直し.json）は 工程データ\マスタ\ の中。読むだけ。5分に1回まで読み直す */
let peopleAt = 0;
async function loadPeople(force) {
  if (!force && Date.now() - peopleAt < 300000) return false;
  peopleAt = Date.now();
  try {
    const [b, f] = await Promise.all([store.get("マスタ/人.json"), store.get("マスタ/人_手直し.json")]);
    const was = JSON.stringify(S.people || null);
    S.people = { base: b ? b.data : null, fix: f ? f.data : null };
    return JSON.stringify(S.people) !== was;
  } catch (e) { console.warn("名簿を読めません", e); return false; }
}

/* ---------- 表示する期間 ---------- */
/* 開始日は好きな日にできる（2026-10-13 ユーザー指定。前は月の1日だけ）。S.view.from＝"YYYY-MM-DD"。前の "YYYY-MM" は1日とみなす。
   終わりは 開始日から「nか月」先の前の日（10/15 から2か月なら 12/14） */
const fromKey = v => /^\d{4}-\d{2}$/.test(v || "") ? v + "-01" : v;
// n か月先の同じ日（無い日は月末：1/31 の1か月先は 2/28）
function addMonths(k, n) {
  const y = +k.slice(0, 4), m = +k.slice(5, 7) - 1 + n, d = +k.slice(8, 10);
  const last = new Date(y, m + 1, 0).getDate();
  return keyOf(new Date(y, m, Math.min(d, last)));
}
/* 表示の長さ（2026-10-30 ユーザー：単位を 1日・1週間・2週間・1か月〜4か月に）。S.view.span＝"1d"／"1w"／"2w"／"1m"〜"4m"。
   前の版の S.view.months（数）は「○か月」とみなす */
/* 2026-11-11 ユーザー：表示する期間を選べるように → 「期間を指定」（S.view.span＝"c"、終わりの日は S.view.to） */
const spanOf = () => S.view.span === "c" && S.view.to ? "c" : /^\d+[dwm]$/.test(S.view.span || "") ? S.view.span : (S.view.months || 2) + "m";
function spanEnd(from, sp) {
  if (sp === "c") return S.view.to < from ? from : S.view.to;
  const n = parseInt(sp, 10), u = sp.slice(-1);
  return u === "d" ? dayAdd(from, n - 1) : u === "w" ? dayAdd(from, n * 7 - 1) : dayAdd(addMonths(from, n), -1);
}
function range() {
  // 印刷の小窓で期間を決めて印刷している間は、その期間（S.print）
  const from = S.print ? S.print.from : fromKey(S.view.from);
  const end = S.print ? S.print.end : spanEnd(from, spanOf());
  const days = [];
  for (let k = from; k <= end; k = dayAdd(k, 1)) days.push(k);
  return { from, end, days };
}
/* 会社の休み（工程データ\休日.json。日付の見出しを押して切り替える。全員で共有） */
const REST_FILE = "休日.json";
const isRest = k => { const f = S.files[REST_FILE]; return !!(f && f.doc && (f.doc.休み || []).includes(k)); };
function toggleRest(k) {
  if (!S.files[REST_FILE]) S.files[REST_FILE] = { doc: { 休み: [] }, eTag: null, pending: [], saving: false, timer: null, err: null };
  const on = !isRest(k);
  mutate(REST_FILE, d => {
    const set = new Set(d.休み || []);
    if (on) set.add(k); else set.delete(k);
    d.休み = [...set].sort();
  });
  toast(`${md(k)}（${WD[dayDow(k)]}）を${on ? "会社の休みにしました" : "休みから外しました"}`);
}

/* 段ごとの作業日（2026-10-07 ユーザー：現場ごとに土曜・日曜・祝日に作業するかが違う。昼夜で違うこともある）
   段.土／日／祝 … その曜日も作業するか（決めていなければ 土＝する・日＝しない・祝＝しない）
   段.休み／出勤 … その日だけの例外（前は段の上を右クリックで切り替えた。2026-10-08 にやめたが、残っているものは効く） */
function ruleWorks(ln, k) {
  if (holidayOf(k)) return ln.祝 === true;
  const w = dayDow(k);
  if (w === 0) return ln.日 === true;
  if (w === 6) return ln.土 !== false;
  return true;
}
// 段.休み／出勤（前の版の右クリックで入れた「段のその日だけ休み」）は 2026-10-08 から見ない。
// 直す画面が無く、残っていると意味の分からない斜線になるため（ユーザー：10/21 の斜線は何？）。工程ごとの休みは バー.休み
/* 工種（段）の区分と作業名（2026-10-08 ユーザー：「夜間」と書いている所を 作業区分（昼／夜）と 作業名 に分けたい）
   段.区分＝"昼"／"夜"、段.名前＝作業名。区分の無い前のデータは、名前の「昼間／夜間」から区分を決め、その字を除いた残りを作業名とみなす */
function laneKubun(ln) { return !ln ? "昼" : ln.区分 || (/夜/.test(ln.名前 || "") ? "夜" : "昼"); }
function laneWork(ln) { return !ln ? "" : ln.区分 ? (ln.名前 || "") : String(ln.名前 || "").replace(/昼間|夜間/g, "").trim(); }
function laneName(ln) { const w = laneWork(ln), k = laneKubun(ln); return w ? k + "　" + w : k + "間"; }
function laneWorks(ln, k) {
  if (!ln || isRest(k)) return false;
  return ruleWorks(ln, k);
}
// 工程（バー）ごとの休工日（バーの小窓の「休工日を設定」）。段の決まりの上にかける
function barWorks(ln, b, k) {
  if (isRest(k)) return false;
  if (b && (b.休み || []).includes(k)) return false;
  if (b && (b.出勤 || []).includes(k)) return true;
  return laneWorks(ln, k);
}
/* 作業員の人数（2026-10-14 ユーザー：「〇名＋〇名」と書きたい（中身の名前は書かない）・日ごとに変えたい）
   バー.人数＝合計（前の版でも読める）、バー.人数内訳＝"1+3"（＋で分けたときだけ）、
   バー.人数日＝{ "YYYY-MM-DD": "2+4" }（その日だけの人数。無い日はふだんの人数） */
function parseHead(t) {
  const s = String(t ?? "").replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)).replace(/[＋*＊]/g, "+").replace(/[名人\s　]/g, "");
  if (!s) return null;
  const parts = s.split("+").filter(x => x !== "");
  if (!parts.length || parts.some(x => !/^\d+$/.test(x))) return null;
  // 0 の側は書かない（2026-10-16 ユーザー：「1」とだけ書いたものが「0名＋1名」と出た → 「1名」だけ）
  let n = parts.map(Number);
  if (n.length > 1 && n.some(x => x)) n = n.filter(x => x);
  return { txt: n.join("+"), parts: n, total: n.reduce((a, x) => a + x, 0) };
}
// 工種（段）にも人数を持つ（段.人数＝"1+3"。2026-10-14 ユーザー：現場の設定の工種の行で〇人＋〇人）。バーに人数が無ければ工種の人数
const headOwn = b => b.人数内訳 || (b.人数 !== "" && b.人数 != null ? String(b.人数) : "");
const headTxt = (b, ln) => headOwn(b) || (ln && ln.人数) || "";
const headTxtAt = (b, k, ln) => (b.人数日 && b.人数日[k] != null && b.人数日[k] !== "") ? b.人数日[k] : headTxt(b, ln);
const headAt = (b, k, ln) => { const p = parseHead(headTxtAt(b, k, ln)); return p ? p.total : 0; };
// 2026-11-18 夜 ユーザー：「1+2名」の書き方は廃止 → いつも合計（前の "1+3" は 4名）
const fmtHead = t => { const p = parseHead(t); return p ? p.total + "名" : ""; };
const dayHeads = b => Object.keys(b.人数日 || {}).sort();
/* 工種は 作業員（自社）か 外注（2026-10-14 ユーザー：作業名の横で 外注 or 作業員(自社)。外注は業者名＋人数、作業員は〇人＋〇人）
   段.種別＝"外注"（無ければ自社）、段.業者＝業者名、段.人数＝"3" */
const isGai = ln => !!ln && ln.種別 === "外注";
/* 作業員と外注の共同作業（2026-11-11 ユーザー：作業員 何名 の隣に 外注 業者名 人数。両方入れられる）
   外注だけの工種は前のまま（段.種別＝"外注"・段.人数＝外注の人数）。両方のときは 段.人数＝作業員、段.業者・段.外注人数＝外注（種別は付けない）。
   バーの人数は、外注だけの工種なら外注の人数、それ以外は作業員の人数。共同の工種の外注の人数は工種の人数を使う */
const jointGai = ln => !!ln && !isGai(ln) && !!(ln.業者 || ln.外注人数) ? { 業者: ln.業者 || "外注", 人数: ln.外注人数 || "" } : null;
const gaiName = ln => isGai(ln) ? (ln.業者 || "外注") : jointGai(ln) ? jointGai(ln).業者 : "";
const hasGai = ln => isGai(ln) || !!jointGai(ln);
/* 2026-11-18 夜 ユーザー：工程の小窓も 社員 □名・作業員 □名・外注 業者名 □名（業者は何社でも）。空の欄は工種の人数。
   バー.社員数＝社員の人数、バー.作業員＝作業員の人数、バー.外注＝[{ 業者, 人数 }]（無ければ工種の外注）。
   バー.人数 は前の版・ほかのアプリ向けに今までどおり（外注だけの工種は外注の合計、ほかは作業員）。
   前のバー（バー.人数・人数内訳・社員の名前）はそのまま読む。日ごとの人数（バー.人数日）は作業員の人数（外注だけの工種は外注の合計）。 */
const dayOv = (b, k) => { const t = b && b.人数日 && b.人数日[k]; if (t == null || t === "") return null; const p = parseHead(t); return p ? p.total : 0; };
function workersBase(b, ln) {
  if (b && b.作業員 != null && b.作業員 !== "") return +b.作業員 || 0;
  if (isGai(ln)) return 0;
  const p = parseHead(headTxt(b || {}, ln)); return p ? p.total : 0;
}
const workersOwn = b => !!b && ((b.作業員 != null && b.作業員 !== "") || (!b.外注 && headOwn(b) !== ""));
function laneVendors(ln) {
  if (isGai(ln)) { const p = parseHead(ln.人数 || ""); return [{ 業者: gaiName(ln), 人数: p ? p.total : 0 }]; }
  const g = jointGai(ln); return g ? [{ 業者: g.業者, 人数: (parseHead(g.人数) || {}).total || 0 }] : [];
}
function vendorsBase(b, ln) {
  if (b && Array.isArray(b.外注)) return b.外注;
  if (isGai(ln) && b && headOwn(b) !== "") return [{ 業者: gaiName(ln), 人数: (parseHead(headOwn(b)) || {}).total || 0 }];   // 前のバー：外注の工種の人数
  return laneVendors(ln);
}
const staffBaseN = (b, ln) => b && b.社員数 != null && b.社員数 !== "" ? +b.社員数 || 0 : laneStaffN(ln);
// その日の人数：作業員（自社）・外注
const ownAt = (b, k, ln) => { if (!isGai(ln)) { const d = dayOv(b, k); if (d != null) return d; } return workersBase(b, ln); };
const gaiAt = (b, k, ln) => { if (isGai(ln)) { const d = dayOv(b, k); if (d != null) return d; } return vendorsBase(b, ln).reduce((a, v) => a + (+v.人数 || 0), 0); };
// バーに出す人数（2026-11-18 夜 ユーザー：社員〇名 作業員〇名 外注業者名 〇名 に統一。1+2名 の書き方は廃止）。日ごとに変えた日があれば ※
const staffUsual = (b, ln) => staffOwn(b) ? b.社員.length : staffBaseN(b, ln);   // ふだんの社員の人数
const staffLabel = (b, ln) => { const n = staffUsual(b, ln), mk = stfDays(b).length && !b._dailyDisplay ? "※" : ""; return n || mk ? "社員" + n + "名" + mk : ""; };
const headLabel = (b, ln) => {
  const mk = dayHeads(b).length && !b._dailyDisplay ? "※" : "", w = workersBase(b, ln), parts = [];
  if (w || (mk && !isGai(ln))) parts.push("作業員" + w + "名" + (isGai(ln) ? "" : mk));
  vendorsBase(b, ln).filter(v => v.業者 || +v.人数).forEach((v, i) => parts.push((v.業者 || "外注") + (+v.人数 ? " " + v.人数 + "名" : "") + (isGai(ln) && i === 0 ? mk : "")));
  return parts.join(" ");
};
const peopleLabel = (b, ln) => [staffLabel(b, ln), headLabel(b, ln)].filter(Boolean).join(" ");

/* 下位の工種（2026-11-11 ユーザー：工種の中に下位の工種を作れるように。例：基礎工 ＞ 掘削床付・基礎工 ＞ グラウンドセル工）
   段.親＝親の工種の id（無ければいちばん上）。並びは 段 の並び（親のすぐ後ろに子）。親の無い・見つからない工種はいちばん上とみなす */
function treeInfo(lanes) {
  const ids = new Set(lanes.map(l => l.id));
  const par = l => l.親 && l.親 !== l.id && ids.has(l.親) ? l.親 : "";
  const order = [], depth = {}, parent = {}, kids = {}, seen = new Set();
  const walk = (p, d) => lanes.forEach(l => {
    if (seen.has(l.id) || par(l) !== p) return;
    seen.add(l.id); order.push(l); depth[l.id] = d; parent[l.id] = p; (kids[p] = kids[p] || []).push(l.id);
    walk(l.id, d + 1);
  });
  walk("", 0);
  lanes.forEach(l => { if (!seen.has(l.id)) { order.push(l); depth[l.id] = 0; parent[l.id] = ""; (kids[""] = kids[""] || []).push(l.id); } });   // 親がめぐっているとき
  return { order, depth, parent, kids, anc: id => { const a = []; for (let p = parent[id]; p; p = parent[p]) { if (a.includes(p)) break; a.push(p); } return a; } };
}
const treeOrder = lanes => treeInfo(lanes).order;
// 工種とその下位ぜんぶの id（段 の並びのまま）
function laneBlockIds(lanes, id) {
  const T = treeInfo(lanes), out = new Set([id]);
  T.order.forEach(l => { if (T.anc(l.id).includes(id)) out.add(l.id); });
  return out;
}
/* 工種（と下位）を、同じ親の中で動かす。beforeId＝この兄弟の前へ（null＝兄弟のいちばん後ろへ） */
function moveLaneBlock(doc, id, beforeId) {
  const L = treeOrder(doc.段), blk = laneBlockIds(L, id);
  if (beforeId && blk.has(beforeId)) return;
  const T = treeInfo(L), p = T.parent[id];
  const moving = L.filter(l => blk.has(l.id)), rest = L.filter(l => !blk.has(l.id));
  let at;
  if (beforeId) at = rest.findIndex(l => l.id === beforeId);
  else {
    const sibs = (T.kids[p] || []).filter(x => !blk.has(x));
    if (sibs.length) { const lb = laneBlockIds(L, sibs[sibs.length - 1]); at = Math.max(...rest.map((l, i) => lb.has(l.id) ? i : -1)) + 1; }
    else at = p ? rest.findIndex(l => l.id === p) + 1 : rest.length;
  }
  if (at < 0) at = rest.length;
  rest.splice(at, 0, ...moving);
  doc.段 = rest;
}

/* 月の境（2026-11-18 ユーザー：どこで月が替わったか見にくい）。1日の列の左に太い色の縦線（app.css の .m1）。工程表・人の流れの両方 */
const monCls = k => k.endsWith("-01") ? " m1" : "";
function dayClass(k) { return (dayClass0(k) + monCls(k)).trim(); }
function dayClass0(k) {
  if (isRest(k)) return "rest";
  if (k === todayKey()) return "today";
  if (holidayOf(k)) return "hol";
  const w = dayDow(k);
  return w === 0 ? "sun" : w === 6 ? "sat" : "";
}

/* ---------- 工程表を描く ---------- */
const DW = () => parseFloat(getComputedStyle(document.documentElement).getPropertyValue("--dw"));

/* バーの下の文字（2026-10-08 ユーザー：文字が多いと見づらい → 空白を省く、収まらなければ名字だけ、重ならないように）
   avail＝同じ行の次のバーまでの幅。長い順に試して、収まる最初の書き方にする */
const measureCtx = document.createElement("canvas").getContext("2d");
function textW(t) { measureCtx.font = '12px "Yu Gothic UI", Meiryo, sans-serif'; return measureCtx.measureText(t).width; }
// barLabel の html の幅（2行なら長いほう）
function lblW(html) { return Math.max(...html.split("<br>").map(t => textW(t.replace(/<[^>]*>/g, "").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#39;/g, "'")))); }
const noSpace = n => String(n).replace(/[\s　]+/g, "");
// 名字だけ。社員に同じ名字が2人以上いれば空白を省いた氏名
function shortStaff(n) { const sn = surname(n), list = namesFor("社員"); return list.filter(x => surname(x) === sn).length > 1 ? noSpace(n) : sn; }
/* 2026-11-18 夜 ユーザー：日にちを動かせない工程に印（人が足りない時に、動かせる工程と見分ける）。バー.確定＝true
   工程表＝線に赤い枠・文字の頭に【確定】／人の流れ＝その期間に赤い枠。確定の工程はドラッグで動かさない（小窓では直せる） */
const FIX_TAG = "【確定】";
// 書ききれないときの略：社員1名 作業員3名 → 社1名 作3名（2026-12-19 ユーザー）
const shortPeople = t => t.replace(/(^| )社員(?=\d)/g, "$1社").replace(/(^| )作業員(?=\d)/g, "$1作");
function barLabel(b, avail, ln) {
  const r = barLabel0(b, avail, ln);
  if (b.確定) r.html = r.html.replace(esc(FIX_TAG), `<b class="fx">${FIX_TAG}</b>`);
  return r;
}
function barLabel0(b, avail, ln) {
  const w = (b.確定 ? FIX_TAG : "") + (b.作業 || ""), pl = peopleLabel(b, ln), hl = headLabel(b, ln);
  const fmt = c => [esc(w), esc(c)].filter(Boolean).join(" ");
  const cs = [pl, shortPeople(pl), hl, shortPeople(hl)];   // そのまま → 略す → 社員を省く
  for (const c of cs) if (c && textW([w, c].filter(Boolean).join(" ")) <= avail) return { html: fmt(c), two: false };
  // 1行に入らないときは、人数を2行目へ（2026-10-14 ユーザー：短い工程で人数が消えた）。その工種の行は少し高くなる
  if (pl && w) return { html: esc(w) + "<br>" + esc(cs.find(c => c && textW(c) <= avail) || shortPeople(pl)), two: true };
  return { html: fmt(shortPeople(pl)), two: false };
}
function barTitle(s, b) {
  const ln = s.段.find(l => l.id === b.段);
  let work = 0;
  for (let k = b.開始; k <= b.終了; k = dayAdd(k, 1)) if (barWorks(ln, b, k)) work++;
  return `${nm(s)}／${b.作業 || ""}\n${md(b.開始)}〜${md(b.終了)}（${dayDiff(b.開始, b.終了) + 1}日・うち作業 ${work}日）` +
    (b.確定 ? "\n確定（日にちを動かせない）" : "") + peopleTitle(b, ln) + (b.メモ ? "\n" + b.メモ : "");
}
function peopleTitle(b, ln) {
  const st = staffOwn(b) ? b.社員.length : staffBaseN(b, ln), sOwn = staffOwn(b) || (b.社員数 != null && b.社員数 !== "");
  const w = workersBase(b, ln), vs = vendorsBase(b, ln).filter(v => v.業者 || +v.人数), vOwn = Array.isArray(b.外注) || (isGai(ln) && headOwn(b) !== "");
  const lane = "（工種の人数）";
  return (st ? "\n社員：" + st + "名" + (sOwn ? "" : lane) : "") +
    (stfDays(b).length ? "\n日ごとの社員の人数：" + stfDays(b).map(k => md(k) + " " + (stfOv(b, k) || 0) + "名").join("、") : "") +
    ((b.不在 || []).length ? "\n来ない日：" + b.不在.map(absTxt).join("、") : "") +
    (w ? "\n作業員：" + w + "名" + (workersOwn(b) ? "" : lane) : "") +
    vs.map(v => "\n外注：" + (v.業者 || "外注") + " " + (+v.人数 || 0) + "名" + (vOwn ? "" : lane)).join("") +
    (dayHeads(b).length ? "\n日ごとの" + (isGai(ln) ? "外注" : "作業員") + "の人数：" + dayHeads(b).map(k => md(k) + " " + (fmtHead(b.人数日[k]) || "0名")).join("、") : "");
}

/* 同じ段で日が重なるバー（複数の工種）は、下に行を足して並べる。開始の早い順に、空いている一番上の行へ */
function packLane(bars) {
  const ends = [], pos = {};
  [...bars].sort((a, b) => a.開始.localeCompare(b.開始) || b.終了.localeCompare(a.終了)).forEach(b => {
    let r = ends.findIndex(e => e < b.開始);
    if (r < 0) { r = ends.length; ends.push(""); }
    ends[r] = b.終了; pos[b.id] = r;
  });
  return { pos, rows: Math.max(1, ends.length) };
}

/* 日ごとに変えた人数を、変えた期間だけ 矢印（◀─▶）と吹き出し「12/21〜22 作業員0名」で示す（2026-12-19 ユーザー：期間ごとに人数を並べると
   いつの人数か分かりにくい → 吹き出しと矢印で期間を）。ふだんの人数は工程線の文字にだけ出す。元の工程は1本のままなので編集・移動・保存は従来どおり。
   lblEnd＝工程線の文字の右端、lblBtm＝文字の下端（バーの上から）。文字の右が空いていれば同じ段に、無ければ下の段に置き、工程線まで細い線でつなぐ */
const dspan = (a, z) => a === z ? md(a) : md(a) + "〜" + (a.slice(0, 7) === z.slice(0, 7) ? +z.slice(8) : md(z));
function dailyHeadLayout(b, ln, from, end, dw, avail, lblEnd, lblBtm) {
  const inBar = k => k >= b.開始 && k <= b.終了 && barWorks(ln, b, k);
  if (!dayHeads(b).some(k => inBar(k) && dayOv(b, k) != null) && !stfDays(b).some(k => inBar(k) && stfOv(b, k) != null)) return null;
  const nBase = isGai(ln) ? vendorsBase(b, ln).reduce((n, v) => n + (+v.人数 || 0), 0) : workersBase(b, ln), sBase = staffUsual(b, ln);
  const runs = [];   // 社員（m）・作業員か外注（n）の人数が同じ間を1つに。休みの日をはさんでもつなげる
  for (let k = b.開始; k <= b.終了; k = dayAdd(k, 1)) {
    if (!barWorks(ln, b, k)) continue;
    const n = isGai(ln) ? gaiAt(b, k, ln) : ownAt(b, k, ln), m = stfOv(b, k) ?? sBase, last = runs[runs.length - 1];
    if (last && last.n === n && last.m === m) last.z = k; else runs.push({ a: k, z: k, n, m });
  }
  const chg = runs.filter(r => r.n !== nBase || r.m !== sBase);
  if (!chg.length) return null;
  const a = b.開始 < from ? from : b.開始, names = [...new Set(vendorsBase(b, ln).map(v => v.業者 || "外注"))].join("・");
  const rows = [[[-1e9, lblEnd]]], put = [];
  for (const r of chg) {
    if (r.z < from || r.a > end) continue;
    const ra = r.a < from ? from : r.a, rz = r.z > end ? end : r.z, x = dayDiff(a, ra) * dw, w = (dayDiff(ra, rz) + 1) * dw;
    const who = [r.m !== sBase ? "社員" + r.m + "名" : "", r.n !== nBase ? (isGai(ln) ? names + (vendorsBase(b, ln).length > 1 ? " 計" : " ") : "作業員") + r.n + "名" : ""].filter(Boolean).join(" ");
    const fit = t => { const text = dspan(r.a, r.z) + " " + t;
    const tw = Math.ceil(textW(text) * 1.08) + 14, cx = x + w / 2, left = Math.max(0, Math.min(cx - tw / 2, Math.max(avail, x + w) - tw));
    const lo = Math.min(x, left), hi = Math.max(x + w, left + tw);
    return { text, tw, cx, left, lo, hi, row: rows.findIndex(l => l.every(([p, q]) => hi + 4 <= p || lo >= q + 4)) }; };
    // 略さずに今ある段へ入ればそのまま。入らなければ略してみる。それでも下の段になるなら、工程の幅に収まる限り略さない
    let f = fit(who);
    if (f.row < 0) { const g = fit(shortPeople(who)); if (g.row >= 0 || f.tw > avail) f = g; }
    const { text, tw, cx, left, lo, hi } = f; let row = f.row;
    if (row < 0) { row = rows.length; rows.push([]); }
    rows[row].push([lo, hi]); put.push({ x, w, text, tw, left, row, px: Math.max(8, Math.min(tw - 8, cx - left)) });
  }
  if (!put.length) return { html: "", height: lblBtm };
  const BH = 27, TOP = 11, up = put.some(p => p.row === 0);
  const topOf = r => r === 0 ? TOP : up ? Math.max(TOP + BH, lblBtm) + (r - 1) * BH : lblBtm + 1 + (r - 1) * BH;
  return { height: Math.max(lblBtm, ...put.map(p => topOf(p.row) + BH)) + 2, html: put.map(p => { const t = topOf(p.row);
    return `<span class="hp-mark" style="left:${p.x}px;width:${p.w}px"></span>` +
      (p.row ? `<span class="hp-ext" style="left:${p.x}px;width:${p.w}px;height:${t - 9 + 7}px"></span>` : "") +
      `<span class="hp-arw" style="left:${p.x}px;width:${p.w}px;top:${t}px"></span>` +
      `<span class="hp-box" style="left:${p.left}px;width:${p.tw}px;top:${t + 10}px;--px:${p.px}px">${esc(p.text)}</span>`; }).join("") };
}
/* 現場のたたみ（その人のブラウザだけに覚える） */
const FOLD_KEY = "kotei_fold";
let folded = new Set();
try { folded = new Set(JSON.parse(localStorage.getItem(FOLD_KEY)) || []); } catch (e) { }
function setFold(ids, on) {
  ids.forEach(id => on ? folded.add(id) : folded.delete(id));
  try { localStorage.setItem(FOLD_KEY, JSON.stringify([...folded])); } catch (e) { }
  render();
}
// たたんだ現場の帯：工事のある日をつないだ期間
function spansOf(s, from, end) {
  const ks = new Set();
  s.バー.forEach(b => { for (let k = b.開始 < from ? from : b.開始; k <= b.終了 && k <= end; k = dayAdd(k, 1)) ks.add(k); });
  const out = [];
  [...ks].sort().forEach(k => { const last = out[out.length - 1]; if (last && dayAdd(last.z, 1) === k) last.z = k; else out.push({ a: k, z: k }); });
  return out;
}

/* 1日の幅を画面の幅に合わせる（2026-10-30 ユーザー：1か月にすると右に余白ができる）。
   表示の長さが短いほど広く、長くて入りきらないときは 14px まで細くして、それでも入らなければ横にスクロール。
   印刷の間（S.print）は印刷の側（fitChart）が決めるので触らない */
const MIN_DW = 14, BASE_DW = 24;
function leftWidth() {
  const cs = getComputedStyle(document.documentElement);
  return (parseFloat(cs.getPropertyValue("--sw")) + parseFloat(cs.getPropertyValue("--lw"))) * (parseFloat(cs.getPropertyValue("--lz")) || 1);
}
function fitDayWidth(n) {
  const w = $("wrap");
  if (S.print || !w || !w.clientWidth) return;
  const avail = w.clientWidth / ZOOM - leftWidth() - 2;
  const dw = Math.max(MIN_DW, Math.floor(avail / n * 100) / 100);
  root.setProperty("--dw", dw + "px");
  $("chart").classList.toggle("narrow", dw < 20);
  $("chart").classList.toggle("wide", dw >= 60);
}
function fitFlowWidth(n) {
  const w = $("flow");
  if (S.print || !w || !w.clientWidth) return;
  const nameW = (w.querySelector("thead th.nm") || {}).offsetWidth || 130;
  const avail = w.clientWidth / ZOOM - nameW - 4;
  root.setProperty("--fw", Math.max(46, Math.floor(avail / n)) + "px");
}
/* 工種名の右に延べ日数（2026-12-19 ユーザー）。表示している期間ではなく、その工種の工程線ぜんぶの作業日数を足す（休工日・会社の休みは数えない。
   同じ日に2本あれば2日）。自分の工程線が無い親の工種は、下位の工種の計 */
function laneDaySum(s, ids) {
  let n = 0, bars = 0; const days = new Set();
  for (const b of s.バー) {
    if (!ids.has(b.段)) continue;
    const ln = s.段.find(l => l.id === b.段); bars++;
    for (let k = b.開始; k <= b.終了; k = dayAdd(k, 1)) if (barWorks(ln, b, k)) { n++; days.add(k); }
  }
  return { n, bars, real: days.size };
}
function laneDaysHtml(s, ln, nk) {
  let d = laneDaySum(s, new Set([ln.id])), kids = false;
  if (!d.bars && nk) { d = laneDaySum(s, laneBlockIds(s.段, ln.id)); kids = true; }
  if (!d.bars) return "";
  const tip = `延べ ${d.n}日${kids ? "（下位の工種の計）" : ""}\n全部の期間の工程 ${d.bars}本の作業日数（休工日は数えない）` + (d.real !== d.n ? `\n同じ日の重なりを除くと ${d.real}日` : "");
  return `<span class="ldays" title="${esc(tip)}">${d.n}日</span>`;
}
let fitTimer = null;
window.addEventListener("resize", () => { clearTimeout(fitTimer); fitTimer = setTimeout(() => { if (!S.print) render(); }, 150); });

function renderChart() {
  const { from, end, days } = range();
  fitDayWidth(days.length);
  const dw = DW(), rh = parseFloat(getComputedStyle(document.documentElement).getPropertyValue("--rh"));
  const width = days.length * dw;
  const h = [];
  // 見出し：月・日・曜
  h.push(`<div class="hrow m"><div class="corner">${esc(from.slice(0, 4))}年 <button type="button" class="sub small fold" data-fold="all">▸ 全部たたむ</button><button type="button" class="sub small fold" data-fold="none">▾ 全部ひらく</button></div>` +
    days.map((k, i) => { const m = k.endsWith("-01") || (i === 0 && +k.slice(8) < 25); return `<div class="hd ${m ? "mon" : ""}${monCls(k)}">${m ? (+k.slice(5, 7)) + "月" : ""}</div>`; }).join("") + "</div>");
  h.push(`<div class="hrow d"><div class="corner"></div>` +
    days.map(k => `<div class="hd ${dayClass(k)}" data-day="${k}" title="${esc((holidayOf(k) ? holidayOf(k) + "\n" : "") + "押すと会社の休みにする／戻す")}">${+k.slice(8)}</div>`).join("") + "</div>");
  h.push(`<div class="hrow w"><div class="corner">現場／工種</div>` +
    days.map(k => `<div class="hd ${dayClass(k)}" data-day="${k}" title="${esc((holidayOf(k) ? holidayOf(k) + "\n" : "") + "押すと会社の休みにする／戻す")}">${isRest(k) ? "休" : WD[dayDow(k)]}</div>`).join("") + "</div>");
  // 本体
  h.push(`<div id="body">`);
  const left = `calc((var(--sw) + var(--lw)) * var(--lz, 1))`;
  days.forEach((k, i) => { const c = dayClass(k); if (c) h.push(`<div class="col ${c}" style="left:calc(${left} + ${i * dw}px)"></div>`); });
  for (const s of shownSites()) {
    const fold = folded.has(s.id);
    h.push(`<div class="site ${fold ? "folded" : ""} ${s.完了 ? "done" : ""}" data-site="${esc(s.id)}"><div class="sname" data-act="site"><span class="tg" title="${fold ? "ひらく" : "たたむ"}">${fold ? "▸" : "▾"}</span>${s.完了 ? '<span class="donemark">完了</span>' : ""}${esc(nm(s))}` +
      (fold ? "" : (s.コード ? `<span class="code">${esc(s.コード)}</span>` : "") + (s.担当 ? `<span class="tanto">担当 ${esc(s.担当)}</span>` : "")) + `</div><div class="lanes">`);
    if (fold) {
      // たたんだ現場：1行に、工事のある期間だけを帯で出す
      const inR = s.バー.filter(b => b.終了 >= from && b.開始 <= end);
      const works = [...new Set(inR.map(b => b.作業).filter(Boolean))];
      h.push(`<div class="lane"><div class="llab" data-act="fold" title="押すとひらく">${inR.length ? works.length + "工種" : "―"}</div><div class="track sum" style="width:${width}px">`);
      for (const p of spansOf(s, from, end)) {
        const x = dayDiff(from, p.a) * dw, w = (dayDiff(p.a, p.z) + 1) * dw;
        h.push(`<div class="bar sumbar" data-act="fold" style="left:${x}px;width:${w}px" title="${esc(md(p.a) + "〜" + md(p.z) + "\n" + works.join("・") + "\n押すとひらく")}">${esc(works.join("・"))}</div>`);
      }
      h.push(`</div></div>`);
    } else { const T = treeInfo(s.段); for (const ln of visibleLanes(s)) {
      if (ln === DONE_ROW) {
        // 完了した工種をたたんだ行（押すと出す／たたむ。その人のブラウザに覚える）
        const T0 = treeInfo(s.段), n = T0.order.filter(l => laneDoneTree(T0, l)).length, open = showLanes.has(s.id);
        h.push(`<div class="lane donerow"><div class="llab" data-act="donelanes" title="${open ? "完了した工種をたたむ" : "完了した工種を出す"}">${open ? "▾" : "▸"} 完了 ${n}工種</div><div class="track sum" style="width:${width}px" data-act="donelanes"></div></div>`);
        continue;
      }
      const bars = s.バー.filter(b => b.段 === ln.id && b.終了 >= from && b.開始 <= end);
      const dep = T.depth[ln.id] || 0, nk = (T.kids[ln.id] || []).length;
      const ldata = `data-lane="${esc(ln.id)}" data-par="${esc(T.parent[ln.id] || "")}" data-dep="${dep}"`;
      const handle = `<span class="lhandle" title="つかんで上下に動かすと順番を入れ替え（下位の工種も一緒に動く）">⠿</span>`;
      if (laneFold.has(ln.id) && !nk) {
        // たたんだ工種：細い1行に色の線だけ（押すとひらく）
        h.push(`<div class="lane lfold" ${ldata}><div class="llab ${isNight(ln) ? "night" : ""} ${ln.完了 ? "ldone" : ""}" data-act="lanefold" title="押すとひらく" style="--ind:${dep}">${handle}<span class="ltg">▸</span><span class="lnm">${esc(laneName(ln))}</span>${laneDaysHtml(s, ln, nk)}</div><div class="track sum" data-act="lanefold" style="width:${width}px">` +
          bars.map(b => { const a = b.開始 < from ? from : b.開始, z = b.終了 > end ? end : b.終了; return `<div class="lfbar" style="left:${dayDiff(from, a) * dw}px;width:${(dayDiff(a, z) + 1) * dw}px;background:${laneCol(ln)}" title="${esc(barTitle(s, b))}"></div>`; }).join("") + `</div></div>`);
        continue;
      }
      const { pos, rows } = packLane(bars);
      // 文字に使える幅：同じ行で次に始まるバーの手前まで（無ければ表の右端まで）
      // 右に入りきらず左が空いているときは、文字を右寄せにして左へ伸ばす（2026-10-19 ユーザー：1日の工程で文字が「鉄...」と切れた）
      const avail = {}, lbl = {}, rAl = {}, used = {}, daily = {}, rightAvail = {};
      for (const b of [...bars].sort((p, q) => p.開始.localeCompare(q.開始))) {
        const a = b.開始 < from ? from : b.開始, x = dayDiff(from, a) * dw;
        const next = bars.filter(o => o !== b && pos[o.id] === pos[b.id] && o.開始 > b.開始).map(o => o.開始).sort()[0];
        avail[b.id] = Math.max(dw, (next ? dayDiff(a, next) : dayDiff(a, end) + 1) * dw - 6);
        rightAvail[b.id] = avail[b.id];
        lbl[b.id] = barLabel(b, avail[b.id], ln);
        used[b.id] = x + Math.max((dayDiff(a, b.終了 > end ? end : b.終了) + 1) * dw, lblW(lbl[b.id].html));
        if (lblW(barLabel(b, 1e9, ln).html) <= avail[b.id]) continue;
        // 同じ行の前のバー（帯と文字）の右端から、このバーの頭までが左の空き
        const prev = bars.filter(o => o !== b && pos[o.id] === pos[b.id] && o.開始 < b.開始 && used[o.id] != null).map(o => used[o.id]);
        const left = x - (prev.length ? Math.max(...prev) + 6 : 0);
        if (left < 12) continue;
        rAl[b.id] = avail[b.id] - 5;  // 文字の右端（バーの左から）。次の文字と少し離す
        avail[b.id] += left;
        lbl[b.id] = barLabel(b, avail[b.id], ln);
        used[b.id] = x + rAl[b.id];
      }
      // 日ごとに変えた人数：工程線の文字はふだんの人数、変えた期間は矢印と吹き出し
      for (const b of bars) {
        const d0 = dailyHeadLayout(b, ln, from, end, dw, rightAvail[b.id], 0, 0);
        if (!d0) continue;
        avail[b.id] = rightAvail[b.id];
        lbl[b.id] = barLabel({ ...b, _dailyDisplay: true }, avail[b.id], ln);
        daily[b.id] = dailyHeadLayout(b, ln, from, end, dw, avail[b.id], Math.min(avail[b.id], lblW(lbl[b.id].html)) + 4, lbl[b.id].two ? 40 : 26);
        delete rAl[b.id];
      }
      const lrh = Math.max(bars.some(b => lbl[b.id].two) ? rh + 14 : rh,
        ...Object.values(daily).map(d => d.height + Math.max(3, (rh - 26) / 2)));
      const kf = nk && laneFold.has(ln.id);
      /* 親をたたんだときは、下位の工種の工程線を親の行の下に細い線で出す（2026-11-11 ユーザー指定）。押すと下位をひらく */
      let kidH = 0, kidHtml = "";
      if (kf) {
        const desc = laneBlockIds(s.段, ln.id); desc.delete(ln.id);
        const kb = s.バー.filter(b => desc.has(b.段) && b.終了 >= from && b.開始 <= end);
        if (kb.length) {
          // 親に自分の工程線が無ければ、行の真ん中に出して行を高くしない
          const kp = packLane(kb), need = kp.rows * 7 + 4, own = bars.length > 0;
          const base = own ? rows * lrh : Math.max(2, (lrh - kp.rows * 7) / 2) - 1;
          kidH = own ? need : Math.max(0, need - lrh);
          kidHtml = kb.map(b => {
            const a = b.開始 < from ? from : b.開始, z = b.終了 > end ? end : b.終了, kl = s.段.find(l => l.id === b.段);
            return `<div class="lfbar kidbar" data-act="lanefold" style="left:${dayDiff(from, a) * dw}px;width:${(dayDiff(a, z) + 1) * dw}px;top:${base + 1 + kp.pos[b.id] * 7}px;background:${laneCol(kl)}" ` +
              `title="${esc((kl ? laneWork(kl) || laneName(kl) : "") + "\n" + barTitle(s, b) + "\n押すと下位の工種をひらく")}"></div>`;
          }).join("");
        }
      }
      h.push(`<div class="lane ${nk ? "lparent" : ""}" ${ldata} style="height:${rows * lrh + kidH}px;${lrh !== rh ? `--rh:${lrh}px` : ""}"><div class="llab ${isNight(ln) ? "night" : ""} ${ln.完了 ? "ldone" : ""}" data-act="site" style="--ind:${dep}" title="${esc(laneName(ln) + "\n" + laneRuleText(ln) + (ln.完了 ? "\n完了した工種" : "") + (nk ? "\n下位の工種 " + nk + "つ" : ""))}">${handle}` +
        `<span class="ltg" data-act="lanefold" title="${nk ? (kf ? "下位の工種を出す" : "下位の工種をたたむ") : "この工種をたたむ"}">${kf ? "▸" : "▾"}</span><span class="lnm">${esc(dep && laneKubun(ln) === laneKubun(s.段.find(l => l.id === T.parent[ln.id])) ? laneWork(ln) || laneName(ln) : laneName(ln))}${kf ? `<small class="kn">（${nk}）</small>` : ""}</span>${laneDaysHtml(s, ln, nk)}</div><div class="track" data-site="${esc(s.id)}" data-lane="${esc(ln.id)}" style="width:${width}px">` + kidHtml);
      // 工種の休みの日（土曜休みなど）の斜線はやめた（2026-10-13 ユーザー：斜線は日付を押した会社の休みの列だけ）。バーの中の白抜きは残す
      for (const b of bars) {
        const a = b.開始 < from ? from : b.開始, z = b.終了 > end ? end : b.終了;
        const x = dayDiff(from, a) * dw, w = (dayDiff(a, z) + 1) * dw;
        // 1本のバーの中で、その段が休む日は白く抜いて細い線でつなぐ（「8〜23日、この日とこの日は休み」を1本で書けるように）
        const gaps = [];
        for (let k = a, i = 0; k <= z; k = dayAdd(k, 1), i++) {
          if (barWorks(ln, b, k)) continue;
          const g = gaps[gaps.length - 1];
          if (g && g.i + g.n === i) g.n++; else gaps.push({ i, n: 1 });
        }
        h.push(`<div class="bar ${isLight(b.色) ? "dark" : ""} ${b.id === selBar ? "sel" : ""} ${b.確定 ? "fixed" : ""} ${b.開始 < from ? "cut-l" : ""} ${b.終了 > end ? "cut-r" : ""}" data-bar="${esc(b.id)}" ` +
          `style="left:${x}px;top:${pos[b.id] * lrh + Math.max(3, (rh - 26) / 2)}px;width:${w}px;--bc:${laneCol(ln)}" title="${esc(barTitle(s, b))}">` +
          `<span class="stripe"></span>` +
          (daily[b.id] ? daily[b.id].html : "") +
          gaps.map(g => `<span class="gap" style="left:${g.i * dw}px;width:${g.n * dw}px"></span>`).join("") +
          `<span class="h l"></span><span class="lbl ${lbl[b.id].two ? "two" : ""}" style="max-width:${avail[b.id]}px${rAl[b.id] ? `;left:auto;right:${w - rAl[b.id]}px;text-align:right` : ""}">${lbl[b.id].html}</span><span class="h r"></span></div>`);
      }
      h.push(`</div></div>`);
    } }
    h.push(`</div></div>`);
  }
  h.push(`</div><div class="addsite"><button id="bAddSite" class="sub">＋ 現場を追加</button></div>`);
  const hidden = sites().length - shownSites().length;
  if (hidden) h.push(`<div class="addsite note">完了した現場 ${hidden} 件を隠しています（上の「完了も出す」で表示）</div>`);
  if (showLabor && !S.print) h.push(laborFoot(from, end, days));
  $("chart").innerHTML = h.join("");
  fitLaneWidth();
  calibrateLeft();
  $("bAddSite").onclick = () => openSite(null);
}

/* 完了した工種（2026-10-13 ユーザー：工種が増えすぎないよう、終わった工種はたたんで見えなくしたい）
   段.完了＝true（全員で共有）。工程表では隠して、現場の一番下に「▸ 完了 n工種」の細い行を出す。押すとその現場だけ出す（kotei_showLanes）。
   人の流れ・一覧は完了の工種も数える（事実なので） */
const DONE_ROW = {};
let showLanes = new Set();
try { showLanes = new Set(JSON.parse(localStorage.getItem("kotei_showLanes")) || []); } catch (e) { }
// 親が完了なら下位も完了とみなす。親をたたんでいれば下位は出さない（2026-11-11）
const laneDoneTree = (T, l) => !!l.完了 || T.anc(l.id).some(id => (T.order.find(x => x.id === id) || {}).完了);
function visibleLanes(s) {
  const T = treeInfo(s.段);
  const done = T.order.filter(l => laneDoneTree(T, l));
  const live = T.order.filter(l => (showLanes.has(s.id) || !laneDoneTree(T, l)) && !T.anc(l.id).some(id => laneFold.has(id)));
  return done.length ? [...live, DONE_ROW] : live;
}
/* 工種を1つずつたたむ／ひらく（2026-10-13 ユーザー指定）。その人のブラウザだけに覚える（kotei_laneFold）。工種名の左の ▾／▸ */
let laneFold = new Set();
try { laneFold = new Set(JSON.parse(localStorage.getItem("kotei_laneFold")) || []); } catch (e) { }
function toggleLaneFold(id) {
  if (!id) return;
  laneFold.has(id) ? laneFold.delete(id) : laneFold.add(id);
  try { localStorage.setItem("kotei_laneFold", JSON.stringify([...laneFold])); } catch (e) { }
  render();
}
function toggleShowLanes(id) {
  showLanes.has(id) ? showLanes.delete(id) : showLanes.add(id);
  try { localStorage.setItem("kotei_showLanes", JSON.stringify([...showLanes])); } catch (e) { }
  render();
}
function setLaneDone(siteId, laneId, on) {
  mutate(fileOfSite(siteId), doc => { const l = doc.段.find(x => x.id === laneId); if (l) { if (on) l.完了 = true; else delete l.完了; } });
}
// 終わった工種：バーがあって、どのバーも今日より前に終わっている
const laneFinished = (s, l) => { const bs = s.バー.filter(b => b.段 === l.id); return bs.length > 0 && bs.every(b => b.終了 < todayKey()); };

/* 工種名の列：いちばん長い工種名が収まる幅にする（2026-10-13 ユーザー指定）。狭すぎ・広すぎは 56〜280px で止める */
function fitLaneWidth() {
  let w = 0;
  document.querySelectorAll("#chart .llab").forEach(el => {
    measureCtx.font = (el.classList.contains("night") || el.parentElement.classList.contains("lparent") ? "bold " : "") + '13px "Yu Gothic UI", Meiryo, sans-serif';
    const t = el.querySelector(".lnm"), dy = el.querySelector(".ldays"), ind = (+el.style.getPropertyValue("--ind") || 0) * 12;
    w = Math.max(w, measureCtx.measureText((t || el).textContent).width + (t ? ind + 40 : 0) + (dy ? measureCtx.measureText(dy.textContent).width + 10 : 0));   // ハンドル・たたむボタン・字下げの分
  });
  $("chart").style.setProperty("--lw", Math.min(360, Math.max(56, Math.ceil(w) + 12)) + "px");
}

/* ---------- 一覧 ---------- */
/* 列ごとの並べ替え（2026-12-19 ユーザー）。見出しを押すたびに 昇順 → 降順 → もとの順（開始日順）。空の欄はどちらの向きでも最後。
   自分の画面だけに覚える（kotei_listSort）。印刷も同じ並び */
const LIST_COLS = [["site", "現場", r => nm(r.s)], ["lane", "段", r => r.ln ? laneName(r.ln) : ""], ["work", "作業", r => r.b.作業 || ""],
  ["from", "開始", r => r.b.開始], ["to", "終了", r => r.b.終了], ["days", "日数", r => dayDiff(r.b.開始, r.b.終了) + 1],
  ["staff", "社員", r => (staffOwn(r.b) ? r.b.社員.length : staffBaseN(r.b, r.ln)) || ""], ...(SHOW_EMP ? [["emp", "従業員", r => (r.b.従業員 || []).join("・")]] : []),
  ["head", "作業員・外注", r => workersBase(r.b, r.ln) + vendorsBase(r.b, r.ln).reduce((a, v) => a + (+v.人数 || 0), 0) || ""],
  ["memo", "メモ", r => r.b.メモ || ""], ["upd", "更新", r => (r.b.更新 && r.b.更新.だれ) || ""]];
let listSort = null;   // { key, dir: 1 | -1 }
try { const v = JSON.parse(localStorage.getItem("kotei_listSort")); if (v && LIST_COLS.some(c => c[0] === v.key)) listSort = { key: v.key, dir: v.dir === -1 ? -1 : 1 }; } catch (e) { }
/* フィルタ（2026-12-19 ユーザー：現場別・業者別等）。組み合わせは「かつ」。候補は、ほかのフィルタで残る工程にあるものだけ（件数付き）。
   絞ったことを忘れて「工程が無い」とならないよう、覚えない（開き直すと全部出る）。値は [キー, 表示名] の並び */
const LIST_NOVEN = "\u0000none";
const LIST_FILTERS = { site: ["現場", r => [[r.s.id, nm(r.s)]]],
  ven: ["業者", r => { const v = vendorsBase(r.b, r.ln).filter(x => x.業者 || +x.人数).map(x => String(x.業者 || "").trim() || "業者名なし"); return v.length ? v.map(n => [venKey(n), n]) : [[LIST_NOVEN, "（外注なし）"]]; }],
  tanto: ["担当", r => r.s.担当 ? [[nk(r.s.担当), r.s.担当]] : [[LIST_NOVEN, "（担当なし）"]]],
  work: ["工種", r => { const w = laneWork(r.ln); return w ? [[venKey(w), w]] : [[LIST_NOVEN, "（工種名なし）"]]; }],
  kubun: ["昼夜", r => [[laneKubun(r.ln), laneKubun(r.ln)]]] };
let listFil = {};   // { site: キー, … }
const listFilOk = (r, skip) => Object.entries(listFil).every(([f, v]) => f === skip || LIST_FILTERS[f][1](r).some(([k]) => k === v));
function listFilterUi(rows) {
  document.querySelectorAll("#listFilters select").forEach(sel => {
    const f = sel.dataset.f, [label, get] = LIST_FILTERS[f], cur = listFil[f], m = new Map();
    for (const r of rows) if (listFilOk(r, f)) for (const [k, t] of new Map(get(r))) { const o = m.get(k) || { t, n: 0 }; o.n++; m.set(k, o); }
    if (cur != null && !m.has(cur)) m.set(cur, { t: sel.dataset.txt || "", n: 0 });   // 期間を変えて0件になっても、選んだものは残す
    const ops = [...m].sort((a, b) => (a[0] === LIST_NOVEN) - (b[0] === LIST_NOVEN) || a[1].t.localeCompare(b[1].t, "ja", { numeric: true }));
    const html = `<option value="">${label}：すべて</option>` + ops.map(([k, o]) => `<option value="${esc(k === LIST_NOVEN ? "-none-" : "=" + k)}">${label}：${esc(o.t)}（${o.n}）</option>`).join("");
    if (sel._html !== html) { sel.innerHTML = html; sel._html = html; }   // 選んでいる途中で作り直さない
    sel.value = cur == null ? "" : cur === LIST_NOVEN ? "-none-" : "=" + cur;
    if (cur != null) sel.dataset.txt = m.get(cur).t;
    sel.classList.toggle("on", cur != null);
  });
  $("bListClear").hidden = !Object.keys(listFil).length;
}
const listFilText = () => Object.keys(listFil).map(f => LIST_FILTERS[f][0] + "：" + (document.querySelector(`#listFilters [data-f=${f}]`).dataset.txt || "")).join("・");
$("listFilters").addEventListener("change", e => {
  const f = e.target.dataset.f, v = e.target.value; if (!f) return;
  if (v) listFil[f] = v === "-none-" ? LIST_NOVEN : v.slice(1); else delete listFil[f];
  renderList();
});
$("bListClear").onclick = () => { listFil = {}; renderList(); };
function sortListBy(key) {
  listSort = !listSort || listSort.key !== key ? { key, dir: 1 } : listSort.dir === 1 ? { key, dir: -1 } : null;
  try { localStorage.setItem("kotei_listSort", JSON.stringify(listSort)); } catch (e) { }
  renderList();
}
function renderList() {
  const { from, end } = range();
  const only = $("inListRange").checked, q = $("inListQ").value.trim();
  const pool = [];
  for (const s of shownSites()) for (const b of s.バー) {
    if (only && (b.終了 < from || b.開始 > end)) continue;
    const ln = s.段.find(l => l.id === b.段);
    const text = [nm(s), officialOf(s), ln && laneName(ln), b.作業, staffBase(b, ln).join(" "), (b.従業員 || []).join(" "), b.メモ].join(" ");
    if (q && !q.split(/\s+/).every(w => text.includes(w))) continue;
    pool.push({ s, b, ln });
  }
  listFilterUi(pool);
  const rows = pool.filter(r => listFilOk(r));
  rows.sort((x, y) => x.b.開始.localeCompare(y.b.開始) || (x.s.並び ?? 0) - (y.s.並び ?? 0));
  if (listSort) {
    const get = LIST_COLS.find(c => c[0] === listSort.key)[2], v = new Map(rows.map(r => [r, get(r)]));
    rows.sort((x, y) => { const a = v.get(x), b = v.get(y);   // 同じ値は開始日順のまま（安定な並べ替え）
      if (a === "" || b === "") return (a === "") - (b === "");
      return listSort.dir * (typeof a === "number" ? a - b : a.localeCompare(b, "ja", { numeric: true })); });
  }
  const tot = rows.reduce((a, r) => a + (dayDiff(r.b.開始, r.b.終了) + 1), 0);
  $("list").innerHTML = `<table><tr>${LIST_COLS.map(([k, t]) => { const on = listSort && listSort.key === k; return `<th data-sort="${k}" class="${on ? "on" : ""}" title="押すと並べ替え（昇順 → 降順 → もとの開始日順）">${t}<i>${on ? (listSort.dir === 1 ? "▲" : "▼") : "↕"}</i></th>`; }).join("")}</tr>` +
    rows.map(({ s, b, ln }) => `<tr class="r" data-site="${esc(s.id)}" data-bar="${esc(b.id)}"><td>${esc(nm(s))}</td><td>${esc(ln ? laneName(ln) : "")}</td>` +
      `<td><span class="chip" style="background:${laneCol(ln)}"></span>${esc(b.作業)}</td><td>${md(b.開始)}（${WD[dayDow(b.開始)]}）</td><td>${md(b.終了)}（${WD[dayDow(b.終了)]}）</td>` +
      `<td class="n">${dayDiff(b.開始, b.終了) + 1}</td><td>${esc(staffLabel(b, ln))}${(b.不在 || []).length ? `<small class="note" title="${esc(b.不在.map(absTxt).join("\n"))}">（来ない日あり）</small>` : ""}</td>${SHOW_EMP ? `<td>${esc((b.従業員 || []).join("・"))}</td>` : ""}<td class="n">${esc(headLabel(b, ln))}</td>` +
      `<td>${esc(b.メモ)}</td><td class="note">${esc(b.更新 ? b.更新.だれ : "")}</td></tr>`).join("") +
    `</table><p class="note">${rows.length} 件（のべ ${tot} 日）${rows.length < pool.length ? `　絞り込み中（全部で ${pool.length} 件）` : ""}</p>`;
}

/* ---------- 人の流れ ----------
   2026-11-11 ユーザー：工事部会資料（PDF）のように、現場ごとに 工程の流れ と 労務人数（従業員／社員）を出し、
   最下行に全体の労務人数（従業員／社員）。従業員 10名・社員 7名 の中でやりくりするので、その人数を超えた日は赤。
   外注の人数は出さない（工程線は外注の工種も出す）。
   - 人数枠は 休日.json の 人数枠：{ 従業員, 社員 }（全員で共有。無ければ 10・7）。最下行の「〇名」を押して変える。
   - 「作業の無い現場も出す」：表示している期間に作業する日が1日も無い現場は、ふだんは出さない（kotei_flowIdle）。
   - 「社員の行き先も出す」：前の版の 社員×日 の表を下に出す（2現場以上の日は赤。kotei_flowPeople）。
   - 最下行の合計は、隠している現場（完了・現場の絞り込み・作業の無い現場）も数える（人のやりくりは全部の現場で決まるため） */
const shortOf = nm;
const isNight = ln => laneKubun(ln) === "夜";
const CAP_DEF = { 従業員: 10, 社員: 7 };
function capOf() {
  const f = S.files[REST_FILE], c = (f && f.doc && f.doc.人数枠) || {};
  return { 従業員: +c.従業員 > 0 ? +c.従業員 : CAP_DEF.従業員, 社員: +c.社員 > 0 ? +c.社員 : CAP_DEF.社員 };
}
function setCap(field) {
  const t = prompt(`${field}の人数（この人数を超えた日は赤くなります。全員で共有）`, capOf()[field]);
  if (t == null) return;
  const n = parseInt(String(t).replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0)), 10);
  if (!(n > 0)) { toast("1 以上の数を入れてください"); return; }
  if (!S.files[REST_FILE]) S.files[REST_FILE] = { doc: { 休み: [] }, eTag: null, pending: [], saving: false, timer: null, err: null };
  mutate(REST_FILE, d => { d.人数枠 = Object.assign({}, d.人数枠 || {}, { [field]: n }); });
  toast(`${field}の人数を ${n}名 にしました`);
}
let flowIdle = false, flowPeople = false, flowLanes = false;   // flowLanes：工種ごとに行を分ける（ふだんは1現場1行）
try { flowIdle = localStorage.getItem("kotei_flowIdle") === "1"; flowPeople = localStorage.getItem("kotei_flowPeople") === "1"; flowLanes = localStorage.getItem("kotei_flowLanes") === "1"; } catch (e) { }
// 現場の 元請（マスタの現場から。コード → 略称 → 名前 の順で探す）
function masterOf(s) {
  const L = M().現場 || [];
  return (s.コード && L.find(x => x.コード && String(x.コード) === String(s.コード))) || L.find(x => x.略称 && x.略称 === nm(s)) || L.find(x => x.名前 === nm(s)) || null;
}
// 現場の昼夜（自社・外注を問わず、完了していない工種の区分から）
function siteKubun(s) {
  const ks = new Set(s.段.filter(l => !l.完了).map(laneKubun));
  return ks.size === 2 ? "昼夜" : ks.has("夜") ? "夜間" : ks.size ? "昼間" : "";
}

/* 2026-11-18 夜 ユーザー：人の流れの最下行（従業員・社員・合計）を工程表の下にも。画面の下に固定。
   上の「労務人数を出す」で出す／隠す（自分の画面だけ kotei_labor）。工程表の印刷には出さない。
   数え方は人の流れと同じ（全部の現場。隠している現場も数える） */
let showLabor = true;
try { showLabor = localStorage.getItem("kotei_labor") !== "0"; } catch (e) { }
function laborAt(from, end) {
  const at = {};
  for (const s of sites()) for (const b of s.バー) {
    if (b.終了 < from || b.開始 > end) continue;
    const ln = s.段.find(l => l.id === b.段);
    for (let k = b.開始 < from ? from : b.開始; k <= b.終了 && k <= end; k = dayAdd(k, 1)) if (barWorks(ln, b, k)) (at[k] = at[k] || []).push({ s, b, ln });
  }
  return at;
}
const workerCount = (entries, k) => entries.reduce((sum, { b, ln }) => sum + ownAt(b, k, ln), 0);
function laborFoot(from, end, days) {
  const at = laborAt(from, end), cap = capOf(), capAll = cap.従業員 + cap.社員;
  const emp = k => workerCount(at[k] || [], k), stf = k => staffCount(at[k] || [], k);
  const row = (cls, label, count, max, field) => {
    const heading = field ? `<button type="button" aria-haspopup="dialog">${label} ▸</button>` : label;
    return `<div class="hrow lf ${cls}"${field ? ` data-labor="${field}"` : ""}><div class="corner" title="全部の現場の合計（隠している現場も含む）。人数枠を超えた日は赤">${heading}</div>` +
      days.map(k => {
        const v = count(k);
        const tip = hmd(k) + " " + label + " " + v + "名" + (field ? "（押すとこの日の現場別内訳）" : "");
        return `<div class="hd lfn ${dayClass(k)}${v > max ? " over" : ""}"${field ? ` data-labor-date="${k}"` : ""} title="${esc(tip)}">${v || ""}</div>`;
      }).join("") + `</div>`;
  };
  return `<div class="lfoot">` + row("", `労務人数（従業員 ${cap.従業員}名）`, emp, cap.従業員, "従業員") + row("", `労務人数（社員 ${cap.社員}名）`, stf, cap.社員, "社員") +
    row("sum", `労務人数 合計（${capAll}名）`, k => emp(k) + stf(k), capAll) + `</div>`;
}
function drawLaborDetail() {
  const date = $("laborDate"), k = date.value;
  if (!k || !date.validity.valid) {
    $("laborDetail").textContent = "工程表の表示期間内の日付を選んでください。";
    return;
  }
  const entries = laborAt(k, k)[k] || [], bySite = new Map();
  for (const entry of entries) {
    if (!bySite.has(entry.s)) bySite.set(entry.s, []);
    bySite.get(entry.s).push(entry);
  }
  let staffSubtotal = 0;
  const rows = sortSites([...bySite.keys()]).map(s => {
    const siteEntries = bySite.get(s);
    const workers = workerCount(siteEntries, k), staff = staffCount(siteEntries, k);
    staffSubtotal += staff;
    return workers || staff ? `<tr><th scope="row">${esc(nm(s))}</th><td>${esc(s.コード || "")}</td><td>${workers}名</td><td>${staff}名</td></tr>` : "";
  }).join("");
  const workersTotal = workerCount(entries, k), staffTotal = staffCount(entries, k);
  const duplicate = staffSubtotal - staffTotal;
  $("laborDetail").innerHTML = `<table class="labor-detail">
    <thead><tr><th scope="col">現場</th><th scope="col">工事コード</th><th scope="col">従業員</th><th scope="col">社員</th></tr></thead>
    <tbody>${rows || '<tr><td colspan="4">この日の該当現場はありません。</td></tr>'}</tbody>
    <tfoot>${duplicate ? `<tr><th scope="row" colspan="2">現場別の合計</th><td>${workersTotal}名</td><td>${staffSubtotal}名</td></tr>
      <tr><th scope="row" colspan="2">同じ社員の現場間重複</th><td></td><td>−${duplicate}名</td></tr>` : ""}
      <tr><th scope="row" colspan="2">全体の労務人数</th><td>${workersTotal}名</td><td>${staffTotal}名</td></tr></tfoot>
  </table>`;
}
function openLaborDetail(k) {
  const dialog = $("dLabor");
  if (!dialog) return;
  const { from, end } = range(), today = todayKey(), date = $("laborDate");
  date.min = from; date.max = end;
  date.value = k || (from <= today && today <= end ? today : from);
  drawLaborDetail();
  $("laborDetailBody").scrollTop = 0;
  openDlg(dialog);
}
$("laborDate")?.addEventListener("change", drawLaborDetail);
function renderFlow() {
  const { from, end, days } = range();
  // 日ごとに、その日に作業する工程（バー）を集める（全部の現場）
  const at = laborAt(from, end);
  const working = new Set(Object.values(at).flat().map(x => x.s.id));
  const all = shownSites(), list = S.print || flowIdle ? all : all.filter(s => working.has(s.id));
  const cap = capOf();
  const empAt = (k, f) => workerCount((at[k] || []).filter(f), k);
  const stfAt = (k, f) => staffCount((at[k] || []).filter(f), k);   // 名前のある人（来ない日・代わりを入れて）＋工種の社員数

  const head = `<thead><tr><th class="nm corner" colspan="2" rowspan="2"><span>月日</span><span>工種</span></th>` +
    days.map(k => `<th class="${dayClass(k)}" title="${esc(holidayOf(k))}">${k.endsWith("-01") || k === from ? `<b>${+k.slice(5, 7)}/</b>` : ""}${+k.slice(8)}</th>`).join("") +
    `</tr><tr>` + days.map(k => `<th class="${dayClass(k)}" title="${esc(holidayOf(k))}">${isRest(k) ? "休" : WD[dayDow(k)]}</th>`).join("") + `</tr></thead>`;
  const cols = days.length + 2;
  const h = [`<table class="fl pdf${S.print ? " prt" : ""}">`, head, `<tbody>`];   // prt：印刷用の字（app.css）
  const cell = (k, v, extra = "", fx = "") => `<td class="${v ? "" : "n0"} ${dayClass(k)} ${extra}">${v || ""}${fx}</td>`;

  // 1. 現場ごと：工程の流れ（工程線）＋ 労務人数（従業員）・労務人数（社員）
  list.forEach((s, i) => {
    const bars = s.バー.filter(b => b.終了 >= from && b.開始 <= end);
    const pk = packLane(bars), rows = flowLanes ? pk.rows : 1;
    const laneIds = [...new Set(bars.sort((a, b) => a.開始.localeCompare(b.開始)).map(b => b.段))];
    const T = treeInfo(s.段), used = new Set(laneIds);
    // 工程のある工種（と、その親）を 段 の並び（下位は親の後ろ・字下げ）で
    T.order.forEach(l => { if (used.has(l.id)) T.anc(l.id).forEach(a => used.add(a)); });
    const lanes = laneIds.length ? T.order.filter(l => used.has(l.id)) : T.order.filter(l => !laneDoneTree(T, l));
    const kb = siteKubun(s), mx = masterOf(s), moto = mx ? (mx.元請 || mx.発注者 || "") : "";
    const mixed = kb === "昼夜";
    // 確定の工程がある日（2026-11-18 夜 ユーザー：人の流れでも、その期間に赤い枠）
    const fxOn = k => bars.some(b => b.確定 && k >= b.開始 && k <= b.終了);
    const fxi = (k, top, bot) => { if (!fxOn(k)) return "";
      const p = dayAdd(k, -1), n = dayAdd(k, 1), w = "2px solid #d32f2f";
      return `<i class="fxbox" style="${top ? "border-top:" + w + ";" : ""}${bot ? "border-bottom:" + w + ";" : ""}${p < from || !fxOn(p) ? "border-left:" + w + ";" : ""}${n > end || !fxOn(n) ? "border-right:" + w + ";" : ""}"></i>`; };
    const siteTh = `<th class="nm sc" rowspan="${rows + 2}"><span class="sno">${i + 1}</span><div class="sbody">` +
      `<div class="scode">${esc(s.コード || "")}</div><div class="snm">${esc(nm(s))}${kb ? `<small>（${kb}）</small>` : ""}${s.完了 ? ` <small class="donemk">完了</small>` : ""}</div>` +
      `<div class="smeta">${esc(moto)}${s.担当 ? `　担当：${esc(s.担当)}` : ""}</div></div></th>`;
    const laneTxt = l => (mixed ? laneName(l) : (laneWork(l) || laneName(l))) + (hasGai(l) ? "（" + (isGai(l) ? "" : "＋") + gaiName(l) + "）" : "");
    // ふだんは1現場1行：工種名は1行につなげて（入りきらなければ …）、全部はマウスを載せると出る
    const kindTh = !flowLanes ? `<th class="nm kc one" title="${esc(lanes.map(l => "　".repeat(T.depth[l.id] || 0) + laneTxt(l)).join("\n"))}"><div>${esc(lanes.filter(l => !T.depth[l.id] || lanes.length <= 3).map(laneTxt).join("・") || lanes.map(laneTxt).join("・"))}${lanes.length > 1 ? `<small class="kcn">${lanes.length}工種</small>` : ""}</div></th>` :
      `<th class="nm kc" rowspan="${rows}">` + lanes.map(l => `<div class="${isGai(l) ? "gai" : ""} ${isNight(l) && mixed ? "night" : ""}" style="padding-left:${(T.depth[l.id] || 0)}em">${esc(mixed ? laneName(l) : (laneWork(l) || laneName(l)))}${hasGai(l) ? `<small>（${isGai(l) ? "" : "＋"}${esc(gaiName(l))}）</small>` : ""}</div>`).join("") + `</th>`;
    if (!flowLanes) {
      /* 1現場1行（2026-11-11 ユーザー：人の流れは工種をたたんで1現場1行に。1ページに収めて印刷したいので優先）。
         重なる工程線は、行の中で細い線を縦に並べる（packLane の段の順。本数が多いほど細く） */
      const R = pk.rows, lh = R <= 2 ? 6 : R <= 3 ? 5 : R <= 4 ? 4 : Math.max(2, Math.floor(18 / R));
      h.push(`<tr class="fb one stop">` + siteTh + kindTh);
      for (const k of days) {
        const on = bars.filter(x => k >= x.開始 && k <= x.終了).sort((a, b) => pk.pos[a.id] - pk.pos[b.id]);
        if (!on.length) { h.push(`<td class="${dayClass(k)}"></td>`); continue; }
        const fx = fxi(k, true, false);
        const tip = hmd(k) + " " + nm(s) + "\n" + on.map(b => { const ln = s.段.find(l => l.id === b.段); return (ln ? laneWork(ln) || laneName(ln) : "") + (b.作業 ? "／" + b.作業 : "") + (barWorks(ln, b, k) ? "" : "（休工）") + (b.確定 ? "【確定】" : ""); }).join("\n");
        h.push(`<td class="${dayClass(k)}" data-site="${esc(s.id)}" data-bar="${esc(on[0].id)}" title="${esc(tip)}">` + on.map(b => {
          const ln = s.段.find(l => l.id === b.段), w = barWorks(ln, b, k);
          return `<i class="fbar${w ? "" : " gap"}${k === b.開始 ? " a" : ""}${k === b.終了 ? " z" : ""}" style="--c:${laneCol(ln)};height:${lh}px;margin-top:${((pk.pos[b.id] - R / 2) * (lh + 1)).toFixed(1)}px"></i>`;
        }).join("") + fx + `</td>`);
      }
      h.push(`</tr>`);
    }
    for (let r = 0; flowLanes && r < rows; r++) {
      h.push(`<tr class="fb${r === 0 ? " stop" : ""}">` + (r === 0 ? siteTh + kindTh : ""));
      for (const k of days) {
        const b = bars.find(x => pk.pos[x.id] === r && k >= x.開始 && k <= x.終了);
        if (!b) { h.push(`<td class="${dayClass(k)}">${fxi(k, r === 0, false)}</td>`); continue; }
        const ln = s.段.find(l => l.id === b.段), w = barWorks(ln, b, k);
        h.push(`<td class="${dayClass(k)}" data-site="${esc(s.id)}" data-bar="${esc(b.id)}" title="${esc(hmd(k) + " " + nm(s) + "／" + (ln ? laneName(ln) : "") + (b.作業 ? "／" + b.作業 : "") + (w ? "" : "（休工）"))}">` +
          `<i class="fbar${w ? "" : " gap"}${k === b.開始 ? " a" : ""}${k === b.終了 ? " z" : ""}" style="--c:${laneCol(ln)}"></i>${fxi(k, r === 0, false)}</td>`);
      }
      h.push(`</tr>`);
    }
    h.push(`<tr class="cnt"><th class="nm kc lb">労務人数（従業員）</th>` + days.map(k => cell(k, empAt(k, x => x.s === s), "", fxi(k, false, false))).join("") + `</tr>`);
    h.push(`<tr class="cnt send"><th class="nm kc lb">労務人数（社員）</th>` + days.map(k => cell(k, stfAt(k, x => x.s === s), "", fxi(k, false, true))).join("") + `</tr>`);
  });
  if (!list.length) h.push(`<tr><th class="nm note" colspan="2">（この期間に作業する現場はありません）</th>${days.map(k => `<td class="${dayClass(k)}"></td>`).join("")}</tr>`);
  const idle = all.length - list.length;
  if (idle) h.push(`<tr class="sec"><th colspan="${cols}">この期間に作業の無い現場 ${idle} 件を隠しています（上の「作業の無い現場も出す」で表示）</th></tr>`);

  // 2. 最下行：全体の労務人数（隠している現場も数える）。人数枠を超えた日は赤
  const totTitle = "全部の現場の合計（完了・絞り込み・作業の無い現場で隠している現場も数える）";
  h.push(`<tr class="tot ttop"><th class="nm" colspan="2" title="${totTitle}">労務人数（従業員 <a class="cap" data-cap="従業員" title="押して人数を変える">${cap.従業員}名</a>）</th>` +
    days.map(k => { const v = empAt(k, () => true); return cell(k, v, v > cap.従業員 ? "over" : ""); }).join("") + `</tr>`);
  h.push(`<tr class="tot"><th class="nm" colspan="2" title="${totTitle}">労務人数（社員 <a class="cap" data-cap="社員" title="押して人数を変える">${cap.社員}名</a>）</th>`);
  for (const k of days) {
    const v = stfAt(k, () => true);
    // 同じ人が同じ日に2現場以上
    const by = {};
    (at[k] || []).forEach(x => staffAt(x.b, k, x.ln).forEach(n => (by[n] = by[n] || new Set()).add(nm(x.s))));
    const dup = Object.entries(by).filter(([, ss]) => ss.size > 1);
    h.push(dup.length ? `<td class="${dayClass(k)} ${v > cap.社員 ? "over" : ""} dupx" title="${esc(md(k) + " 2現場以上：" + dup.map(([n, ss]) => n + "（" + [...ss].join("・") + "）").join("、"))}">${v || ""}<sup>!</sup></td>` : cell(k, v, v > cap.社員 ? "over" : ""));
  }
  h.push(`</tr>`);
  /* 2026-11-12 ユーザー：最下行に、従業員・社員を合計した欄を設ける。
     合計＝その日の 労務人数（従業員）＋ 労務人数（社員）。人数枠（従業員＋社員）を超えた日は赤 */
  const capAll = cap.従業員 + cap.社員;
  h.push(`<tr class="tot tsum"><th class="nm" colspan="2" title="${totTitle}">労務人数 合計（従業員＋社員 ${capAll}名）</th>` +
    days.map(k => { const v = empAt(k, () => true) + stfAt(k, () => true); return cell(k, v, v > capAll ? "over" : ""); }).join("") + `</tr>`);

  // 3. 社員の行き先（「社員の行き先も出す」のとき。マスタの全員を出すので、空いている人も分かる）
  if (flowPeople) {
    const staff = namesFor("社員");
    h.push(`<tr class="sec"><th colspan="${cols}">社員の行き先（${staff.length}人）</th></tr>`);
    for (const n of staff) {
      h.push(`<tr><th class="nm" colspan="2">${esc(n)}</th>`);
      for (const k of days) {
        const hits = (at[k] || []).filter(x => staffAt(x.b, k, x.ln).some(y => nk(y) === nk(n)));
        const siteIds = [...new Set(hits.map(x => x.s.id))];
        if (!hits.length) h.push(`<td class="${dayClass(k)}"></td>`);
        else if (siteIds.length > 1) h.push(`<td class="dup${monCls(k)}" data-site="${esc(hits[0].s.id)}" data-bar="${esc(hits[0].b.id)}" title="${esc(md(k) + " 重複：" + hits.map(x => nm(x.s) + "／" + (x.b.作業 || "")).join("、"))}">${siteIds.length}現場</td>`);
        else { const x = hits[0];
          h.push(`<td class="as ${isLight(x.b.色) ? "dark" : ""}${monCls(k)}" style="background:${laneCol(x.ln)}" data-site="${esc(x.s.id)}" data-bar="${esc(x.b.id)}" title="${esc(md(k) + " " + nm(x.s) + "／" + (x.b.作業 || "") + (x.ln ? "（" + laneName(x.ln) + "）" : ""))}">${esc(shortOf(x.s))}</td>`); }
      }
      h.push(`</tr>`);
    }
    h.push(`<tr><th class="nm" colspan="2" style="color:#c62828">社員 未定</th>`);
    for (const k of days) {
      const un = (at[k] || []).filter(x => staffAnonAt(x.b, k, x.ln) > 0);   // 社員が行くが名前が決まっていない（社員が行かない工種は出さない）
      const ss = [...new Set(un.map(x => shortOf(x.s)))];
      h.push(un.length ? `<td class="un ${dayClass(k)}" data-site="${esc(un[0].s.id)}" data-bar="${esc(un[0].b.id)}" title="${esc(md(k) + " 社員未定：" + un.map(x => nm(x.s) + "／" + (x.b.作業 || "")).join("、"))}">${ss.length > 1 ? ss.length + "件" : esc(ss[0])}</td>` : `<td class="${dayClass(k)}"></td>`);
    }
    h.push(`</tr>`);
  }
  h.push(`</tbody></table>`);
  $("flow").innerHTML = h.join("");
  // 表示の長さが短いときは画面の幅いっぱいに（左の2列の幅を測ってから合わせ直す）
  if (!S.print) { const before = root.getPropertyValue("--fw"); fitFlowWidth(days.length); if (root.getPropertyValue("--fw") !== before) $("flow").innerHTML = h.join(""); }
  /* 2026-11-18 夜 ユーザー：最下行の 従業員・社員・合計 は画面の下に固定（いつも出す。印刷にも出る：印刷では固定をやめて表の下に） */
  if (!S.print) { let bt = 0;   // #flow の下の余白は 0 にした（拡大縮小しても画面の下にぴったり）
    [...$("flow").querySelectorAll("tr.tot")].reverse().forEach(tr => { tr.querySelectorAll("th, td").forEach(c => { c.style.bottom = bt + "px"; }); bt += tr.offsetHeight; }); }
}

/* 現場名の候補（2026-11-13 ユーザー：完了した物、すでに載っている物は候補に出したくない）
   ・この工程表にもう載っている現場（完了も含む）は出さない。コード → 略称 → 名前 のどれかが同じなら同じ現場
   ・マスタの 工期（至）が今日より前の現場（終わった現場）は出さない。工期（至）が空なら出す */
function siteCands() {
  const all = sites(), codes = new Set(all.map(s => String(s.コード || "")).filter(Boolean));
  const names = new Set(all.flatMap(s => [s.略称, s.名前]).filter(Boolean));
  const today = todayKey();
  return (M().現場 || []).filter(x =>
    !(x.コード && codes.has(String(x.コード))) && !(x.略称 && names.has(x.略称)) && !(x.名前 && names.has(x.名前)) &&
    !(x.工期至 && x.工期至 < today));
}

function render() {
  if (S.tab === "chart") renderChart(); else if (S.tab === "flow") renderFlow(); else if (S.tab === "sum") renderSum(); else renderList();
  if ($("dLabor")?.open) drawLaborDetail();
  showOnly();
  // 候補（マスタ＋入力済み）
  $("staffList").innerHTML = namesFor("社員").map(n => `<option value="${esc(n)}">`).join("");
  $("siteList").innerHTML = siteCands().map(x => `<option value="${esc(x.略称 || x.名前)}">${esc([x.コード, x.略称 && x.略称 !== x.名前 ? x.名前 : "", x.担当 ? "担当 " + x.担当 : ""].filter(Boolean).join("　"))}</option>`).join("");
}

/* ---------- ドラッグ（動かす・延ばす・作る） ----------
   マウス：つかんで動かす／端で延ばす／空いている所をなぞって作る／押すと直す。
   タブレット（2026-10-13 ユーザー指定：スワイプしたのにタップと取られて編集画面が開いた）：
     1本指タップ＝バーを選ぶ／ダブルタップ＝直す（空いている所なら新しいバー）／
     選んだバーは1本指で動かす・端で延ばす／空いている所を1本指でなぞると新しいバー／長押し＝メニュー／
     2本指スワイプ＝スクロール／2本指ピンチ＝拡大縮小（下の「拡大縮小」） */
let drag = null;
let selBar = null;        // タブレットで選んでいるバーの id（描き直しても残す）
// 1日の幅（画面の px）。工程表だけを拡大縮小しているので、その倍率をかける
const pxDay = () => DW() * ZOOM;
function dayAt(track, clientX) {
  const r = track.getBoundingClientRect();
  return Math.floor((clientX - r.left) / pxDay());
}
function setSel(id) {
  selBar = id;
  document.querySelectorAll("#chart .bar.sel").forEach(el => el.classList.remove("sel"));
  if (id) { const el = document.querySelector(`#chart .bar[data-bar="${CSS.escape(id)}"]`); if (el) el.classList.add("sel"); }
}
function startBarDrag(e, barEl, track, mode, x0) {
  const site = S.files[fileOfSite(track.dataset.site)].doc;
  const b = site.バー.find(x => x.id === barEl.dataset.bar);
  if (!b) return;
  drag = { kind: "bar", mode, el: barEl, track, site, b, x0, moved: false, a: b.開始, z: b.終了, from: range().from,
    left0: barEl.style.left, width0: barEl.style.width, title0: barEl.title, copyEl: null };
}
function startNewDrag(track, d0) {
  const ghost = document.createElement("div");
  ghost.className = "bar ghost";
  track.appendChild(ghost);
  drag = { kind: "new", track, site: S.files[fileOfSite(track.dataset.site)].doc, lane: track.dataset.lane, d0, d1: d0, el: ghost, from: range().from };
  placeGhost();
}
function cancelDrag() {
  if (!drag) return;
  const d = drag; drag = null;
  if (d.copyEl) d.copyEl.remove();
  if (d.kind === "new") d.el.remove(); else if (d.moved) render();
}
// 写しを作る：中身はそのまま、日付（休工日・日ごとの人数も）を dd 日ずらす
function shiftBarCopy(b, dd) {
  const sh = arr => (arr || []).map(k => dayAdd(k, dd));
  const c = JSON.parse(JSON.stringify(b));
  delete c.更新;
  c.id = newId("b"); c.開始 = dayAdd(b.開始, dd); c.終了 = dayAdd(b.終了, dd);
  if (b.休み) c.休み = sh(b.休み);
  if (b.出勤) c.出勤 = sh(b.出勤);
  for (const f of ["人数日", "社員数日"]) if (b[f]) c[f] = Object.fromEntries(Object.entries(b[f]).map(([k, v]) => [dayAdd(k, dd), v]));
  stamp(c);
  return c;
}
function saveDragCopy(d) {
  const dd = dayDiff(d.b.開始, d.a);
  if (!dd) { render(); return; }   // 同じ日に重ねたコピーは作らない
  const c = shiftBarCopy(d.b, dd);
  mutate(fileOfSite(d.site.id), doc => { doc.バー.push(c); });
  toast(`「${c.作業 || "工程"}」を ${md(c.開始)}〜${md(c.終了)} にコピーしました`, 2200);
}
// 動かしている途中で Ctrl を押した・離した
window.addEventListener("keydown", e => { if ((e.key === "Control" || e.key === "Meta") && drag && drag.moved) { setDragCopy(true); dragMove({ clientX: drag.lastX, ctrlKey: true, pointerType: "mouse" }); } });
window.addEventListener("keyup", e => { if ((e.key === "Control" || e.key === "Meta") && drag && drag.moved) { setDragCopy(false); dragMove({ clientX: drag.lastX, ctrlKey: false, pointerType: "mouse" }); } });
$("wrap").addEventListener("pointerdown", e => {
  if (e.pointerType !== "mouse") return touchDown(e);
  if (e.button !== 0) return;
  const barEl = e.target.closest(".bar"), track = e.target.closest(".track");
  if (!track || track.classList.contains("sum") || e.target.closest(".kidbar")) return;
  if (barEl) {
    const mode = e.target.classList.contains("l") ? "l" : e.target.classList.contains("r") ? "r" : "move";
    startBarDrag(e, barEl, track, mode, e.clientX);
    barEl.setPointerCapture(e.pointerId);
  } else {
    startNewDrag(track, dayAt(track, e.clientX));
    track.setPointerCapture(e.pointerId);
  }
  e.preventDefault();
});
function placeGhost() {
  const dw = DW(), a = Math.min(drag.d0, drag.d1), z = Math.max(drag.d0, drag.d1);
  drag.el.style.left = a * dw + "px"; drag.el.style.width = (z - a + 1) * dw + "px";
  drag.el.textContent = `${md(dayAdd(drag.from, a))}〜${md(dayAdd(drag.from, z))}（${z - a + 1}日）`;
}
/* Ctrl（Mac は ⌘）を押しながら動かす＝コピー（2026-10-24 ユーザー指定）。元の工程線はそのまま、写しを動かす。
   押す・離すは動かしている途中でも切り替わる（キーの押し下げでも見直す） */
function setDragCopy(on) {
  if (!drag || drag.kind !== "bar" || drag.mode !== "move" || !!drag.copyEl === on) return;
  if (on) {
    const c = drag.el.cloneNode(true);
    c.removeAttribute("data-bar"); c.classList.remove("sel", "lift");
    c.classList.add("drag", "copy");
    drag.el.parentNode.appendChild(c);
    drag.copyEl = c;
    // 元の工程線は元の場所へ戻す
    drag.el.classList.remove("drag"); drag.el.style.left = drag.left0; drag.el.style.width = drag.width0; drag.el.title = drag.title0;
  } else { drag.copyEl.remove(); drag.copyEl = null; }
}
function dragMove(e) {
  if (drag.kind === "new") { drag.d1 = dayAt(drag.track, e.clientX); if (drag.d1 !== drag.d0) drag.moved = true; placeGhost(); return; }
  drag.lastX = e.clientX;
  const dd = Math.round((e.clientX - drag.x0) / pxDay());
  if (Math.abs(e.clientX - drag.x0) > 4) drag.moved = true;
  if (!drag.moved) return;
  if (e.pointerType === "mouse" || e.pointerType === undefined) setDragCopy(!!(e.ctrlKey || e.metaKey));
  const b = drag.b;
  // 確定の工程は動かさない（Ctrl を押したコピーはできる）
  if (b.確定 && !drag.copyEl) {
    drag.a = b.開始; drag.z = b.終了;
    if (!drag.warned) { drag.warned = true; toast("確定の工程は動かせません。動かすときは、工程の小窓で「確定」を外してください", 2600); }
    return;
  }
  let a = b.開始, z = b.終了;
  if (drag.mode === "move") { a = dayAdd(b.開始, dd); z = dayAdd(b.終了, dd); }
  else if (drag.mode === "l") { a = dayAdd(b.開始, dd); if (a > z) a = z; }
  else { z = dayAdd(b.終了, dd); if (z < a) z = a; }
  drag.a = a; drag.z = z;
  // 見た目だけ先に動かす（離したときに保存）
  const { from, end } = range(), dw = DW(), el = drag.copyEl || drag.el;
  const va = a < from ? from : a, vz = z > end ? end : z;
  el.style.left = dayDiff(from, va) * dw + "px";
  el.style.width = Math.max(dw, (dayDiff(va, vz) + 1) * dw) + "px";
  el.classList.add("drag");
  el.title = `${md(a)}〜${md(z)}（${dayDiff(a, z) + 1}日）`;
  toast(`${drag.copyEl ? "コピー　" : ""}${md(a)}（${WD[dayDow(a)]}）〜 ${md(z)}（${WD[dayDow(z)]}）　${dayDiff(a, z) + 1}日`, 900);
}
function dragEnd() {
  const d = drag; drag = null;
  if (d.kind === "new") {
    d.el.remove();
    const a = Math.min(d.d0, d.d1), z = Math.max(d.d0, d.d1);
    openBar(d.site, null, { 段: d.lane, 開始: dayAdd(d.from, a), 終了: dayAdd(d.from, z) });
    return;
  }
  if (!d.moved) { openBar(d.site, d.b); return; }
  if (d.copyEl) { d.copyEl.remove(); saveDragCopy(d); return; }
  if (d.a === d.b.開始 && d.z === d.b.終了) { render(); return; }
  const id = d.b.id, a = d.a, z = d.z;
  mutate(fileOfSite(d.site.id), doc => { const b = doc.バー.find(x => x.id === id); if (b) { b.開始 = a; b.終了 = z; stamp(b); } });
}
window.addEventListener("pointermove", e => {
  if (e.pointerType !== "mouse") return touchMove(e);
  if (drag) dragMove(e);
});
window.addEventListener("pointerup", e => {
  if (e.pointerType !== "mouse") return touchUp(e);
  if (drag) dragEnd();
});
window.addEventListener("pointercancel", e => { if (e.pointerType !== "mouse") { if (tp) clearTimeout(tp.timer); tp = null; clearTouchMarks(); cancelDrag(); } });

/* タブレット（指・ペン）の1本指（2026-10-14 ユーザー指定で作り替え。2本指は下の touchstart が引き取る）
   - 1本指で動かす＝画面のスクロール（どこからでも）。2本指＝拡大縮小
   - 長押し（LONG_MS）して、そのまま指を動かす：
       空いている所＝工程線を書く（離すと作る。小窓は出さない）
       工程線の上＝影を付けて「移動」／工程線の端＝矢印を付けて「延長・短縮」
   - 長押しして動かさずに離す＝メニュー（右クリックと同じ：休工日・完了・消す など）
   - ダブルタップ：工程線＝工程の小窓。左の工事名・工種名＝現場の設定（click の方で受ける） */
const LONG_MS = 500;
let tp = null, lastTap = null, lastTouchAt = 0;
const fingers = new Set();
function touchDown(e) {
  fingers.add(e.pointerId);
  lastTouchAt = Date.now();
  if (fingers.size > 1) { if (tp) clearTimeout(tp.timer); tp = null; cancelDrag(); return; }
  const track = e.target.closest(".track"), barEl = e.target.closest(".bar");
  tp = { id: e.pointerId, x0: e.clientX, y0: e.clientY, x: e.clientX, y: e.clientY, target: e.target, track: track && !track.classList.contains("sum") && !e.target.closest(".kidbar") ? track : null,
    barEl: barEl && !barEl.classList.contains("sumbar") ? barEl : null, moved: false, long: false, pan: false, sl: $("wrap").scrollLeft, st: $("wrap").scrollTop };
  tp.timer = setTimeout(touchLong, LONG_MS);
}
function touchLong() {
  if (!tp || tp.moved || !tp.track) return;
  tp.long = true;
  if (navigator.vibrate) try { navigator.vibrate(25); } catch (x) { }
  if (tp.barEl) {
    // 端（指なので広め）なら延ばす・縮める、ほかは移動。状態が分かるよう 影／矢印 を付ける
    const r = tp.barEl.getBoundingClientRect(), edge = Math.min(24, r.width / 3);
    const mode = tp.x0 - r.left < edge ? "l" : r.right - tp.x0 < edge ? "r" : "move";
    startBarDrag(null, tp.barEl, tp.track, mode, tp.x0);
    if (!drag) return;
    tp.barEl.classList.add(mode === "move" ? "lift" : "edge-" + mode);
    toast(mode === "move" ? "移動します：指を左右に動かしてください" : "長さを変えます：指を左右に動かしてください", 1800);
  } else {
    startNewDrag(tp.track, dayAt(tp.track, tp.x0));
    drag.el.classList.add("drawing");
    toast("工程線を書きます：指を左右に動かして線を引き、離すと作ります", 2200);
  }
}
function touchMove(e) {
  if (!tp || e.pointerId !== tp.id) return;
  tp.x = e.clientX; tp.y = e.clientY;
  if (!tp.moved && Math.hypot(e.clientX - tp.x0, e.clientY - tp.y0) > 10) {
    tp.moved = true;
    if (!tp.long) { clearTimeout(tp.timer); tp.pan = true; }   // 長押しの前に動いた＝スクロール
  }
  if (drag) { dragMove(e); return; }
  if (tp.pan) { $("wrap").scrollLeft = tp.sl - (e.clientX - tp.x0); $("wrap").scrollTop = tp.st - (e.clientY - tp.y0); }
}
function touchUp(e) {
  fingers.delete(e.pointerId);
  if (!tp || e.pointerId !== tp.id) return;
  const t = tp; tp = null; clearTimeout(t.timer);
  if (drag) {
    // 長押しして動かさずに離した＝メニュー
    if (t.long && !t.moved) { clearTouchMarks(); cancelDrag(); openCtx(t.track, t.barEl, t.x, t.y); return; }
    touchDragEnd(); return;
  }
  if (t.moved || t.long || !t.track || !t.barEl) return;
  // 工程線のダブルタップ＝工程の小窓
  const key = t.barEl.dataset.bar, now = Date.now();
  if (lastTap && lastTap.key === key && now - lastTap.at < 400) {
    lastTap = null;
    const site = S.files[fileOfSite(t.track.dataset.site)].doc;
    openBar(site, site.バー.find(x => x.id === key));
    return;
  }
  lastTap = { key, at: now };
}
function clearTouchMarks() { document.querySelectorAll("#chart .bar.lift, #chart .bar.edge-l, #chart .bar.edge-r").forEach(el => el.classList.remove("lift", "edge-l", "edge-r")); }
// 指で引いた工程線は、小窓を出さずにそのまま作る（作業名は工種の作業名。ダブルタップで直す）
function touchDragEnd() {
  const d = drag; drag = null;
  clearTouchMarks();
  if (d.kind === "new") {
    d.el.remove();
    const a = dayAdd(d.from, Math.min(d.d0, d.d1)), z = dayAdd(d.from, Math.max(d.d0, d.d1));
    const ln = d.site.段.find(l => l.id === d.lane);
    const b = { id: newId("b"), 段: d.lane, 作業: laneWork(ln), 開始: a, 終了: z, 社員: [], 人数: "", 色: lastColor, メモ: "" };
    stamp(b);
    mutate(fileOfSite(d.site.id), doc => { doc.バー.push({ ...b }); });
    toast(`${md(a)}〜${md(z)}（${dayDiff(a, z) + 1}日）の工程線を作りました。中身はダブルタップで入れます`, 2600);
    return;
  }
  if (!d.moved || (d.a === d.b.開始 && d.z === d.b.終了)) { render(); return; }
  const id = d.b.id, a = d.a, z = d.z;
  mutate(fileOfSite(d.site.id), doc => { const b = doc.バー.find(x => x.id === id); if (b) { b.開始 = a; b.終了 = z; stamp(b); } });
}
/* 右クリックのメニュー（2026-10-08 ユーザー：右クリックの「その日だけ休み」は要らない。
   同じ日に工種を足すと「工程を直す」が開いてしまう → 右クリックで足す・消すを選べるように）
   これまでに右クリックで入れた段の休み（段.休み／出勤）は残っていれば効く。新しくは作らない */
$("wrap").addEventListener("contextmenu", e => {
  // 指の長押しはこちらで出す（touchDown）。ブラウザの長押しメニューは止める
  if (Date.now() - lastTouchAt < 1500) { e.preventDefault(); return; }
  const track = e.target.closest(".track");
  if (!track || track.classList.contains("sum")) return;
  e.preventDefault();
  openCtx(track, e.target.closest(".bar"), e.clientX, e.clientY);
});
function openCtx(track, barEl, cx, cy) {
  const site = S.files[fileOfSite(track.dataset.site)].doc;
  const day = dayAdd(range().from, dayAt(track, cx));
  const b = barEl && site.バー.find(x => x.id === barEl.dataset.bar);
  const lane = track.dataset.lane;
  const ln = site.段.find(l => l.id === lane);
  const laneDoneItem = () => ln && ln.完了
    ? [`「${laneName(ln)}」の完了を取り消す`, () => setLaneDone(site.id, lane, false)]
    : [`「${ln ? laneName(ln) : "工種"}」を完了にしてたたむ`, () => setLaneDone(site.id, lane, true)];
  const items = b ? [
    [`「${b.作業 || "工程"}」を直す`, () => openBar(site, b)],
    [`「${b.作業 || "工程"}」をコピーする`, () => { openBar(site, b); copyBarForm(); }],
    ["同じ期間で工種を足す", () => openBar(site, null, { 段: b.段, 開始: b.開始, 終了: b.終了 })],
    [`${md(day)} から工種を足す`, () => openBar(site, null, { 段: lane, 開始: day, 終了: day })],
    ["休工日を設定", () => { openBar(site, b); $("bOffBtn").click(); }],
    [b.確定 ? `「${b.作業 || "工程"}」の確定を外す` : `「${b.作業 || "工程"}」を確定にする（動かせない）`, () => {
      const id = b.id, on = !b.確定;
      mutate(fileOfSite(site.id), doc => { const x = doc.バー.find(y => y.id === id); if (x) { if (on) x.確定 = true; else delete x.確定; stamp(x); } });
      toast(on ? "確定にしました（ドラッグで動きません）" : "確定を外しました");
    }],
    laneDoneItem(),
    ["-"],
    [`「${b.作業 || "工程"}」を消す`, () => {
      if (!confirm(`「${b.作業 || "工程"}」（${md(b.開始)}〜${md(b.終了)}）を消します。よろしいですか？`)) return;
      const id = b.id;
      mutate(fileOfSite(site.id), doc => { doc.バー = doc.バー.filter(x => x.id !== id); });
    }, "danger"],
  ] : [
    [`${md(day)} から工種を足す`, () => openBar(site, null, { 段: lane, 開始: day, 終了: day })],
    laneDoneItem(),
    ["現場の設定を開く", () => openSite(site.id)],
  ];
  showCtx(cx, cy, items);
}
function showCtx(x, y, items) {
  const m = $("ctx");
  m.innerHTML = items.map((it, i) => it[0] === "-" ? `<hr>` : `<button type="button" data-i="${i}" class="${it[2] || ""}">${esc(it[0])}</button>`).join("");
  m.hidden = false;
  const r = m.getBoundingClientRect();
  const vw = document.documentElement.clientWidth || innerWidth || 1e5, vh = document.documentElement.clientHeight || innerHeight || 1e5;
  m.style.left = Math.max(0, Math.min(x, vw - r.width - 4)) + "px";
  m.style.top = Math.max(0, Math.min(y, vh - r.height - 4)) + "px";
  m.onclick = ev => { const i = ev.target.dataset.i; if (i === undefined) return; hideCtx(); items[+i][1](); };
}
function hideCtx() { $("ctx").hidden = true; }
document.addEventListener("pointerdown", e => { if (!e.target.closest("#ctx")) hideCtx(); }, true);
document.addEventListener("keydown", e => { if (e.key === "Escape") hideCtx(); });
/* 小窓が開いている間は、小窓の外（灰色の所）を触っても後ろが動かない（2026-10-14 ユーザー：タブレットで後ろがスクロールした）。
   外を触ると target は dialog そのもの（中身は form）。そこでの指の動き・ホイールを止める。小窓の中のスクロールは CSS の overscroll-behavior で後ろへ伝えない */
const onBackdrop = e => e.target instanceof HTMLDialogElement && e.target.open;
["touchstart", "touchmove", "wheel"].forEach(ev => document.addEventListener(ev, e => {
  if (onBackdrop(e) && e.cancelable && !(ev === "wheel" && e.ctrlKey)) e.preventDefault();
}, { passive: false, capture: true }));
/* 小窓の入力欄で Enter を押しても保存して閉じない（2026-10-14 ユーザー：タブレットのキーボードのエンターで小窓が閉じた）。
   Enter＝次の入力欄へ（同日 ユーザー：パソコンもタブレットも次の欄へ。タブレットは次の欄に合ったキーボード＝数字の欄は inputmode で数字）。
   次の欄＝同じ小窓の中の、文字を打つ欄（見えていて、使えるもの）。選ぶ欄・チェックは飛ばす。最後の欄なら欄を離れる（キーボードがしまわれる）。
   日本語の変換中の Enter はそのまま。複数行の欄（メモ）は改行のまま。保存は帯の「保存」で */
const TYPE_FIELDS = 'input:not([type=hidden]):not([type=checkbox]):not([type=radio]):not([type=file]):not([type=range]):not([type=button]):not([type=submit]):not([type=color]), textarea';
document.addEventListener("keydown", e => {
  if (e.key !== "Enter" || e.isComposing || e.keyCode === 229 || e.shiftKey || e.ctrlKey || e.altKey) return;
  const t = e.target, d = t.closest && t.closest("dialog");
  if (!d || t.tagName !== "INPUT" || !t.matches(TYPE_FIELDS)) return;
  e.preventDefault();
  const list = [...d.querySelectorAll(TYPE_FIELDS)].filter(x => !x.disabled && !x.readOnly && x.offsetParent !== null && x.getClientRects().length);
  const next = list[list.indexOf(t) + 1];
  if (!next) { t.blur(); return; }
  kpadPrep(next);
  next.focus();
  // 数字の欄は中身を選んでおく（すぐ打ち直せる）
  if ((/^(numeric|tel|decimal)$/.test(next.inputMode) || next.matches(KPAD_SEL)) && next.value) { try { next.select(); } catch (x) { } }
});

/* 人数のテンキー（2026-10-14 ユーザー：タブレットで作業員の欄に 数字と＋ の電卓式テンキーを）
   端末のキーボードでは「数字と＋だけ」を出せない機種がある（Android の数字キーボードに＋が無い）ので、アプリの中にテンキーを出す。
   指の端末だけ。欄は inputmode="none"（端末のキーボードを出さない）にして、触る前（pointerdown）・Enter で進む前に切り替える。
   テンキーは開いている小窓の中へ移して出す（モーダルの外の要素は押せないため）。押しても欄からフォーカスが外れないよう pointerdown を止める */
const KPAD_SEL = "#bNum, #bStf, #bGaiRows input.gn, #headBody input[data-k], #sLanes input.hn";
function kpadPrep(el) { if (el && el.matches && el.matches(KPAD_SEL) && IS_TOUCH()) el.inputMode = "none"; }
document.addEventListener("pointerdown", e => kpadPrep(e.target), true);
const kpad = document.createElement("div");
kpad.id = "kpad"; kpad.hidden = true;
kpad.innerHTML = ["7", "8", "9", "⌫", "4", "5", "6", "C", "1", "2", "3", "+", "0", "次へ", "閉じる"]
  .map(k => `<button type="button" tabindex="-1" data-k="${k}" class="${k === "0" ? "k0" : ""} ${/^(⌫|C)$/.test(k) ? "kfn" : ""} ${k === "+" ? "kplus" : ""} ${k === "次へ" ? "knext" : ""} ${k === "閉じる" ? "kclose" : ""}">${k}</button>`).join("");
let kpadEl = null;
function kpadShow(el) {
  const again = kpadEl === el && !kpad.hidden;   // テンキーを押したあと欄へフォーカスを戻しただけ（カーソルはそのまま）
  kpadEl = el;
  const d = el.closest("dialog");
  if (kpad.parentNode !== d) d.appendChild(kpad);
  kpad.querySelector(".kplus").disabled = true;   // 2026-11-18 夜「1+2」の書き方は廃止。＋は使わない
  kpad.hidden = false;
  // 電卓のように後ろへ打ち足す（全部選んである＝Enter で来たときは、そのまま打ち直し）
  if (!again) setTimeout(() => { if (kpadEl === el && !(el.selectionStart === 0 && el.selectionEnd === el.value.length && el.value)) try { el.setSelectionRange(el.value.length, el.value.length); } catch (x) { } }, 0);
  // 欄がテンキーに隠れないように
  setTimeout(() => { const r = el.getBoundingClientRect(), k = kpad.getBoundingClientRect(); if (r.bottom > k.top - 8) el.scrollIntoView({ block: "center" }); }, 0);
}
function kpadHide() { kpad.hidden = true; kpadEl = null; }
document.addEventListener("focusin", e => { if (e.target.matches && e.target.matches(KPAD_SEL) && IS_TOUCH()) kpadShow(e.target); else if (!kpad.contains(e.target)) kpadHide(); });
/* 2026-12-17 ユーザー：タブレット（iPad）で社員の人数のテンキーを押すとテンキーが閉じて何も入らない。
   端末によっては pointerdown を止めてもボタンにフォーカスが移る → 欄から外れたとみなして閉じ、押したキーが捨てられていた。
   フォーカスがテンキーの中へ移ったときは閉じずに欄へ戻す */
document.addEventListener("focusout", () => setTimeout(() => {
  const a = document.activeElement;
  if (kpadEl && a && kpad.contains(a)) { try { kpadEl.focus({ preventScroll: true }); } catch (x) { } return; }
  if (!a || !a.matches || !a.matches(KPAD_SEL)) kpadHide();
}, 0));
document.addEventListener("close", e => { if (kpad.parentNode === e.target) kpadHide(); }, true);
["pointerdown", "mousedown"].forEach(ev => kpad.addEventListener(ev, e => e.preventDefault()));   // 欄のフォーカスを保つ
kpad.addEventListener("click", e => {
  const b = e.target.closest("button[data-k]"), el = kpadEl;
  if (!b || !el) return;
  const k = b.dataset.k;
  if (document.activeElement !== el && k !== "閉じる") { try { el.focus({ preventScroll: true }); } catch (x) { } }
  if (k === "閉じる") { el.blur(); kpadHide(); return; }
  if (k === "次へ") { el.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })); return; }
  const v = el.value, a = el.selectionStart ?? v.length, z = el.selectionEnd ?? v.length;
  let nv, pos;
  if (k === "C") { nv = ""; pos = 0; }
  else if (k === "⌫") { const s = a === z ? Math.max(0, a - 1) : a; nv = v.slice(0, s) + v.slice(z); pos = s; }
  else { nv = v.slice(0, a) + k + v.slice(z); pos = a + 1; }
  el.value = nv;
  try { el.setSelectionRange(pos, pos); } catch (x) { }
  el.dispatchEvent(new Event("input", { bubbles: true }));
});
$("wrap").addEventListener("scroll", hideCtx);
$("wrap").addEventListener("click", e => {
  if (e.target.closest(".lhandle")) return;
  const labor = e.target.closest(".lfoot [data-labor]");
  if (labor) { openLaborDetail(e.target.dataset.laborDate); return; }
  const fb = e.target.closest("[data-fold]");
  if (fb) { setFold(shownSites().map(s => s.id), fb.dataset.fold === "all"); return; }
  const hd = e.target.closest(".hd[data-day]");
  if (hd) { toggleRest(hd.dataset.day); return; }
  if (e.target.closest("[data-act=lanefold]")) { toggleLaneFold(e.target.closest(".lane").dataset.lane); return; }
  if (e.target.closest("[data-act=donelanes]")) { toggleShowLanes(e.target.closest(".site").dataset.site); return; }
  if (e.target.closest(".tg") || e.target.closest("[data-act=fold]")) {
    const id = e.target.closest(".site").dataset.site;
    setFold([id], !folded.has(id)); return;
  }
  if (e.target.closest("[data-act=site]")) {
    const id = e.target.closest(".site").dataset.site;
    // 指で触ったときは ダブルタップで開く（1本指のスクロールで うっかり開かないように。2026-10-14 ユーザー指定）
    if (Date.now() - lastTouchAt < 800) {
      const now = Date.now();
      if (lastSiteTap && lastSiteTap.id === id && now - lastSiteTap.at < 450) { lastSiteTap = null; openSite(id); }
      else lastSiteTap = { id, at: now };
      return;
    }
    openSite(id);
  }
});
let lastSiteTap = null;

/* ---------- バーの小窓 ---------- */
let barCtx = null;
$("bColors").innerHTML = COLORS.map(([n, c], i) => `<input type="radio" name="bColor" id="bc${i}" value="${n}"><label for="bc${i}" style="background:${c}" title="${n}"></label>`).join("");
// 名前は「名字　名前」と全角空白を含むので、空白では区切らない
const splitNames = s => s.split(/[、,，・\n]+/).map(x => x.trim()).filter(Boolean);
const toHalf = s => s.replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));

function openBar(site, b, init) {
  barCtx = { siteId: site.id, barId: b ? b.id : null, 休み: [...((b && b.休み) || [])], 出勤: [...((b && b.出勤) || [])], 人数日: { ...((b && b.人数日) || {}) }, 社員数日: { ...((b && b.社員数日) || {}) } };
  const v = b || { 段: init.段, 開始: init.開始, 終了: init.終了, 作業: "", 社員: [], 人数: "", 色: lastColor, メモ: "" };
  $("dBarTtl").textContent = b ? "工程を直す" : "工程を足す";
  $("dBarSite").textContent = nm(site);
  const T = treeInfo(site.段);
  $("bLane").innerHTML = T.order.map(l => `<option value="${esc(l.id)}">${"　".repeat(T.depth[l.id] || 0)}${esc(T.depth[l.id] ? laneWork(l) || laneName(l) : laneName(l))}${l.完了 ? "（完了）" : ""}</option>`).join("");
  $("bLane").value = v.段;
  $("bWork").value = v.作業 || "";
  $("bFrom").value = v.開始; $("bTo").value = v.終了;
  // 社員の人数（前の名前は人数にする）・外注の行（無ければ工種の外注）
  $("bStf").value = v.社員数 != null && v.社員数 !== "" ? v.社員数 : staffOwn(v) ? v.社員.length : "";
  setGaiRows(b ? vendorsBase(v, s0lane(site, v.段)) : laneVendors(s0lane(site, v.段)));
  barCtx.gaiTouched = false;
  $("bEmp").value = joinSplit(v.従業員 || [], M().従業員 || []).join("、");
  $("bNum").value = v.作業員 != null && v.作業員 !== "" ? v.作業員 : isGai(s0lane(site, v.段)) || Array.isArray(v.外注) ? "" : headOwn(v) ? String((parseHead(headOwn(v)) || {}).total ?? "") : "";
  autoNum = SHOW_EMP && (!v.人数 || v.人数 === (v.従業員 || []).length);
  document.querySelectorAll("#dBar .emp").forEach(el => { el.hidden = !SHOW_EMP; });
  drawPick("従業員");
  (document.querySelector(`#bColors input[value="${v.色 || "青"}"]`) || document.querySelector("#bColors input")).checked = true;
  $("bMemo").value = v.メモ || "";
  $("bFix").checked = !!v.確定;
  $("dBarWho").textContent = b && b.更新 ? `最後に直した人：${b.更新.だれ}（${b.更新.いつ}）` : "";
  $("bBarDel").hidden = !b; $("bBarCopy").hidden = !b;
  openDlg($("dBar"));
  showOffInfo(); showHeadInfo(); numPlaceholder();
  if (!b && !IS_TOUCH()) $("bWork").focus();
}
let lastColor = "青";
const s0lane = (site, id) => site.段.find(l => l.id === id);
function readBarForm() {
  let a = $("bFrom").value, z = $("bTo").value;
  if (z < a) [a, z] = [z, a];
  const ln = calLane(), gai = isGai(ln);
  const num = id => { const t = toHalf($(id).value).trim(); return t === "" ? undefined : parseInt(t, 10) || 0; };
  const stf = num("bStf"), wk = num("bNum");
  // 外注：工種の外注と同じなら残さない（工種に合わせる）
  const rows = getGaiRows(), same = JSON.stringify(rows) === JSON.stringify(laneVendors(ln).filter(v => v.業者 || v.人数));
  const gaiList = same ? undefined : rows;
  const gaiTot = (gaiList || laneVendors(ln)).reduce((a, v) => a + (+v.人数 || 0), 0);
  // その日だけの人数は、期間の中でふだんの人数（作業員。外注だけの工種は外注の合計）と違う日だけ残す
  const base = gai ? gaiTot : wk != null ? wk : workersBase({}, ln);
  const hd = {};
  for (const [k, t] of Object.entries(barCtx.人数日 || {})) { const q = parseHead(t); if (k >= a && k <= z && q && q.total !== base) hd[k] = String(q.total); }
  // 社員も同じ
  const sBase = stf != null ? stf : laneStaffN(ln), sd = {};
  for (const [k, t] of Object.entries(barCtx.社員数日 || {})) { const q = parseHead(t); if (k >= a && k <= z && q && q.total !== sBase) sd[k] = String(q.total); }
  return {
    段: $("bLane").value, 作業: $("bWork").value.trim(), 開始: a, 終了: z,
    社員: undefined, 不在: undefined, 社員数: stf, 社員数日: Object.keys(sd).length ? sd : undefined, 作業員: wk, 外注: gaiList,
    従業員: [...new Set(splitNames($("bEmp").value).map(x => resolveName(x, namesFor("従業員"))))],
    // バー.人数 は前の版・ほかのアプリ向け（外注だけの工種は外注の合計、ほかは作業員）
    人数: gai ? (gaiList ? gaiTot : "") : wk != null ? wk : "", 人数内訳: undefined, 人数日: Object.keys(hd).length ? hd : undefined,
    色: (document.querySelector("#bColors input:checked") || {}).value || "青", メモ: $("bMemo").value.trim(),
    確定: $("bFix").checked || undefined,
    // 期間の外になった休工日は捨てる
    休み: (barCtx.休み || []).filter(k => k >= a && k <= z).sort(), 出勤: (barCtx.出勤 || []).filter(k => k >= a && k <= z).sort()
  };
}

/* ---------- 休工日のカレンダー ---------- */
let calWork = null;   // カレンダーで直している途中の { 休み:Set, 出勤:Set }
function calLane() { const s = S.files[fileOfSite(barCtx.siteId)].doc; return s.段.find(l => l.id === $("bLane").value); }
function showOffInfo() {
  let a = $("bFrom").value, z = $("bTo").value;
  if (!a || !z) { $("bOffInfo").textContent = ""; return; }
  if (z < a) [a, z] = [z, a];
  const ln = calLane(), b = { 休み: barCtx.休み, 出勤: barCtx.出勤 };
  let n = 0, w = 0;
  for (let k = a; k <= z; k = dayAdd(k, 1)) { n++; if (barWorks(ln, b, k)) w++; }
  const own = barCtx.休み.filter(k => k >= a && k <= z).length;
  $("bOffInfo").textContent = `${n}日のうち作業 ${w}日・休み ${n - w}日` + (own ? `（この工程だけの休工 ${own}日）` : "");
}
["bFrom", "bTo", "bLane"].forEach(id => $(id).addEventListener("change", showOffInfo));
function drawCal() {
  let a = $("bFrom").value, z = $("bTo").value;
  if (z < a) [a, z] = [z, a];
  const ln = calLane(), b = { 休み: [...calWork.休み], 出勤: [...calWork.出勤] };
  const color = laneCol(ln);
  const h = [];
  let n = 0, w = 0;
  // 期間にかかる月を、日曜はじまりのカレンダーで並べる
  for (let m = a.slice(0, 7) + "-01"; m <= z; m = keyOf(new Date(+m.slice(0, 4), +m.slice(5, 7), 1))) {
    h.push(`<div class="cal"><div class="calm">${+m.slice(0, 4)}年${+m.slice(5, 7)}月</div><div class="calg">` +
      [...WD].map((x, i) => `<div class="calw ${i === 0 ? "sun" : i === 6 ? "sat" : ""}">${x}</div>`).join("") +
      `<div></div>`.repeat(dayDow(m)));
    for (let k = m; k.slice(0, 7) === m.slice(0, 7); k = dayAdd(k, 1)) {
      const hol = holidayOf(k), wd = dayDow(k), num = `<span class="${hol || wd === 0 ? "red" : wd === 6 ? "blue" : ""}">${+k.slice(8)}</span>`;
      if (k < a || k > z) { h.push(`<div class="cald out">${num}</div>`); continue; }
      n++;
      if (isRest(k)) { h.push(`<div class="cald rest" title="会社の休み">${num}<i>休</i></div>`); continue; }
      const on = barWorks(ln, b, k);
      if (on) w++;
      h.push(`<div class="cald ${on ? "con" : "coff"}" data-k="${k}" style="--bc:${color}" title="${esc((hol ? hol + "\n" : "") + (on ? "作業する日（押すと休工）" : "休み（押すと作業する日）"))}">${num}</div>`);
    }
    h.push(`</div></div>`);
  }
  $("calBody").innerHTML = h.join("");
  $("calSum").textContent = `期間 ${n}日　作業 ${w}日　休み ${n - w}日`;
}
$("bOffBtn").onclick = () => {
  if (!$("bFrom").value || !$("bTo").value) { alert("先に開始と終了を入れてください。"); return; }
  calWork = { 休み: new Set(barCtx.休み), 出勤: new Set(barCtx.出勤) };
  $("dCalTtl").textContent = "休工日を設定　" + ($("bWork").value || "（作業名なし）");
  drawCal();
  openDlg($("dCal"));
};
$("calBody").addEventListener("click", e => {
  const c = e.target.closest(".cald[data-k]");
  if (!c) return;
  const k = c.dataset.k, ln = calLane();
  const nowOn = c.classList.contains("con"), base = laneWorks(ln, k);
  calWork.休み.delete(k); calWork.出勤.delete(k);
  if (nowOn && base) calWork.休み.add(k);        // 作業する日 → この工程だけ休工
  if (!nowOn && !base) calWork.出勤.add(k);      // 段の休みの日 → この工程だけ作業
  drawCal();
});
$("bCalReset").onclick = () => { calWork = { 休み: new Set(), 出勤: new Set() }; drawCal(); };
$("bCalCancel").onclick = () => $("dCal").close();
$("fCal").addEventListener("submit", e => {
  e.preventDefault();
  barCtx.休み = [...calWork.休み].sort(); barCtx.出勤 = [...calWork.出勤].sort();
  $("dCal").close();
  showOffInfo();
});

/* ---------- 小窓：見出しをつかんで動かす。枠の外を押しても閉じない（閉じるのは ボタン か Esc） ---------- */
function openDlg(d) {
  d.style.margin = ""; d.style.left = ""; d.style.top = "";
  d.showModal();
  // 指の端末では、開いたときに入力欄へ移らない（候補の一覧が開き、キーボードも出てしまう。2026-10-14 ユーザー指定）
  if (IS_TOUCH() && document.activeElement && d.contains(document.activeElement)) document.activeElement.blur();
}
// 指の端末（タブレット・スマホ。ペンや指も使えるパソコンも含める）
const IS_TOUCH = () => matchMedia("(any-pointer: coarse)").matches || navigator.maxTouchPoints > 0;
/* 小窓の見出しの帯（2026-10-14 ユーザー：タブレットで 保存・やめる がスクロールしないと出ない → 見出しを上に止めて、そこにボタン）
   .btns の右側（.sp より後ろ）のボタンを見出しの帯へ移す。左側（削除・取り消しなど）は下に残す。
   見出しに tabindex・autofocus を付け、開いたときに入力欄へ移らないようにする（キーボード・候補の一覧が出ないように） */
document.querySelectorAll("dialog").forEach(d => {
  const h3 = d.querySelector("h3"), btns = d.querySelector(".btns");
  if (!h3) return;
  const head = document.createElement("div");
  head.className = "dhead";
  h3.parentNode.insertBefore(head, h3); head.appendChild(h3);
  h3.tabIndex = -1; h3.autofocus = true;
  if (!btns) return;
  const sp = btns.querySelector(".sp"), right = document.createElement("span");
  right.className = "dbtns";
  for (let n = sp ? sp.nextElementSibling : null; n;) { const nx = n.nextElementSibling; right.appendChild(n); n = nx; }
  head.appendChild(right);
  if (![...btns.children].some(c => c !== sp)) btns.remove();
});
document.querySelectorAll("dialog h3").forEach(h3 => {
  h3.addEventListener("pointerdown", e => {
    if (e.button !== 0) return;
    const d = h3.closest("dialog"), r = d.getBoundingClientRect();
    const dx = e.clientX - r.left, dy = e.clientY - r.top;
    d.style.margin = "0"; d.style.left = r.left + "px"; d.style.top = r.top + "px";
    try { h3.setPointerCapture(e.pointerId); } catch (x) { }
    const mv = ev => {
      d.style.left = Math.min(Math.max(0, ev.clientX - dx), innerWidth - 80) + "px";
      d.style.top = Math.min(Math.max(0, ev.clientY - dy), innerHeight - 40) + "px";
    };
    const up = () => { h3.removeEventListener("pointermove", mv); h3.removeEventListener("pointerup", up); };
    h3.addEventListener("pointermove", mv); h3.addEventListener("pointerup", up);
    e.preventDefault();
  });
});
// 枠の外（背景）を押しても閉じない：背景で始まった押し下げは何もしない
document.querySelectorAll("dialog").forEach(d => d.addEventListener("click", e => { if (e.target === d) e.stopPropagation(); }));
$("fBar").addEventListener("submit", e => {
  e.preventDefault();
  if (!$("bFrom").value || !$("bTo").value) return;
  for (const [id, nmz] of [["bStf", "社員"], ["bNum", "作業員"]]) if (toHalf($(id).value).trim() && !/^\d+$/.test(toHalf($(id).value).trim())) { alert(nmz + "は数字で入れてください（例：3）。"); $(id).focus(); return; }
  if ([...$("bGaiRows").querySelectorAll(".gn")].some(i => toHalf(i.value).trim() && !/^\d+$/.test(toHalf(i.value).trim()))) { alert("外注の人数は数字で入れてください（例：5）。"); return; }
  const v = readBarForm(), { siteId, barId } = barCtx;   // undefined の項目は保存で消える（社員の名前・来ない日・人数内訳 など前の形）
  lastColor = v.色;
  const id = barId || newId("b");
  mutate(fileOfSite(siteId), doc => {
    let b = doc.バー.find(x => x.id === id);
    if (!b) { b = { id }; doc.バー.push(b); }
    Object.assign(b, v); Object.keys(v).forEach(k => { if (v[k] === undefined) delete b[k]; }); stamp(b);
  });
  $("dBar").close();
});
$("bBarCancel").onclick = () => $("dBar").close();
/* 小窓の「コピー」（2026-10-24 ユーザー指定）：いま小窓に出ている中身で「工程を足す」に切り替える。
   元の工程は変えない（直した所は元には入らない）。日付は元の終わりの次の日から同じ日数（休工日・日ごとの人数も同じだけずらす）。
   工種・日付を直して「保存」で新しい工程になる */
function copyBarForm() {
  if (!barCtx || !barCtx.barId) return;
  let a = $("bFrom").value, z = $("bTo").value;
  if (!a || !z) return;
  if (z < a) [a, z] = [z, a];
  const dd = dayDiff(a, z) + 1, sh = k => dayAdd(k, dd);
  barCtx = { siteId: barCtx.siteId, barId: null, 休み: barCtx.休み.map(sh), 出勤: barCtx.出勤.map(sh),
    人数日: Object.fromEntries(Object.entries(barCtx.人数日 || {}).map(([k, v]) => [sh(k), v])),
    社員数日: Object.fromEntries(Object.entries(barCtx.社員数日 || {}).map(([k, v]) => [sh(k), v])) };
  $("bFrom").value = sh(a); $("bTo").value = sh(z);
  $("dBarTtl").textContent = "工程を足す（コピー）";
  $("dBarWho").textContent = "コピーです。工種・日付を直して「保存」すると新しい工程になります（元の工程はそのまま）。";
  $("bBarDel").hidden = true; $("bBarCopy").hidden = true;
  showOffInfo(); showHeadInfo();
  toast(`コピーしました：${md(sh(a))}〜${md(sh(z))}（日付を直して保存してください）`, 2600);
}
$("bBarCopy").onclick = copyBarForm;
$("bBarDel").onclick = () => {
  const { siteId, barId } = barCtx;
  if (!confirm("この工程を消します。よろしいですか？")) return;
  mutate(fileOfSite(siteId), doc => { doc.バー = doc.バー.filter(x => x.id !== barId); });
  $("dBar").close();
};
// 「続きを作る」は 2026-10-07 にやめた（休みをはさむ工程は「休工日を設定」で1本に書く。ユーザー指定）
["bNum", "bStf"].forEach(id => $(id).addEventListener("input", e => { const t = toHalf(e.target.value).replace(/[^\d]/g, ""); if (t !== e.target.value) e.target.value = t; autoNum = false; showHeadInfo(); }));

/* ---------- 日ごとの人数（2026-10-14 ユーザー：工種の作業員の人数を日ごとに変えたい） ----------
   作業する日ごとに欄。空＝ふだんの人数（バーの小窓の「作業員」）。決めると barCtx.人数日 に入り、バーの「保存」で決まる */
// 作業員の欄の薄い字：工種の人数があればそれ（空ならその人数になる）
function numPlaceholder() {
  const ln = calLane(), w = workersBase({}, ln), st = laneStaffN(ln);
  $("bNum").placeholder = w ? w + "（工種）" : "例：3";
  $("bStf").placeholder = st ? st + "（工種）" : "";
  $("bGaiNote").textContent = laneVendors(ln).length ? "工種の外注：" + laneVendors(ln).map(v => (v.業者 || "外注") + " " + (+v.人数 || 0) + "名").join("・") : "";
}
$("bLane").addEventListener("change", numPlaceholder);
// 工種を変えたとき、外注の行をまだ触っていなければ、選んだ工種の外注に合わせる
$("bLane").addEventListener("change", () => { if (barCtx && !barCtx.gaiTouched) setGaiRows(laneVendors(calLane())); });
/* 外注の行（2026-11-18 夜 ユーザー：外注業者を増やす・消すボタン）。1行＝業者名＋人数。業者名の候補は前に入れた業者 */
function gaiRow(v) {
  return `<div class="grow"><input type="text" class="gy" list="gyoList" value="${esc(v.業者 || "")}" placeholder="業者名"><input type="text" class="num gn" inputmode="numeric" value="${v.人数 || v.人数 === 0 ? esc(String(v.人数)) : ""}"> 名` +
    `<button type="button" class="danger small" data-gdel title="この外注を消す">✕</button></div>`;
}
function setGaiRows(list) {
  $("bGaiRows").innerHTML = (list || []).map(gaiRow).join("");
  $("gyoList").innerHTML = [...new Set(Object.values(S.files).flatMap(f => (f.doc && f.doc.段 || []).filter(hasGai).map(l => l.業者).concat((f.doc && f.doc.バー || []).flatMap(b => (b.外注 || []).map(v => v.業者)))).filter(Boolean))]
    .sort((a, b) => a.localeCompare(b, "ja")).map(g => `<option value="${esc(g)}">`).join("");
}
function getGaiRows() {
  return [...$("bGaiRows").children].map(r => ({ 業者: r.querySelector(".gy").value.trim(), 人数: parseInt(toHalf(r.querySelector(".gn").value).trim() || "0", 10) || 0 }))
    .filter(v => v.業者 || v.人数);
}
$("bGaiAdd").onclick = () => { barCtx.gaiTouched = true; $("bGaiRows").insertAdjacentHTML("beforeend", gaiRow({})); if (!IS_TOUCH()) $("bGaiRows").lastElementChild.querySelector(".gy").focus(); };
$("bGaiRows").addEventListener("click", e => { if ("gdel" in e.target.dataset) { barCtx.gaiTouched = true; e.target.closest(".grow").remove(); } });
$("bGaiRows").addEventListener("input", e => {
  barCtx.gaiTouched = true;
  if (e.target.classList.contains("gn")) { const t = toHalf(e.target.value).replace(/[^\d]/g, ""); if (t !== e.target.value) e.target.value = t; }
});
function showHeadInfo() {
  let a = $("bFrom").value, z = $("bTo").value;
  if (z < a) [a, z] = [z, a];
  for (const [f, id] of [["人数日", "bHeadInfo"], ["社員数日", "bStfHeadInfo"]]) {
  const ks = Object.keys(barCtx[f] || {}).filter(k => k >= a && k <= z);
  $(id).textContent = ks.length ? `日ごとに変えた日 ${ks.length}日（${ks.sort().slice(0, 3).map(md).join("・")}${ks.length > 3 ? "…" : ""}）` : "";
  }
}
/* 日ごとの人数の小窓は 作業員（外注だけの工種は外注）と 社員 で同じものを使う。headFor＝barCtx のどちらを直すか */
let headFor = "人数日";
const headWho = () => headFor === "社員数日" ? "社員" : isGai(calLane()) ? "外注" : "作業員";
["bFrom", "bTo"].forEach(id => $(id).addEventListener("change", showHeadInfo));
function drawHeadCal() {
  let a = $("bFrom").value, z = $("bTo").value;
  if (z < a) [a, z] = [z, a];
  const ln = calLane(), b = { 休み: barCtx.休み, 出勤: barCtx.出勤 };
  const ph = String(headBase());
  const h = [];
  for (let m = a.slice(0, 7) + "-01"; m <= z; m = keyOf(new Date(+m.slice(0, 4), +m.slice(5, 7), 1))) {
    h.push(`<div class="cal"><div class="calm">${+m.slice(0, 4)}年${+m.slice(5, 7)}月</div><div class="calg hg">` +
      [...WD].map((x, i) => `<div class="calw ${i === 0 ? "sun" : i === 6 ? "sat" : ""}">${x}</div>`).join("") +
      `<div></div>`.repeat(dayDow(m)));
    for (let k = m; k.slice(0, 7) === m.slice(0, 7); k = dayAdd(k, 1)) {
      const hol = holidayOf(k), wd = dayDow(k), num = `<span class="${hol || wd === 0 ? "red" : wd === 6 ? "blue" : ""}">${+k.slice(8)}</span>`;
      if (k < a || k > z) { h.push(`<div class="cald out">${num}</div>`); continue; }
      if (!barWorks(ln, b, k)) { h.push(`<div class="cald hd hoff" title="休み">${num}<i>休</i></div>`); continue; }
      const v0 = barCtx[headFor][k], v = v0 == null || v0 === "" ? "" : String((parseHead(v0) || { total: v0 }).total);   // 前の "2+4" は 6
      h.push(`<div class="cald hd ${v ? "ov" : ""}">${num}<input type="text" inputmode="tel" data-k="${k}" value="${esc(v)}" placeholder="${esc(ph)}" title="${esc(md(k) + "の" + headWho() + "の人数（空＝ふだん " + ph + "名）")}"></div>`);
    }
    h.push(`</div></div>`);
  }
  $("headBody").innerHTML = h.join("");
  sumHeadCal();
}
// 日ごとの人数の「ふだん」：作業員（外注だけの工種は外注の合計）
function headBase() {
  const ln = calLane(), t = toHalf($("bNum").value).trim();
  if (headFor === "社員数日") { const s = toHalf($("bStf").value).trim(); return s !== "" ? parseInt(s, 10) || 0 : laneStaffN(ln); }
  if (isGai(ln)) return getGaiRows().reduce((a, v) => a + v.人数, 0);
  return t !== "" ? parseInt(t, 10) || 0 : workersBase({}, ln);
}
function sumHeadCal() {
  const base = { total: headBase() };
  let tot = 0, n = 0, bad = 0;
  $("headBody").querySelectorAll("input[data-k]").forEach(i => {
    const v = i.value.trim(), p = v ? parseHead(v) : base;
    i.parentElement.classList.toggle("ov", !!v); i.classList.toggle("bad", !!v && !p);
    if (v && !p) bad++;
    if (p) tot += p.total;
    n++;
  });
  $("headSum").textContent = `作業する日 ${n}日　のべ ${tot}人` + (bad ? `　（数字でない欄が ${bad} か所）` : "");
}
$("headBody").addEventListener("input", e => {
  const i = e.target;
  if (!i.dataset.k) return;
  const t = toHalf(i.value).replace(/[^\d]/g, "");
  if (t !== i.value) i.value = t;
  sumHeadCal();
});
function openHead(f) {
  headFor = f;
  if (!$("bFrom").value || !$("bTo").value) { alert("先に開始と終了を入れてください。"); return; }
  $("dHeadTtl").textContent = "日ごとの" + headWho() + "の人数　" + ($("bWork").value || "（作業名なし）");
  drawHeadCal();
  openDlg($("dHead"));
}
$("bHeadBtn").onclick = () => openHead("人数日");
$("bStfHeadBtn").onclick = () => openHead("社員数日");
$("bHeadReset").onclick = () => { $("headBody").querySelectorAll("input[data-k]").forEach(i => { i.value = ""; }); sumHeadCal(); };
$("bHeadCancel").onclick = () => $("dHead").close();
$("fHead").addEventListener("submit", e => {
  e.preventDefault();
  const ins = [...$("headBody").querySelectorAll("input[data-k]")];
  const bad = ins.find(i => i.value.trim() && !parseHead(i.value));
  if (bad) { alert(md(bad.dataset.k) + " の人数が数字ではありません（例：3、0）。"); bad.focus(); return; }
  // 欄の無い日（休みの日など）に前から入っていた分は残す（休みを戻したときのため。期間の外はバーの保存で捨てる）
  const keep = Object.fromEntries(Object.entries(barCtx[headFor]).filter(([k]) => !ins.some(i => i.dataset.k === k)));
  for (const i of ins) if (i.value.trim()) keep[i.dataset.k] = String(parseHead(i.value).total);
  barCtx[headFor] = keep;
  $("dHead").close();
  showHeadInfo();
});

// 社員・従業員を名簿の一覧（フルネーム）から選ぶ。選んである人は ✓。もう一度選ぶと外す
let autoNum = true;
const PICK = { 従業員: ["bEmp", "bEmpPick"] };

function drawPick(field) {
  const [inp, box] = PICK[field], list = namesFor(field);
  const cur = splitNames($(inp).value).map(x => resolveName(x, list));
  $(box).innerHTML = `<option value="">＋ 選ぶ</option>` +
    list.map(n => `<option value="${esc(n)}">${cur.includes(n) ? "✓ " : "　 "}${esc(n)}</option>`).join("");
  $(box).value = "";
}
function afterPick(field) {
  if (field === "従業員" && autoNum) { const c = splitNames($("bEmp").value).length; $("bNum").value = c || ""; }
}
Object.entries(PICK).forEach(([field, [inp, box]]) => {
  $(box).addEventListener("change", e => {
    const n = e.target.value;
    if (!n) return;
    const list = namesFor(field);
    let cur = splitNames($(inp).value).map(x => resolveName(x, list));
    cur = cur.includes(n) ? cur.filter(x => x !== n) : [...cur, n];
    $(inp).value = cur.join("、");
    drawPick(field); afterPick(field);
  });
  $(inp).addEventListener("input", () => { drawPick(field); afterPick(field); });
});

/* ---------- ハンドルで順番を入れ替える（2026-11-11 ユーザー指定） ----------
   工程表の工種の行・現場の設定の工種の行の左の ⠿ をつかんで上下に動かす。同じ親の中（兄弟）だけで動き、下位の工種も一緒に動く */
let ldrag = null;
function ldRows(box, inDlg) {
  const rows = [...box.children].filter(r => inDlg ? r.classList.contains("ln") : r.dataset.lane && r.dataset.dep != null);
  const dep = r => inDlg ? dDep(r) : +r.dataset.dep || 0;
  return rows.map((r, i) => { let j = i + 1; while (j < rows.length && dep(rows[j]) > dep(r)) j++; return { r, d: dep(r), blk: rows.slice(i, j) }; })
    .map((x, i, all) => { let p = null; for (let k = i - 1; k >= 0; k--) if (all[k].d < x.d) { p = all[k].r; break; } return { ...x, p }; });
}
/* 2026-11-11 ユーザー（試して）：つかんでも手がグーにならない／つかんだ行が上へ動き、上の行が下へ下がるように見えない
   → つかんでいる間は手をグー（body.ldragging）。つかんだ行（と下位）は指・マウスについて動き、ほかの兄弟の行は空いた所へ滑って入れ替わって見える。離すと決まる */
const ldShift = (x, px) => x.blk.forEach(r => { r.style.transform = px ? `translateY(${px}px)` : ""; });
document.addEventListener("pointerdown", e => {
  const hd = e.target.closest(".lhandle");
  if (!hd || (e.pointerType === "mouse" && e.button !== 0)) return;
  const inDlg = !!hd.closest("#sLanes"), row = hd.closest(inDlg ? ".ln" : ".lane");
  const box = inDlg ? $("sLanes") : row.parentNode;
  const all = ldRows(box, inDlg), me = all.find(x => x.r === row);
  if (!me) return;
  e.preventDefault(); e.stopPropagation();
  const sibs = all.filter(x => x.p === me.p && x.d === me.d);
  const rect = x => { const a = x.blk[0].getBoundingClientRect(), z = x.blk[x.blk.length - 1].getBoundingClientRect(); return { top: a.top, bottom: z.bottom }; };
  sibs.forEach(x => { const r = rect(x); x.top = r.top; x.h = r.bottom - r.top; x.mid = (r.top + r.bottom) / 2; });
  ldrag = { inDlg, me, sibs, i0: sibs.indexOf(me), y0: e.clientY, id: inDlg ? row.dataset.id : row.dataset.lane, site: !inDlg && row.closest(".site").dataset.site, slot: null, pid: e.pointerId };
  me.blk.forEach(r => r.classList.add("lifting"));
  sibs.forEach(x => { if (x !== me) x.blk.forEach(r => r.classList.add("ldslide")); });
  document.body.classList.add("ldragging");
  try { hd.setPointerCapture(e.pointerId); } catch (x) { }
}, true);
window.addEventListener("pointermove", e => {
  if (!ldrag || e.pointerId !== ldrag.pid) return;
  e.stopPropagation(); e.preventDefault();
  const d = ldrag, me = d.me, others = d.sibs.filter(x => x !== me);
  // 動かせる範囲は兄弟の中だけ（いちばん上の兄弟の上・いちばん下の兄弟の下まで）
  const first = d.sibs[0], last = d.sibs[d.sibs.length - 1];
  const minDy = first.top - me.top, maxDy = (last.top + last.h) - (me.top + me.h);
  const dy = Math.max(minDy, Math.min(maxDy, e.clientY - d.y0));
  ldShift(me, dy);
  const c = me.mid + dy;
  let slot = 0;
  others.forEach(x => { if (x.mid < c) slot++; });
  d.slot = slot;
  // 空いた所へほかの行を滑らせる：もとより上の行で新しい位置より下になるものは下へ、もとより下の行で上になるものは上へ
  others.forEach((x, j) => ldShift(x, j < d.i0 && j >= slot ? me.h : j >= d.i0 && j < slot ? -me.h : 0));
}, true);
function ldEnd(e, cancel) {
  if (!ldrag || e.pointerId !== ldrag.pid) return;
  e.stopPropagation();
  const d = ldrag; ldrag = null;
  document.body.classList.remove("ldragging");
  d.sibs.forEach(x => x.blk.forEach(r => { r.classList.remove("lifting", "ldslide"); r.style.transform = ""; }));
  if (cancel || d.slot == null || d.slot === d.i0) return;   // 動かしていない・同じ所
  const others = d.sibs.filter(x => x !== d.me), target = others[d.slot] || null;
  if (d.inDlg) {
    if (target) target.blk[0].before(...d.me.blk);
    else { const lastO = others[others.length - 1]; lastO.blk[lastO.blk.length - 1].after(...d.me.blk); }
  } else {
    const before = target ? target.r.dataset.lane : null, id = d.id;
    mutate(fileOfSite(d.site), doc => moveLaneBlock(doc, id, before));
  }
}
window.addEventListener("pointerup", e => ldEnd(e, false), true);
window.addEventListener("pointercancel", e => ldEnd(e, true), true);

/* ---------- 現場の小窓 ---------- */
let siteCtx = null;
const laneRuleText = ln => "作業：平日" + (ln.土 !== false ? "・土" : "") + (ln.日 === true ? "・日" : "") + (ln.祝 === true ? "・祝" : "");
/* 工種の行（2026-11-11 ユーザー指定で作り替え）：左のハンドルで並べ替え、◀▶ で階層（下位の工種）、✕ の横の ＋ で下に空の行。
   作業員 〇人＋〇人 と 外注 業者名 〇人 を両方入れられる（共同作業） */
function laneRow(l, dep = 0) {
  const ck = (key, label, def) => `<label class="dw"><input type="checkbox" data-k="${key}" ${(l[key] ?? def) ? "checked" : ""}>${label}</label>`;
  const kb = laneKubun(l), gai = isGai(l), jg = jointGai(l);
  const own = gai ? "" : l.人数, gy = gai ? l.業者 || "" : jg ? l.業者 || "" : "", gn = gai ? l.人数 : jg ? l.外注人数 : "";
  const sn = laneStaffN(l), wn = gai ? "" : laneWorkers(l);   // 社員・作業員の人数
  return `<div class="ln" data-id="${esc(l.id)}" data-depth="${dep}" style="--d:${dep}"><span class="lhandle" title="つかんで上下に動かすと順番を入れ替え（下位の工種も一緒に動く）">⠿</span><span class="lind"></span>` +
    `<select class="kb"><option ${kb === "昼" ? "selected" : ""}>昼</option><option ${kb === "夜" ? "selected" : ""}>夜</option></select>` +
    `<input type="text" class="wk" value="${esc(laneWork(l))}" placeholder="作業名（例：立坑工）">` +
    `<span class="lhd" title="この工種のふだんの人数（社員＋作業員）。社員が行かない工種は社員を空のまま。人の流れの 労務人数（社員）・（従業員）で数える"><b>社員</b><input type="text" class="hn" data-h="0" inputmode="numeric" value="${sn || ""}">名` +
    `<b>作業員</b><input type="text" class="hn" data-h="1" inputmode="numeric" value="${wn}">名</span>` +
    `<span class="lgai" title="外注の業者名とふだんの人数（作業員と両方入れると共同作業）"><b>外注</b><input type="text" class="gy" list="gyoList" value="${esc(gy)}" placeholder="業者名">` +
    `<input type="text" class="hn" data-h="g" inputmode="numeric" value="${gn ? esc(String(parseHead(gn)?.total ?? "")) : ""}">名</span>` +
    ck("土", "土", true) + ck("日", "日", false) + ck("祝", "祝", false) +
    `<label class="dw ldn" title="終わった工種。工程表ではたたんで隠す（下位の工種も）"><input type="checkbox" data-done ${l.完了 ? "checked" : ""}>完了</label>` +
    `<button type="button" class="sub small" data-ind="-1" title="上の階層へ（親の工種と同じ並びに出す）">◀</button><button type="button" class="sub small" data-ind="1" title="下位の工種にする（すぐ上の同じ階層の工種の下へ）">▶</button>` +
    `<button type="button" class="danger small" data-del title="この工種を消す（下位の工種も）">✕</button><button type="button" class="sub small" data-add title="下に空の行を足す">＋</button></div>`;
}
// 現場の設定の工種の行：階層（data-depth）で親子を決める。親＝上にある、1つ浅い行
const dRows = () => [...$("sLanes").children];
const dDep = r => +r.dataset.depth || 0;
const setDep = (r, d) => { r.dataset.depth = d; r.style.setProperty("--d", d); };
function dBlock(r) { const rows = dRows(), i = rows.indexOf(r), d = dDep(r), out = [r]; for (let j = i + 1; j < rows.length && dDep(rows[j]) > d; j++) out.push(rows[j]); return out; }
function dParent(r) { const rows = dRows(), d = dDep(r); for (let j = rows.indexOf(r) - 1; j >= 0; j--) if (dDep(rows[j]) < d) return rows[j]; return null; }
function dPrevSib(r) { const rows = dRows(), d = dDep(r); for (let j = rows.indexOf(r) - 1; j >= 0; j--) { const x = dDep(rows[j]); if (x < d) return null; if (x === d) return rows[j]; } return null; }
const LANE_DEPTH_MAX = 4;
/* 2026-11-17：職長＋作業員の欄（段.職長数・段.作業員数）を作った → 2026-11-18 夕 社員＋作業員に変えた（下） */
/* 2026-11-18 夕 ユーザー：職長＋作業員 → 社員＋作業員。作業員の欄＝自社の作業員（従業員）の人数で、段.人数 にも同じ数を書く。
   前の 職長＋作業員（段.職長数・段.作業員数、または 段.人数 "1+3"）は、どちらも作業員なので足して作業員の欄に出す（人の流れの従業員の数は変わらない） */
function laneWorkers(l) {
  if (!l) return "";
  if (l.職長数 != null || l.作業員数 != null) return String((+l.職長数 || 0) + (+l.作業員数 || 0));
  const p = parseHead(l.人数 || "");
  return p ? String(p.total) : "";
}
function laneHeadOf(r) {
  const b = toHalf(r.querySelector('.lhd input.hn[data-h="1"]').value).trim();
  return b ? String(parseInt(b, 10) || 0) : "";
}
function openSite(id) {
  const s = id ? S.files[fileOfSite(id)].doc : null;
  siteCtx = { id, lanes: s ? s.段.map(l => l.id) : [] };
  $("dSiteTtl").textContent = s ? "現場の設定" : "現場を追加";
  $("sName").value = s ? nm(s) : "";
  $("sCode").value = s ? s.コード || "" : "";
  $("sDone").checked = !!(s && s.完了);
  $("sTanto").value = s ? s.担当 || "" : "";
  // 週間工程表に出す（2026-10-13）
  $("sKouji").value = s ? officialOf(s) : "";
  $("sKiFrom").value = s ? s.工期自 || "" : ""; $("sKiTo").value = s ? s.工期至 || "" : "";
  $("sAddr").value = s ? s.住所 || "" : "";
  siteCtx.map = undefined;   // undefined＝変えない／mapCrop＝新しい画像・切り取りを直した／null＝外す
  showMapBox(null);
  if (s && s.地図) loadMap(s).then(u => { if (siteCtx && siteCtx.id === s.id && siteCtx.map === undefined) showMapBox(u); });
  const T = treeInfo(s ? s.段 : [{ id: newId("l"), 区分: "昼", 名前: "" }]);
  $("sLanes").innerHTML = T.order.map(l => laneRow(l, T.depth[l.id])).join("");
  // 業者名の候補：どの現場でも前に入れた業者名
  $("gyoList").innerHTML = [...new Set(Object.values(S.files).flatMap(f => (f.doc && f.doc.段 || []).filter(hasGai).map(l => l.業者).filter(Boolean)))]
    .sort((a, b) => a.localeCompare(b, "ja")).map(g => `<option value="${esc(g)}">`).join("");
  $("bSiteDel").hidden = !s; $("bSiteUp").parentElement.hidden = !s;
  // ▲▼ は「設定順」の並びを変える。ほかの並びで見ているときは、その旨を出す
  $("sOrdNote").hidden = sortBy === "manual";
  openDlg($("dSite"));
  if (!s && !IS_TOUCH()) $("sName").focus();
}
// 使用方法は別の窓（2026-10-14 ユーザー：説明の帯をやめて場所を空ける。パソコン用とスマホ用を分ける）
$("bHelp").onclick = () => {
  const touch = matchMedia("(pointer: coarse)").matches;
  const w = window.open("help.html?v=" + encodeURIComponent($("ver").textContent) + (touch ? "#sp" : "#pc"), "kotei_help", touch ? "" : "width=820,height=900");
  if (w) w.focus();
};
$("sLanes").addEventListener("input", e => { if (e.target.classList.contains("hn")) { const t = toHalf(e.target.value).replace(/[^\d]/g, ""); if (t !== e.target.value) e.target.value = t; } });
$("sLanes").addEventListener("click", e => {
  const row = e.target.closest(".ln"), btn = e.target.closest("button");
  if (!row || !btn) return;
  if (btn.dataset.ind) {
    const blk = dBlock(row), d = dDep(row);
    if (btn.dataset.ind === "1") {
      // ▶ 下位にする：すぐ上の同じ階層の工種の、いちばん下の子になる（いまの場所のまま）
      if (!dPrevSib(row)) { toast("すぐ上に同じ階層の工種が無いので、下位にできません"); return; }
      if (Math.max(...blk.map(dDep)) >= LANE_DEPTH_MAX) { toast(`下位は ${LANE_DEPTH_MAX} 段までです`); return; }
      blk.forEach(r => setDep(r, dDep(r) + 1));
    } else {
      // ◀ 上の階層へ：親の工種（とその下位）のすぐ後ろへ出て、親と同じ階層になる
      if (!d) { toast("いちばん上の階層です"); return; }
      const p = dParent(row), rest = dBlock(p).filter(x => !blk.includes(x));
      rest[rest.length - 1].after(...blk);
      blk.forEach(r => setDep(r, dDep(r) - 1));
    }
  } else if ("add" in btn.dataset) {
    // ＋：この工種（と下位）のすぐ下に、同じ階層の空の行
    const blk = dBlock(row);
    blk[blk.length - 1].insertAdjacentHTML("afterend", laneRow({ id: newId("l"), 区分: row.querySelector("select.kb").value, 名前: "" }, dDep(row)));
    blk[blk.length - 1].nextElementSibling.querySelector("input.wk").focus();
  } else if ("del" in btn.dataset) {
    const blk = dBlock(row);
    if (dRows().length - blk.length < 1) { alert("工種は1つ以上要ります。"); return; }
    // バーのある工種も消せる（2026-10-13 ユーザー指定）。バーも一緒に消える。下位の工種も一緒（2026-11-11）。決まるのは「保存」のとき
    const s = siteCtx.id && S.files[fileOfSite(siteCtx.id)].doc, ids = blk.map(r => r.dataset.id);
    const n = s ? s.バー.filter(b => ids.includes(b.段)).length : 0;
    const msg = (blk.length > 1 ? `下位の工種 ${blk.length - 1} つも一緒に消えます。` : "") + (n ? `工種のバー ${n} 本も一緒に消えます。` : "");
    if (msg && !confirm(msg + "（「保存」を押したとき）よろしいですか？\n残しておくなら「完了」にチェックすると、たたんで隠せます。")) return;
    blk.forEach(r => r.remove());
  }
});
$("sName").addEventListener("change", () => {
  const n = $("sName").value.trim(), x = M().現場.find(s => s.略称 === n) || M().現場.find(s => s.名前 === n);
  if (!x) return;
  // 現場名は配置表の書き方（略称）、マスタの正式な名前は 正式工事名 へ
  if (x.略称 && n !== x.略称) $("sName").value = x.略称;
  if (!$("sKouji").value && x.名前 && x.名前 !== $("sName").value) $("sKouji").value = x.名前;
  if (!$("sCode").value) $("sCode").value = x.コード || "";
  if (!$("sTanto").value && x.担当) $("sTanto").value = resolveName(x.担当, namesFor("社員"));
  if (!$("sAddr").value && x.場所) $("sAddr").value = x.場所;
});
/* 工種を足すとき、たたむ／そのまま／消す を選ぶ（2026-10-13 ユーザー指定）
   出すのは ①終わった工種（バーがあって、どのバーも今日より前に終わっている）がある ②完了でない工種がもう3つ以上ある（増えすぎないように）とき。
   一覧は完了でない工種ぜんぶ。終わった工種は「たたむ」、まだの工種は「そのまま」をはじめに選んでおく */
const LANE_MAX = 3;
function addLaneRow() { $("sLanes").insertAdjacentHTML("beforeend", laneRow({ id: newId("l"), 区分: "昼", 名前: "" })); $("sLanes").lastElementChild.querySelector("input.wk").focus(); }
$("fOld").addEventListener("submit", e => {
  e.preventDefault();
  const picks = [...$("oldBody").children].map(d => ({ id: d.dataset.id, v: d.querySelector("input:checked").value }));
  const dels = picks.filter(p => p.v === "消す");
  if (dels.length) {
    const s = S.files[fileOfSite(siteCtx.id)].doc;
    const n = s.バー.filter(b => dels.some(p => p.id === b.段)).length;
    if (!confirm(`工種 ${dels.length} 件とそのバー ${n} 本を消します（現場の設定の「保存」を押したとき）。よろしいですか？`)) return;
  }
  for (const p of picks) {
    const row = $("sLanes").querySelector(`.ln[data-id="${CSS.escape(p.id)}"]`);
    if (!row) continue;
    if (p.v === "たたむ") row.querySelector("input[data-done]").checked = true;
    if (p.v === "消す") row.remove();
  }
  $("dOld").close();
  addLaneRow();
});
$("bOldCancel").onclick = () => $("dOld").close();
$("fSite").addEventListener("submit", e => {
  e.preventDefault();
  const name = $("sName").value.trim();
  if (!name) return;
  const stack = [];
  const lanes = dRows().map(r => {
    const l = { id: r.dataset.id, 区分: r.querySelector("select.kb").value, 名前: r.querySelector("input.wk").value.trim() };
    // 親：上にある 1つ浅い行（段の並びは 親のすぐ後ろに子）
    const d = Math.min(dDep(r), stack.length); stack.length = d;
    if (d) l.親 = stack[d - 1];
    stack.push(l.id);
    r.querySelectorAll("input[data-k]").forEach(c => { l[c.dataset.k] = c.checked; });
    if (r.querySelector("input[data-done]").checked) l.完了 = true;
    const own = laneHeadOf(r), gy = r.querySelector("input.gy").value.trim(), gt = toHalf(r.querySelector('input.hn[data-h="g"]').value).trim();
    const gn = gt ? String(parseInt(gt, 10) || 0) : "";
    // 外注だけなら前の形（種別＝外注・人数＝外注の人数）、作業員も入っていれば 人数＝作業員・業者・外注人数
    if (!own && (gy || gn)) { l.種別 = "外注"; if (gy) l.業者 = gy; if (gn) l.人数 = gn; }
    else { if (own) l.人数 = own; if (gy) l.業者 = gy; if (gn) l.外注人数 = gn; }
    // 社員の人数（空・0 は残さない＝社員は行かない）。作業員は 段.人数 と同じ数を 段.作業員数 にも（前の 職長数・社員の名前は残さない）
    const sA = parseInt(toHalf(r.querySelector('.lhd input.hn[data-h="0"]').value).trim() || "0", 10) || 0;
    if (sA) l.社員数 = sA;
    if (own) l.作業員数 = +own;
    return l;
  });
  // その日だけの休み・出勤は、保存するときの最新の中身から引き継ぐ
  const keepDays = (doc, l) => { const o = (doc.段 || []).find(x => x.id === l.id); return { ...l, 休み: o ? o.休み || [] : [], 出勤: o ? o.出勤 || [] : [] }; };
  const v = { 名前: name, 完了: $("sDone").checked, 略称: name, コード: toHalf($("sCode").value.trim()), 担当: resolveName($("sTanto").value.trim(), namesFor("社員")),
    工事名: $("sKouji").value.trim(), 工期自: $("sKiFrom").value, 工期至: $("sKiTo").value, 住所: $("sAddr").value.trim() };
  if (siteCtx.map === null) v.地図 = null;
  const newMap = siteCtx.map;
  if (siteCtx.id) {
    // この小窓で消した工種（開いたときにあって、いま無いもの）のバーも消す。ほかの人が同時に足した工種は残す
    const opened = siteCtx.lanes || [], gone = opened.filter(id => !lanes.some(l => l.id === id));
    if (newMap) { const sid = siteCtx.id; renderMap(newMap).then(m => saveMap(sid, m)); }
    mutate(fileOfSite(siteCtx.id), doc => {
      Object.assign(doc, v);
      const extra = (doc.段 || []).filter(l => !opened.includes(l.id) && !lanes.some(x => x.id === l.id));
      doc.段 = [...lanes.map(l => keepDays(doc, l)), ...extra];
      if (gone.length) doc.バー = doc.バー.filter(b => !gone.includes(b.段));
    });
  } else {
    const id = newId("s"), file = fileOfSite(id);
    const maxOrd = Math.max(0, ...sites().map(s => s.並び ?? 0));
    S.files[file] = { doc: { id, ...v, 段: lanes, バー: [], 並び: maxOrd + 10 }, eTag: null, pending: [], saving: false, timer: null, err: null };
    mutate(file, () => { });
    if (newMap) renderMap(newMap).then(m => saveMap(id, m));
  }
  $("dSite").close();
});
$("bSiteCancel").onclick = () => $("dSite").close();

/* 現場の地図（2026-10-13 ユーザー：週間工程表の右の地図は別に用意して貼り付けたい）
   工程データ\地図_<現場id>.jpg に置く（.json ではないので30秒ごとの読み直しには入らない）。現場.地図＝入れた時刻（版）。
   画像は長い辺 1400px の JPEG に縮めてから保存。読んだものは S.maps に覚える */
S.maps = {};
const mapFile = id => "地図_" + id + ".jpg";
async function loadMap(s) {
  if (!s || !s.地図) return null;
  const c = S.maps[s.id];
  if (c && c.ver === s.地図) return c.url;
  try { const url = await store.getRaw(mapFile(s.id)); S.maps[s.id] = { ver: s.地図, url }; return url; }
  catch (e) { console.error(e); return null; }
}
function saveMap(id, m) {
  const ver = Date.now();
  toast("地図を保存しています…");
  store.putRaw(mapFile(id), m.blob)
    .then(() => { S.maps[id] = { ver, url: m.url }; mutate(fileOfSite(id), d => { d.地図 = ver; }); toast("地図を保存しました"); })
    .catch(e => { console.error(e); toast("地図の保存に失敗：" + e.message); });
}
// 画像を読み終わるまで待つ（decode() は画面が隠れていると終わらないことがあるので onload。5秒で諦める）
const loadImg = src => new Promise(ok => { const i = new Image(); const t = setTimeout(() => ok(null), 5000); i.onload = () => { clearTimeout(t); ok(i); }; i.onerror = () => { clearTimeout(t); ok(null); }; i.src = src; });
/* 地図の切り取り（2026-10-14 ユーザー：Excel の週間工程表にちょうどいい縦横比に加工したい・ドラッグ＆ドロップでも入れたい）
   枠＝Excel の地図の場所（AA〜AJ 列 × 4行目〜記事の下。作業8行のとき 幅 247.5pt・高さ 528pt。出した Excel を実際の Excel で測った）と同じ縦横の比。
   画像は枠の中でつかんで動かす・大きさを変える。はじめは「全体を入れる」（余りは白）。保存は 754×1400px の JPEG。
   mapCrop＝{ img, s:倍率, x, y }（枠の左上からの位置・枠の px）。siteCtx.map に入れると「保存」で書く */
const MAP_RATIO = 247.5 / 462, MAP_FH = 300, MAP_FW = Math.round(MAP_FH * MAP_RATIO), MAP_OUT_H = 1400, MAP_OUT_W = Math.round(MAP_OUT_H * MAP_RATIO);
let mapCrop = null;
const mapFit = img => Math.min(MAP_FW / img.naturalWidth, MAP_FH / img.naturalHeight);
const mapFill = img => Math.max(MAP_FW / img.naturalWidth, MAP_FH / img.naturalHeight);
const mapMax = img => mapFill(img) * 4;
function mapClamp() {
  const c = mapCrop, W = c.img.naturalWidth * c.s, H = c.img.naturalHeight * c.s;
  c.x = W <= MAP_FW ? Math.min(Math.max(c.x, 0), MAP_FW - W) : Math.min(Math.max(c.x, MAP_FW - W), 0);
  c.y = H <= MAP_FH ? Math.min(Math.max(c.y, 0), MAP_FH - H) : Math.min(Math.max(c.y, MAP_FH - H), 0);
}
function mapZoomTo(ns, cx = MAP_FW / 2, cy = MAP_FH / 2) {
  const c = mapCrop, lo = mapFit(c.img), hi = mapMax(c.img);
  ns = Math.min(Math.max(ns, lo), hi);
  c.x = cx - (cx - c.x) * ns / c.s; c.y = cy - (cy - c.y) * ns / c.s; c.s = ns;
  mapClamp(); mapDraw();
}
function mapSetFit(fill) {
  const c = mapCrop; c.s = fill ? mapFill(c.img) : mapFit(c.img);
  c.x = (MAP_FW - c.img.naturalWidth * c.s) / 2; c.y = (MAP_FH - c.img.naturalHeight * c.s) / 2; mapDraw();
}
function mapDraw() {
  const box = $("sMapBox"), c = mapCrop;
  box.style.width = MAP_FW + "px"; box.style.height = MAP_FH + "px";
  box.classList.toggle("has", !!c);
  $("sMapDel").hidden = !c; $("sMapAdj").hidden = !c;
  if (!c) { box.innerHTML = `<span class="note">（地図なし）<br>この枠を押して Ctrl＋V で貼り付け、<br>または画像ファイルをドラッグ</span>`; return; }
  let im = box.querySelector("img");
  if (!im || im.src !== c.img.src) { box.innerHTML = ""; im = c.img; im.alt = "地図"; im.draggable = false; box.appendChild(im); }
  Object.assign(im.style, { left: c.x + "px", top: c.y + "px", width: c.img.naturalWidth * c.s + "px", height: c.img.naturalHeight * c.s + "px" });
  const lo = mapFit(c.img), hi = mapMax(c.img);
  $("sMapZoom").value = Math.round(100 * Math.log(c.s / lo) / Math.log(hi / lo));
}
// 画像を読んで枠に入れる。changed＝新しい画像（保存のとき書く）
async function setMapImage(src, changed) {
  const img = await loadImg(src);
  if (!img) throw new Error("画像を読めません");
  mapCrop = { img, s: 1, x: 0, y: 0 };
  mapSetFit(false);
  if (changed) siteCtx.map = mapCrop;
}
function mapTouched() { if (mapCrop) siteCtx.map = mapCrop; }
async function renderMap(c) {
  const cv = document.createElement("canvas"), k = MAP_OUT_W / MAP_FW;
  cv.width = MAP_OUT_W; cv.height = MAP_OUT_H;
  const x = cv.getContext("2d");
  x.fillStyle = "#fff"; x.fillRect(0, 0, cv.width, cv.height);
  x.imageSmoothingQuality = "high";
  x.drawImage(c.img, c.x * k, c.y * k, c.img.naturalWidth * c.s * k, c.img.naturalHeight * c.s * k);
  const blob = await new Promise(r => cv.toBlob(r, "image/jpeg", 0.85));
  return { blob, url: cv.toDataURL("image/jpeg", 0.85) };
}
function showMapBox(url) {
  mapCrop = null; mapDraw();
  if (url) setMapImage(url, false).catch(e => console.error(e));
}
async function takeMap(file) {
  if (!file || !/^image\//.test(file.type)) { toast("画像のファイルではありません"); return; }
  try { await setMapImage(URL.createObjectURL(file), true); toast("地図を入れました。枠に合わせて動かせます（「保存」で決まります）"); }
  catch (e) { console.error(e); toast("画像を読めませんでした"); }
}
$("sMapFile").onchange = e => { takeMap(e.target.files[0]); e.target.value = ""; };
$("sMapDel").onclick = () => { siteCtx.map = null; mapCrop = null; mapDraw(); };
$("sMapFit").onclick = () => { mapSetFit(false); mapTouched(); };
$("sMapFill").onclick = () => { mapSetFit(true); mapTouched(); };
$("sMapZoom").addEventListener("input", e => {
  const c = mapCrop; if (!c) return;
  const lo = mapFit(c.img), hi = mapMax(c.img);
  mapZoomTo(lo * Math.pow(hi / lo, e.target.value / 100)); mapTouched();
});
$("sMapBox").addEventListener("wheel", e => {
  if (!mapCrop) return;
  e.preventDefault();
  const r = $("sMapBox").getBoundingClientRect();
  mapZoomTo(mapCrop.s * (e.deltaY < 0 ? 1.1 : 1 / 1.1), e.clientX - r.left, e.clientY - r.top); mapTouched();
}, { passive: false });
$("sMapBox").addEventListener("pointerdown", e => {
  $("sMapBox").focus();
  if (!mapCrop || e.button > 0) return;
  e.preventDefault();
  const box = $("sMapBox"), sx = e.clientX, sy = e.clientY, ox = mapCrop.x, oy = mapCrop.y;
  try { box.setPointerCapture(e.pointerId); } catch (x) { }
  const mv = ev => { mapCrop.x = ox + ev.clientX - sx; mapCrop.y = oy + ev.clientY - sy; mapClamp(); mapDraw(); mapTouched(); };
  const up = () => { box.removeEventListener("pointermove", mv); box.removeEventListener("pointerup", up); box.removeEventListener("pointercancel", up); };
  box.addEventListener("pointermove", mv); box.addEventListener("pointerup", up); box.addEventListener("pointercancel", up);
});
// 小窓の中で画像を貼り付け（文字の欄に貼るときは文字のまま）
// Excel・Word からコピーした画像は、先頭に文字の形の image/svg+xml（ファイルとして取れない）、後ろに image/png が入る
// → ファイルとして取れる画像を使う。無ければ HTML の中の data: の画像
$("dSite").addEventListener("paste", e => {
  const cd = e.clipboardData; if (!cd) return;
  // Excel のセルをコピーすると絵（image/png）も一緒に入る → 文字の欄へ貼るときは文字のまま
  if (e.target.matches("input,textarea") && cd.getData("text/plain")) return;
  const files = [...cd.items || []].filter(i => i.kind === "file" && i.type.startsWith("image/"))
    .map(i => i.getAsFile()).filter(Boolean);
  const f = files.find(x => x.type !== "image/svg+xml") || files[0];
  if (f) { e.preventDefault(); takeMap(f); return; }
  const m = /<img[^>]+src="(data:image\/[^"]+)"/i.exec(cd.getData("text/html") || "");
  if (m) {
    e.preventDefault();
    setMapImage(m[1], true).then(() => toast("地図を入れました。枠に合わせて動かせます（「保存」で決まります）"))
      .catch(err => { console.error(err); toast("画像を読めませんでした"); });
    return;
  }
  if ([...cd.items || []].some(i => i.type.startsWith("image/"))) { e.preventDefault(); toast("この画像は貼り付けられません。画像として保存してから選ぶか、画面キャプチャで貼り付けてください"); }
});
// ドラッグ＆ドロップ（現場の小窓のどこへ落としてもよい）。ほかの所へ落としてもブラウザが画像を開いてしまわないように止める
const hasFiles = e => [...((e.dataTransfer || {}).types || [])].includes("Files");
document.addEventListener("dragover", e => { if (hasFiles(e)) e.preventDefault(); });
document.addEventListener("drop", e => { if (hasFiles(e)) e.preventDefault(); });
$("dSite").addEventListener("dragover", e => { if (!hasFiles(e)) return; e.preventDefault(); e.dataTransfer.dropEffect = "copy"; $("sMapBox").classList.add("drop"); });
$("dSite").addEventListener("dragleave", e => { if (!$("dSite").contains(e.relatedTarget)) $("sMapBox").classList.remove("drop"); });
$("dSite").addEventListener("drop", e => {
  $("sMapBox").classList.remove("drop");
  if (!hasFiles(e)) return;
  e.preventDefault();
  const f = [...e.dataTransfer.files].find(x => /^image\//.test(x.type));
  if (f) takeMap(f); else toast("画像のファイルを落としてください（jpg・png など）");
});
$("bSiteDel").onclick = () => {
  const s = S.files[fileOfSite(siteCtx.id)].doc;
  if (!confirm(`「${nm(s)}」を工程表から消します（バー ${s.バー.length} 本も見えなくなります）。よろしいですか？`)) return;
  mutate(fileOfSite(siteCtx.id), doc => { doc.消した = true; });
  $("dSite").close();
};
function moveSite(dir) {
  const list = sites(), i = list.findIndex(s => s.id === siteCtx.id), j = i + dir;
  if (j < 0 || j >= list.length) return;
  // 並びを10おきに振り直してから入れ替える（2つのファイルだけ書く）
  const a = list[i], b = list[j];
  const oa = (j + 1) * 10, ob = (i + 1) * 10;
  list.forEach((s, k) => { if (s !== a && s !== b && (s.並び ?? 0) !== (k + 1) * 10) { const ord = (k + 1) * 10; mutate(fileOfSite(s.id), d => { d.並び = ord; }); } });
  mutate(fileOfSite(a.id), d => { d.並び = oa; });
  mutate(fileOfSite(b.id), d => { d.並び = ob; });
}
$("bSiteUp").onclick = () => moveSite(-1);
$("bSiteDown").onclick = () => moveSite(1);

/* ---------- 上の操作 ---------- */
function setFrom(k) {
  // 期間を指定しているときは、長さを変えずに終わりの日も動かす
  if (spanOf() === "c") { const len = Math.max(0, dayDiff(fromKey(S.view.from), S.view.to)); S.view.to = dayAdd(fromKey(k), len); $("inTo").value = S.view.to; }
  S.view.from = fromKey(k); $("inFrom").value = S.view.from;
  try { localStorage.setItem("kotei_view", JSON.stringify(S.view)); } catch (e) { }
  render();
}
$("inFrom").onchange = e => e.target.value && setFrom(e.target.value);
$("inMonths").onchange = e => {
  const v = e.target.value;
  if (v === "c") { if (!S.view.to || S.view.to < fromKey(S.view.from)) S.view.to = range().end; }   // はじめは今の表示の終わりの日
  else S.view.months = parseInt(v, 10);
  S.view.span = v; showTo(); $("wrap").scrollLeft = 0; setFrom(S.view.from);
};
function showTo() { const c = spanOf() === "c"; $("inTo").hidden = $("toSep").hidden = !c; if (c) $("inTo").value = S.view.to; }
$("inTo").onchange = e => {
  const v = e.target.value; if (!v) return;
  if (v < fromKey(S.view.from)) { toast("終わりの日は最初の日より後にしてください"); $("inTo").value = S.view.to; return; }
  S.view.to = v; $("wrap").scrollLeft = 0; setFrom(S.view.from);
};
// ◀ ▶ は ○か月なら1か月ずつ（日はそのまま）、1日・○週間ならその長さの分。今日＝今日から
function stepView(dir) {
  const sp = spanOf(), n = parseInt(sp, 10), u = sp.slice(-1), f = fromKey(S.view.from);
  if (sp === "c") { setFrom(dayAdd(f, dir * (dayDiff(f, S.view.to) + 1))); return; }
  setFrom(u === "m" ? addMonths(f, dir) : dayAdd(f, dir * (u === "w" ? n * 7 : n)));
}
$("bPrev").onclick = () => stepView(-1);
$("bNext").onclick = () => stepView(1);
/* 表示する現場を選ぶ（2026-10-30 ユーザー：指定した現場だけ表示する機能）。その人のブラウザに覚える kotei_only（id の並び。null＝すべて） */
function openOnly() {
  const all = sortSites(sites()), on = onlySet();
  $("oSites").innerHTML = all.map(s => `<label class="${s.完了 ? "done" : ""}"><input type="checkbox" value="${esc(s.id)}" ${!on || on.has(s.id) ? "checked" : ""}>` +
    `${s.完了 ? "【完了】" : ""}${esc(nm(s))}${s.担当 ? `<span class="tanto">担当 ${esc(s.担当)}</span>` : ""}</label>`).join("");
  const tantos = [...new Set(all.map(s => s.担当).filter(Boolean))].sort((a, b) => a.localeCompare(b, "ja"));
  $("oTanto").innerHTML = `<option value="">担当で選ぶ…</option>` + tantos.map(t => `<option>${esc(t)}</option>`).join("");
  openDlg($("dOnly"));
}
$("bOnly").onclick = openOnly;
$("oAll").onclick = () => $("oSites").querySelectorAll("input").forEach(c => { c.checked = true; });
$("oNone").onclick = () => $("oSites").querySelectorAll("input").forEach(c => { c.checked = false; });
$("oTanto").onchange = e => {
  const t = e.target.value; if (!t) return;
  $("oSites").querySelectorAll("input").forEach(c => { const s = sites().find(x => x.id === c.value); c.checked = !!s && s.担当 === t; });
  e.target.value = "";
};
$("bOnlyCancel").onclick = () => $("dOnly").close();
$("fOnly").onsubmit = () => {
  const boxes = [...$("oSites").querySelectorAll("input")], ids = boxes.filter(c => c.checked).map(c => c.value);
  setOnly(ids.length === boxes.length ? null : ids);
};
$("bToday").onclick = () => { setFrom(todayKey()); $("wrap").scrollLeft = 0; };
$("bReload").onclick = () => { checkVersion(); pull().then(() => toast("最新にしました")); };
$("tabs").addEventListener("click", e => {
  const t = e.target.dataset.tab;
  if (!t) return;
  S.tab = t;
  try { localStorage.setItem("kotei_tab", t); } catch (e) { }
  document.querySelectorAll("#tabs button").forEach(b => b.classList.toggle("on", b.dataset.tab === t));
  $("pChart").hidden = t !== "chart"; $("pFlow").hidden = t !== "flow"; $("pList").hidden = t !== "list"; $("pSum").hidden = t !== "sum";
  document.body.classList.toggle("tabsum", t === "sum");   // 人数集計は期間を自分で持つので、上の期間の操作を隠す
  $("inLabor").parentElement.hidden = t !== "chart";
  render();
});
$("inShowDone").checked = showDone;
$("inLabor").checked = showLabor;
$("inLabor").onchange = e => { showLabor = e.target.checked; try { localStorage.setItem("kotei_labor", showLabor ? "1" : "0"); } catch (x) { } render(); };
$("inSort").value = sortBy;
$("inSort").onchange = e => { sortBy = e.target.value; try { localStorage.setItem("kotei_sort", sortBy); } catch (x) { } render(); };
$("inShowDone").onchange = e => { showDone = e.target.checked; try { localStorage.setItem("kotei_showDone", showDone ? "1" : "0"); } catch (x) { } render(); };
$("inListRange").onchange = renderList;
/* 2026-11-19 人の流れの案内の「工程表」ボタン：工程表タブへ切り替える */
if ($("bToChart")) $("bToChart").onclick = () => document.querySelector("#tabs [data-tab=chart]").click();
$("inFlowIdle").checked = flowIdle; $("inFlowPeople").checked = flowPeople; $("inFlowLanes").checked = flowLanes;
$("inFlowLanes").onchange = e => { flowLanes = e.target.checked; try { localStorage.setItem("kotei_flowLanes", flowLanes ? "1" : "0"); } catch (x) { } render(); };
$("inFlowIdle").onchange = e => { flowIdle = e.target.checked; try { localStorage.setItem("kotei_flowIdle", flowIdle ? "1" : "0"); } catch (x) { } render(); };
$("inFlowPeople").onchange = e => { flowPeople = e.target.checked; try { localStorage.setItem("kotei_flowPeople", flowPeople ? "1" : "0"); } catch (x) { } render(); };
$("inListQ").oninput = renderList;
$("flow").addEventListener("click", e => {
  const cp = e.target.closest("[data-cap]");
  if (cp) { setCap(cp.dataset.cap); return; }
  const td = e.target.closest("td[data-bar]");
  if (!td) return;
  const s = S.files[fileOfSite(td.dataset.site)].doc;
  openBar(s, s.バー.find(b => b.id === td.dataset.bar));
});
$("list").addEventListener("click", e => {
  const th = e.target.closest("th[data-sort]");
  if (th) { sortListBy(th.dataset.sort); return; }
  const tr = e.target.closest("tr.r");
  if (!tr) return;
  const s = S.files[fileOfSite(tr.dataset.site)].doc;
  openBar(s, s.バー.find(b => b.id === tr.dataset.bar));
});
window.addEventListener("beforeunload", e => {
  if (Object.values(S.files).some(f => f.pending.length || f.saving)) { e.preventDefault(); e.returnValue = ""; }
});
document.addEventListener("visibilitychange", () => { if (!document.hidden) pull(); });

let toastTimer = null;
function toast(msg, ms = 3000) {
  const el = $("toast"); el.textContent = msg; el.classList.add("on");
  clearTimeout(toastTimer); toastTimer = setTimeout(() => el.classList.remove("on"), ms);
}

/* ---------- 拡大縮小（2026-10-13 ユーザー：Ctrl＋ホイールでブラウザごと拡大すると誤動作する → 表だけを拡大縮小）
   Ctrl＋ホイール・Ctrl＋＋／－／0・上の「－ 100% ＋」・2本指ピンチ。上の操作や小窓の大きさは変えない。
   倍率はその人のブラウザに覚える（kotei_zoom）。CSS の zoom を表（#chart・人の流れ・一覧の表）にかける ---------- */
let ZOOM = 1;
try { ZOOM = Math.min(2, Math.max(0.4, +localStorage.getItem("kotei_zoom") || 1)); } catch (e) { }
const scroller = () => S.tab === "chart" ? $("wrap") : S.tab === "flow" ? $("flow") : S.tab === "sum" ? $("sum") : $("list");
function applyZoom() {
  document.documentElement.style.setProperty("--z", ZOOM);
  // 拡大したときも現場名・工種名の列は広げない（2026-10-14 ユーザー指定）：左の列だけ 1/倍率 をかけて、見た目を 100% のままにする。縮小のときは一緒に縮む
  // 同日 ユーザー：字は小さくしない → 左の列は 倍率の平方根 だけ大きくする（200% で約 1.4 倍。幅も字も）
  document.documentElement.style.setProperty("--lz", leftScale() / ZOOM);
  document.documentElement.style.setProperty("--lfz", leftScale() / ZOOM);
  $("bZoom").textContent = Math.round(ZOOM * 100) + "%";
  calibrateLeft();
}
/* 左の列の打ち消しを、実際に表示された大きさで合わせる（2026-10-14 ユーザー：タブレットでは拡大するほど字が小さくなった）。
   CSS の zoom の効き方はブラウザ（版）で違い、字の大きさに 1/倍率 が二重に効くことがある。
   #chart の中に 幅 100px・字 100px の見本を置いて実際の大きさを測り、見た目が 100px × leftScale() になるよう --lz（幅）・--lfz（字）を2回まで直す。
   縮小のとき（倍率 1 以下）は打ち消さない */
const leftScale = () => ZOOM > 1 ? Math.sqrt(ZOOM) : ZOOM;   // 左の列の見た目の倍率
function calibrateLeft() {
  const chart = $("chart"), root = document.documentElement.style, T = leftScale();
  if (!chart || ZOOM <= 1) { root.setProperty("--lz", 1); root.setProperty("--lfz", 1); return; }
  const p = document.createElement("div");
  p.style.cssText = "position:absolute;left:0;top:0;visibility:hidden;pointer-events:none;width:calc(100px * var(--lz, 1));height:10px";
  const f = document.createElement("span");
  f.style.cssText = "position:absolute;left:0;top:0;visibility:hidden;pointer-events:none;font-size:calc(100px * var(--lfz, 1));line-height:1;white-space:nowrap;font-family:monospace";
  f.textContent = "0";
  chart.append(p, f);
  const f0 = (() => { const t = document.createElement("span"); t.style.cssText = "position:absolute;visibility:hidden;font-size:100px;line-height:1;font-family:monospace"; t.textContent = "0"; document.body.append(t); const h = t.getBoundingClientRect().height; t.remove(); return h; })();
  for (let i = 0; i < 2; i++) {
    const w = p.getBoundingClientRect().width, h = f.getBoundingClientRect().height;
    if (!w || !h || !f0) break;   // 工程表が隠れている（ほかのタブ）
    const lz = +getComputedStyle(document.documentElement).getPropertyValue("--lz") || 1;
    const lfz = +getComputedStyle(document.documentElement).getPropertyValue("--lfz") || 1;
    if (Math.abs(w - 100 * T) > 0.5) root.setProperty("--lz", lz * 100 * T / w);
    if (Math.abs(h - f0 * T) > 0.5) root.setProperty("--lfz", lfz * f0 * T / h);
  }
  p.remove(); f.remove();
}
// ax, ay：画面上でこの点が動かないように拡大する（指やマウスの位置）。省けば表示の左上
function setZoom(z, ax, ay) {
  z = Math.min(2, Math.max(0.4, Math.round(z * 100) / 100));
  const sc = scroller(), r = sc.getBoundingClientRect();
  const mx = ax == null ? 0 : ax - r.left, my = ay == null ? 0 : ay - r.top;
  const cx = (sc.scrollLeft + mx) / ZOOM, cy = (sc.scrollTop + my) / ZOOM;
  ZOOM = z; applyZoom();
  sc.scrollLeft = cx * z - mx; sc.scrollTop = cy * z - my;
  try { localStorage.setItem("kotei_zoom", z); } catch (e) { }
}
// Ctrl＋ホイール（ノートのタッチパッドのピンチも Ctrl＋ホイールで来る）はブラウザの拡大を止めて表だけ
window.addEventListener("wheel", e => {
  if (!e.ctrlKey) return;
  e.preventDefault();
  if (document.querySelector("dialog[open]")) return;
  const d = Math.max(-100, Math.min(100, e.deltaMode === 1 ? e.deltaY * 33 : e.deltaY));
  setZoom(ZOOM * Math.exp(-d * 0.0015), e.clientX, e.clientY);
}, { passive: false });
window.addEventListener("keydown", e => {
  if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
  const k = e.key;
  if (k === "+" || k === "=" || k === ";") { e.preventDefault(); setZoom(ZOOM * 1.1); }
  else if (k === "-" || k === "_") { e.preventDefault(); setZoom(ZOOM / 1.1); }
  else if (k === "0") { e.preventDefault(); setZoom(1); }
});
$("bZoomIn").onclick = () => setZoom(ZOOM * 1.1);
$("bZoomOut").onclick = () => setZoom(ZOOM / 1.1);
$("bZoom").onclick = () => setZoom(1);
applyZoom();

/* 2本指：スワイプ＝スクロール、ピンチ＝拡大縮小（タブレット）。工程表・人の流れ・一覧で */
let g2 = null;
const dist2 = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
const mid2 = t => [(t[0].clientX + t[1].clientX) / 2, (t[0].clientY + t[1].clientY) / 2];
["wrap", "flow", "list", "sum"].forEach(id => {
  const sc = $(id);
  sc.addEventListener("touchstart", e => {
    if (e.touches.length !== 2) { if (e.touches.length > 2) g2 = null; return; }
    if (tp) clearTimeout(tp.timer);
    tp = null; clearTouchMarks(); cancelDrag(); hideCtx();
    const [x, y] = mid2(e.touches), r = sc.getBoundingClientRect();
    g2 = { sc, d0: dist2(e.touches), z0: ZOOM, zoomed: false,
      cx: (sc.scrollLeft + x - r.left) / ZOOM, cy: (sc.scrollTop + y - r.top) / ZOOM };
  }, { passive: false });
  sc.addEventListener("touchmove", e => {
    if (!g2 || g2.sc !== sc || e.touches.length !== 2) return;
    if (e.cancelable) e.preventDefault();
    const k = dist2(e.touches) / g2.d0;
    // 指の間が少し動いただけでは拡大しない（2本指で横に流したいとき）
    if (!g2.zoomed && Math.abs(k - 1) > 0.12) g2.zoomed = true;
    const z = Math.min(2, Math.max(0.4, g2.zoomed ? g2.z0 * k : g2.z0));
    if (z !== ZOOM) { ZOOM = Math.round(z * 100) / 100; applyZoom(); }
    const [x, y] = mid2(e.touches), r = sc.getBoundingClientRect();
    sc.scrollLeft = g2.cx * ZOOM - (x - r.left); sc.scrollTop = g2.cy * ZOOM - (y - r.top);
  }, { passive: false });
  sc.addEventListener("touchend", e => {
    if (!g2 || e.touches.length >= 2) return;
    if (g2.zoomed) try { localStorage.setItem("kotei_zoom", ZOOM); } catch (x) { }
    g2 = null;
  });
});
// 工程表の上で動かしているときは、ブラウザに画面を流させない（iPad の Safari 向け。touch-action が効かないときの保険）
$("wrap").addEventListener("touchmove", e => { if ((drag || (tp && tp.pan)) && e.cancelable) e.preventDefault(); }, { passive: false });

/* ---------- 印刷・PDF（2026-10-13 ユーザー指定）
   「印刷・PDF」の小窓で 期間・現場・用紙・ページの分け方 を選んで印刷。Ctrl＋P は画面の期間・現場を1ページで。
   1ページずつ、用紙に収まるよう工程表を作り直して写し（#printPages）を作る。どのページにも上の年月日の行が出る。
   PDF はブラウザの印刷画面で「送信先：PDF に保存」 ---------- */
const PAPER = { A3: [420, 297], A4: [297, 210] };
const PAGE_MM = 7;
const root = document.documentElement.style;
// 用紙の向き・大きさは印刷画面を開く前から決めておく（2026-10-13 ユーザー：A3 にしても A4 で出た）
function setPageStyle() {
  const size = $("inPaper").value || "A3";
  let st = $("printPage");
  if (!st) { st = document.createElement("style"); st.id = "printPage"; document.head.appendChild(st); }
  st.textContent = `@page { size: ${size} landscape; margin: ${PAGE_MM}mm; }`;
}
/* 1ページを用紙いっぱいに（2026-10-13 ユーザー：下と右に余白ができないように／1ページに収めたいのにはみ出す）
   ①行 30px の高さで縦が収まる倍率（文字ごと拡大縮小）→②その倍率で横が埋まる 1日の幅（18px より細くなるなら 18〜24px にして横に合わせる）
   →③それでも縦がはみ出すなら、縦に合わせてさらに縮める（右が少し空く）→④下が余れば行の高さを広げて埋める。返り値＝倍率 */
function fitChart(W, H) {
  const cw = $("chart"), n = range().days.length;
  // 高さは「完了 n工種」の細い行を除いて測る（印刷には出さない）
  const tall = () => { const hw = cw.querySelector(".hrow.w"); let t = hw.offsetTop + hw.offsetHeight + $("body").offsetHeight; cw.querySelectorAll(".lane.donerow").forEach(x => { t -= x.offsetHeight; }); return t; };
  const left = () => cw.querySelector(".corner").offsetWidth;
  root.setProperty("--rh", "30px"); root.setProperty("--dw", "24px"); renderChart();
  let z = Math.min(2.6, H / tall());
  let dw = (W / z - left()) / n;
  if (dw < 18) dw = Math.max(18, Math.min(24, dw));
  if (dw > 90) dw = 90;
  root.setProperty("--dw", dw + "px"); renderChart();
  z = Math.min(W / (left() + dw * n), H / tall());
  if (tall() * z < H) {
    let lo = 30, hi = 240;
    for (let i = 0; i < 12; i++) { const m = (lo + hi) / 2; root.setProperty("--rh", m + "px"); renderChart(); if (tall() * z <= H) lo = m; else hi = m; }
    root.setProperty("--rh", lo + "px"); renderChart();
  }
  return z;
}
/* 人の流れを1ページに収める（2026-11-11 ユーザー：10現場で1ページに収まらなかった。部会資料の PDF は11現場で収まっていた）
   2026-11-12 ユーザー：1か月など短い期間を印刷するときは、列の幅を広げて用紙に合わせる。字も読みやすく。
   → 倍率 z（字ごと拡大）を、横（日の幅が 22px を切らない）・縦（行の高さ 14px で収まる）の両方で入る一番大きな値にする（2.0 まで）。
     短い期間ほど字が大きくなる。日の幅が余るときは左の列（現場名・工種）も広げて … で切れにくくする。
     そのあと行の高さ --fh を、ちょうど用紙の縦に収まる高さにする（14〜70px）。用紙の端で2ページ目に回らないよう、縦は 5% 控える */
function fitFlow(W, H) {
  const tb = () => $("flow").querySelector("table"), n = range().days.length;
  const MINW = 22, ZMAX = 2.0;
  H *= 0.95;
  let nameW = 0, z = 1;
  const setFw = () => root.setProperty("--fw", Math.max(MINW, Math.floor((W / z - nameW - 4) / n * 100) / 100) + "px");
  const pickZ = () => {
    root.setProperty("--fw", MINW + "px"); root.setProperty("--fh", "14px"); renderFlow();
    nameW = tb().querySelector("thead th.nm").offsetWidth;
    z = Math.min(ZMAX, W / (nameW + 4 + MINW * n), H / tb().offsetHeight);
  };
  root.setProperty("--fscw", "168px"); root.setProperty("--fkcw", "150px");
  pickZ();
  // 日の幅が十分に余る（短い期間）なら、左の列を広げて選び直す
  if ((W / z - nameW) / n > 70) { root.setProperty("--fscw", "240px"); root.setProperty("--fkcw", "220px"); pickZ(); }
  setFw();
  let lo = 14, hi = 70;
  for (let i = 0; i < 14; i++) { const m = (lo + hi) / 2; root.setProperty("--fh", m + "px"); renderFlow(); if (tb().offsetHeight * z <= H) lo = m; else hi = m; }
  root.setProperty("--fh", lo + "px"); renderFlow();
  return Math.min(z, W / tb().offsetWidth, H / tb().offsetHeight);
}
/* 2026-11-27 ユーザー：人の流れを1か月で印刷すると、2けたの人数（10・13 など）が「1‥」と切れて読めない。
   印刷の写しを作る前に、升に入りきらない数字だけ、左右の余白をなくし、字を少しずつ小さくして升に収める（… にしない）。 */
function shrinkFlowCells(t) {
  if (!t) return;
  // 画面でぎりぎり入っても、印刷で拡大したときの端数で「…」になるので、升の幅より 4px 控えて収める
  const textW = td => { const r = document.createRange(); r.selectNodeContents(td); return r.getBoundingClientRect().width; };
  t.querySelectorAll("td").forEach(td => {
    if (!td.textContent.trim()) return;
    const avail = td.clientWidth - 4;
    if (td.scrollWidth <= td.clientWidth && textW(td) <= avail - 4) return;   // 余白（左右 2px）を除いても十分に入る
    td.style.paddingLeft = td.style.paddingRight = "0";
    td.style.textOverflow = "clip";
    td.style.letterSpacing = "-0.04em";
    let f = parseFloat(getComputedStyle(td).fontSize) || 12;
    while ((td.scrollWidth > td.clientWidth || textW(td) > avail) && f > 6) { f -= 0.5; td.style.fontSize = f + "px"; }
  });
}
// 期間を nx ページに分ける。期間がちょうど nか月で nx で割り切れるなら月の切れ目で、そうでなければ日数で等分
function dayChunks(from, end, nx) {
  const total = dayDiff(from, end) + 1;
  nx = Math.max(1, Math.min(nx, total));
  let months = 0;
  for (let m = 1; m <= 24; m++) if (dayAdd(addMonths(from, m), -1) === end) { months = m; break; }
  const out = [];
  for (let i = 0; i < nx; i++) {
    let a, z;
    if (months && months % nx === 0) { const k = months / nx; a = addMonths(from, i * k); z = dayAdd(addMonths(from, (i + 1) * k), -1); }
    else { a = dayAdd(from, Math.round(total * i / nx)); z = dayAdd(from, Math.round(total * (i + 1) / nx) - 1); }
    out.push({ a, z });
  }
  return out;
}
// 現場を ny ページに分ける（工種の行の数がだいたい同じになるように。並びはそのまま）
function siteGroups(ids, ny) {
  const list = shownSitesOf(ids);
  const wt = s => folded.has(s.id) ? 1 : visibleLanes(s).length;
  const total = list.reduce((a, s) => a + wt(s), 0);
  ny = Math.max(1, Math.min(ny, list.length));
  const out = Array.from({ length: ny }, () => []);
  let acc = 0;
  for (const s of list) { const g = Math.min(ny - 1, Math.floor(acc / total * ny)); out[g].push(s.id); acc += wt(s); }
  return out.filter(g => g.length);
}
const shownSitesOf = ids => sortSites(sites().filter(s => ids.includes(s.id)));
const kd = (k, y) => (y ? k.slice(0, 4) + "年" : "") + `${+k.slice(5, 7)}月${+k.slice(8)}日`;
/* 週間工程表（2026-10-13 ユーザー：Excel の週間工程表の書式でも出したい）。元：現場の週間工程の Excel
   1現場1ページ。開始日の週の月曜から3週間（今週・来週・再来週）。行＝作業（バーの作業名。夜間の工種は（夜間））・作業員（その日の人数の合計）・記事（バーのメモ）。
   右に現場の地図（現場の設定で貼り付けた画像）。土日祝・会社の休みの列は灰色。1500×1040px で組んで用紙に合わせて縮める */
const COMPANY = "株式会社 ハシックス";
const WK_W = 1500, WK_H = 1040;
const monday = k => dayAdd(k, -((dayDow(k) + 6) % 7));
const reiwa = (k, wd) => { const y = +k.slice(0, 4) - 2018; return `令和${pad2(y)}年${k.slice(5, 7)}月${k.slice(8, 10)}日` + (wd ? `(${WD[dayDow(k)]})` : ""); };
function weekPage(s, mon) {
  const days = Array.from({ length: 21 }, (_, i) => dayAdd(mon, i)), end = days[20];
  const laneOf = b => s.段.find(l => l.id === b.段);
  const hasNight = s.段.some(isNight);
  // 行：作業ごと（同じ作業名・同じ昼夜はまとめる）
  const rows = [], byKey = {};
  for (const b of s.バー) {
    if (b.終了 < mon || b.開始 > end) continue;
    const ln = laneOf(b);
    const name = (b.作業 || (ln ? laneWork(ln) : "") || "（作業）") + (ln && isNight(ln) ? "（夜間）" : hasNight ? "（昼間）" : "");
    let r = byKey[name];
    if (!r) { r = byKey[name] = { name, on: new Map(), first: b.開始 }; rows.push(r); }
    if (b.開始 < r.first) r.first = b.開始;
    days.forEach(k => { if (k >= b.開始 && k <= b.終了 && barWorks(ln, b, k)) r.on.set(k, laneCol(ln)); });
  }
  rows.sort((a, b) => a.first.localeCompare(b.first));
  const nRows = Math.max(8, rows.length);
  while (rows.length < nRows) rows.push({ name: "", on: new Map() });
  const mono = weekMono();   // 白黒なら線は黒、カラーなら全体工程の線の色（2026-10-16 ユーザー指定）
  const headH = 104, weekH = 26 + 22 + 30 + 26, workerH = 46, noteH = 92;
  const rowH = Math.max(22, Math.min(70, Math.floor((WK_H - headH - weekH - workerH - noteH) / nRows)));
  const offCls = k => (isRest(k) || dayDow(k) === 0 || dayDow(k) === 6 || holidayOf(k)) ? "wkoff" : "";
  const numCls = k => (dayDow(k) === 0 || holidayOf(k)) ? "red" : dayDow(k) === 6 ? "blue" : "";
  // 作業員：その日に作業するバーの人数の合計
  const workers = days.map(k => s.バー.reduce((a, b) => a + (k >= b.開始 && k <= b.終了 && barWorks(laneOf(b), b, k) ? ownAt(b, k, laneOf(b)) + gaiAt(b, k, laneOf(b)) : 0), 0));
  // 記事：その週に始まる（1週目はそれより前から続く）バーのメモ
  const notes = [0, 1, 2].map(w => {
    const a = days[w * 7], z = days[w * 7 + 6];
    return s.バー.filter(b => b.メモ && (w === 0 ? b.開始 <= z && b.終了 >= a : b.開始 >= a && b.開始 <= z))
      .sort((x, y) => x.開始.localeCompare(y.開始))
      .map(b => `<div><b>${+(b.開始 < a ? a : b.開始).slice(8)}日</b>　${esc(b.作業 || "")}　${esc(b.メモ)}</div>`).join("");
  });
  // 月の見出し（月が変わる所で区切る）
  const months = [];
  days.forEach(k => { const m = +k.slice(5, 7), last = months[months.length - 1]; if (last && last.m === m) last.n++; else months.push({ m, n: 1 }); });
  const map = S.maps[s.id] && s.地図 && S.maps[s.id].ver === s.地図 ? S.maps[s.id].url : null;
  const totalRows = 4 + nRows + 2;
  // 地図の列は Excel の地図の場所と同じ縦横の比（現場の設定の枠で切り取ってある）
  const mapW = Math.round((weekH + nRows * rowH + workerH + noteH) * MAP_RATIO);
  return `<div class="wkpage">
  <table class="wkhd"><colgroup><col style="width:34px"><col style="width:380px"><col style="width:34px"><col style="width:230px"><col style="width:34px"><col style="width:250px"><col></colgroup>
    <tr><td colspan="5" class="wkttl">週　　間　　工　　程　　表</td><td class="wkmade">${reiwa(todayKey(), true)}作成</td><td class="wkco" rowspan="2"><img src="logo.png" alt="${esc(COMPANY)}"></td></tr>
    <tr><td class="vt">工事名</td><td class="wkname"><div>${esc(officialOf(s) || nm(s))}</div><div>工事略称　　${esc(nm(s))}</div></td>
      <td class="vt">工期</td><td class="wkki"><div>自　　${s.工期自 ? reiwa(s.工期自) : ""}</div><div>至　　${s.工期至 ? reiwa(s.工期至) : ""}</div></td>
      <td class="vt">住所</td><td class="wkaddr">${esc(s.住所 || "")}</td></tr>
    <tr><td colspan="6"></td><td class="wktanto">担当：　${esc(s.担当 || "")}</td></tr>
  </table>
  <table class="wk"><colgroup><col style="width:180px">${days.map(() => `<col>`).join("")}<col style="width:${mapW}px"></colgroup>
    <tr style="height:26px"><td rowspan="2" class="wkym">令和${+mon.slice(0, 4) - 2018}年${+mon.slice(5, 7)}月</td>
      <td colspan="7" class="wkw">今　　　　週</td><td colspan="7" class="wkw">来　　　　週</td><td colspan="7" class="wkw">再　来　週</td>
      <td rowspan="${totalRows}" class="wkmap">${map ? `<img src="${map}" alt="">` : `<div class="nomap">地図</div>`}</td></tr>
    <tr style="height:22px">${months.map(x => `<td colspan="${x.n}" class="wkm">${x.m}　月</td>`).join("")}</tr>
    <tr style="height:30px"><td rowspan="2" class="wkdiag"></td>${days.map(k => `<td class="wkd ${numCls(k)} ${offCls(k)}">${+k.slice(8)}</td>`).join("")}</tr>
    <tr style="height:26px">${days.map(k => `<td class="wkd ${numCls(k)} ${offCls(k)}">${isRest(k) ? "休" : WD[dayDow(k)]}</td>`).join("")}</tr>
    ${rows.map(r => `<tr style="height:${rowH}px"><td class="wkl">${esc(r.name)}</td>${days.map(k => `<td class="${offCls(k)}">${r.on.has(k) ? `<div class="wkbar"${mono ? "" : ` style="background:${r.on.get(k)}"`}></div>` : ""}</td>`).join("")}</tr>`).join("")}
    <tr style="height:${workerH}px"><td class="wkl">作業員</td>${days.map((k, i) => `<td class="${offCls(k)} wkn">${workers[i] ? workers[i] + "名" : ""}</td>`).join("")}</tr>
    <tr style="height:${noteH}px"><td class="wkl wknote">記　　　　事</td>${notes.map(n => `<td colspan="7" class="wkmemo">${n}</td>`).join("")}</tr>
  </table></div>`;
}
function preparePrint() {
  setPageStyle();
  const size = $("inPaper").value || "A3";
  const [w, h] = PAPER[size];
  root.setProperty("--z", 1); root.setProperty("--lz", 1); root.setProperty("--lfz", 1);
  const W = ((w - PAGE_MM * 2) * 96 / 25.4) * 0.985;          // 用紙の中の幅（px）。少し控える
  const H = ((h - PAGE_MM * 2) * 96 / 25.4 - 24) * 0.97;      // 上の題の行（22px）の分を引き、少し控える（はみ出して2ページになるのを防ぐ）
  const view = range();
  const P = S.print || { from: view.from, end: view.end, sites: shownSites().map(s => s.id), nx: 1, ny: 1 };
  const tabName = { chart: "全体工程表", flow: "人の流れ", list: "工程の一覧" }[S.tab];
  const out = $("printPages");
  out.innerHTML = "";
  if (P.fmt === "week" && S.tab !== "sum") {
    const z = Math.min(W / WK_W, ((h - PAGE_MM * 2) * 96 / 25.4) * 0.97 / WK_H);
    for (const s of shownSitesOf(P.sites)) {
      const div = document.createElement("div");
      div.className = "ppage";
      div.innerHTML = weekPage(s, monday(P.from));
      div.firstElementChild.style.zoom = z.toFixed(4);
      out.appendChild(div);
    }
  } else if (S.tab === "sum") {
    printSum(out, W, H);
  } else if (S.tab === "list") {
    // 一覧は横に合わせて縮めるだけ（縦は続けて次のページへ）
    S.print = P; renderList();
    const t = $("list").querySelector("table").cloneNode(true);
    t.classList.add("plist");   // 写しは #list の外に出るので、罫線などは table.plist に付ける
    t.style.zoom = Math.min(1.4, W / $("list").querySelector("table").scrollWidth);
    out.innerHTML = `<div class="ptitle"><b>${tabName}</b>${listFilText() ? `<span>${esc(listFilText())}</span>` : ""}　${kd(P.from, true)} 〜 ${kd(P.end, P.end.slice(0, 4) !== P.from.slice(0, 4))}</div>`;
    out.appendChild(t);
  } else {
    const chunks = dayChunks(P.from, P.end, P.nx || 1);
    const groups = S.tab === "chart" ? siteGroups(P.sites, P.ny || 1) : [P.sites];
    const pages = [];
    for (const g of groups) for (const c of chunks) pages.push({ g, c });
    pages.forEach((pg, i) => {
      S.print = { from: pg.c.a, end: pg.c.z, sites: pg.g };
      const div = document.createElement("div");
      div.className = "ppage";
      div.innerHTML = `<div class="ptitle"><b>${tabName}</b>　${kd(pg.c.a, true)} 〜 ${kd(pg.c.z, pg.c.z.slice(0, 4) !== pg.c.a.slice(0, 4))}${pages.length > 1 ? `<span>${i + 1} / ${pages.length}</span>` : ""}</div>`;
      let el, z;
      if (S.tab === "chart") {
        z = fitChart(W, H);
        el = $("chart").cloneNode(true);
        el.removeAttribute("id"); el.classList.add("pchart");
        const b = el.querySelector("#body"); if (b) { b.removeAttribute("id"); b.classList.add("cbody"); }
        el.querySelectorAll(".addsite, .lane.donerow").forEach(x => x.remove());
      } else {
        z = fitFlow(W, H);
        shrinkFlowCells($("flow").querySelector("table"));
        el = $("flow").querySelector("table").cloneNode(true);
      }
      // 写しにはそのページの幅・高さ・倍率を持たせる（:root の値はページごとに変わるため）
      ["--dw", "--rh", "--fw", "--fh", "--fscw", "--fkcw"].forEach(k => { const v = root.getPropertyValue(k); if (v) el.style.setProperty(k, v); });
      el.style.zoom = z.toFixed(4);
      div.appendChild(el);
      out.appendChild(div);
    });
  }
  S.print = P;
  ["--dw", "--rh", "--fw", "--fh", "--fscw", "--fkcw"].forEach(k => root.removeProperty(k));
  document.body.classList.add("printing");
}
function afterPrint() {
  document.body.classList.remove("printing");
  $("printPages").innerHTML = "";
  S.print = null;
  ["--dw", "--rh", "--fw", "--fh", "--fscw", "--fkcw"].forEach(k => root.removeProperty(k));
  applyZoom(); render();
}
window.addEventListener("beforeprint", preparePrint);
window.addEventListener("afterprint", afterPrint);
/* 印刷の小窓（2026-10-13 ユーザー：印刷する現場と期間を決めてから印刷したい／2ページ以上に分けるのは自分で決めたい）
   期間（はじめは画面の期間）・現場（チェック。はじめは画面に出ている現場）・用紙・ページの分け方（期間を n ページ・現場を n ページ）を選んで「印刷する」 */
const PRINT_OFF_KEY = "kotei_printOff";   // 前に外した現場（その人のブラウザに覚える）
$("bPrint").onclick = () => {
  if (S.tab === "sum") { window.print(); return; }   // 人数集計は出ている表をそのまま（用紙は前に選んだ大きさ）
  const { from, end } = range();
  $("pFrom").value = from; $("pTo").value = end;
  let off = [];
  try { off = JSON.parse(localStorage.getItem(PRINT_OFF_KEY)) || []; } catch (e) { }
  const all = sortSites(sites());
  $("pSites").innerHTML = all.map(s => `<label class="${s.完了 ? "done" : ""}"><input type="checkbox" value="${esc(s.id)}" ${(showDone || !s.完了) && !off.includes(s.id) ? "checked" : ""}>` +
    `${s.完了 ? '<span class="donemark">完了</span>' : ""}${esc(nm(s))}${s.コード ? ` <span class="note">${esc(s.コード)}</span>` : ""}</label>`).join("");
  $("pTab").textContent = { chart: "工程表", flow: "人の流れ", list: "一覧" }[S.tab];
  $("pNy").disabled = S.tab !== "chart"; $("pNx").disabled = S.tab === "list";
  snapMonday(); fmtView();
  printCount();
  openDlg($("dPrint"));
};
const isWeek = () => $("pFmt").value === "week";
const weekMono = () => $("pColor").value === "mono";   // 週間工程表：カラー／白黒（2026-10-16 ユーザー指定）
function fmtView() {
  document.querySelectorAll("#dPrint .fmt-chart").forEach(el => { el.hidden = isWeek(); });
  document.querySelectorAll("#dPrint .fmt-week").forEach(el => { el.hidden = !isWeek(); });
  // Excel は 週間工程表（現場ごとに1シート）と 工程表（1シート。2026-10-31 追加）
  $("bPrintXlsx").title = isWeek() ? "週間工程表を Excel ファイルで出す（地図の貼り付けや細かい直しは Excel で）" : "工程表を Excel ファイルで出す（工程線は図形。細かい直しは Excel で）";
}
// 週間工程表は必ず月曜はじまり（2026-10-13 ユーザー指定）：開始日を月曜に寄せる
function snapMonday() { if (isWeek() && $("pFrom").value) $("pFrom").value = monday($("pFrom").value); }
$("pFrom").addEventListener("change", () => { snapMonday(); printCount(); });
$("pFmt").addEventListener("change", () => { snapMonday(); fmtView(); printCount(); try { localStorage.setItem("kotei_printFmt", $("pFmt").value); } catch (x) { } });
function printCount() {
  const n = $("pSites").querySelectorAll("input:checked").length, a = $("pFrom").value, z = $("pTo").value;
  if (isWeek()) {
    const m = a ? monday(a) : "";
    $("pSum").textContent = `現場 ${n} 件・${m ? md(m) + "（月）〜 " + md(dayAdd(m, 20)) + "（日）の3週間" : "開始日を入れてください"}・${n} ページ`;
    $("bPrintGo").disabled = $("bPrintXlsx").disabled = !n || !a;
    return;
  }
  const days = a && z && z >= a ? dayDiff(a, z) + 1 : 0;
  const pages = S.tab === "list" ? 0 : (+$("pNx").value || 1) * (S.tab === "chart" ? Math.min(n || 1, +$("pNy").value || 1) : 1);
  $("pSum").textContent = `現場 ${n} 件・${days ? days + " 日間" : "期間が正しくありません"}` + (pages ? `・${pages} ページ` : "");
  $("bPrintGo").disabled = !n || !days || days > 366;
  $("bPrintXlsx").disabled = $("bPrintGo").disabled || S.tab !== "chart";   // 工程表の Excel は工程表のタブから
  if (days > 366) $("pSum").textContent += "（1年までにしてください）";
}
["pFrom", "pTo", "pNx", "pNy"].forEach(id => $(id).addEventListener("change", printCount));
$("pSites").addEventListener("change", printCount);
$("pAll").onclick = () => { $("pSites").querySelectorAll("input").forEach(c => { c.checked = true; }); printCount(); };
$("pNone").onclick = () => { $("pSites").querySelectorAll("input").forEach(c => { c.checked = false; }); printCount(); };
// 期間に作業がある現場だけ（2026-10-31 ユーザー指定）：小窓の期間（週間工程表は月曜から3週間）に工程（バー）が掛かる現場だけチェック。完了の工種のバーも数える
$("pWork").onclick = () => {
  let a = $("pFrom").value, z = isWeek() ? (a ? dayAdd(monday(a), 20) : "") : $("pTo").value;
  if (isWeek() && a) a = monday(a);
  if (!a || !z || z < a) { toast("期間を入れてください"); return; }
  const has = new Set(sites().filter(s => s.バー.some(b => b.開始 <= z && b.終了 >= a)).map(s => s.id));
  $("pSites").querySelectorAll("input").forEach(c => { c.checked = has.has(c.value); });
  printCount();
  toast(`${md(a)}〜${md(z)} に作業がある現場 ${$("pSites").querySelectorAll("input:checked").length} 件にチェックしました`);
};
$("pView").onclick = () => { const v = range(); $("pFrom").value = v.from; $("pTo").value = v.end; printCount(); };
document.querySelectorAll("#dPrint [data-pm]").forEach(b => b.onclick = () => {
  const a = $("pFrom").value || fromKey(S.view.from);
  $("pTo").value = dayAdd(addMonths(a, +b.dataset.pm), -1); printCount();
});
$("bPrintCancel").onclick = () => $("dPrint").close();
$("fPrint").addEventListener("submit", async e => {
  e.preventDefault();
  const boxes = [...$("pSites").querySelectorAll("input")];
  const ids = boxes.filter(c => c.checked).map(c => c.value);
  try {
    localStorage.setItem(PRINT_OFF_KEY, JSON.stringify(boxes.filter(c => !c.checked).map(c => c.value)));
    localStorage.setItem("kotei_printSplit", JSON.stringify([$("pNx").value, $("pNy").value]));
  } catch (x) { }
  $("dPrint").close();
  setPageStyle();
  S.print = { from: $("pFrom").value, end: $("pTo").value, sites: ids, nx: +$("pNx").value || 1, ny: +$("pNy").value || 1, fmt: $("pFmt").value };
  if (S.print.fmt === "week") {
    // 地図は先に読んでおく（印刷の直前には読み込みを待てない）
    toast("地図を読んでいます…", 1500);
    const urls = await Promise.all(shownSitesOf(ids).map(loadMap));
    await Promise.all(urls.filter(Boolean).map(loadImg));
  }
  // 小窓が閉じきってから印刷画面を出す
  setTimeout(() => window.print(), 50);
});
try {
  $("inPaper").value = localStorage.getItem("kotei_paper") || "A3";
  const sp = JSON.parse(localStorage.getItem("kotei_printSplit")) || [];
  if (sp[0]) $("pNx").value = sp[0];
  if (sp[1]) $("pNy").value = sp[1];
  $("pFmt").value = localStorage.getItem("kotei_printFmt") || "chart";
  $("pColor").value = localStorage.getItem("kotei_weekColor") || "color";
} catch (e) { }
$("pColor").onchange = e => { try { localStorage.setItem("kotei_weekColor", e.target.value); } catch (x) { } };
$("inPaper").onchange = e => { try { localStorage.setItem("kotei_paper", e.target.value); } catch (x) { } setPageStyle(); };
setPageStyle();

/* ---------- 試しのデータ（?demo のときだけ。社員名は入れない） ---------- */
function seedDemo() {
  if (Object.keys(DemoStore.all()).length) return;
  const ym = todayKey().slice(0, 7) + "-";
  const mk = (n, name, lanes, bars) => {
    const id = "demo" + n, ls = lanes.map((l, i) => ({ id: "l" + n + i, 名前: l }));
    return [fileOfSite(id), { id, 名前: name, コード: "", 担当: "", 並び: n * 10, 段: ls,
      バー: bars.map(([li, w, a, z, num, c], i) => ({ id: "b" + n + i, 段: ls[li].id, 作業: w, 開始: ym + pad2(a), 終了: ym + pad2(z), 社員: [], 人数: num, 色: c, メモ: "" })) }];
  };
  const a = {};
  [mk(1, "A現場 配水管", ["夜間", "25t夜間"], [[0, "布設工", 3, 10, 3, "青"], [0, "布設工", 15, 22, 3, "青"], [1, "クレーン", 5, 6, "", "橙"]]),
   mk(2, "B現場 道路改良", ["昼間"], [[0, "舗装", 8, 12, 5, "緑"]]),
   mk(3, "C現場 下水", ["昼間"], [[0, "推進工", 1, 25, 4, "紫"]])]
    .forEach(([f, d]) => { a[f] = { data: d, eTag: "d0" }; });
  a["マスタ.json"] = { eTag: "d0", data: { 社員: ["試し　太郎", "試し　次郎", "例題　花子"], 従業員: ["見本　一郎", "見本　二郎", "見本　三郎"],
    現場: [{ 名前: "E現場 新設工事", 略称: "E新設", コード: "520009", 担当: "試し" }] } };
  // 名簿（工程データ\マスタ\）：名簿の画面で足した社員も候補に出る（2026-11-18）
  a["マスタ/人.json"] = { eTag: "d0p", data: { 形式: "人", 人: [{ 名前: "試し　太郎", 区分: "社員" }, { 名前: "試し　次郎", 区分: "社員" }] } };
  a["マスタ/人_手直し.json"] = { eTag: "d0f", data: { 形式: "人_手直し", 人: { "名簿足子": { 名前: "名簿　足子", 区分: "社員", 追加: true } } } };
  DemoStore.save(a);
}

/* ---------- 起動 ---------- */
// 版の表示（公開するとき tools\公開する.py が __VER__ を「Vr001 10/07 19:15」のように書き換える）
if ($("ver").textContent === "__VER__") $("ver").textContent = "開発中";
/* 新しい版の知らせ（2026-10-14 ユーザー：ホーム画面に置いた Web アプリには読み直すボタンが無く、新しい版にできない）。
   公開中の index.html を読んで版（id="ver" の中身）を比べ、違えば下に「更新する」の帯を出す。押すと読み直す。
   見るのは 開いたとき・画面に戻ったとき・5分ごと・「↻ 最新にする」のとき。右上の版を押しても読み直す */
const MY_VER = $("ver").textContent;
async function checkVersion(say) {
  if (!/^Vr/.test(MY_VER)) return;   // 手元の試し（開発中）は見ない
  try {
    const t = await (await fetch("index.html?check=" + Date.now(), { cache: "no-store" })).text();
    const m = t.match(/id="ver"[^>]*>([^<]+)</), v = m && m[1].trim();
    if (v && v !== MY_VER && /^Vr/.test(v)) { $("updVer").textContent = v; $("updBar").hidden = false; }
    else if (say) toast("いまの画面が最新の版です（" + MY_VER + "）");
  } catch (e) { console.warn("版の確認に失敗", e); }
}
const hardReload = () => { const q = new URLSearchParams(location.search); q.set("r", Date.now()); location.replace(location.pathname + "?" + q.toString().replace(/=(&|$)/g, "$1") + location.hash); };
$("bUpd").onclick = hardReload;
$("ver").style.cursor = "pointer";
$("ver").title = "いま開いている版。押すと新しい版があるか確かめます";
$("ver").onclick = () => checkVersion(true);
setInterval(checkVersion, 5 * 60 * 1000);
document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") checkVersion(); });
setTimeout(checkVersion, 3000);
async function start() {
  try { const v = JSON.parse(localStorage.getItem("kotei_view")); if (v && v.from) Object.assign(S.view, v); } catch (e) { }
  S.view.from = fromKey(S.view.from) || todayKey().slice(0, 8) + "01";
  $("inFrom").value = S.view.from; $("inMonths").value = spanOf(); showTo(); showOnly();

  if (DEMO) {
    seedDemo();
    me.name = "試し";
    $("who").textContent = "試し（このブラウザの中だけ。OneDrive には書きません）";
  } else {
    msalApp = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/" + CFG.tenantId, redirectUri: new URL("./", location.href).href },
      cache: { cacheLocation: "localStorage" }
    });
    await msalApp.initialize();
    try { const r = await msalApp.handleRedirectPromise(); if (r) msalApp.setActiveAccount(r.account); }
    catch (e) { $("signinMsg").textContent = "サインインできませんでした：" + e.message; }
    const acc = msalApp.getActiveAccount() || msalApp.getAllAccounts()[0];
    if (!acc) {
      $("signin").hidden = false;
      $("bSignIn").onclick = () => msalApp.loginRedirect({ scopes: SCOPES });
      return;
    }
    msalApp.setActiveAccount(acc);
    me.name = acc.name || acc.username;
    $("who").textContent = me.name;
  }
  $("loading").hidden = false;
  ready = true;
  await pull();
  $("loading").hidden = true;
  if (typeof kmLoad === "function") kmLoad();   // 機械予定（読むだけ）
  showSync();
  // 2026-11-19 ユーザー：開いたときは必ず工程表（前に開いたタブ kotei_tab は使わない。人の流れで開いて「線が引けない」となったため）
  let tab = "chart";
  const requestedSite = new URLSearchParams(location.search).get("site");
  if (requestedSite && sites().some(s => s.id === requestedSite)) { setOnly([requestedSite]); tab="chart"; }
  (document.querySelector(`#tabs [data-tab="${tab}"]`) || document.querySelector("#tabs [data-tab=chart]")).click();
  setInterval(() => { if (!document.hidden) pull(); }, POLL_MS);
}
// 部会資料は独立Vr001。最新版の原版（Vr002以降）を正式な入口にする。
// 更新時に旧HTMLと新JSが混在しても、存在しないボタンで起動を停止しない。
const bukaiButton = $("bBukai");
if (bukaiButton) bukaiButton.onclick = () => {
  const u=new URL("bukai/",location.href);
  u.searchParams.set("from","kotei"); u.searchParams.set("sourceVersion",/^Vr\d+/.test($("ver").textContent) ? $("ver").textContent : "Vr002 開発中");
  if (DEMO) u.searchParams.set("demo","");
  // 2026-11-13 利用者指定：別窓で開かず同じ窓で切り替える（工程表が2つ開くのを防ぐ）。未保存時はbeforeunloadで確認が出る。
  location.href = u.href;
};
if (!bukaiButton) {
  // 保存済みデータを保持したまま、キャッシュを避ける既存の更新操作へ案内する。
  $("updVer").textContent = "Vr002以降";
  $("updBar").hidden = false;
}
start();

