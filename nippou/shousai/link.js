/* 工事日報とつなぐ（2026-11-03 ユーザー：入り口は工事日報の1本。常用工は詳細日報を最初から開く。どちらに書いても反映。同じ窓で移る）
   ・ほかのアプリへ：上の帯の 工事日報・全体工程・機械予定（同じ窓）。
   ・工事日報 → 詳細日報：開いている日に、工事日報に手で書いた行（配置表から取り込んだ行は入れない）の人・外注・作業・機械を入れる。
     一度入れたものは 日.連携 に覚える（詳細日報で消したものを、また入れない）。LINK_FROM より前の日はつながない（前の日報は変えない）。
   ・詳細日報 → 工事日報：工事日報の側が読むときに重ねる（工事日報の link.js）。
   ・機械の予定：自社機械稼働表のこの日・この現場の予約を知らせ、窓で「使った」「使わなかった」「予定になかったが使った」を選んで使用機材へ入れる（2026-12-30）。
   ・自社機械稼働表へ：窓で「反映する」を選んだときだけ書く（続いている予約は延ばす。「使わなかった」は 未使用 に入れる）。黙っては書かない。
   ・確かめ：配置表・前の日・機械の予定とくらべ、前の日のコピーのまま・人や機械のちがいを上に出す。「確認した」で消える（中身が変わるとまた出す）。 */
"use strict";
const LINK_FROM = "2026-11-01";
const LK = { key: "", busy: false, ndocs: {}, kk: null, chk: 0, timer: null };
// 開いたときのアドレスの引数（linkEntry はすぐ消すので、あとで読む writer.js の MINE はこれを見る。2026-11-21：消えたアドレスを見て今日の自分の日報へ移っていた）
const OPEN_Q = new URLSearchParams(location.search);
const linkUrl = (id, q) => HX.appUrl(id, q);   // アプリの一覧とアドレスは共通の部品（common/apps.js）
// 上の帯のボタン：書いた分を共有してから移る
async function linkGo(id, q) {
  for (const k of ["up", "dn", "gai", "car"]) if (grids[k] && grids[k].editing()) grids[k].commit();
  try { await Promise.race([sync(), new Promise(r => setTimeout(r, 2500))]); } catch (e) { }
  location.href = linkUrl(id, q);
}
$("goNippou").onclick = () => linkGo("nippou", "?stay=1");
$("bBackCal").onclick = () => linkGo("nippou", "?stay=1");   // 作業日報の上「← 作業報告カレンダーに戻る」（2026-11-21 ユーザー）
// タイトルのプルダウン（common/appmenu.js）で移るときも、入力中の欄を確定して共有してから（2026-11-17）
window.appMenuBefore = async () => { for (const k of ["up", "dn", "gai", "car"]) if (grids[k] && grids[k].editing()) grids[k].commit(); try { await Promise.race([sync(), new Promise(r => setTimeout(r, 2500))]); } catch (e) { } };
$("goKotei").onclick = () => linkGo("kotei");
$("goKikai").onclick = () => linkGo("kikai");
$("calTop").onclick = () => linkGo("nippou", "?stay=1");   // 「日を選ぶ」から入口（1週間の表）へ（2026-11-15 ユーザー）
// 用紙の上の「現場ごと／記入者ごと」と左右の ◀▶ はやめた（2026-11-15 ユーザー：記入者ごとで戻れなくなる）。前に記入者ごとを選んでいた端末も現場ごとに戻す
if (UI.detailView === "writer") { UI.detailView = "site"; saveUI(); }

/* ---------- 読む・書く ---------- */
const demoNippou = () => { try { return JSON.parse(localStorage.getItem("nippou_demo_v4")) || {}; } catch (e) { return {}; } };
async function nippouDocs(m, force) {
  const c = LK.ndocs[m]; if (c && !force && Date.now() - c.t < 30000) return c.docs;
  let docs = [];
  let incomplete = false;
  if (DEMO) docs = Object.entries(demoNippou()).filter(([n]) => n.startsWith("日報/個人_") && n.endsWith(`_${m}.json`)).map(([, x]) => x.data);
  else {
    const F = CFG.kotei, auth = { headers: { Authorization: "Bearer " + await token() } };
    const base = `${GRAPH}/drives/${F.driveId}/items/${F.itemId}:/${enc("日報")}`;
    const files = [];
    let url = base + ":/children?$top=999";
    while (url) {
      const res = await fetch(url, auth);
      if (!res.ok) throw httpErr(res, "工事日報");
      const page = await res.json();
      files.push(...page.value.filter(x => x.name.startsWith("個人_") && x.name.endsWith(`_${m}.json`)));
      url = page["@odata.nextLink"];
    }
    for (let i = 0; i < files.length; i += 8) {
      const batch = await Promise.allSettled(files.slice(i, i + 8).map(async file => {
        let download = file["@microsoft.graph.downloadUrl"];
        if (!download) {
          const meta = await fetch(`${base}/${enc(file.name)}`, { ...auth, cache: "no-store" });
          if (!meta.ok) throw httpErr(meta, "工事日報");
          download = (await meta.json())["@microsoft.graph.downloadUrl"];
        }
        if (!download) throw new Error("工事日報をダウンロードできません");
        const res = await fetch(download, { cache: "no-store" });
        if (!res.ok) throw httpErr(res, "工事日報");
        return res.json();
      }));
      for (const item of batch) {
        if (item.status === "fulfilled") docs.push(item.value);
        else incomplete = true;
      }
    }
  }
  if (incomplete && !docs.length) throw new Error("工事日報のファイルを読み込めませんでした");
  if (!incomplete) LK.ndocs[m] = { t: Date.now(), docs };
  return docs;
}
const KFILE = "稼働データ.json";
async function kikaiRead() {
  if (DEMO) { const x = demoNippou()["機械/" + KFILE]; return x ? { doc: x.data, eTag: x.eTag } : null; }
  const F = CFG.kikai, res = await fetch(`${GRAPH}/drives/${F.driveId}/items/${F.itemId}:/${enc(KFILE)}`, { headers: { Authorization: "Bearer " + await token() } });
  if (res.status === 404) return null; if (!res.ok) throw httpErr(res, KFILE);
  const m = await res.json(), b = await fetch(m["@microsoft.graph.downloadUrl"], { cache: "no-store" });
  return { doc: await b.json(), eTag: m.eTag };
}
async function kikaiWrite(doc, eTag) {
  if (DEMO) { const a = demoNippou(); a["機械/" + KFILE] = { data: doc, eTag: "d" + Date.now() }; localStorage.setItem("nippou_demo_v4", JSON.stringify(a)); return; }
  const F = CFG.kikai, res = await fetch(`${GRAPH}/drives/${F.driveId}/items/${F.itemId}:/${enc(KFILE)}:/content`, { method: "PUT", headers: { Authorization: "Bearer " + await token(), "Content-Type": "application/json", "If-Match": eTag }, body: JSON.stringify(doc) });
  if (!res.ok) throw httpErr(res, KFILE);
}
async function kikaiDoc(force) {
  if (LK.kk && !force && Date.now() - LK.kk.t < 60000) return LK.kk.doc;
  const r = await kikaiRead(); LK.kk = { t: Date.now(), doc: r ? r.doc : null };
  return LK.kk.doc;
}
const JP_HOL = {}, pad2 = pad, dayAdd = addD, dow = wd;   // 祝日（工事日報と同じ）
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
    if (h[n] && !h[mid] && dow(mid) !== 0 && mid.slice(0, 4) === String(y)) h[mid] = "国民の休日"; });
  Object.keys(h).sort().forEach(x => { if (dow(x) !== 0) return; let n = dayAdd(x, 1); while (h[n]) n = dayAdd(n, 1); if (n.slice(0, 4) === String(y)) h[n] = "振替休日"; });
  return JP_HOL[y] = h;
}
const kikaiName = m => m.名前 + (m.規格 ? " " + m.規格 : "");
function kikaiWorks(y, k) {
  if (k < y.開始 || k > y.終了) return false;
  if ((y.未使用 || []).includes(k) || (y.休み || []).includes(k)) return (y.出勤 || []).includes(k);
  if ((y.出勤 || []).includes(k)) return true;
  const w = wd(k);
  if (jpHolidays(+k.slice(0, 4))[k]) return !!(y.祝 ?? y.日祝);   // 2026-12-08 日と祝を分けた（祝日は曜日によらず 祝。前の予約は 日祝 を両方に）
  if (w === 0) return !!(y.日 ?? y.日祝);
  return w === 6 ? !!y.土 : true;
}
// 稼働表の現場の名前：コードが同じ現場・略称・正式名
function kikaiSiteNames(s, doc) {
  const g = (doc.現場 || []).filter(x => s.コード && x.コード && String(x.コード) === String(s.コード)).map(x => x.名前);
  return [...g, s.略称, s.名前].filter(Boolean).map(nk);
}
// この日・この現場の予約（使わなかった日も見せる）。同じ機械でも昼と夜は別。on＝使う日（使わなかった が付いていない）
function kikaiPlans(s, k, doc) {
  const names = kikaiSiteNames(s, doc), ms = doc.機械 || [], out = [];
  (doc.予約 || []).forEach(y => {
    const on = kikaiWorks(y, k), q = Number(y.台数) || 1;
    if (y.状態 === "仮" || !names.includes(nk(y.現場)) || !(on || (k >= y.開始 && k <= y.終了 && (y.未使用 || []).includes(k)))) return;
    const m = ms.find(x => x.id === y.機械); if (!m) return;
    const o = out.find(v => v.m.id === m.id && kkSh(v.y) === kkSh(y));
    if (!o) out.push({ y, m, on, qty: q }); else if (on) { o.qty = o.on ? o.qty + q : q; o.on = true; }
  });
  return out;
}
const rowOfMach = (d, m) => ((d && d.下) || []).find(r => r && r[5] && nk(r[5]) === nk(m.名前) && nk(r[6] || "") === nk(m.規格 || ""));
const slotOf = (arr, i) => { let r = 0; while (arr[r] && arr[r][i]) r++; return r; };
// 足りなければページを足して、その行を入れる
function linkPut(key, r, cells) {
  const d = ensureDay(), n = Math.ceil((r + 1) / PG[key]); if (n > pageCount(d)) d.頁 = n;
  applyCells(key, cells.map(([c, v]) => ({ r, c, v })), true);
}

/* ---------- 工事日報 → 詳細日報 ---------- */
const sameSite = (s, r) => (s.コード && r.コード ? String(s.コード) === String(r.コード) : siteScore(s, r.行先) === 3);
const oldPick = (s, k) => { const E = LK.entry; return !!(E && E.rid && E.site === s.id && E.k === k && !day()); };
async function linkPull(s, k) {
  const docs = await nippouDocs(k.slice(0, 7));
  if (site() !== s || UI.day !== k || RO || !canEdit() || busyEditing()) return;   // 見るだけのときは黙って入れない
  // LINK_FROM より前の日：工事日報で押した行から開いて、まだ日報が無いときだけ、その行を入れる（2026-12-30。前に書いた日報は変えない）
  const old = k < LINK_FROM; if (old && !oldPick(s, k)) return;
  const got = [];
  // 工事日報で押した行：その日の日報がまだ無いときだけ、取り込んだ行（配置表など）でも入れる。同じ現場の人（行.同行）も作業員に
  let pickHon = false;   // 押した行が「本社（現場名）」：この現場の日報に（本社）✓ を付ける（2026-11-21）
  // まだどの記入者のファイルにも無い日（この端末だけの空の日も）なら入れる（2026-11-21：前に開いた空の日が残っていると入らなかった）
  const saved = typeof WS !== "undefined" && WS.where && WS.where[wKey(s.id, k)];
  const E = LK.entry && LK.entry.site === s.id && LK.entry.k === k && LK.entry.rid && (!day() || !saved) ? LK.entry : null;
  if (E && E.hon) pickHon = true;
  docs.forEach(doc => (((doc.日 || {})[k] || {}).行 || []).forEach(r => {
    if (isHonPart(s) && nk(doc.名前) !== nk(s.書き手)) return;   // 本社は記入者ごと：ほかの人が工事日報に書いた本社の分は入れない（2026-12-25）
    const picked = E && r.id === E.rid; if (picked && r.行先 === "本社") pickHon = true;
    // 押した行は、名前が詳細日報の現場名とちがっても（阿久和南道路改良 ↔ 正式名の 造成工事。2026-11-21）この現場の行（開くときに現場を決めた行なので）
    if (old && !picked) return;
    if (!r.行先 || !(picked || sameSite(s, r)) || r.詳細 || r.書式 || (!picked && /^(jouyou|haichi):/.test(String(r.取込 || "")))) return;   // 書式のある行は、この用紙で書いた日報そのもの
    const h = parseInt(String(r.始め || "").split(":")[0], 10), sh = r.区分 === "夜" || (!r.区分 && (h >= 17 || h < 5)) ? "夜" : "昼";
    const rep = r.人 || [], who = [...(r.本人 !== false && doc.名前 ? [doc.名前] : []), ...(rep.length ? rep : ((r.予定 || {}).人 || [])), ...(picked ? r.同行 || [] : [])];
    who.forEach(n => got.push({ t: "人", key: `人|${nk(n)}|${sh}`, n, sh }));
    (r.外注 || []).forEach(g => (g.名前 || []).forEach(x => x && x.名前 && got.push({ t: "外", key: `外|${nk(x.名前)}|${sh}`, n: x.名前, sh, co: g.業者 })));
    (r.作業行 || []).forEach(l => { if (l.予定) got.push({ t: "予", key: "予|" + nk(l.予定), v: l.予定 }); if (l.報告) got.push({ t: "報", key: "報|" + nk(l.報告), v: l.報告, p: l.予定 }); });
    (r.機械 || []).forEach(v => got.push({ t: "機", key: "機|" + nk(v), v }));
  }));
  if (pickHon && !(day() || {}).本社) { const d0 = ensureDay(); d0.本社 = true; d0.更新 = now(); save(); }
  const seen = (day() || {}).連携 || {}, news = got.filter((x, i) => !seen[x.key] && got.findIndex(y => y.key === x.key) === i);
  if (!news.length) return;
  const mach = news.some(x => x.t === "機") ? await kikaiDoc().catch(() => null) : null;
  if (site() !== s || UI.day !== k) return;
  let n = 0; const mine = [];
  news.forEach(x => {
    const d = ensureDay();
    if (x.t === "人" || x.t === "外") {
      const dup = rowsOf(d).some(r => r && r[0] && nk(r[0]) === nk(x.n) && shiftOf(r, s) === x.sh);
      if (!dup) { const key = x.t === "人" ? "dn" : "gai"; const at = slotOf(d[ARR[key]] ||= [], 0); linkPut(key, at, [[0, masterName(x.n)], [14, x.sh], ...(x.co ? [[12, x.co]] : [])]); n++; if (key === "dn") mine.push((ensureDay().下 || [])[at]); }
    } else if (x.t === "予") {
      if (!d.上.some(r => r && String(r[1] || "").trim() === x.v.trim())) { linkPut("up", slotOf(d.上, 1), [[1, x.v]]); n++; }
    } else if (x.t === "報") {
      const i = x.p ? d.上.findIndex(r => r && String(r[1] || "").trim() === x.p.trim()) : -1;
      if (!d.上.some(r => r && String(r[4] || "").trim() === x.v.trim())) { linkPut("up", i >= 0 && !(d.上[i] || [])[4] ? i : slotOf(d.上, 4), [[4, x.v]]); n++; }
    } else if (x.t === "機") {
      const m = mach && (mach.機械 || []).find(v => nk(kikaiName(v)) === nk(x.v));
      if (!(m ? rowOfMach(d, m) : d.下.some(r => r && nk(r[5] || "") === nk(x.v)))) { linkPut("dn", slotOf(d.下, 5), m ? [[5, m.名前], [6, m.規格 || ""], [13, SELF], [7, "1"]] : [[5, x.v]]); n++; }
    }
    const dd = ensureDay(); (dd.連携 ||= {})[x.key] = 1;
  });
  const dd = day(); if (dd) { mine.forEach(r => PULL.delete(r)); const mv = pullSelf(s, dd, new Set(mine)); dd.更新 = now(); save(); if (mv) refreshSheet(); }   // 自社の人は、いまの自社の続きへ（2026-12-30）
  if (n) toast(`工事日報に書いてある分を ${n}件 入れました`, 4000);
}

/* ---------- 機械の予定の確認（2026-12-30 ユーザー：予定があることを知らせ、窓で 使った・使わなかった・予定になかったが使った を選んで使用機材へ。
   稼働表の予定とちがう分を稼働表へ反映するかどうかも、使う人が窓で決める） ----------
   ・前は所有者が自社の使用機材を黙って稼働表の予約に入れていた（kikaiPush）。やめて、窓の「決める」で「反映する」を選んだときだけ書く。
   ・日.機械確認 ＝ { 行:[{ id, 名, 区分, 使用, 予定 }], 反映:true／false／null（ちがいなし）, 反映済, 者, 日時 }。日.未使用機材 ＝ 使わなかった機械の id（前と同じ） */
const kkSh = y => y.区分 === "夜" ? "夜" : "昼";
// 使用機材の行 → 稼働表の機械（所有者が他社の行は見ない。規格が同じもの、無ければ名前が1つに決まるとき）
function kkMach(r, ms) {
  if (!r || !r[5] || (r[13] && r[13] !== SELF)) return null;
  const A = ms.filter(m => nk(m.名前) === nk(r[5])), e = A.find(m => nk(m.規格 || "") === nk(r[6] || ""));
  return e || (A.length === 1 && !r[6] ? A[0] : null);
}
// 予定の機械と、日報に書いてある予定外の自社機械
function kkItems(s, k, doc, d) {
  const ms = doc.機械 || [], rec = ((d && d.機械確認) || {}).行 || [], ans = (id, sh) => rec.find(x => x.id === id && x.区分 === sh);
  const rows = ((d && d.下) || []).map((r, i) => ({ r, i, m: kkMach(r, ms) })).filter(x => x.m), out = [];
  kikaiPlans(s, k, doc).forEach(p => out.push({ m: p.m, sh: kkSh(p.y), plan: true, off: !p.on, qty: p.qty, row: null }));
  const claim = (it, f) => { if (it.row != null) return; const i = rows.findIndex(x => x.m.id === it.m.id && f(x)); if (i >= 0) { it.row = rows[i].i; it.qty = Number(rows[i].r[7]) || it.qty; rows.splice(i, 1); } };
  out.forEach(it => claim(it, x => shiftOf(x.r, s) === it.sh));
  out.forEach(it => { const a = ans(it.m.id, it.sh); if (!(it.off || (a && !a.使用))) claim(it, () => true); });
  out.forEach(it => { const a = ans(it.m.id, it.sh); it.ans = a || null; it.use = it.row != null ? true : it.off || (a && !a.使用) ? false : null; });
  rows.forEach(x => {
    const taken = sh => out.some(o => o.m.id === x.m.id && o.sh === sh), a = rec.find(v => v.id === x.m.id && v.使用 && !taken(v.区分)), sh = a ? a.区分 : shiftOf(x.r, s);
    out.push({ m: x.m, sh, plan: false, off: false, qty: Number(x.r[7]) || 1, row: x.i, use: true, ans: a || null });
  });
  return out;
}
// まだ決めていないもの（予定なのに答えていない・使わないと答えたのに行がある・予定に無い自社の機械が書いてある）
const kkLeft = items => items.filter(it => it.plan ? it.use === null || (it.row != null && (it.off || (it.ans && !it.ans.使用))) : !it.ans);
const kkName = it => kikaiName(it.m) + "（" + it.sh + "）";
// 稼働表の予定とちがうところ
const kkDiff = items => items.map(it => ({ it, t: !it.plan ? (it.use ? "この日の予約を足す" : "") : it.use === true && it.off ? "「使わなかった」を取り消して、使った日にする" : it.use === false && !it.off ? "この日を「使わなかった」にする" : "" })).filter(x => x.t);
// 稼働表へ書く（ほかの人と重なったら読み直してかけ直す）。直した数を返す
async function kikaiReflect(s, k, items) {
  const ids = items.map(() => "n" + uid());
  const fn = doc => {
    const R = doc.予約 ||= [], names = kikaiSiteNames(s, doc), gen = (doc.現場 || []).find(x => names.includes(nk(x.名前))), place = gen ? gen.名前 : s.略称 || s.名前;
    let n = 0;
    items.forEach((it, i) => {
      const hs = R.filter(y => y.機械 === it.m.id && y.状態 !== "仮" && names.includes(nk(y.現場)) && kkSh(y) === it.sh), cov = hs.filter(y => y.開始 <= k && y.終了 >= k);
      if (!it.use) { cov.forEach(y => { if (kikaiWorks(y, k)) { (y.未使用 ||= []).push(k); y.出勤 = (y.出勤 || []).filter(x => x !== k); y.更新 = now(); n++; } }); return; }
      if (cov.some(y => kikaiWorks(y, k))) return;
      if (cov.length) {
        const y = cov.find(v => (v.未使用 || []).includes(k)) || cov[0];
        y.未使用 = (y.未使用 || []).filter(x => x !== k); y.休み = (y.休み || []).filter(x => x !== k);
        if (!kikaiWorks(y, k)) (y.出勤 ||= []).push(k);
        y.更新 = now(); n++; return;
      }
      // 前の予約が続いている（あいだが使わない日だけ・4日まで・同じ台数）→ 延ばす
      const prev = hs.filter(y => y.終了 < k && y.終了 >= addD(k, -4) && (Number(y.台数) || 1) === it.qty).find(y => { for (let t = addD(y.終了, 1); t < k; t = addD(t, 1)) if (kikaiWorks({ ...y, 終了: "9999-12-31" }, t)) return false; return true; });
      if (prev) { prev.終了 = k; if (!kikaiWorks(prev, k)) (prev.出勤 ||= []).push(k); prev.更新 = now(); n++; return; }
      const w = wd(k), hol = !!jpHolidays(+k.slice(0, 4))[k];
      R.push({ id: ids[i], 機械: it.m.id, 区分: it.sh, 現場: place, 開始: k, 終了: k, 土: w === 6 && !hol, 日: w === 0 && !hol, 祝: hol, 日祝: false, 休み: [], 出勤: [], 未使用: [], 状態: "確定", メモ: `詳細日報から（${ME.名前 || ""}）`, 更新: now(), ...(it.qty > 1 ? { 台数: it.qty } : {}) });
      n++;
    });
    return n;
  };
  for (let i = 0; i < 5; i++) {
    const cur = await kikaiRead(); if (!cur) throw new Error("稼働データが見つかりません");
    const n = fn(cur.doc);
    try { if (n) await kikaiWrite(cur.doc, cur.eTag); LK.kk = null; return n; }
    catch (e) { if (e.status !== 412 && e.status !== 409) throw e; }
  }
  throw new Error("ほかの人と同時に書いていて保存できませんでした");
}

/* ---------- 知らせ（用紙の上）と、いまの状態の行（表の下） ---------- */
async function linkPaintKikai() {
  const el = $("kikaiPlan"), top = $("kikaiNote"), s = site(), k = UI.day;
  if (!el || !top) return;
  const clear = () => { el.innerHTML = ""; top.innerHTML = ""; };
  if (!s || !signedIn() || k < LINK_FROM) return clear();
  const doc = await kikaiDoc().catch(() => null);
  if (site() !== s || UI.day !== k) return;
  if (!doc) return clear();
  const d = day(), rec = d && d.機械確認, items = kkItems(s, k, doc, d), plans = items.filter(x => x.plan);
  if (!items.length && !(rec && rec.反映 && !rec.反映済)) return clear();
  const left = kkLeft(items), lp = left.filter(x => x.plan), le = left.filter(x => !x.plan), fail = !!(rec && rec.反映 && !rec.反映済), ro = RO || (d && d.仮), future = k > ymd(new Date());
  const btn = (t, c = "") => ro ? "" : `<button type="button" class="${c || "sub small"}" data-kkopen>${t}</button>`, nm = L => L.map(x => esc(kkName(x))).join("・");
  const st = it => it.use === true ? `<span class="kkS on">✓ ${esc(kkName(it))}${it.plan ? "" : "・予定外"}</span>` : it.use === false ? `<span class="kkS no">× ${esc(kkName(it))} 使わなかった</span>` : `<span class="kkS">${esc(kkName(it))}</span>`;
  el.innerHTML = `<div class="secT"><b>機械の予定（自社機械稼働表）</b><span class="kkL">${items.map(st).join("")}</span>${rec && rec.反映 === false ? `<span class="cnt">稼働表は変えていません</span>` : ""}${btn(left.length || !rec ? "確認" : "直す")}</div>`;
  const msg = [];
  if (lp.length) msg.push(`この日は機械の予定が ${plans.length}台 あります：<b>${nm(plans)}</b>。使ったかどうかを確認してください`);
  if (le.length) msg.push(`稼働表の予定に無い自社の機械が日報にあります：<b>${nm(le)}</b>`);
  if (fail) msg.push("前に決めた内容を、自社機械稼働表へまだ反映できていません。もう一度「確認」から決めてください");
  top.innerHTML = msg.length && !ro && !future ? `<div class="kkW"><span>🚜 ${msg.join("<br>")}</span>${btn("確認", "kkGo")}</div>` : "";
}

/* ---------- 窓：使った機械の確認 ---------- */
let KK = null;
async function kkOpen() {
  const s = site(), k = UI.day; if (!s || !canEdit()) return;
  detailCommit();
  let doc = null; try { doc = await kikaiDoc(true); } catch (e) { toast("自社機械稼働表を読めませんでした：" + e.message, 6000); return; }
  if (!doc) { toast("自社機械稼働表を読めませんでした", 5000); return; }
  if (site() !== s || UI.day !== k || $("dKiki").open) return;
  const rec = (day() || {}).機械確認;
  KK = { s, k, doc, items: kkItems(s, k, doc, day()), gone: [], ref: rec && rec.反映 != null ? rec.反映 : null };
  kkDraw(); openDlg($("dKiki"));
}
// その日その機械が、ほかの現場で予約されていれば知らせる
function kkOther(it) {
  const names = kikaiSiteNames(KK.s, KK.doc), y = (KK.doc.予約 || []).find(v => v.機械 === it.m.id && v.状態 !== "仮" && kkSh(v) === it.sh && !names.includes(nk(v.現場)) && kikaiWorks(v, KK.k));
  return y && !((Number(it.m.台数) || 1) > 1) ? `<small class="kkO">稼働表ではこの日「${esc(y.現場)}」に予約があります</small>` : "";
}
const kkSay = t => { $("kkMsg").textContent = t; if (t) $("kkMsg").scrollIntoView({ block: "nearest" }); };   // 知らせは窓の中に（画面の下の知らせは窓の後ろで見えにくい）
function kkDraw() {
  kkSay("");
  const I = KK.items, q = i => `<label class="kkQ">数量 <input type="text" inputmode="numeric" data-kkq="${i}" value="${I[i].qty}"></label>`;
  const P = I.map((it, i) => ({ it, i })).filter(x => x.it.plan), X = I.map((it, i) => ({ it, i })).filter(x => !x.it.plan);
  $("kkHead").textContent = `${jpDate(KK.k)}　${KK.s.略称 || KK.s.名前}`;
  $("kkPlan").innerHTML = P.map(({ it, i }) => `<div class="kkR"><div class="kkN">${esc(kikaiName(it.m))}<small>${it.sh}</small>${it.use ? kkOther(it) : ""}</div>${it.use ? q(i) : ""}<span class="kkB"><button type="button" class="sub" data-kku="${i}" aria-pressed="${it.use === true}">使った</button><button type="button" class="sub" data-kkn="${i}" aria-pressed="${it.use === false}">使わなかった</button></span></div>`).join("") || `<p class="note">この日の予定はありません。</p>`;
  $("kkExtra").innerHTML = X.map(({ it, i }) => `<div class="kkR"><div class="kkN">${esc(kikaiName(it.m))}<small>${it.sh}</small>${kkOther(it)}</div>${q(i)}<button type="button" class="sub" data-kkx="${i}">外す</button></div>`).join("");
  // 足す機械：稼働表の自社機械（分類ごと）
  const sel = $("kkAdd"), v0 = sel.value, G = new Map();
  (KK.doc.機械 || []).filter(m => !m.使わない).forEach(m => { const g = m.分類 || "そのほか"; if (!G.has(g)) G.set(g, []); G.get(g).push(m); });
  sel.innerHTML = `<option value="">機械を選ぶ</option>` + [...G].map(([g, L]) => `<optgroup label="${esc(g)}">${L.map(m => `<option value="${esc(m.id)}">${esc(kikaiName(m))}</option>`).join("")}</optgroup>`).join("");
  sel.value = v0; if (sel.selectedIndex < 0) sel.value = "";
  const D = kkDiff(I);
  $("kkRef").innerHTML = D.length ? `<h4>稼働表の予定とちがうところ</h4><ul>${D.map(x => `<li><b>${esc(kkName(x.it))}</b>：${x.t}</li>`).join("")}</ul><p class="kkAsk">上の内容を自社機械稼働表へ反映しますか？</p><span class="kkB"><button type="button" class="sub" data-kkr="1" aria-pressed="${KK.ref === true}">反映する</button><button type="button" class="sub" data-kkr="0" aria-pressed="${KK.ref === false}">反映しない（日報だけ）</button></span>`
    : `<p class="note">${I.some(x => x.use === null) ? "使ったかどうかを選ぶと、稼働表の予定とのちがいがここに出ます。" : "稼働表の予定とちがうところはありません。"}</p>`;
}
$("dKiki").addEventListener("input", e => { const q = e.target.closest("[data-kkq]"); if (!q) return; const v = Number(han(q.value).replace(/[^\d.]/g, "")); KK.items[+q.dataset.kkq].qty = v > 0 ? v : 1; });
$("dKiki").addEventListener("click", e => {
  const b = e.target.closest("button"); if (!b || !KK) return; const ds = b.dataset;
  if (ds.kku != null) { KK.items[+ds.kku].use = true; kkDraw(); }
  else if (ds.kkn != null) { KK.items[+ds.kkn].use = false; kkDraw(); }
  else if (ds.kkx != null) { const [it] = KK.items.splice(+ds.kkx, 1); if (it.row != null) KK.gone.push(it.row); kkDraw(); }
  else if (ds.kkr != null) { KK.ref = ds.kkr === "1"; kkDraw(); }
  else if (b.id === "kkPut") {
    const m = (KK.doc.機械 || []).find(x => x.id === $("kkAdd").value), sh = $("kkSh").value; if (!m) { kkSay("足す機械を選んでください"); return; }
    const same = KK.items.find(x => x.m.id === m.id && x.sh === sh);
    let say = "";
    if (same) { if (same.plan) { same.use = true; say = "予定に入っている機械なので「使った」にしました"; } else say = "もう入っています"; }
    else KK.items.push({ m, sh, plan: false, off: false, qty: 1, row: null, use: true, ans: null });
    $("kkAdd").value = ""; kkDraw(); if (say) kkSay(say);
  }
  else if (b.id === "kkOk") kkApply();
});
document.addEventListener("click", e => { if (e.target.closest("[data-kkopen]")) kkOpen(); });
function kkApply() {
  const { s, k, items } = KK, un = items.filter(x => x.use === null), D = kkDiff(items);
  if (un.length) { kkSay(`「使った」「使わなかった」を選んでください：${un.map(kkName).join("、")}`); return; }
  if (D.length && KK.ref === null) { kkSay("稼働表へ反映するかどうかを選んでください"); return; }
  if (site() !== s || UI.day !== k || !canEdit()) { closeDlg($("dKiki")); return; }
  // 窓を開いている間に共有の読み直しで行が動いていたら、入れずに開き直してもらう
  const same = (r, m) => { const x = kkMach(((day() || {}).下 || [])[r], KK.doc.機械 || []); return x && (!m || x.id === m.id); };
  if (items.some(it => it.row != null && !same(it.row, it.m)) || KK.gone.some(r => !same(r))) { closeDlg($("dKiki")); toast("開いている間に日報の使用機材が変わりました。もう一度「確認」を押してください", 6000); return; }
  pushUndo();
  const d = ensureDay(), A = d.下 ||= [], at = r => { while (A.length <= r) A.push(Array(16).fill("")); while (A[r].length < 16) A[r].push(""); return A[r]; };
  const wipe = r => { const x = at(r); [5, 6, 7, 13].forEach(c => x[c] = ""); };
  KK.gone.forEach(wipe); items.forEach(it => { if (!it.use && it.row != null) wipe(it.row); });
  const free = r => !A[r] || [5, 6, 7, 13].every(c => A[r][c] === "" || A[r][c] == null);
  items.filter(it => it.use).forEach(it => {
    if (it.row != null) { const x = at(it.row); x[7] = String(it.qty); if (!x[13]) x[13] = SELF; return; }
    // 同じ昼夜の人の行を先に、無ければ空いている行へ
    let r = A.findIndex((x, i) => x && x[0] && free(i) && shiftOf(x, s) === it.sh); if (r < 0) { r = 0; while (!free(r)) r++; }
    const x = at(r); x[5] = it.m.名前; x[6] = it.m.規格 || ""; x[13] = SELF; x[7] = String(it.qty); rememberKizai(s, x);
  });
  { const n = Math.ceil(A.length / PG.dn); if (n > detailGridPageCount(d)) d.頁 = n; }
  const no = items.filter(it => !it.use), ref = D.length ? KK.ref : null;
  d.未使用機材 = [...new Set(no.map(it => it.m.id).filter(id => !items.some(x => x.use && x.m.id === id)))];
  d.機械確認 = { 行: items.map(it => ({ id: it.m.id, 名: kikaiName(it.m), 区分: it.sh, 使用: it.use, 予定: it.plan })), 反映: ref, 反映済: false, 者: ME.名前 || "", 日時: now() };
  tidy(d); d.更新 = now(); save(); closeDlg($("dKiki")); refreshSheet();
  if (ref !== true) { toast(ref === false ? "使用機材に反映しました（稼働表は変えていません）" : "使用機材に反映しました", 4000); return; }
  const stamp = d.機械確認.日時;
  kikaiReflect(s, k, D.map(x => x.it)).then(n => {
    const c = (s.日[k] || {}).機械確認; if (c && c.日時 === stamp) { c.反映済 = true; s.日[k].更新 = now(); save(); }
    toast(n ? "使用機材と自社機械稼働表に反映しました" : "使用機材に反映しました（稼働表はもう同じ内容でした）", 4000); linkPaintKikai();
  }).catch(e => { toast("使用機材には入れましたが、自社機械稼働表には書けませんでした：" + e.message, 8000); linkPaintKikai(); });
}

/* ---------- 確かめ（前の日のコピーのまま・配置表とのちがい） ---------- */
async function linkCheck(s, k, tk) {
  const el = $("chkBar"), d = s.日[k]; if (!el) return;
  if (!hasData(d)) { el.innerHTML = ""; return; }
  const L = [], names = rows => rows.filter(r => r && r[0]).map(r => r[0]);
  const prevK = Object.keys(s.日).filter(x => x < k && hasData(s.日[x])).sort().pop(), prev = prevK ? s.日[prevK] : null, ml = x => `${+x.slice(5, 7)}/${+x.slice(8)}`;
  const work = x => (x.上 || []).map(r => r && String(r[1] || "").trim()).filter(Boolean).sort().join("\n"), ppl = x => names(rowsOf(x)).map(nk).sort().join();
  const mach = x => ((x.下 || []).filter(r => r && r[5] && !/通勤/.test(r[5])).map(r => nk(r[5] + (r[6] || "")))).sort().join();
  let hai = null; try { hai = await haichiDay(k); } catch (e) { }
  if (tk !== LK.chk) return;
  const dn = new Set(names(rowsOf(d)).map(nk));
  if (hai) {
    const D = hai.data, rows = bestOf((D.現場 || []).filter(r => r && r.現場名), r => siteScore(s, r.現場名, r.現場コード)), hp = [];
    rows.forEach(r => (r.作業員 || []).forEach(w => { const n = masterName(String((w && w.氏名) || w || "").trim()); if (n && !hp.includes(n)) hp.push(n); }));
    // 担当が現場に行った人（配置表は名字だけ）は、日報にいれば配置表にもいるとみる
    const tanto = rows.filter(r => r.担当が行った && r.担当).map(r => nk(r.担当));
    const lack = hp.filter(n => !dn.has(nk(n)));
    if (lack.length) L.push(`配置表（${hai.版}）にいるのに、日報にいない人：${lack.join("、")}`);
    if (rows.length || hp.length) {
      const hs = new Set(hp.map(nk)), other = names(rowsOf(d)).filter(n => !noName(n) && !hs.has(nk(n)) && !tanto.some(t => nk(n).startsWith(t)));
      const where = n => { const x = (D.現場 || []).find(r => (r.作業員 || []).some(w => nk((w && w.氏名) || w) === nk(n))); return x ? `${n}（配置表は ${x.現場名}）` : (D.本社 || []).some(h => nk(h.氏名) === nk(n)) ? `${n}（配置表は 本社など）` : n; };
      if (other.length) L.push(`日報にいるのに、配置表（${hai.版}）のこの現場にいない人：${other.map(where).join("、")}`);
    }
    const hw = [...new Set(rows.map(r => String(r.作業内容 || "").trim()).filter(Boolean))].join(" ／ ");
    if (hw && prev && work(d) && work(d) === work(prev)) L.push(`作業予定が前の日（${ml(prevK)}）と同じです。配置表の作業内容：${hw}`);
  }
  if (prev) {
    if (!hai && work(d) && work(d) === work(prev)) L.push(`作業予定が前の日（${ml(prevK)}）と同じです。今日の作業か確かめてください`);
    if (!hai && ppl(d) && ppl(d) === ppl(prev)) L.push(`作業員が前の日（${ml(prevK)}）と全員同じです。今日の人か確かめてください`);
    if (mach(d) && mach(d) === mach(prev)) L.push(`使用機材が前の日（${ml(prevK)}）と全部同じです。今日使った機械か確かめてください`);
  }
  const doc = await kikaiDoc().catch(() => null);
  if (tk !== LK.chk) return;
  if (doc) {
    const names2 = kikaiSiteNames(s, doc), ms = doc.機械 || [];
    (d.下 || []).forEach(r => { if (!r || !r[5] || !(Number(r[7]) > 0) || r[13] !== SELF) return; const m = ms.find(v => nk(v.名前) === nk(r[5]) && nk(v.規格 || "") === nk(r[6] || "")); if (!m) return;
      const y = (doc.予約 || []).find(y => y.機械 === m.id && y.状態 !== "仮" && (y.区分 || "昼") === shiftOf(r, s) && kikaiWorks(y, k) && !names2.includes(nk(y.現場)));
      if (y) L.push(`${kikaiName(m)} は稼働表ではこの日「${y.現場}」に予約があります`); });
  }
  const fp = JSON.stringify(L);
  if (!L.length) { el.innerHTML = ""; return; }
  if (d.確認済 === fp) { el.innerHTML = `<div class="chkOk">確認済みです（${L.length}件）<button type="button" class="sub small" id="chkShow">見る</button></div>`; $("chkShow").onclick = () => { delete d.確認済; linkPaint(true); }; return; }
  el.innerHTML = `<div class="chkW"><b>⚠ 確かめてください（${L.length}件）</b><ul>${L.map(x => `<li>${esc(x)}</li>`).join("")}</ul><button type="button" class="sub small" id="chkDone">確認した（このままでよい）</button></div>`;
  $("chkDone").onclick = () => { if (!canEdit()) return; d.確認済 = fp; d.更新 = now(); save(); linkPaint(true); };
}

/* ---------- 見るだけで開いて、まだ日報の書式で書いていない日：押した行の中身を上に見せる（2026-11-21 ユーザー：閲覧だけ・編集は「編集する」） ---------- */
function linkEntryNote() {
  let el = $("entryNote");
  if (!el) { el = document.createElement("div"); el.id = "entryNote"; el.className = "wrbar"; $("roBar").after(el); }
  const E = LK.entry, s = site();
  if (!RO || !E || !E.rid || !s || E.site !== s.id || E.k !== UI.day || (day() && !day().仮)) { el.hidden = true; return; }
  el.hidden = false;
  nippouDocs(E.k.slice(0, 7)).then(docs => {
    if (site() !== s || UI.day !== E.k || (day() && !day().仮)) { el.hidden = true; return; }
    let r = null, who = "";
    docs.forEach(doc => ((((doc.日 || {})[E.k] || {}).行) || []).forEach(y => { if (y.id === E.rid) { r = y; who = doc.名前 || ""; } }));
    if (!r) { el.hidden = true; return; }
    const L = (r.作業行 || []).map(l => [l.予定 ? "予定：" + l.予定 : "", l.報告 ? "報告：" + l.報告 : ""].filter(Boolean).join("　")).filter(Boolean);
    const ppl = [...new Set([...(r.本人 !== false && who ? [who] : []), ...(r.人 || []), ...(r.同行 || [])])];
    el.innerHTML = `📝 この日は、まだ日報の書式で書かれていません。工事日報の内容：${esc(L.join(" ／ ") || "（作業内容なし）")}${ppl.length ? `　人：${esc(ppl.join("、"))}` : ""}<br><small>下の用紙は、この内容を入れて見せているだけです（保存していません）。書くときは上の「編集する」を押してください</small>`;
  }).catch(() => { el.hidden = true; });
}
/* ---------- 閲覧のみで現場名を押す：この現場のひと月分を縦に（2026-11-21 ユーザー：日・曜日・記入者・参加者・作業内容。記入者が違ってもこの現場だけ） ----------
   行を押すとその日の日報（見るだけのまま）。◀▶ で月を移る。 */
function siteMonthOpen(m) {
  const s = site(); if (!s) return;
  m = m || UI.day.slice(0, 7);
  const [y, mo] = m.split("-").map(Number), n = new Date(y, mo, 0).getDate(), rows = [];
  for (let i = 1; i <= n; i++) {
    const k = `${m}-${pad(i)}`, d = s.日[k], w = wd(k), has = hasData(d);
    const ppl = has ? [...new Set(rowsOf(d).filter(r => r && r[0]).map(r => String(r[0]).trim()))] : [];
    const work = has ? (d.上 || []).filter(r => r && (r[1] || r[4])).map(r => String(r[4] || r[1]).trim()).filter(Boolean) : [];
    rows.push(`<tr data-smk="${k}" class="${w === 0 ? "sun" : w === 6 ? "sat" : ""}${k === UI.day ? " on" : ""}${has ? " has" : ""}"><td class="c">${i}</td><td class="c">${WD[w]}</td><td>${has ? esc(d.担当者 || "―") : ""}</td><td>${esc(ppl.join("、"))}</td><td>${esc(work.join(" ／ "))}</td></tr>`);
  }
  const prev = new Date(y, mo - 2, 1), next = new Date(y, mo, 1), mk = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
  $("eTtl").textContent = `${s.略称 || s.名前}　${y}年${mo}月の日報`;
  $("eBody").innerHTML = `<div class="smnav"><button type="button" class="sub small" data-smm="${mk(prev)}">◀ 前の月</button><span class="sp"></span><button type="button" class="sub small" data-smm="${mk(next)}">次の月 ▶</button></div>
    <div class="smwrap"><table class="smlist"><thead><tr><th>日</th><th>曜日</th><th>記入者</th><th>参加者</th><th>作業内容</th></tr></thead><tbody>${rows.join("")}</tbody></table></div>
    <p class="note">行を押すと、その日の日報を開きます（見るだけ）。</p>`;
  if (!$("dEdit").open) openDlg($("dEdit"));
  $("eBody").onkeydown = null;
  $("eBody").onclick = e => {
    const b = e.target.closest("[data-smm]"); if (b) { siteMonthOpen(b.dataset.smm); return; }
    const tr = e.target.closest("[data-smk]"); if (!tr) return;
    closeDlg($("dEdit")); UI.detailView = "site"; VB = "site"; detailSelectSite(s.id, tr.dataset.smk);   // 現場の一覧から開いた：この現場の日報だけを見る
  };
}
/* ---------- 見るだけのとき、工事日報の行の中身を用紙に入れて見せる（2026-11-21 ユーザー：日報一覧の作業内容を作業日報に反映。
   今は皆まだ日報を書いていないので、配置表から取り込んだ行の 現場・作業内容・人 を見せる）。
   日.仮＝true：保存しない・集計しない（app.js hasData）・共有しない（writer.js siteForShare）。「編集する」でそのまま正式な日報になる（app.js setRO） ---------- */
let PREV_BUSY = "";
async function linkPreview(s, k) {
  const E = LK.entry; if (!RO || !s || !E || !E.rid || E.site !== s.id || E.k !== k) return;
  const cur = s.日[k]; if (cur && !cur.仮) return;
  const key = s.id + "|" + k + "|" + E.rid; if (PREV_BUSY === key) return; PREV_BUSY = key;
  try {
    const docs = await nippouDocs(k.slice(0, 7)); if (site() !== s || UI.day !== k || !RO) return;
    let r = null, doc = null;
    docs.forEach(x => ((((x.日 || {})[k] || {}).行) || []).forEach(y => { if (y.id === E.rid) { r = y; doc = x; } }));
    if (!r) return;
    const h = parseInt(String(r.始め || "").split(":")[0], 10), sh = r.区分 === "夜" || (!r.区分 && (h >= 17 || h < 5)) ? "夜" : "昼";
    const ppl = [...new Set(rowPeople(doc, r).map(n => masterName(n) || String(n).trim()).filter(Boolean))];
    const L = (r.作業行 || []).filter(l => l && (l.予定 || l.報告));
    const mach = [...new Set([...(r.機械 || []), ...((r.予定 || {}).機械 || [])])];
    const row = n => { const a = Array(15).fill(""); a[0] = n; a[1] = r.始め || ""; a[2] = r.終わり || ""; a[14] = sh; return a; };
    const d = { 仮: true, 天気: "", 気温: "", 担当者: entryWriter() || "", 上: L.map(l => ["", l.予定 || "", "", "", l.報告 || ""]), 下: ppl.map(row), 外注: [], 車: [], 備考: "", サイン: "", サイン日時: "", 人員手: false, 更新: "", 形態: nextForm(s) };
    mach.forEach((m, i) => { const a = d.下[i] || (d.下[i] = Array(15).fill("")); a[5] = m; });
    if (E.hon) d.本社 = true;
    s.日[k] = d; refreshSheet();
  } catch (e) { console.warn("工事日報の行を見せられませんでした", e); }
  finally { PREV_BUSY = ""; }
}
// 見せていた仮の日報は、ほかの日・現場へ移ったら消す（残さない）
function linkPreviewClean() { const s0 = site(); for (const s of DB.現場) for (const k of Object.keys(s.日 || {})) { const d = s.日[k]; if (d && d.仮 && !(s === s0 && k === UI.day && RO)) delete s.日[k]; } }
/* ---------- 画面を描くたびに ---------- */
function linkPaint(force) {
  const s = site(), k = UI.day; if (!$("kikaiPlan")) return;
  linkPreviewClean(); linkPreview(s, k);
  linkPaintKikai(); linkEntryNote();
  const tk = ++LK.chk; if (s) linkCheck(s, k, tk).catch(e => console.warn(e)); else $("chkBar").innerHTML = "";
  clearTimeout(LK.timer);
  if (!s || !signedIn() || (k < LINK_FROM && !oldPick(s, k))) return;
  const key = s.id + "|" + k, fresh = key !== LK.key;
  LK.timer = setTimeout(async () => {
    if (loadHold() || site() !== s || UI.day !== k || RO || !canEdit() || busyEditing() || LK.busy) return;
    // 2026-11-21 ユーザー：工事日報から開くと自分が記入者の空の日報になる。記入者ごとの日報を読み終わる前に入れると、
    // まだ読んでいない日を「新しい日（記入者＝自分）」として作ってしまうので、読み終わるまで待つ（読み終わると描き直しでもう一度ここへ来る）
    // 読み直しは何度も走る（readOk はそのたびに false に戻る）ので、一度読み終わったかで見る（2026-11-21：読み直しと重なって入らなかった）
    if (signedIn() && !DEMO && typeof WS !== "undefined" && !WS.readOnce) return;
    LK.busy = true;
    try { if (fresh || force) { LK.key = key; await linkPull(s, k); } }
    catch (e) { console.warn("工事日報・稼働表とつなげませんでした", e); }
    LK.busy = false;
  }, fresh ? 300 : 2000);
}
const linkRS0 = refreshSheet;
refreshSheet = function () { linkRS0(); linkPaint(); };
setInterval(() => { if (!document.hidden && UI.tab !== "master" && !busyEditing()) { LK.key = ""; linkPaint(); } }, 60000);

/* ---------- 工事日報の入り口から（?open=entry&code=&name=&d=） ---------- */
function linkEntry(n) {
  const q = new URLSearchParams(location.search); if (q.get("open") !== "entry") return;
  if (!q.get("code") && !q.get("name")) {   // 現場を決めずに開く（今日の日報でまだ現場が無いとき）：用紙の上の現場名の欄に入れる
    history.replaceState(null, "", location.pathname + (DEMO ? "?demo" : ""));
    UI.site = null; UI.gen = null; UI.newForm = ""; UI.day = q.get("d") || ymd(new Date()); UI.pg = 0; saveUI(); showTab("sheet"); renderAll();   // 新規の日報：元請・現場は空欄（区分を先に選ばせるのは 2026-11-18 にやめた）
    return;
  }
  // 同じ工事コードの現場と、同じ名前の現場が別にあるとき（例：正式名の「造成工事」と「阿久和南道路改良」。2026-11-21 ユーザー：押した所と違う現場が開いた）は、
  // その日の日報が入っている方を先に。どちらにも無ければ 名前がそのまま同じ現場 → 工事コード → 名前の近い現場
  const code = q.get("code"), name = q.get("name"), dk = q.get("d") || "";
  const byCode = DB.現場.filter(v => code && String(v.コード) === code), byName = name ? bestOf(DB.現場, v => siteScore(v, name)) : [];
  let x = [...byName.filter(v => siteScore(v, name) === 3), ...byCode].find(v => dk && hasData(v.日[dk])) || byName.find(v => siteScore(v, name) === 3) || byCode[0] || byName[0];
  if (!x) {   // 現場一覧を読む前かもしれないので、しばらく待ってから探し直す。見つからなければ知らせる
    if ((n || 0) < 6) setTimeout(() => linkEntry((n || 0) + 1), 2000);
    else toast(`「${name || code}」は詳細日報の現場にまだありません。「現場名を選ぶ」か「現場・名簿」で現場を足してから開いてください`, 8000);
    return;
  }
  if (isHonshaSite(x)) { const who = q.get("w") || q.get("p") || ME.名前; x = honOf(who, dk); LK.hon = { who, k: dk, id: x.id }; }   // 本社は記入者ごと。日報を読み終わったら writer.js がもう一度探す
  history.replaceState(null, "", location.pathname + (DEMO ? "?demo" : ""));
  // 工事日報で押した行（まだ日報の書式で書いていない行）：その人を記入者に、その行の中身を用紙に（2026-11-21 ユーザー）
  LK.entry = q.get("w") || q.get("rid") ? { site: x.id, k: q.get("d") || "", w: q.get("w") || "", rid: q.get("rid") || "", hon: q.get("hon") === "1", imp: q.get("imp") === "1" } : null;
  UI.gen = x.元請id; UI.site = x.id; if (q.get("d")) UI.day = q.get("d"); UI.pg = 0; saveUI(); showTab("sheet"); renderAll(); askForm();
  // 配置表から取り込んだ行：記入者は配置表のその現場の担当者（writer.js の entryTanto）。
  // link.js は writer.js より先に読むので、すぐ呼ぶと「entryTanto が無い」で止まり、上の現場の切り替えまで届かなかった
  // （2026-11-21 ユーザー：配置表から取り込んだ行を押したのに、前に見ていた別の現場が開いた）。現場を切り替えてから、読み終わった後に呼ぶ
  // 開いた直後はサインインの準備が済んでいないことがあり、1回目が戻ってこない・担当者が分からないまま終わる（2026-11-21 確認）
  // → 1回目の終わりを待たずに、担当者が分かるまで2秒ごとに呼ぶ（8回まで）
  // writer.js がまだ読まれていない（entryTanto が無い）ときも、あきらめずに次の回へ
  const E0 = LK.entry, tanto = n => { if (LK.entry !== E0 || E0.tanto) return;
    if (typeof entryTanto === "function") entryTanto().catch(e => console.warn(e));
    if (n < 8) setTimeout(() => tanto(n + 1), n ? 2000 : 500); };
  if (E0 && E0.imp) setTimeout(() => tanto(0), 0);
}
linkEntry();
linkPaint();
