/* ---------- 機械予定との連動（2026-11-30 ユーザー） ----------
   工程を直したとき、自社機械稼働表の予定が「工程の無い日」に残っていたら警告する。
   機械予定の 稼働データ.json（会社の OneDrive 03_自社機械稼働表\稼働データ）を読むだけ（機械予定には書かない）。
   決まりは機械予定の「工程との連動」と同じ：
   ・機械の現場と工程の現場は、工事コード → 現場名（工程の略称・名前）で合わせる。置場・整備は見ない。
   ・工程が有る日＝その現場の、同じ昼／夜の工種（段）の工程線が、その日に作業する日（barWorks）。
   ・見るのは今日から先の予定だけ。
   読めない人（稼働データが共有されていない等）は、この機能が出ないだけ。 */
const KM = { D: null, ready: false, tag: "" };
const kmCfg = () => (window.KOTEI_CONFIG || {}).kikaiFolder;

async function kmLoad() {
  try {
    let d = null;
    if (DEMO) d = kmDemo();
    else {
      const f = kmCfg(); if (!f || !f.itemId || !ready) return;
      const p = `/drives/${f.driveId}/items/${f.itemId}:/${encodeURIComponent("稼働データ.json")}`;
      const res = await g(p); if (!res.ok) return;
      const meta = await res.json();
      if (KM.ready && meta.eTag === KM.tag) { kmBadge(); return; }   // 工程の側がほかの人の変更で変わったかもしれない
      const dl = meta["@microsoft.graph.downloadUrl"];
      const body = dl ? await fetch(dl, { cache: "no-store" }) : await g(p + ":/content");
      if (!body.ok) return;
      d = await body.json(); KM.tag = meta.eTag;
    }
    if (!d || !Array.isArray(d.予約)) return;
    KM.D = d; KM.ready = true;
    kmBadge();
  } catch (e) { console.warn("機械予定を読めませんでした", e); }
}

const kmMachine = id => (KM.D.機械 || []).find(m => m.id === id);
const kmMLabel = m => m ? m.名前 + (m.規格 ? " " + m.規格 : "") : "（消した機械）";
// 機械予定で、その予約がその日に機械を使うか（機械予定の planned／works と同じ）
function kmUses(r, k) {
  if (k < r.開始 || k > r.終了) return false;
  if ((r.未使用 || []).includes(k)) return false;
  if ((r.出勤 || []).includes(k)) return true;
  if ((r.休み || []).includes(k)) return false;
  if (holidayOf(k)) return !!(r.祝 ?? r.日祝);   // 2026-12-08 日と祝を分けた（祝日は曜日によらず 祝。前の予約は 日祝 を両方に）
  if (dayDow(k) === 0) return !!(r.日 ?? r.日祝);
  if (dayDow(k) === 6) return !!r.土;
  return true;
}
// 機械の現場名 → 工程の現場（docs は工程の現場の一覧。直している現場だけ差し替えて渡せる）
function kmSiteOf(name, docs) {
  if (!name) return null;
  const s = (KM.D.現場 || []).find(x => x.名前 === name);
  if (s && (s.種類 || "現場") !== "現場") return null;
  return (s && s.コード && docs.find(x => x.コード && String(x.コード) === String(s.コード))) || docs.find(x => nm(x) === name) || docs.find(x => x.名前 === name) || null;
}
// その現場・その昼夜で、その日に工程があるか
function kmWorks(doc, kb, k) {
  return (doc.バー || []).some(b => b.開始 <= k && k <= b.終了 && (() => { const ln = (doc.段 || []).find(l => l.id === b.段); return ln && laneKubun(ln) === kb && barWorks(ln, b, k); })());
}
/* 工程に無い日に残っている、これからの機械の予定 → [{ r, doc, ds }]。only を渡すとその現場（id）だけ */
function kmIssues(docs, only) {
  if (!KM.ready) return [];
  const t = todayKey(), out = [];
  for (const r of KM.D.予約 || []) {
    if (!r.現場 || !r.開始 || !r.終了 || r.終了 < t) continue;
    const doc = kmSiteOf(r.現場, docs); if (!doc || (only && doc.id !== only)) continue;
    const ds = [];
    for (let k = r.開始 > t ? r.開始 : t; k <= r.終了; k = dayAdd(k, 1)) if (kmUses(r, k) && !kmWorks(doc, r.区分 || "昼", k)) ds.push(k);
    if (ds.length) out.push({ r, doc, ds });
  }
  return out;
}
const kmDocs = () => sites().filter(s => !s.消した);
/* mutate の前に呼ぶ：直す現場の、今の工程外の日 */
function kmSnap(doc) {
  if (!KM.ready || !doc || !Array.isArray(doc.バー) || !doc.id) return null;
  const m = {};
  kmIssues(kmDocs(), doc.id).forEach(x => { m[x.r.id] = new Set(x.ds); });
  return { id: doc.id, m };
}
/* mutate の後に呼ぶ：直したことで、新しく工程外になった日があれば警告 */
function kmCheck(doc, before) {
  if (!before) return;
  const L = kmIssues(kmDocs(), before.id).map(x => ({ ...x, nw: x.ds.filter(k => !(before.m[x.r.id] && before.m[x.r.id].has(k))) })).filter(x => x.nw.length);
  kmBadge();
  if (L.length) kmShow(L, true);
}
// 日付の並びを「12/5〜12/9、12/12」の形に
function kmSpan(keys) {
  const out = []; let s = null, p = null;
  [...keys].sort().forEach(k => { if (p && dayAdd(p, 1) === k) { p = k; return; } if (s) out.push(s === p ? md(s) : md(s) + "〜" + md(p)); s = p = k; });
  if (s) out.push(s === p ? md(s) : md(s) + "〜" + md(p));
  return out.join("、");
}
/* 上の帯の「⚠ 機械の予定 n件」（工程の無い日に残っている、これからの機械の予定。全部の現場） */
function kmBadge() {
  const b = $("kmN"); if (!b) return;
  const L = kmIssues(kmDocs());
  b.hidden = !L.length;
  b.textContent = `⚠ 工程に無い日の機械 ${L.length}件`;
}
function kmShow(L, justEdited) {
  const d = $("dKm"); if (!d) return;
  $("dKmTtl").textContent = justEdited ? "⚠ 機械の予定が、工程の無い日に残っています" : `⚠ 工程に無い日の機械の予定（${L.length}件）`;
  $("kmLead").innerHTML = justEdited
    ? "いま直した工程では、次の日に工程がありません。<b>機械予定（自社機械稼働表）の予定が前のまま残っています。</b><br>機械予定の日付を直すか、工程の日付を確かめてください。"
    : "工程表で工程が無い日に、機械の予定が入っています（今日から先）。機械予定の日付を直すか、工程の日付を確かめてください。";
  $("kmBody").innerHTML = `<table class="kmt"><tr><th>現場</th><th>機械</th><th>機械の予定</th><th>工程が無い日</th></tr>` +
    L.sort((a, b) => a.ds[0] < b.ds[0] ? -1 : 1).map(x => `<tr><td>${esc(nm(x.doc))}</td><td>${esc(kmMLabel(kmMachine(x.r.機械)))}<span class="kb ${x.r.区分 === "夜" ? "n" : "d"}">${esc(x.r.区分 || "昼")}</span></td>` +
      `<td>${md(x.r.開始)}〜${md(x.r.終了)}</td><td class="w">${esc(kmSpan(x.nw || x.ds))}</td></tr>`).join("") + `</table>`;
  if (!d.open) openDlg(d);
}
$("kmN") && ($("kmN").onclick = () => { const L = kmIssues(kmDocs()); if (L.length) kmShow(L, false); });
$("bKmClose") && ($("bKmClose").onclick = () => $("dKm").close());
$("bKmOpen") && ($("bKmOpen").onclick = () => {
  const u = new URL("kikai/", location.href); if (DEMO) u.searchParams.set("demo", "");
  window.open(u.href, "_blank");
});

/* 試し（?demo）：A現場（夜）にウェルダー、B現場（昼）にバックホウの予定（明日から） */
function kmDemo() {
  const t = todayKey(), p = n => dayAdd(t, n);   // 今日から何日後
  const R = (id, m, kb, site, a, z) => ({ id, 機械: m, 区分: kb, 現場: site, 開始: p(a), 終了: p(z), 土: true, 日祝: false, 休み: [], 出勤: [], 未使用: [] });
  return {
    機械: [{ id: "m1", 名前: "ウェルダー", 規格: "10K" }, { id: "m2", 名前: "バックホウ", 規格: "0.25" }],
    現場: [{ 名前: "A現場 配水管", 種類: "現場" }, { 名前: "B現場 道路改良", 種類: "現場" }],
    予約: [R("r1", "m1", "夜", "A現場 配水管", 1, 8), R("r2", "m2", "昼", "B現場 道路改良", 2, 6)]
  };
}

setTimeout(kmLoad, 1500);
setInterval(() => { if (!document.hidden) kmLoad(); }, 2 * 60 * 1000);
document.addEventListener("visibilitychange", () => { if (!document.hidden) kmLoad(); });
