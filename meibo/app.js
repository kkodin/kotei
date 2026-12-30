/* 名簿（2026-11-16 開発環境の整理 4.2：人の名簿を1本にして、確かめる・直す・足す・退職を入れる）
   読む：工程データ\マスタ\人.json（毎朝 01_マスタ抽出\人を作る.py が作る。直さない）
         工程データ\マスタ\人_手直し.json（この画面が書く）・工程データ\退職者.json（前からある退職の一覧）
   書く：人_手直し.json だけ（ほかの人と同時に直しても消し合わないように、書く直前に読み直して1人分だけ入れる・eTag）。
         最後の月（退職）を直したときは、移る間だけ 退職者.json にも同じものを入れる（工事日報がまだそちらを読むため）。
   合わせ方は共通の部品（common/master.js の HX.people）。どのアプリも同じ結果になる。
   この画面には人の名前を書かない（公開の置き場に置くため）。名前はサインインしてから OneDrive から読む。 */
"use strict";
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const DEMO = HX.demo;
const S = { base: null, fix: null, fixTag: null, ret: null, retTag: null, list: [], f: "all", q: "", me: "" };
let app = null, mst = null, root = null;

function toast(t, ms) { const el = $("toast"); el.textContent = t; el.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => el.hidden = true, ms || 3500); }
const ym = d => d.toISOString().slice(0, 7);
const nowStr = () => { const d = new Date(), p = n => String(n).padStart(2, "0"); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`; };

/* ---------- 試し（?demo）：ブラウザの中だけ。名前は作りもの ---------- */
function seedDemo() {
  const KEY = "meibo_demo_store";
  try { if (localStorage.getItem(KEY)) return; } catch (e) { return; }
  const P = (名前, ふりがな, 区分, 会社, 職種, 元) => ({ 名前, ふりがな, 区分, 会社, 職種, 元 });
  const base = { 形式: "人", 作成: nowStr(), 人: [
    P("試し　一郎", "ためし　いちろう", "社員", "", "現場監督(土木)", ["配置表", "作業員名簿"]),
    P("試し　二郎", "ためし　じろう", "社員", "", "現場監督(土木)", ["配置表", "作業員名簿"]),
    P("見本　花子", "みほん　はなこ", "従業員", "", "土工", ["配置表", "作業員名簿"]),
    P("見本　三太", "", "従業員", "", "", ["配置表"]),
    P("例題　太郎", "れいだい　たろう", "外注", "Ａ工業", "土工", ["作業員名簿"]),
    P("例題　次郎", "れいだい　じろう", "外注", "Ｂ建設", "オペ", ["作業員名簿"])
  ], 違い: [{ 名前: "見本　三太", 内容: "作業員名簿にいない（ふりがな・職種が無い）" }] };
  const a = { "マスタ/人.json": { data: base, eTag: "d1" }, "マスタ.json": { data: { 外注業者: ["Ａ工業", "Ｂ建設", "Ｃ組"] }, eTag: "d3" },"退職者.json": { data: { 形式: "退職者", 人: [{ 名前: "試し　二郎", 最後の月: "2026-09" }] }, eTag: "d2" } };
  try { localStorage.setItem(KEY, JSON.stringify(a)); } catch (e) { }
}

/* ---------- 読む ---------- */
async function load(keep) {
  const [b, f, r, g, k, y] = await Promise.all([mst.get("人.json"), mst.get("人_手直し.json"), root.get("退職者.json").catch(() => null), mst.get("外注_手直し.json").catch(() => null), root.get("マスタ.json").catch(() => null), mst.get("業者情報.json").catch(() => null)]);
  S.gyo = (y && y.data && y.data.会社) || {};   // 業者の住所・電話など（提出の取り込みで入る。irai.js）
  S.base = b ? b.data : null; S.fix = f ? f.data : { 形式: "人_手直し", 版: 1, 人: {} }; S.fixTag = f ? f.eTag : null;
  S.ret = r ? r.data : { 形式: "退職者", 版: 1, 人: [] }; S.retTag = r ? r.eTag : null;
  relist();
  // 外注業者マスタ（配置表の外注業者＋作業員名簿の会社＋マスター画面で足した業者。外した業者は出さない）
  S.gai = HX.mergeRows ? HX.liveRows(HX.gaichu(k && k.data, S.base, g && g.data)).map(x => x.名前) : [];
  if (keep) reflow(); else render();
}
// 一覧を合わせ直す。まだ書き終わっていない直しは上に重ねる（読み直しで打った字が前に戻らないように）
function relist() {
  S.list = HX.people(S.base, S.fix, S.ret);
  for (const ch of [PEND.fly, PEND.ch]) for (const [n, f] of Object.entries(ch)) { const p = S.list.find(x => HX.nameKey(x.名前) === HX.nameKey(n)); if (p) Object.assign(p, f); }
}
/* 書き終わったあとの描き直し（2026-12-25 ユーザー：1人入れて確定すると、次の人の欄が入力できる状態でなくなる）
   表の欄を触っている間・マウスを押している間・窓を開いている間は描き直さず、離れてから描く。行の並びも変えない（render(true)） */
const inGrid = () => { const a = document.activeElement; return !!a && $("tblwrap").contains(a) && a.matches("input, select, textarea"); };
function reflow() {
  clearTimeout(S.flowT);
  S.wait = S.view === "grid" && (inGrid() || S.mouse || $("dlg").open);
  if (!S.wait) render(true);
}
const later = () => { if (S.wait) { clearTimeout(S.flowT); S.flowT = setTimeout(reflow, 300); } };
const SELFCO = "（自社：社員・従業員）";
// その人の業者（外注は会社。会社が空の外注は「会社未定」）
const coOf = p => p.区分 === "外注" ? (p.会社 || "（会社未定）") : SELFCO;
const health = d => { if (!d) return ""; const due = new Date(d + "T12:00:00"); due.setFullYear(due.getFullYear() + 1); return new Date() <= due ? "1年以内" : "1年を超えています"; };
const age = d => { if (!d) return ""; const b = new Date(d + "T12:00:00"), n = new Date(); let a = n.getFullYear() - b.getFullYear(); if (n < new Date(n.getFullYear(), b.getMonth(), b.getDate())) a--; return a >= 0 ? a + "歳" : ""; };
const br = s => esc(s || "").replace(/\n/g, "<br>");
// セルの表の列（カードの項目。[項目, 見出し, 入力の種類]）
const GC = [["名前", "名前", "text"], ["ふりがな", "ふりがな", "text"], ["職種", "職種", "text"], ["会社ふりがな", "会社のふりがな", "text"], ["生年月日", "生年月日", "date"], ["経験年数", "経験年数（年）", "number"], ["免許", "免許", "text"], ["技能講習", "技能講習", "text"], ["特別安全教育", "特別安全教育", "text"], ["健康診断受診日", "健康診断の受診日", "date"], ["最後の月", "最後の月（辞めた）", "month"]];
S.newRows = {}; S.blank = 10;
S.addNo = new Map();   // 空き行で足した人 → 足した順。書いたあとも打った順のまま出す（2026-12-30 ユーザー：ふりがなが別の人に付いた。名前を続けて入れると、保存のあと漢字の順に並べ替わり、元の順のつもりで入れたふりがながずれた）
try { S.view = localStorage.getItem("meibo_view") || "grid"; } catch (e) { S.view = "grid"; }   // 表／カード（この端末で覚える）
try { S.hideOut = localStorage.getItem("meibo_hideout") === "1"; } catch (e) { S.hideOut = false; }   // 辞めた・外した人を隠す（2026-12-25 ユーザー。この端末で覚える）
/* セルを直したのをまとめて書く（貼り付けで何十セル変わっても書くのは1回。書いている間に直した分は次の回） */
const PEND = { ch: {}, fly: {}, t: null, busy: false };   // ch＝これから書く分、fly＝書いている最中の分
function queue(name, fields) { PEND.ch[name] = { ...(PEND.ch[name] || {}), ...fields }; clearTimeout(PEND.t); PEND.t = setTimeout(flush, 700); }
async function flush() {
  if (PEND.busy) { PEND.t = setTimeout(flush, 500); return; }
  const ch = PEND.ch; if (!Object.keys(ch).length) return;
  PEND.ch = {}; PEND.fly = ch; PEND.busy = true;
  try { const r = await HX.savePeople(mst, ch, S.me); S.fix = r.fix; PEND.fly = {}; relist(); toast(`${r.n}人分を共有の名簿に入れました（ほかの端末・アプリにも届きます）`, 3000); }
  catch (e) {
    // 書けなかった分は捨てずに戻し、少しあとでもう一度書く（あとから直した値を優先）
    for (const [n, f] of Object.entries(PEND.fly)) PEND.ch[n] = { ...f, ...(PEND.ch[n] || {}) };
    PEND.fly = {}; PEND.busy = false; clearTimeout(PEND.t); PEND.t = setTimeout(flush, 10000);
    toast("まだ保存できていません（10秒後にもう一度書きます）：" + e.message, 8000); return;
  }
  PEND.busy = false;
  reflow();
}
function gridChange(e) {
  const t = e.target; if (!t.dataset || !t.dataset.f) return;
  const f = t.dataset.f; let v = String(t.value || "").trim();
  // 日付の年を打っている途中（0001年・0019年…）は書かない
  if (t.type === "date" && v && v < "1900") return;
  if (f === "経験年数" && v) { v = v.normalize("NFKC").replace(/[,\s年]/g, ""); if (isNaN(Number(v)) || Number(v) < 0) { toast("経験年数は0以上の数で入れてください"); t.value = ""; return; } }
  if (t.dataset.k != null) {
    const p = S.list.find(x => HX.nameKey(x.名前) === t.dataset.k); if (!p) return;
    p[f] = v; queue(p.名前, { [f]: v }); return;
  }
  if (t.dataset.new != null) {
    // 空き行：名前が入ったら、この業者の人として足す（同じ行のほかの欄も一緒に）
    const i = +t.dataset.new, row = S.newRows[i] = { ...(S.newRows[i] || {}), [f]: v };
    if (f === "名前" && row._added) { if (HX.nameKey(v) !== HX.nameKey(row._nm)) toast("もう足した人です。名前は、この行が上に移ってから「詳しく」で直してください", 5000); row.名前 = t.value = row._nm; return; }
    if (f === "名前") { row.名前 = v.replace(/[\s　]+/g, "　"); t.value = row.名前; }
    const nm = row.名前; if (!nm) return;
    if (!/^\S+　\S+$/.test(nm)) { toast(`「${nm}」：姓と名の間に空白を入れてください`, 4000); return; }
    const k = HX.nameKey(nm), dup = S.list.find(x => HX.nameKey(x.名前) === k);
    if (dup && !row._added) { toast(`「${nm}」はもう名簿にいます（${dup.区分 === "外注" ? dup.会社 || "会社未定" : "自社"}${HX.activeOn(dup, ym(new Date())) ? "" : "・辞めた・外した人"}）。足しません`, 5000); return; }
    // 業者を選んでいればその業者。選んでいなければ 区分・会社 の列（会社だけなら外注、どちらも無ければ外注・会社未定）
    const base = !S.co ? { 区分: row.区分 || (row.会社 ? "外注" : "外注"), 会社: "" } : S.co === SELFCO ? { 区分: "従業員", 会社: "" } : { 区分: "外注", 会社: S.co === "（会社未定）" ? "" : S.co };
    const fields = Object.fromEntries(Object.entries(row).filter(([c, x]) => x && !c.startsWith("_")));
    row._added = true; row._nm = nm; S.addNo.set(k, i + 1e4 * (S.drawNo || 0)); queue(nm, { ...base, ...fields });
    if (Object.keys(S.newRows).length >= S.blank - 1) S.blank += 10;   // 空き行が少なくなったら足す（次に描くとき）
  }
}



/* ---------- 見せる ---------- */
// すべての条件に合う人（隠す前）。「辞めた・外した」のタブでは隠さない
const hiding = () => S.hideOut && S.f !== "out";
function shown() { const now = ym(new Date()), all = matched(); return hiding() ? all.filter(p => HX.activeOn(p, now)) : all; }
function matched() {
  const q = HX.nameKey(S.q).toLowerCase(), now = ym(new Date());
  return S.list.filter(p => {
    const out = !HX.activeOn(p, now);
    if (S.f === "out") { if (!out) return false; }
    else if (S.f === "fix") { if (!(p.直した.length || p.追加)) return false; }
    else if (S.f !== "all" && p.区分 !== S.f) return false;
    if (q && ![p.名前, p.ふりがな, p.会社, p.職種].some(v => HX.nameKey(v).toLowerCase().includes(q))) return false;
    if (S.co && HX.normName(coOf(p)) !== HX.normName(S.co)) return false;   // 業者ごと（2026-12-04 ユーザー）
    return true;
  });
}
function render(keep) {
  S.wait = false; S.drawNo = (S.drawNo || 0) + 1;
  // 足した空き行は空に戻す（足した人は上の行に出る）。足せなかった行は残す
  const has = new Set(S.list.map(p => HX.nameKey(p.名前)));
  S.newRows = Object.fromEntries(Object.values(S.newRows).filter(r => !(r._added && has.has(HX.nameKey(r._nm)))).map((r, i) => [i, r]));
  if (!S.base) { $("info").textContent = "人.json がまだありません（01_マスタ抽出\\人を作る.py で作って、工程データ\\マスタ に置く）。足した人だけ出します。"; }
  const diffs = (S.base && S.base.違い) || [];
  $("diffs").hidden = !diffs.length;
  $("diffs").innerHTML = diffs.length ? `<b>2つの名簿（配置表の名簿・作業員名簿）に違いがあります：${diffs.length}件</b>　名前を押して確かめ、必要なら直してください。<ul>${diffs.map(d => `<li><a href="#" data-n="${esc(d.名前)}">${esc(d.名前)}</a>：${esc(d.内容)}</li>`).join("")}</ul>` : "";
  // 業者：自社（社員・従業員）＋外注業者マスタ（人数0の業者も出す）＋名簿にだけ出てくる会社＋会社未定
  const now0 = ym(new Date()), live = S.list.filter(p => HX.activeOn(p, now0));
  const cnt = new Map(); live.forEach(p => { const c = HX.normName(coOf(p)); cnt.set(c, (cnt.get(c) || 0) + 1); });
  const names = new Map(); (S.gai || []).forEach(n => names.set(HX.normName(n), n)); live.forEach(p => { if (p.区分 === "外注" && p.会社 && !names.has(HX.normName(p.会社))) names.set(HX.normName(p.会社), p.会社); });
  const cos = [...names.values()].sort((a, b) => (cnt.get(HX.normName(b)) ? 1 : 0) - (cnt.get(HX.normName(a)) ? 1 : 0) || a.localeCompare(b, "ja"));
  const cb = (v, t, n) => `<button type="button" class="${(S.co || "") === v ? "on" : ""}${n ? "" : " zero"}" data-co="${esc(v)}">${esc(t)}<span class="n">${n}</span></button>`;
  $("cobar").innerHTML = cb("", "すべて", live.length) + cb(SELFCO, "自社（社員・従業員）", cnt.get(HX.normName(SELFCO)) || 0) + cos.map(c => cb(c, c, cnt.get(HX.normName(c)) || 0)).join("") + (cnt.get(HX.normName("（会社未定）")) ? cb("（会社未定）", "会社未定", cnt.get(HX.normName("（会社未定）"))) : "");
  $("bAdd").textContent = S.co && S.co !== "（会社未定）" ? `＋ ${S.co === SELFCO ? "自社" : S.co} に作業員を足す` : "＋ 人を足す";
  // 書いたあとの描き直しでは、いま出ている行をそのままの順に残す（ふりがなを入れると並びが変わる・最後の月で消える、を打っている最中に起こさない）。
  // 並べ直すのは、タブ・業者・検索・見せ方を変えたときと開き直したとき
  let rows = shown();
  if (keep && S.keys) { const by = new Map(S.list.map(p => [HX.nameKey(p.名前), p])), old = new Set(S.keys); rows = [...S.keys.map(x => by.get(x)).filter(Boolean), ...rows.filter(p => !old.has(HX.nameKey(p.名前))).map((p, i) => [S.addNo.get(HX.nameKey(p.名前)) ?? 1e9 + i, p]).sort((a, b) => a[0] - b[0]).map(x => x[1])]; }
  S.keys = rows.map(p => HX.nameKey(p.名前));
  if (typeof coInfo === "function") coInfo();
  const now = ym(new Date()), dk = new Set(diffs.map(d => HX.nameKey(d.名前)));
  if (S.base) $("info").textContent = `${rows.length}人を表示（全部で ${S.list.length}人）。名簿の元：${S.base.作成 || ""} に作ったもの。行を押すと直せます。`;
  else $("info").textContent = `${rows.length}人を表示。` + $("info").textContent;
  const tagsOf = p => (p.追加 ? `<span class="tag add">足した</span>` : "") + (p.直した.filter(c => c !== "外す" && c !== "最後の月").length ? `<span class="tag fix" title="${esc(p.直した.join("・"))}">直した</span>` : "") + (dk.has(HX.nameKey(p.名前)) ? `<span class="tag dif">違い</span>` : "") + (p.外す ? `<span class="tag">外した</span>` : "");
  // 見せ方（表／カード）はどのタブ・どの業者でも切り替えられる（2026-12-04 ユーザー：セルのように選べない・押すとカードが開く → 表はどこでもセル）
  $("vtog").hidden = false;
  $("vtog").querySelectorAll("[data-v]").forEach(b => b.classList.toggle("on", b.dataset.v === S.view));
  $("hideOut").checked = S.hideOut; $("hideOut").disabled = S.f === "out"; $("hideOut").parentElement.classList.toggle("off", S.f === "out");
  const inRows = new Set(S.keys), nHid = matched().filter(p => !inRows.has(HX.nameKey(p.名前))).length, hidNote = nHid ? `（ほかに辞めた・外した ${nHid}人を隠しています）` : "";
  const card = S.view === "card", coLabel = S.co === SELFCO ? "自社" : S.co && S.co !== "（会社未定）" ? S.co : "";
  $("cards").hidden = !card; $("tblwrap").hidden = card;
  if (card) {
    // カード（2026-12-04 ユーザー：表とカードを切り替え。良いとこ取り）：1人1枚に項目をぜんぶ見せる。押すと直す窓。最後の「＋」で足す
    const it = (l, v, cls) => v ? `<div class="ci${cls ? " " + cls : ""}"><span>${l}</span><b>${v}</b></div>` : "";
    $("cards").innerHTML = rows.map(p => {
      const out = !HX.activeOn(p, now), h = health(p.健康診断受診日);
      return `<div class="card${out ? " out" : ""}" data-more="${esc(HX.nameKey(p.名前))}" tabindex="0" role="button" title="押すと直す">
        <div class="ch"><b>${esc(p.名前)}</b>${tagsOf(p)}<span class="kana">${esc(p.ふりがな || "")}</span></div>
        ${S.co ? "" : it("区分・会社", esc(p.区分 === "外注" ? p.会社 || "会社未定" : p.区分 || ""))}
        ${it("職種", esc(p.職種 || ""))}${it("生年月日", p.生年月日 ? esc(p.生年月日) + `（${age(p.生年月日)}）` : "")}${it("経験年数", p.経験年数 ? esc(p.経験年数) + "年" : "")}
        ${it("免許", br(p.免許))}${it("技能講習", br(p.技能講習))}${it("特別安全教育", br(p.特別安全教育))}
        ${it("健康診断", p.健康診断受診日 ? esc(p.健康診断受診日) + `（${h}）` : "未入力", h === "1年以内" ? "" : "ng")}${it("最後の月", esc(p.最後の月 || ""))}
      </div>`;
    }).join("") + `<button type="button" class="card add" id="cardAdd">＋ ${coLabel ? esc(coLabel) + " に作業員を足す" : "人を足す"}（カードで）</button>`;
    $("info").textContent = `${rows.length}人${hidNote}。カードを押すと直せます。キーボードでまとめて打つ・Excel から貼り付けるときは「表」に切り替えてください。`;
    return;
  }
  // 表（セル）：1行＝1人、列＝カードの項目。直すとその場で共有の名簿へ（まとめて1回で書く）。Excel の範囲を貼り付け・逆に Excel へも。
  // 下の空き行に名前を入れる・貼り付けると足す（業者を選んでいればその業者、選んでいなければ 区分・会社 の列のとおり）
  const cols = S.co ? GC : [GC[0], GC[1], ["区分", "区分", "select"], ["会社", "会社", "text"], ...GC.slice(2)];
  $("tbl").classList.add("ed", "grid");
  $("tbl").tHead.innerHTML = `<tr>${cols.map(c => `<th>${esc(c[1])}</th>`).join("")}<th></th></tr>`;
  const ctl = (c, v, attr, cls) => c[2] === "select"
    ? `<select ${attr} data-f="${c[0]}">${["", "社員", "従業員", "外注"].map(o => `<option${o === v ? " selected" : ""}>${o}</option>`).join("")}</select>`
    : `<input type="${c[2]}" value="${esc(v)}" ${attr} data-f="${c[0]}"${c[2] === "number" ? ' min="0" step="0.1"' : ""}${c[0] === "会社" ? ' list="coList"' : ""}${cls || ""} autocomplete="off">`;
  const cell = (p, c, attr) => {
    const v = p[c[0]] ?? "";
    if (c[0] === "名前") return `<td class="nm"><input value="${esc(v)}" readonly title="名前を変えるときは「詳しく」から" ${attr}>${tagsOf(p)}</td>`;
    const h = c[0] === "健康診断受診日" ? health(v) : "", ng = c[0] === "健康診断受診日" && (!v || h !== "1年以内");
    return `<td>${ctl(c, v, attr, ng ? ` class="ng" title="${h || "未入力"}"` : h ? ` title="${h}"` : "")}</td>`;
  };
  S.blank = Math.max(S.blank || 10, 5);
  $("tbl").tBodies[0].innerHTML = rows.map(p => {
    const out = !HX.activeOn(p, now), k = esc(HX.nameKey(p.名前));
    return `<tr data-k="${k}" class="${out ? "out" : ""}">${cols.map(c => cell(p, c, `data-k="${k}"`)).join("")}<td class="btn"><button type="button" class="sub" data-more="${k}">詳しく</button></td></tr>`;
  }).join("") + Array.from({ length: S.blank }, (_, i) => `<tr class="newrow">${cols.map(c => `<td>${c[0] === "名前"
    ? `<input type="text" data-new="${i}" data-f="名前" value="${esc((S.newRows[i] || {}).名前 || "")}" placeholder="ここに名前（貼り付けも）" autocomplete="off">`
    : ctl(c, (S.newRows[i] || {})[c[0]] || "", `data-new="${i}"`)}</td>`).join("")}<td class="btn"></td></tr>`).join("") +
    `<datalist id="coList">${(S.gai || []).map(c => `<option value="${esc(c)}">`).join("")}</datalist>`;
  $("info").textContent = `${rows.length}人${hidNote}。セルを直すとその場で共有の名簿に入ります。Excel の範囲を貼り付けられます（Ctrl+V・右クリック）。下の空き行に名前を入れる・貼り付けると、${coLabel ? coLabel + " の作業員として" : "区分・会社の列のとおりに"}足します。`;
  if (window.TableSel) TableSel.refresh($("tblwrap"));
}

/* ---------- 直す・足す ---------- */
function baseOf(k) { return ((S.base && S.base.人) || []).find(p => HX.nameKey(p.名前) === k) || null; }
function edit(k, preset) {
  const p = k ? S.list.find(x => HX.nameKey(x.名前) === k) : null, b = k ? baseOf(k) : null, isNew = !p;
  const v = p || { 名前: "", ふりがな: "", 区分: "外注", 会社: "", 職種: "", 最後の月: "", ...(preset || {}) };
  const opt = (a, cur) => a.map(x => `<option${x === cur ? " selected" : ""}>${x}</option>`).join("");
  const diff = ((S.base && S.base.違い) || []).filter(d => HX.nameKey(d.名前) === k).map(d => esc(d.内容)).join("<br>");
  // フォームの共通ルール（引継ぎ仕様書 §7・2026-12-04 ユーザー「大事なこと」）：閉じる・やめる・直すのボタンは上の帯に入れて、
  // 中身だけがスクロールする（ボタンはスクロールしても消えない）。帯を掴んで動かせる。外を押しても閉じない。背景は回らない
  $("dlgBody").innerHTML = `<div class="dhead"><span class="grip" title="ここを持って動かす">⠿</span><h2>${isNew ? "人を足す" : esc(v.名前)}</h2>
    <span class="hbtns">${!isNew && S.fix.人[k] ? `<button type="button" data-act="undo" title="この人の直しをやめて、名簿のとおりに戻す">直したのをやめる</button>` : ""}<button type="button" data-act="close">閉じる</button><button type="submit" class="pri" data-act="save">${isNew ? "足す" : "直す"}</button></span></div>
    <div class="dbody">
    ${b ? `<div class="src">名簿から作った値：${esc(b.区分)}${b.会社 ? "・" + esc(b.会社) : ""}${b.職種 ? "・" + esc(b.職種) : ""}${b.ふりがな ? "・" + esc(b.ふりがな) : ""}（元：${esc((b.元 || []).join("・"))}）${diff ? `<br><b>違い：</b>${diff}` : ""}</div>` : ""}
    ${p && p.追加 ? `<div class="src">この画面で足した人です。</div>` : ""}
    <label>名前（姓と名の間は全角の空白）<input name="名前" value="${esc(v.名前)}" ${isNew ? "required" : ""} placeholder="例：山田　太郎"></label>
    <div class="row"><label>ふりがな<input name="ふりがな" value="${esc(v.ふりがな)}"></label>
      <label>区分<select name="区分">${opt(["社員", "従業員", "外注"], v.区分)}</select></label></div>
    <div class="row"><label>会社（外注のとき）<input name="会社" value="${esc(v.会社)}" list="coListD" autocomplete="off"><datalist id="coListD">${(S.gai || []).map(c => `<option value="${esc(c)}">`).join("")}</datalist></label>
      <label>職種<input name="職種" value="${esc(v.職種)}"></label></div>
    <details class="more"${HX.PEOPLE_MORE.some(c => v[c]) ? " open" : ""}><summary>作業員名簿（施工体制台帳）の項目</summary>
      <div class="row"><label>会社のふりがな<input name="会社ふりがな" value="${esc(v.会社ふりがな || "")}"></label>
        <label>生年月日<input name="生年月日" type="date" value="${esc(v.生年月日 || "")}"></label></div>
      <div class="row"><label>経験年数（年）<input name="経験年数" type="number" min="0" step="0.1" value="${esc(v.経験年数 || "")}"></label>
        <label>健康診断の受診日<input name="健康診断受診日" type="date" value="${esc(v.健康診断受診日 || "")}"></label></div>
      <label>免許<textarea name="免許" rows="2">${esc(v.免許 || "")}</textarea></label>
      <label>技能講習<textarea name="技能講習" rows="2">${esc(v.技能講習 || "")}</textarea></label>
      <label>特別安全教育<textarea name="特別安全教育" rows="2">${esc(v.特別安全教育 || "")}</textarea></label>
    </details>
    <div class="row"><label>最後の月（辞めた人。次の月から候補に出さない。前の記録はそのまま）<input name="最後の月" type="month" value="${esc(v.最後の月 || "")}"></label>
      <label>メモ<input name="メモ" value="${esc(p && p.メモ || "")}"></label></div>
    ${isNew ? "" : `<label class="chk"><input type="checkbox" name="外す" ${p.外す ? "checked" : ""}> 名簿から外す（間違って入った人など。どの月にも出さない）</label>`}
    ${p && p.更新 ? `<div class="src">最後に直した：${esc(p.更新)}　${esc(p.更新者 || "")}</div>` : ""}
    </div>`;
  const fm = $("dlgBody"); $("dlg").classList.remove("wide");
  S.dirty = false; fm.oninput = () => { S.dirty = true; };
  fm.onclick = async e => {
    const a = e.target.closest("[data-act]"); if (!a) return;
    if (a.dataset.act === "close") { closeDlg(); return; }
    if (a.dataset.act === "undo") { e.preventDefault(); if (!confirm("この人の直しをやめて、名簿のとおりに戻しますか？")) return; await saveOne(k, null, null); $("dlg").close(); }
  };
  fm.onsubmit = async e => {
    e.preventDefault();
    const fd = new FormData(fm), val = c => String(fd.get(c) || "").trim();
    const name = val("名前").replace(/\s+/g, "　");
    if (isNew) {
      if (!/^\S+　\S+$/.test(name)) { toast("名前は「姓　名」の形で入れてください（間に空白）"); return; }
      if (S.list.some(x => HX.nameKey(x.名前) === HX.nameKey(name))) { toast("同じ名前の人がもういます"); return; }
    }
    const nk = isNew ? HX.nameKey(name) : k, ref = b || {};
    const ent = { ...(S.fix.人[nk] || {}) };
    for (const c of ["名前", "ふりがな", "区分", "会社", "職種", ...HX.PEOPLE_MORE]) { const x = c === "名前" ? name : val(c); if (isNew || x !== (ref[c] || "")) ent[c] = x; else delete ent[c]; }
    const last = val("最後の月"), lastChanged = last !== ((p && p.最後の月) || "");
    if (lastChanged) ent.最後の月 = last;
    if (fd.get("外す")) ent.外す = true; else delete ent.外す;
    if (val("メモ")) ent.メモ = val("メモ"); else delete ent.メモ;
    if (isNew) ent.追加 = true;
    const keys = Object.keys(ent).filter(c => !["更新", "更新者"].includes(c));
    await saveOne(nk, keys.length ? ent : null, lastChanged ? { name, last } : null);
    $("dlg").close();
  };
  const d = $("dlg"); d.style.left = ""; d.style.top = ""; d.style.margin = "";
  d.showModal();
  const f0 = fm.querySelector(".dbody input:not([type=checkbox]):not([readonly])"); if (f0) f0.focus({ preventScroll: true });
}
// 閉じる（入れかけなら確かめる）
function closeDlg() { if (S.dirty && !confirm("入れかけの内容があります。保存しないで閉じますか？")) return; S.dirty = false; $("dlg").close(); }
// 窓：Esc は入れかけなら確かめる・帯を掴んで動かす（画面の外へ出切らない）・中身の外のホイールで背景を回さない
(function () {
  const d = $("dlg");
  d.addEventListener("cancel", e => { e.preventDefault(); closeDlg(); });
  let drag = null;
  d.addEventListener("pointerdown", e => {
    const h = e.target.closest(".dhead"); if (!h || e.target.closest("button")) return;
    const r = d.getBoundingClientRect(); drag = { dx: e.clientX - r.left, dy: e.clientY - r.top, w: r.width };
    d.style.margin = "0"; d.style.left = r.left + "px"; d.style.top = r.top + "px";
    h.setPointerCapture(e.pointerId); e.preventDefault();
  });
  d.addEventListener("pointermove", e => {
    if (!drag) return;
    const x = Math.min(Math.max(e.clientX - drag.dx, 60 - drag.w), innerWidth - 60), y = Math.min(Math.max(e.clientY - drag.dy, 0), innerHeight - 40);
    d.style.left = x + "px"; d.style.top = y + "px";
  });
  d.addEventListener("pointerup", () => { drag = null; });
  d.addEventListener("wheel", e => { const sc = e.target.closest(".dbody"); if (!sc || sc.scrollHeight <= sc.clientHeight) e.preventDefault(); }, { passive: false });
})();
// 1人分を書く：書く直前に読み直して、その人の分だけ入れる（ほかの人が同時に直した分を消さない）
async function saveOne(k, ent, mirror) {
  for (let i = 0; i < 3; i++) {
    const cur = await mst.get("人_手直し.json"), data = cur ? cur.data : { 形式: "人_手直し", 版: 1, 説明: "名簿の画面（meibo/）が書く。人.json への直し・足した人・最後の月（退職）", 人: {} };
    data.人 = data.人 || {};
    if (ent) data.人[k] = { ...ent, 更新: nowStr(), 更新者: S.me }; else delete data.人[k];
    try { await mst.put("人_手直し.json", data, cur ? cur.eTag : null); break; }
    catch (e) { if ((e.status === 412 || e.status === 409) && i < 2) continue; toast("保存できませんでした：" + e.message, 6000); throw e; }
  }
  // 移る間だけ：最後の月を 退職者.json にも入れる（工事日報がまだそちらを読む）
  if (mirror) await mirrorRetire(mirror.name, mirror.last).catch(e => toast("退職者.json に入れられませんでした：" + e.message, 6000));
  toast(ent ? "直しました（ほかの端末・アプリにも届きます）" : "名簿のとおりに戻しました（最後の月は 退職者.json の値が残ります）", 5000);
  await load(true);
}
async function mirrorRetire(name, last) {
  for (let i = 0; i < 3; i++) {
    const cur = await root.get("退職者.json"), data = cur ? cur.data : { 形式: "退職者", 版: 1, 人: [] };
    data.人 = (data.人 || []).filter(r => HX.nameKey(r.名前) !== HX.nameKey(name));
    if (last) data.人.push({ 名前: name, 最後の月: last, メモ: `${nowStr()} 名簿の画面で ${S.me}` });
    try { await root.put("退職者.json", data, cur ? cur.eTag : null); return; }
    catch (e) { if ((e.status === 412 || e.status === 409) && i < 2) continue; throw e; }
  }
}

/* ---------- はじめ ---------- */
async function start() {
  if (DEMO) {
    seedDemo(); S.me = "試し";
    $("who").textContent = "試し（このブラウザの中だけ。OneDrive には書きません）";
    mst = HX.demoStore("meibo_demo_store", "マスタ/"); root = HX.demoStore("meibo_demo_store", "");
  } else {
    if (location.protocol === "file:") { $("signin").hidden = false; $("bSignIn").hidden = true; $("signinMsg").textContent = "パソコンのファイルを直接開いているため、サインインできません。公開先から開いてください。"; return; }
    const s = await HX.signIn(); app = s.app;
    if (s.error) $("signinMsg").textContent = "サインインできませんでした：" + s.error.message;
    if (!s.account) { $("signin").hidden = false; $("bSignIn").onclick = () => HX.login(app); return; }
    S.me = s.account.name || s.account.username; $("who").textContent = S.me;
    mst = HX.store(app, "kotei", "マスタ"); root = HX.store(app, "kotei");
  }
  $("app").hidden = false;
  $("tabs").onclick = e => { const b = e.target.closest("[data-f]"); if (!b) return; S.f = b.dataset.f; $("tabs").querySelectorAll("button").forEach(x => x.classList.toggle("on", x === b)); render(); };
  $("q").oninput = e => { S.q = e.target.value; render(); };
  $("cobar").onclick = e => { const b = e.target.closest("[data-co]"); if (!b) return; S.co = b.dataset.co; render(); };
  // 業者を選んでいるときは、その業者の作業員として足す
  $("bAdd").onclick = () => edit(null, !S.co || S.co === "（会社未定）" ? null : S.co === SELFCO ? { 区分: "従業員", 会社: "" } : { 区分: "外注", 会社: S.co });
  // ?co=業者名 で開くとその業者（マスター画面の外注から）
  try { const c = new URLSearchParams(location.search).get("co"); if (c) S.co = c; } catch (e) { }
  // 表を押すと直す窓。セルの表（業者を選んだとき）は「詳しく」だけ
  $("tbl").tBodies[0].onclick = e => { const m = e.target.closest("[data-more]"); if (m) { edit(m.dataset.more); return; } if ($("tbl").classList.contains("grid")) return; const tr = e.target.closest("tr[data-k]"); if (tr) edit(tr.dataset.k); };
  $("tbl").addEventListener("change", gridChange);
  $("vtog").onclick = e => { const b = e.target.closest("[data-v]"); if (!b) return; S.view = b.dataset.v; try { localStorage.setItem("meibo_view", S.view); } catch (x) { } render(); };
  $("hideOut").onchange = e => { S.hideOut = e.target.checked; try { localStorage.setItem("meibo_hideout", S.hideOut ? "1" : "0"); } catch (x) { } render(); };
  $("cards").onclick = e => { if (e.target.closest("#cardAdd")) { $("bAdd").click(); return; } const c = e.target.closest("[data-more]"); if (c) edit(c.dataset.more); };
  $("cards").onkeydown = e => { const c = e.target.closest("[data-more]"); if (c && (e.key === "Enter" || e.key === " ")) { e.preventDefault(); edit(c.dataset.more); } };
  if (window.TableSel) { TableSel.attach($("tblwrap")); TableSel.onNeedRows = n => { S.blank += n + 5; render(true); }; }
  $("tblwrap").addEventListener("focusout", later);
  document.addEventListener("pointerdown", () => { S.mouse = true; }, true);
  for (const ev of ["pointerup", "pointercancel"]) document.addEventListener(ev, () => { S.mouse = false; later(); }, true);
  $("dlg").addEventListener("close", later);
  window.addEventListener("beforeunload", e => { if (PEND.busy || Object.keys(PEND.ch).length) { flush(); e.preventDefault(); } });
  $("diffs").onclick = e => { const a = e.target.closest("[data-n]"); if (!a) return; e.preventDefault(); edit(HX.nameKey(a.dataset.n)); };
  try { await load(); } catch (e) { toast("名簿を読めませんでした：" + e.message, 8000); }
}
start();
