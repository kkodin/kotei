/* 業者へ名簿の入力を依頼する・届いた提出ファイルを取り込む（2026-12-25 ユーザー）
   依頼：irai/ のリンク（# の後ろに 会社名・期限・依頼の番号）を入れたメールの文面を作る。送るのは利用者のメールソフト。
   取り込み：業者が irai/ で作った「名簿_会社名_日付.txt」（中身は JSON・形式:"名簿提出"）を読み、いまの名簿との違いを見せ、選んだ分だけ書く。
     人 → 人_手直し.json（HX.savePeople）／会社 → マスタ\業者情報.json { 形式:"業者情報", 版:1, 会社:{ "<HX.normName(会社名)>": { 会社名, ふりがな, 住所 …, 更新, 更新者 } } }
   空の欄では上書きしない。ファイルは社外から届くものなので、決まった項目だけを長さを切って受け、出すときは必ず esc。 */
"use strict";
const COF = ["会社名", "ふりがな", "代表者", "郵便番号", "住所", "電話番号", "FAX", "メール", "担当者", "担当者電話"];
const TKF = ["ふりがな", "職種", "生年月日", "経験年数", "免許", "技能講習", "特別安全教育", "健康診断受診日"];
function coInfo() {
  const c = S.co && (S.gyo || {})[HX.normName(S.co)], el = $("coinfo"); el.hidden = !c; if (!c) return;
  el.innerHTML = COF.slice(1).filter(f => c[f]).map(f => `<span>${f}：<b>${esc(c[f])}</b></span>`).join("") + `<span class="ver">（${esc(c.更新 || "")} 取り込み）</span>`;
}
// 窓の外枠（ボタンは上の帯・中身だけスクロール）
function openWin(title, btns, body, wide) {
  const fm = $("dlgBody"), d = $("dlg"); S.dirty = false;
  fm.innerHTML = `<div class="dhead"><span class="grip" title="ここを持って動かす">⠿</span><h2>${title}</h2><span class="hbtns"><button type="button" data-act="close">閉じる</button>${btns}</span></div><div class="dbody">${body}</div>`;
  fm.onsubmit = e => e.preventDefault(); fm.oninput = null; fm.onclick = e => { if (e.target.closest('[data-act="close"]')) closeDlg(); };
  d.classList.toggle("wide", !!wide); d.style.left = d.style.top = d.style.margin = ""; if (!d.open) d.showModal();
  return fm;
}
const gaiOpts = () => (S.gai || []).map(c => `<option value="${esc(c)}">`).join("");
const pickedCo = () => S.co && S.co !== SELFCO && S.co !== "（会社未定）" ? S.co : "";

/* ---------- 依頼 ---------- */
function ask() {
  const p2 = n => String(n).padStart(2, "0"), t = new Date(Date.now() + 14 * 864e5), id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  const fm = openWin("業者へ入力を依頼", `<button type="button" id="akCopy">文面をコピー</button><button type="button" class="pri" id="akMail">メールを開く</button>`, `
    <div class="row"><label>業者<input id="akCo" value="${esc(pickedCo())}" list="coListA" autocomplete="off"><datalist id="coListA">${gaiOpts()}</datalist></label>
      <label>いつまでに<input id="akDue" type="date" value="${t.getFullYear()}-${p2(t.getMonth() + 1)}-${p2(t.getDate())}"></label></div>
    <label>送り先のメールアドレス（空なら、メールソフトで入れる）<input id="akTo" type="email" autocomplete="off"></label>
    <label>文面（直せます。リンクの行は消さないでください）<textarea id="akBody" rows="13"></textarea></label>
    <div class="src">「メールを開く」で、いつものメールソフトに宛先・件名・文面が入ります（まだ送られません）。文面は同時にコピーもするので、入らなかったときは貼り付けてください。<br><a id="akTry" target="_blank" rel="noopener">業者に見える入力画面を開いてみる</a></div>`);
  const link = () => {
    const b = new TextEncoder().encode(JSON.stringify({ c: $("akCo").value.trim(), d: $("akDue").value, id }));
    return new URL("irai/", location.href.split(/[?#]/)[0]).href + "#" + btoa(String.fromCharCode(...b)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  };
  let own = false;   // 文面を手で直したら、作り直さずリンクだけ入れ替える
  const mk = () => {
    const co = $("akCo").value.trim(), d = $("akDue").value, u = link(), my = (S.list.find(p => p.区分 === "社員" && p.会社) || {}).会社 || "";
    $("akTry").href = u;
    if (own) { $("akBody").value = $("akBody").value.replace(/https?:\/\/\S+\/irai\/#\S+/, u); return; }
    $("akBody").value = `${co ? co + " 御中\n\n" : ""}お世話になっております。${(my + " " + S.me).trim()}です。\n作業員名簿の入力をお願いします。\n\n${u}\n\n入力後「提出ファイルを作る」を押し、できたファイルをこのメールに返信して付けてください。\n${d ? `期限：${+d.slice(5, 7)}月${+d.slice(8, 10)}日\n` : ""}`;
  };
  const mailOf = () => { const c = (S.gyo || {})[HX.normName($("akCo").value)]; if (c && c.メール) $("akTo").value = c.メール; };
  $("akCo").onchange = () => { mailOf(); mk(); }; $("akDue").onchange = mk; $("akBody").oninput = () => { own = true; };
  mailOf(); mk();
  const copy = async () => { try { await navigator.clipboard.writeText($("akBody").value); return true; } catch (e) { $("akBody").select(); return document.execCommand("copy"); } };
  const need = () => { if ($("akCo").value.trim()) return true; toast("業者の名前を入れてください"); $("akCo").focus(); return false; };
  $("akCopy").onclick = async () => { if (need()) toast(await copy() ? "文面をコピーしました。メールに貼り付けてください" : "コピーできませんでした", 4000); };
  $("akMail").onclick = async () => {
    if (!need()) return;
    const ok = await copy(), head = `mailto:${encodeURIComponent($("akTo").value.trim()).replace(/%40/g, "@")}?subject=${encodeURIComponent("作業員名簿の入力のお願い")}`;
    let url = head + "&body=" + encodeURIComponent($("akBody").value.replace(/\n/g, "\r\n"));
    // Windows は長い mailto を開けないことがある → 文面は貼り付けてもらう
    if (url.length > 2000) { url = head; toast(ok ? "文面が長いので、メールの本文に貼り付けてください（コピー済み）" : "文面が長くて入りません。「文面をコピー」して貼り付けてください", 9000); }
    location.href = url;
  };
}

/* ---------- 取り込み ---------- */
function readSub(text) {
  const o = JSON.parse(String(text).replace(/^\uFEFF/, "")); if (!o || o.形式 !== "名簿提出" || !Array.isArray(o.人)) throw new Error("提出ファイルではありません");
  const s = (v, n) => typeof v === "string" || typeof v === "number" ? String(v).trim().slice(0, n || 300) : "";
  const co = Object.fromEntries(COF.map(f => [f, s((o.会社 || {})[f])])), seen = new Set(), ppl = [];
  for (const r of o.人.slice(0, 500)) {
    if (!r) continue;
    const p = { 名前: s(r.名前, 60).replace(/[\s　]+/g, "　") }, k = HX.nameKey(p.名前); if (!k || seen.has(k)) continue; seen.add(k);
    for (const f of TKF) p[f] = s(r[f]);
    for (const f of ["生年月日", "健康診断受診日"]) if (!/^\d{4}-\d\d-\d\d$/.test(p[f])) p[f] = "";
    if (isNaN(Number(p.経験年数))) p.経験年数 = "";
    ppl.push(p);
  }
  if (!ppl.length) throw new Error("人が入っていません");
  return { co, ppl, 作成: s(o.作成, 20) };
}
function take() {
  let sub = null, plan = [];
  const fm = openWin("提出を取り込む", `<button type="button" class="pri" id="tkGo" disabled>名簿に入れる</button>`, `
    <div class="drop" id="tkDrop">業者から届いた「名簿_会社名_日付.txt」をここに落とす<br>または <button type="button" id="tkPick">ファイルを選ぶ</button><input type="file" id="tkFile" accept=".txt,.json" hidden></div><div id="tkView"></div>`, true);
  const diff = (now, neu, fs) => fs.filter(f => neu[f] && neu[f] !== String((now || {})[f] ?? "")).map(f => [f, String((now || {})[f] ?? ""), neu[f]]);
  const show = d => d.map(x => `${x[0]}：${x[1] ? `<del>${esc(x[1])}</del> → ` : ""}<b>${esc(x[2])}</b>`).join("<br>");
  function view() {
    const co = $("tkCo") ? $("tkCo").value.trim() : (S.gai || []).find(c => HX.normName(c) === HX.normName(sub.co.会社名)) || sub.co.会社名, ck = HX.normName(co), now = ym(new Date());
    plan = sub.ppl.map(p => {
      const cur = S.list.find(x => HX.nameKey(x.名前) === HX.nameKey(p.名前)), neu = { ...p, 会社ふりがな: sub.co.ふりがな }, d = diff(cur, neu, [...TKF, "会社ふりがな"]);
      const other = cur && (cur.区分 !== "外注" || cur.会社 && HX.normName(cur.会社) !== ck), out = cur && !HX.activeOn(cur, now);
      if (cur && cur.区分 === "外注" && !cur.会社) d.unshift(["会社", "", co]);
      return { name: cur ? cur.名前 : p.名前, isNew: !cur, d, other, out, on: !other && !out && (!cur || d.length > 0), 
        note: other ? `いまは「${cur.区分 === "外注" ? cur.会社 : "自社の" + cur.区分}」の人です。同じ名前の別の人でないか確かめてください（会社は変えません）` : out ? "辞めた・外した人になっています（入れても、その印は変わりません）" : "" };
    });
    const cd = diff((S.gyo || {})[ck], { ...sub.co, 会社名: co }, COF), names = new Set(sub.ppl.map(p => HX.nameKey(p.名前)));
    const miss = S.list.filter(p => p.区分 === "外注" && HX.normName(p.会社) === ck && HX.activeOn(p, now) && !names.has(HX.nameKey(p.名前)));
    $("tkView").innerHTML = `<label>どの業者に入れるか${(S.gai || []).some(c => HX.normName(c) === ck) ? "" : "（いまの一覧に無い業者です。表記ちがいなら選び直してください）"}<input id="tkCo" value="${esc(co)}" list="coListT" autocomplete="off"><datalist id="coListT">${gaiOpts()}</datalist></label>
      <p class="info">提出ファイルの会社名：${esc(sub.co.会社名)}　作成：${esc(sub.作成)}　${plan.length}人（新しい人 ${plan.filter(p => p.isNew).length}・変わる人 ${plan.filter(p => !p.isNew && p.d.length).length}）。空の欄では上書きしません。</p>
      <table class="take"><thead><tr><th></th><th>名前</th><th>入る内容</th></tr></thead><tbody>
      <tr><td><input type="checkbox" id="tkCoOn"${cd.length ? " checked" : " disabled"}></td><td>会社の情報</td><td>${show(cd) || "変わりません"}</td></tr>
      ${plan.map((p, i) => `<tr><td><input type="checkbox" data-i="${i}"${p.on ? " checked" : ""}${p.isNew || p.d.length ? "" : " disabled"}></td><td>${esc(p.name)}${p.isNew ? '<span class="tag add">新しい</span>' : ""}</td><td>${p.note ? `<span class="warn">${esc(p.note)}</span><br>` : ""}${show(p.d) || (p.isNew ? "名前だけ" : "変わりません")}</td></tr>`).join("")}</tbody></table>
      ${miss.length ? `<p class="info">いまの名簿にいて、今回の提出にいない人（何も変えません）：${miss.map(p => esc(p.名前)).join("、")}</p>` : ""}`;
    $("tkCo").onchange = view; $("tkGo").disabled = false;
  }
  const open = async f => { if (!f) return; try { sub = readSub(await f.text()); $("tkView").innerHTML = ""; view(); S.dirty = true; } catch (e) { sub = null; S.dirty = false; $("tkGo").disabled = true; $("tkView").innerHTML = `<p class="warn">読めませんでした。業者の入力画面で作ったファイルか確かめてください（${esc(e.message)}）</p>`; } };
  const dz = $("tkDrop"); $("tkPick").onclick = () => $("tkFile").click(); $("tkFile").onchange = e => { open(e.target.files[0]); e.target.value = ""; };
  fm.ondragover = e => { e.preventDefault(); dz.classList.add("on"); }; fm.ondragleave = () => dz.classList.remove("on");
  fm.ondrop = e => { e.preventDefault(); dz.classList.remove("on"); if (dz.isConnected) open(e.dataTransfer.files[0]); };
  $("tkGo").onclick = async () => {
    const co = $("tkCo").value.trim(); if (!co) { toast("業者の名前を入れてください"); return; }
    const ch = {}; fm.querySelectorAll("[data-i]:checked").forEach(c => { const p = plan[+c.dataset.i]; ch[p.name] = { ...(p.isNew ? { 区分: "外注", 会社: co } : {}), ...Object.fromEntries(p.d.map(x => [x[0], x[2]])) }; });
    const n = Object.keys(ch).length, coOn = $("tkCoOn").checked; if (!n && !coOn) { toast("入れるものが選ばれていません"); return; }
    $("tkGo").disabled = true;
    try {
      if (coOn) await saveCo(co, sub.co);
      if (n) await HX.savePeople(mst, ch, S.me);
      S.dirty = false; $("dlg").close(); S.co = co; toast(`${co}：${n}人${coOn ? "と会社の情報" : ""}を共有の名簿に入れました`, 5000);
    } catch (e) { $("tkGo").disabled = false; toast("入れられませんでした。もう一度押してください：" + e.message, 8000); return; }
    await load().catch(e => toast("入れましたが、読み直せませんでした。画面を開き直してください：" + e.message, 8000));
  };
}
// 会社の情報を書く：書く直前に読み直し、その会社の分だけ入れる
async function saveCo(co, v) {
  for (let i = 0; i < 3; i++) {
    const cur = await mst.get("業者情報.json"), data = cur ? cur.data : { 形式: "業者情報", 版: 1, 説明: "名簿の画面（meibo/）の「提出を取り込む」が書く。業者の住所・電話など", 会社: {} };
    data.会社 = data.会社 || {}; const k = HX.normName(co);
    data.会社[k] = { ...(data.会社[k] || {}), ...Object.fromEntries(COF.filter(f => v[f]).map(f => [f, v[f]])), 会社名: co, 更新: nowStr(), 更新者: S.me };
    try { await mst.put("業者情報.json", data, cur ? cur.eTag : null); return; }
    catch (e) { if ((e.status === 412 || e.status === 409) && i < 2) continue; throw e; }
  }
}
$("bAsk").onclick = ask; $("bTake").onclick = take;
