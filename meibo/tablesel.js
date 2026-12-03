/* 入力欄の表（table.ed）を Excel のように扱う（2026-12-04 ユーザー：現場・名簿の表。名簿の画面は 14_常用日報 の tablesel.js の写し。直すときは両方）
   ・ドラッグ／Shift+クリック／Shift+矢印で複数のセルを選ぶ
   ・Ctrl+C／Ctrl+X でタブ区切り（Excel と同じ形）に写す。Ctrl+V で Excel の表を貼り付ける（1つの値なら選んだ範囲すべてに）
   ・Delete で選んだセルを空にする。右クリックのメニューで コピー・切り取り・貼り付け・消去
   ・↑↓・Enter で上下のセルへ移る
   値は各セルの入力欄に入れて change を起こす（保存・確かめは今までの処理のまま）。
   入れるたびに表が描き直されるので、セルは data-* の属性で探し直す。 */
(function () {
  const TS = {};
  let box = null, sel = null, drag = null, menu = null;   // sel = { ti, r0, c0, r1, c1 }（r0,c0 が始点）

  const tables = () => box ? [...box.querySelectorAll("table.ed")] : [];
  const ctlOf = td => td && td.querySelector("input:not([type=button]):not([type=file]):not([type=hidden]), select, textarea");
  const cellAt = (ti, r, c) => { const t = tables()[ti]; return t && t.rows[r] ? t.rows[r].cells[c] || null : null; };
  const posOf = td => { const t = td.closest("table.ed"); return { ti: tables().indexOf(t), r: td.parentElement.rowIndex, c: td.cellIndex }; };
  const isData = td => td && td.tagName === "TD" && !td.classList.contains("btn") && td.closest("table.ed") && box.contains(td);
  const rect = () => sel && { ti: sel.ti, ra: Math.min(sel.r0, sel.r1), rb: Math.max(sel.r0, sel.r1), ca: Math.min(sel.c0, sel.c1), cb: Math.max(sel.c0, sel.c1) };
  const multi = () => sel && (sel.r0 !== sel.r1 || sel.c0 !== sel.c1);
  const say = (m, ms) => { if (typeof toast === "function") toast(m, ms); };
  const closeCombo = () => { try { window.HX && HX.combobox && HX.combobox.close(); } catch (e) {} };   // 候補の一覧（common/combobox.js）

  function paint() {
    if (!box) return;
    box.querySelectorAll(".tsel, .tsel-a").forEach(x => x.classList.remove("tsel", "tsel-a"));
    const R = rect(); if (!R) return;
    for (let r = R.ra; r <= R.rb; r++) for (let c = R.ca; c <= R.cb; c++) { const td = cellAt(R.ti, r, c); if (isData(td)) td.classList.add("tsel"); }
    const a = cellAt(sel.ti, sel.r0, sel.c0); if (a) a.classList.add("tsel-a");
    box.classList.toggle("tsel-multi", !!multi());
  }
  // 描き直しのあと（表の数が変われば選びをやめる）
  TS.refresh = el => { if (el && el !== box) TS.attach(el); if (sel && !tables()[sel.ti]) sel = null; paint(); };

  /* ---------- 値の読み書き ---------- */
  function getVal(td) {
    const el = ctlOf(td);
    if (!el) return td.classList.contains("btn") ? "" : td.innerText.trim();
    if (el.type === "checkbox") return el.checked ? "TRUE" : "";
    if (el.tagName === "SELECT") { const o = el.selectedOptions[0]; return o && o.value !== "" ? o.text.trim() : ""; }
    return el.value;
  }
  const han = v => String(v).replace(/[０-９．，－／：]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0)).replace(/　/g, " ");
  function toDate(v) {
    v = han(v).trim(); if (!v) return "";
    let m = v.match(/^(\d{4})[\/\-.年](\d{1,2})[\/\-.月](\d{1,2})日?/);
    if (!m) { const n = v.match(/^(\d{1,2})[\/\-.月](\d{1,2})日?$/); if (n) m = [0, new Date().getFullYear(), n[1], n[2]]; }
    if (!m) { const r = v.match(/^R(\d{1,2})[\/\-.年](\d{1,2})[\/\-.月](\d{1,2})/i) || v.match(/^令和(\d{1,2})年(\d{1,2})月(\d{1,2})日/); if (r) m = [0, 2018 + +r[1], r[2], r[3]]; }
    if (!m) return null;
    return `${m[1]}-${String(m[2]).padStart(2, "0")}-${String(m[3]).padStart(2, "0")}`;
  }
  // 戻り値：true 入れた／false 入れられない／null 変わらない
  function setCtl(el, v) {
    v = v == null ? "" : String(v);
    if (el.disabled || el.readOnly) return false;
    if (el.type === "checkbox") { const on = /^(true|1|○|〇|✓|✔|はい|済|y|yes|on)$/i.test(han(v).trim()); if (el.checked === on) return null; el.checked = on; }
    else if (el.tagName === "SELECT") {
      const k = s => han(s).normalize("NFKC").replace(/\s/g, "");
      let o = [...el.options].find(x => x.value !== "__new" && (k(x.text) === k(v) || (x.value && k(x.value) === k(v))));
      if (!o && !v.trim()) o = [...el.options].find(x => x.value === "");
      if (!o) {
        if (!v.trim() || ![...el.options].some(x => x.value === "__new")) return false;
        o = new Option(v.trim(), v.trim()); el.insertBefore(o, el.querySelector('option[value="__new"]'));   // 新しい会社・所有者
      }
      if (el.value === o.value) return null; el.value = o.value;
    } else if (el.type === "date") { const d = toDate(v); if (d === null) return false; if (el.value === d) return null; el.value = d; }
    else if (el.type === "number") { const n = han(v).replace(/[,\s年]/g, ""); if (n !== "" && isNaN(Number(n))) return false; if (el.value === n) return null; el.value = n; }
    else { if (el.tagName !== "TEXTAREA") v = v.replace(/\r?\n/g, " "); if (el.value === v) return null; el.value = v; }
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
    return true;
  }
  // セルの入力欄を、描き直しのあとでも探せる形で覚える
  function keyOf(td) {
    const el = ctlOf(td); if (!el) return null;
    let q;
    if (el.id) q = "#" + CSS.escape(el.id);
    else {
      const at = [...el.attributes].filter(a => a.name.startsWith("data-"));
      if (!at.length) q = null; else q = el.tagName.toLowerCase() + at.map(a => `[${a.name}="${CSS.escape(a.value)}"]`).join("");
    }
    if (q && box.querySelectorAll(q).length === 1) return q;
    const p = posOf(td); return { p };
  }
  const find = k => typeof k === "string" ? box.querySelector(k) : ctlOf(cellAt(k.p.ti, k.p.r, k.p.c));

  /* ---------- タブ区切り ---------- */
  function toTSV(rows) {
    return rows.map(r => r.map(v => /[\t\n"]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v).join("\t")).join("\r\n");
  }
  function parseTSV(t) {
    t = String(t).replace(/\r\n?/g, "\n"); if (t.endsWith("\n")) t = t.slice(0, -1);
    const out = [[]]; let f = "", q = false;
    for (let i = 0; i < t.length; i++) {
      const ch = t[i];
      if (q) { if (ch === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; }
      else if (ch === '"' && f === "") q = true;
      else if (ch === "\t") { out[out.length - 1].push(f); f = ""; }
      else if (ch === "\n") { out[out.length - 1].push(f); f = ""; out.push([]); }
      else f += ch;
    }
    out[out.length - 1].push(f);
    return out;
  }
  function copyText() {
    const R = rect(); if (!R) return "";
    const rows = [];
    for (let r = R.ra; r <= R.rb; r++) { const row = []; for (let c = R.ca; c <= R.cb; c++) { const td = cellAt(R.ti, r, c); row.push(td ? getVal(td) : ""); } rows.push(row); }
    return toTSV(rows);
  }

  /* ---------- まとめて入れる ---------- */
  function apply(grid, label) {
    const R = rect(); if (!R) return;
    let t = tables()[R.ti]; if (!t) return;
    const one = grid.length === 1 && grid[0].length === 1;
    let rb = one ? R.rb : R.ra + grid.length - 1, cb = one ? R.cb : R.ca + Math.max(...grid.map(r => r.length)) - 1;
    // 行が足りないとき、画面が空き行を増やせるなら増やしてもらう（TableSel.onNeedRows(足りない行の数)。名簿の空き行など）
    if (rb > t.rows.length - 1 && TS.onNeedRows) { TS.onNeedRows(rb - (t.rows.length - 1)); t = tables()[R.ti]; if (!t) return; }
    const lost = Math.max(0, rb - (t.rows.length - 1)); rb = Math.min(rb, t.rows.length - 1);
    const jobs = [];
    for (let r = R.ra; r <= rb; r++) for (let c = R.ca; c <= cb; c++) {
      const td = cellAt(R.ti, r, c); if (!isData(td)) continue;
      const k = keyOf(td); if (!k) continue;
      jobs.push([k, one ? grid[0][0] : (grid[r - R.ra] || [])[c - R.ca] ?? ""]);
    }
    const ae = document.activeElement; if (ae && box.contains(ae) && ae.blur) ae.blur(); closeCombo();
    let n = 0, ng = 0;
    for (const [k, v] of jobs) { const el = find(k); if (!el) { ng++; continue; } const r = setCtl(el, v); if (r) n++; else if (r === false) ng++; }
    sel = { ti: R.ti, r0: R.ra, c0: R.ca, r1: rb, c1: cb };
    paint();
    say(`${label}：${n} セル${ng ? `（入れられないセル ${ng}）` : ""}${lost ? `　表の行が足りず ${lost} 行は入れていません` : ""}`, ng || lost ? 5000 : 2500);
  }
  const clear = () => apply([[""]], "消しました");

  /* ---------- マウス ---------- */
  function down(e) {
    if (e.button !== 0) return;
    const td = e.target.closest("td"); if (!isData(td)) { if (!e.target.closest(".ctx")) { sel = null; paint(); } return; }
    const p = posOf(td);
    if (e.shiftKey && sel && sel.ti === p.ti) { e.preventDefault(); sel.r1 = p.r; sel.c1 = p.c; paint(); readyAnchor(); return; }
    sel = { ti: p.ti, r0: p.r, c0: p.c, r1: p.r, c1: p.c }; drag = { ...p, on: false }; paint();
  }
  function move(e) {
    if (!drag || !(e.buttons & 1)) { drag = null; return; }
    const td = document.elementFromPoint(e.clientX, e.clientY)?.closest("td"); if (!isData(td)) return;
    const p = posOf(td); if (p.ti !== drag.ti) return;
    if (!drag.on && (p.r !== drag.r || p.c !== drag.c)) { drag.on = true; const ae = document.activeElement; if (ae && box.contains(ae)) ae.blur(); closeCombo(); }
    if (drag.on) { e.preventDefault(); window.getSelection()?.removeAllRanges(); if (sel.r1 !== p.r || sel.c1 !== p.c) { sel.r1 = p.r; sel.c1 = p.c; paint(); } }
  }
  // 範囲を選び終えたら、始めのセルを打てる状態にする（中身を選んだ状態。打てば置き換わる・日本語入力もそのまま）。Ctrl+Enter で範囲すべてへ（Excel と同じ）
  function readyAnchor() {
    if (!multi()) return;
    const el = ctlOf(cellAt(sel.ti, sel.r0, sel.c0));
    if (!el || el.readOnly || el.disabled || el.tagName === "SELECT") return;
    el.focus({ preventScroll: true }); if (el.select && !["checkbox", "date", "month"].includes(el.type)) el.select();
  }
  function up() { const was = drag && drag.on; drag = null; if (was) readyAnchor(); }
  function focusIn(e) {
    const td = e.target.closest("td"); if (!isData(td) || drag) return;
    const p = posOf(td);
    if (!sel || sel.ti !== p.ti || sel.r1 !== p.r || sel.c1 !== p.c || multi()) { if (!(sel && multi() && inRect(p))) { sel = { ti: p.ti, r0: p.r, c0: p.c, r1: p.r, c1: p.c }; paint(); } }
  }
  const inRect = p => { const R = rect(); return R && R.ti === p.ti && p.r >= R.ra && p.r <= R.rb && p.c >= R.ca && p.c <= R.cb; };

  /* ---------- キー ---------- */
  function goCell(r, c) {
    const t = tables()[sel.ti]; if (!t) return;
    const k = []; for (let rr = r; rr >= 0 && rr < t.rows.length; rr += (r >= sel.r1 ? 1 : -1)) { const td = cellAt(sel.ti, rr, c); if (isData(td) && ctlOf(td)) { k.push(keyOf(td), rr); break; } }
    if (!k.length) return;
    const ae = document.activeElement; if (ae && box.contains(ae)) ae.blur();   // ここで change → 描き直し
    const el = find(k[0]); if (!el) return;
    sel = { ti: sel.ti, r0: k[1], c0: c, r1: k[1], c1: c }; el.focus(); if (el.select && el.type !== "date") el.select(); paint();
  }
  function key(e) {
    if (!sel || !box || box.closest("[hidden]")) return;
    const ae = document.activeElement, inBox = ae && (box.contains(ae) || ae === document.body);
    if (!inBox) return;
    const kind = ae && ae.tagName, txt = kind === "INPUT" && !["checkbox", "date", "number"].includes(ae.type) || kind === "TEXTAREA";
    // Excel と同じ：範囲を選んで打ち、Ctrl+Enter で選んだ範囲すべてに同じ値（2026-12-04 ユーザー：職種の列を複数行選んで名前を打って Ctrl+Enter）
    if (e.key === "Enter" && (e.ctrlKey || e.metaKey) && !e.isComposing && multi()) {
      const td0 = cellAt(sel.ti, sel.r0, sel.c0), el0 = ctlOf(td0);
      const src = ae && box.contains(ae) && ae.closest("td") ? ae : el0;
      if (src) { e.preventDefault(); e.stopPropagation(); apply([[getVal(src.closest("td"))]], "選んだ範囲に入れました"); }
      return;
    }
    // 範囲を選んだあとに打ち始めたら、始めのセルに打つ（Excel と同じ。前の中身は消して打つ）
    if (multi() && ae === document.body && !e.ctrlKey && !e.altKey && !e.metaKey && (e.key.length === 1 || e.key === "Process")) {
      const el0 = ctlOf(cellAt(sel.ti, sel.r0, sel.c0));
      if (el0 && !el0.readOnly && !el0.disabled && (el0.tagName === "TEXTAREA" || el0.tagName === "INPUT" && !["checkbox", "date", "month", "number"].includes(el0.type))) { el0.focus(); if (e.key.length === 1) { e.preventDefault(); el0.value = e.key; } else el0.select(); }
      return;
    }
    if (e.key === "Escape" && multi()) { sel.r1 = sel.r0; sel.c1 = sel.c0; paint(); return; }
    if ((e.key === "Delete" || e.key === "Backspace" && ae === document.body) && multi()) { e.preventDefault(); clear(); return; }
    if (e.shiftKey && !e.ctrlKey && !e.altKey && /^Arrow/.test(e.key)) {
      const lr = e.key === "ArrowLeft" || e.key === "ArrowRight";
      if (kind === "TEXTAREA" && !multi()) return;
      if (lr && txt && !multi() && ae.value) return;   // 文字の中の選び
      e.preventDefault(); if (ae && box.contains(ae)) ae.blur();
      const t = tables()[sel.ti], d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
      const r = sel.r1 + d[0], c = sel.c1 + d[1];
      if (t && r >= 1 && r < t.rows.length && c >= 0 && isData(cellAt(sel.ti, r, c))) { sel.r1 = r; sel.c1 = c; paint(); readyAnchor(); }
      return;
    }
    if (!e.shiftKey && !e.ctrlKey && !e.altKey && ae && box.contains(ae) && kind === "INPUT" && ae.type !== "checkbox" && (e.key === "ArrowDown" || e.key === "ArrowUp" || e.key === "Enter")) {
      if (ae.list && e.key !== "Enter") return;   // 候補の一覧を選ぶ矢印
      e.preventDefault(); goCell(sel.r1 + (e.key === "ArrowUp" ? -1 : 1), sel.c1); return;
    }
  }
  function onCopy(e, cut) {
    if (!sel || !multi()) return;
    const ae = document.activeElement; if (ae && ae.selectionStart != null && ae.selectionStart !== ae.selectionEnd && !multi()) return;
    e.preventDefault(); e.clipboardData.setData("text/plain", copyText());
    if (cut) clear(); else say("コピーしました", 1500);
  }
  function onPaste(e) {
    if (!sel || !box || box.closest("[hidden]")) return;
    const ae = document.activeElement; if (ae && !box.contains(ae) && ae !== document.body) return;
    if (!ae || (ae !== document.body && !ae.closest("table.ed"))) return;
    const t = e.clipboardData.getData("text/plain"), g = parseTSV(t);
    if (g.length === 1 && g[0].length === 1 && !multi()) return;   // 1つのセルへ1つの値：ふつうの貼り付け
    e.preventDefault(); apply(g, "貼り付けました");
  }

  /* ---------- 右クリックのメニュー ---------- */
  function closeMenu() { if (menu) { menu.remove(); menu = null; } }
  function ctx(e) {
    const td = e.target.closest("td"); if (!isData(td)) return;
    e.preventDefault(); closeMenu();
    const p = posOf(td); if (!inRect(p)) { sel = { ti: p.ti, r0: p.r, c0: p.c, r1: p.r, c1: p.c }; paint(); }
    menu = document.createElement("div"); menu.className = "ctx";
    const items = [["コピー", "Ctrl+C", async () => { try { await navigator.clipboard.writeText(copyText()); say("コピーしました", 1500); } catch (x) { say("コピーできませんでした。Ctrl+C を使ってください"); } }],
      ["切り取り", "Ctrl+X", async () => { try { await navigator.clipboard.writeText(copyText()); clear(); } catch (x) { say("切り取れませんでした。Ctrl+X を使ってください"); } }],
      ["貼り付け", "Ctrl+V", async () => { let t; try { t = await navigator.clipboard.readText(); } catch (x) { say("ブラウザが読み取りを許可していません。セルを選んで Ctrl+V で貼り付けてください", 5000); return; } apply(parseTSV(t), "貼り付けました"); }],
      null, ["消去", "Delete", clear]];
    for (const it of items) {
      if (!it) { menu.appendChild(document.createElement("hr")); continue; }
      const d = document.createElement("div"); d.innerHTML = `<span>${it[0]}</span><kbd>${it[1]}</kbd>`;
      d.onmousedown = ev => ev.preventDefault();
      d.onclick = () => { closeMenu(); it[2](); };
      menu.appendChild(d);
    }
    document.body.appendChild(menu);
    const w = menu.offsetWidth, h = menu.offsetHeight;
    menu.style.left = Math.min(e.clientX, innerWidth - w - 4) + "px"; menu.style.top = Math.min(e.clientY, innerHeight - h - 4) + "px";
  }

  TS.attach = el => {
    if (box === el) return; box = el;
    el.addEventListener("mousedown", down);
    el.addEventListener("focusin", focusIn);
    el.addEventListener("contextmenu", ctx);
    document.addEventListener("mousemove", move);
    document.addEventListener("mouseup", up);
    document.addEventListener("keydown", key, true);
    document.addEventListener("copy", e => onCopy(e, false));
    document.addEventListener("cut", e => onCopy(e, true));
    document.addEventListener("paste", onPaste);
    document.addEventListener("mousedown", e => { if (menu && !menu.contains(e.target)) closeMenu(); }, true);
    window.addEventListener("blur", closeMenu);
    document.addEventListener("scroll", closeMenu, true);
  };
  window.TableSel = TS;
})();
