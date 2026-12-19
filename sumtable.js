/* 人数集計タブ（2026-12-19 ユーザー：社員・従業員・外注の人数の集計表を、1か月分・全工程分で見たい）
   - 1か月：現場ごとに 社員／従業員／外注 の日ごとの人数と月の計。全工程：現場ごとに月ごとの延べ人数と総計。
   - 数え方は人の流れと同じ（staffCount・ownAt）。外注は gaiAt。休工日・会社の休みは数えない。実績ではなく工程表の予定。
   - 合計は表に出ている現場の合計。上の「現場：」で絞ると、その現場だけの集計になる。
   - 読むだけ（データは書かない）。app.js の関数を使うので app.js の後に読み込む */
const SUM_KINDS = [["stf", "社員"], ["emp", "従業員"], ["gai", "外注"]];
let sumMode = "month", sumDone = true, sumYm = todayKey().slice(0, 7);
try { sumMode = localStorage.getItem("kotei_sumMode") === "all" ? "all" : "month"; sumDone = localStorage.getItem("kotei_sumDone") !== "0"; } catch (e) { }
const ymJp = ym => `${+ym.slice(0, 4)}年${+ym.slice(5, 7)}月`;
const sumNum = v => v ? v.toLocaleString("ja-JP") : "";
const sumCount = (xs, k) => ({ stf: staffCount(xs, k), emp: xs.reduce((a, x) => a + ownAt(x.b, k, x.ln), 0), gai: xs.reduce((a, x) => a + gaiAt(x.b, k, x.ln), 0) });
const sumAdd = (o, key, c) => { const t = o[key] = o[key] || { stf: 0, emp: 0, gai: 0 }; SUM_KINDS.forEach(([f]) => { t[f] += c[f]; }); };

// 現場ごと・列（日 または 月）ごとの人数。cols が列の並び、"計" が右端の計
function sumData() {
  const on = onlySet();
  const list = sortSites(sites().filter(s => (on ? on.has(s.id) : true) && (sumDone || !s.完了)));
  const all = sumMode === "all", bars = list.flatMap(s => s.バー).filter(b => b.開始 && b.終了 >= b.開始);
  let from = sumYm + "-01", end = dayAdd(addMonths(from, 1), -1);
  if (all) {
    if (!bars.length) return { all, list: [], cols: [], per: {}, tot: {}, blank: [], from: "", end: "" };
    from = bars.reduce((m, b) => b.開始 < m ? b.開始 : m, bars[0].開始);
    end = bars.reduce((m, b) => b.終了 > m ? b.終了 : m, bars[0].終了);
  }
  const colOf = k => all ? k.slice(0, 7) : k;
  const cols = [];
  if (all) for (let m = from.slice(0, 7); m <= end.slice(0, 7); m = addMonths(m + "-01", 1).slice(0, 7)) cols.push(m);
  else for (let k = from; k <= end; k = dayAdd(k, 1)) cols.push(k);
  const per = {}, tot = {}, dayAll = {}, blank = [];
  for (const s of list) {
    const at = {};
    for (const b of s.バー) {
      const ln = s.段.find(l => l.id === b.段);
      let works = false, any = false;
      for (let k = b.開始 < from ? from : b.開始; k <= b.終了 && k <= end; k = dayAdd(k, 1)) {
        if (!barWorks(ln, b, k)) continue;
        const x = { s, b, ln }, c = sumCount([x], k);
        works = true; if (c.stf || c.emp || c.gai) any = true;
        (at[k] = at[k] || []).push(x); (dayAll[k] = dayAll[k] || []).push(x);
      }
      if (works && !any) blank.push(nm(s) + "／" + (ln ? laneName(ln) : "") + (b.作業 ? "／" + b.作業 : "") + "（" + md(b.開始) + "〜" + md(b.終了) + "）");
    }
    if (!Object.keys(at).length) continue;
    const p = per[s.id] = {};
    for (const k in at) { const c = sumCount(at[k], k); sumAdd(p, colOf(k), c); sumAdd(p, "計", c); }
  }
  // 合計の社員は人の流れと同じく、同じ日に2現場へ行く同じ名前の人を1人と数える
  for (const k in dayAll) { const c = sumCount(dayAll[k], k); sumAdd(tot, colOf(k), c); sumAdd(tot, "計", c); }
  return { all, list: list.filter(s => per[s.id]), cols, per, tot, blank, from, end };
}

const sumTitle = d => "人数集計　" + (d.all ? (d.from ? `全工程（${kd(d.from, true)} 〜 ${kd(d.end, true)}）` : "全工程") : ymJp(sumYm));
function renderSum() {
  const d = sumData(), on = onlySet();
  $("sumMonthly").classList.toggle("on", !d.all); $("sumWhole").classList.toggle("on", d.all);
  $("sumNav").hidden = d.all; $("sumYm").textContent = ymJp(sumYm);
  const cls = c => d.all ? (c === todayKey().slice(0, 7) ? "now" : "") : dayClass(c);
  const val = (o, c, f) => (o && o[c] && o[c][f]) || 0;
  const total = (o, c) => SUM_KINDS.reduce((a, [f]) => a + val(o, c, f), 0);
  const unit = d.all ? "人日" : "延べ";
  const h = [`<table class="sumt${d.all ? " whole" : ""}"><thead>`];
  if (d.all) {
    const ys = []; d.cols.forEach(c => { const y = c.slice(0, 4), l = ys[ys.length - 1]; if (l && l.y === y) l.n++; else ys.push({ y, n: 1 }); });
    h.push(`<tr><th class="sn" rowspan="2">現場</th><th class="sk" rowspan="2">区分</th>${ys.map(y => `<th colspan="${y.n}">${y.y}年</th>`).join("")}<th class="st" rowspan="2">総計<br><small>${unit}</small></th></tr>` +
      `<tr>${d.cols.map(c => `<th class="${cls(c)}">${+c.slice(5)}月</th>`).join("")}</tr>`);
  } else {
    h.push(`<tr><th class="sn" rowspan="2">現場</th><th class="sk" rowspan="2">区分</th>${d.cols.map(c => `<th class="${cls(c)}" title="${esc(holidayOf(c))}">${+c.slice(8)}</th>`).join("")}<th class="st" rowspan="2">月の計<br><small>${unit}</small></th></tr>` +
      `<tr>${d.cols.map(c => `<th class="${cls(c)}" title="${esc(holidayOf(c))}">${isRest(c) ? "休" : WD[dayDow(c)]}</th>`).join("")}</tr>`);
  }
  h.push(`</thead>`);
  for (const s of d.list) {
    const p = d.per[s.id];
    h.push(`<tbody>`);   // 現場ごとに tbody：印刷で現場の途中でページを分けない
    SUM_KINDS.forEach(([f, label], i) => h.push(`<tr class="${f}${i === 2 ? " last" : ""}">` +
      (i ? "" : `<th class="sn" rowspan="3">${s.コード ? `<small>${esc(s.コード)}</small>` : ""}<div>${esc(nm(s))}${s.完了 ? ` <small class="donemk">完了</small>` : ""}</div><small>計 ${sumNum(total(p, "計")) || 0} 人日</small></th>`) +
      `<th class="sk">${label}</th>` + d.cols.map(c => `<td class="${cls(c)}">${sumNum(val(p, c, f))}</td>`).join("") + `<td class="st">${sumNum(val(p, "計", f))}</td></tr>`));
    h.push(`</tbody>`);
  }
  if (!d.list.length) h.push(`<tbody><tr><td class="none" colspan="${d.cols.length + 3}">${d.all ? "工程がありません" : "この月に作業する現場はありません"}</td></tr></tbody>`);
  h.push(`<tfoot>`);
  SUM_KINDS.forEach(([f, label], i) => h.push(`<tr class="${f}">` + (i ? "" : `<th class="sn" rowspan="4">${on ? "選んだ現場の合計" : "合計"}</th>`) + `<th class="sk"${f === "stf" ? ` title="同じ日に2現場へ行く同じ名前の社員は1人と数えます（人の流れと同じ）。現場ごとの計を足した数より少ないことがあります"` : ""}>${label}</th>` +
    d.cols.map(c => `<td class="${cls(c)}">${sumNum(val(d.tot, c, f))}</td>`).join("") + `<td class="st">${sumNum(val(d.tot, "計", f))}</td></tr>`));
  h.push(`<tr class="all"><th class="sk">計</th>${d.cols.map(c => `<td class="${cls(c)}">${sumNum(total(d.tot, c))}</td>`).join("")}<td class="st">${sumNum(total(d.tot, "計"))}</td></tr></tfoot></table>`);
  $("sumBody").innerHTML = h.join("");
  $("sumBlank").hidden = !d.blank.length;
  $("sumBlank").textContent = `⚠ 人数の入っていない工程 ${d.blank.length} 件（0人で集計）`;
  $("sumBlank").title = d.blank.join("\n");
  $("sumBlank").onclick = () => alert("人数の入っていない工程（工程表で人数を入れると集計に入ります）\n\n" + d.blank.join("\n"));
}
/* 印刷：出ている表をそのまま用紙の横幅に合わせる。少しはみ出すだけなら1ページに収め、長ければ次のページへ続ける */
function printSum(out, W, H) {
  renderSum();
  const t = $("sumBody").querySelector("table"), z0 = Math.min(1.4, W / t.scrollWidth), z1 = H / t.offsetHeight;
  const c = t.cloneNode(true);
  c.style.zoom = (z1 < z0 && z1 >= z0 * 0.7 ? z1 : z0).toFixed(4);
  out.innerHTML = `<div class="ptitle"><b>${esc(sumTitle(sumData()))}</b><span>社員・従業員・外注の延べ人数（工程表の予定）</span></div>`;
  out.appendChild(c);
}

function setSumMode(m) { sumMode = m; try { localStorage.setItem("kotei_sumMode", m); } catch (e) { } $("sum").scrollLeft = $("sum").scrollTop = 0; renderSum(); }
function setSumYm(ym) { sumYm = ym; renderSum(); }
$("sumMonthly").onclick = () => setSumMode("month");
$("sumWhole").onclick = () => setSumMode("all");
$("sumPrev").onclick = () => setSumYm(addMonths(sumYm + "-01", -1).slice(0, 7));
$("sumNext").onclick = () => setSumYm(addMonths(sumYm + "-01", 1).slice(0, 7));
$("sumNow").onclick = () => setSumYm(todayKey().slice(0, 7));
$("inSumDone").checked = sumDone;
$("inSumDone").onchange = e => { sumDone = e.target.checked; try { localStorage.setItem("kotei_sumDone", sumDone ? "1" : "0"); } catch (x) { } renderSum(); };
