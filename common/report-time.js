"use strict";

// 打った字を時刻に：500 → 5:00、2105 → 21:05、8 → 8:00、17.5 → 17:30。読めなければ ""
function reportTimeText(text) {
  const v = String(text || "").normalize("NFKC").replace(/\s/g, "");
  let m = /^(\d{1,2}):(\d{1,2})$/.exec(v) || /^(\d{1,2})(\d{2})$/.exec(v) || /^(\d{1,2})$/.exec(v), min = m && Number(m[2] || 0);
  if (!m && (m = /^(\d{1,2})\.(\d+)$/.exec(v))) min = Math.round(Number("0." + m[2]) * 60);
  return m && Number(m[1]) <= 24 && min < 60 ? Number(m[1]) + ":" + String(min).padStart(2, "0") : "";
}

// Scroll, tap, or use arrow keys to choose each part of the time.
// PC では上の欄に数字でも打てる（2026-12-30 ユーザー）。スマホ・タブレットは回して選ぶだけ（キーボードが窓を隠すので欄を出さない）
function openReportTime(value, done) {
  const dialog = document.createElement("dialog");
  dialog.className = "report-time";
  dialog.setAttribute("aria-label", "時刻を選ぶ");
  const form = document.createElement("form");
  form.method = "dialog";
  form.innerHTML = '<header class="report-time-head"><strong>時刻を選ぶ</strong><button value="cancel">閉じる</button><button value="ok">決める</button></header><div class="report-time-body"></div>';
  dialog.append(form);
  const header = form.querySelector(".report-time-head");
  let drag;
  header.addEventListener("pointerdown", event => {
    if (event.target.closest("button")) return;
    const { left, top } = dialog.getBoundingClientRect();
    drag = { dx: event.clientX - left, dy: event.clientY - top };
    header.setPointerCapture(event.pointerId);
    event.preventDefault();
  });
  header.addEventListener("pointermove", event => {
    if (!drag) return;
    dialog.style.margin = "0";
    dialog.style.left = Math.min(innerWidth - 90, Math.max(90 - dialog.offsetWidth, event.clientX - drag.dx)) + "px";
    dialog.style.top = Math.min(innerHeight - header.offsetHeight, Math.max(0, event.clientY - drag.dy)) + "px";
  });
  header.addEventListener("lostpointercapture", () => { drag = null; });
  const body = form.querySelector(".report-time-body");
  let typed = false, input = null, note = null;   // typed：最後に使ったのが打つ欄（その時刻で決める）
  if (!matchMedia("(pointer: coarse)").matches) {
    const box = document.createElement("div");
    box.className = "report-time-type";
    box.innerHTML = '<label>数字で打つ <input type="text" inputmode="numeric" autocomplete="off" maxlength="5"></label><small role="status"></small>';
    header.after(box);
    input = box.querySelector("input"); note = box.querySelector("small");
  }
  const HINT = "500 → 5:00　2105 → 21:05（Enter で決める）";
  const say = ng => { if (!note) return; note.textContent = ng ? "時刻として読めません。" + HINT : HINT; note.classList.toggle("ng", !!ng); };
  say();
  const byWheel = () => { typed = false; say(); };
  const parts = String(value || "").split(":");
  let ready = false;
  const wheels = [["時", 24], ["分", 60]].map(([label, count], column) => {
    const wheel = document.createElement("div");
    wheel.className = "report-time-wheel";
    wheel.setAttribute("aria-label", label);
    wheel.tabIndex = 0;
    let index = Math.min(count - 1, Math.max(0, Number(parts[column]) || 0));
    for (let i = 0; i < count; i++) {
      const button = document.createElement("button");
      button.type = "button";
      button.tabIndex = -1;
      button.textContent = String(i).padStart(2, "0");
      button.addEventListener("click", () => move(i));
      wheel.append(button);
    }
    const step = 40;
    function mark() {
      index = Math.min(count - 1, Math.max(0, Math.round(wheel.scrollTop / step)));
      for (let i = 0; i < count; i++) wheel.children[i].classList.toggle("selected", i === index);
      show();
    }
    function move(i) {
      wheel.scrollTop = Math.min(count - 1, Math.max(0, i)) * step;
      mark();
    }
    wheel.addEventListener("scroll", mark, { passive: true });
    ["wheel", "pointerdown", "keydown"].forEach(t => wheel.addEventListener(t, event => { if (event.key !== "Tab") byWheel(); }, { passive: true }));
    wheel.addEventListener("keydown", event => {
      if (!["ArrowUp", "ArrowDown", "Home", "End"].includes(event.key)) return;
      event.preventDefault();
      move({ ArrowUp: index - 1, ArrowDown: index + 1, Home: 0, End: count - 1 }[event.key]);
    });
    const group = document.createElement("div");
    group.innerHTML = "<span>" + label + "</span>";
    group.append(wheel);
    body.append(group);
    return { init: () => move(index), move, at: () => index, read: () => { mark(); return index; } };
  });
  // 回したら、打つ欄にも同じ時刻を出す
  function show() { if (input && !typed && ready) input.value = wheels[0].at() + ":" + String(wheels[1].at()).padStart(2, "0"); }
  if (input) {
    const ok = form.querySelector('[value="ok"]');
    let enter = false;
    input.addEventListener("input", () => {
      typed = true; say();
      const t = reportTimeText(input.value); if (t) t.split(":").forEach((x, i) => wheels[i].move(Number(x)));
    });
    // Enter は「決める」（日本語入力で変換中の Enter は、確定と同時に決める）
    input.addEventListener("keydown", event => {
      if (event.key !== "Enter" && event.code !== "Enter" && event.code !== "NumpadEnter") return;
      if (event.isComposing || event.keyCode === 229) { enter = true; return; }
      event.preventDefault(); if (!event.repeat) form.requestSubmit(ok);
    });
    input.addEventListener("compositionstart", () => { enter = false; });
    input.addEventListener("compositionend", () => { if (enter) { enter = false; setTimeout(() => dialog.open && form.requestSubmit(ok), 0); } });
  }
  let val;
  form.addEventListener("submit", event => {
    if (event.submitter?.value !== "ok") return;
    if (!typed) { val = wheels.map(w => w.read()); return; }
    const t = reportTimeText(input.value);
    if (!t) { event.preventDefault(); say(true); input.focus(); input.select(); return; }
    val = t.split(":").map(Number);
  });
  dialog.addEventListener("close", () => {
    dialog.remove();
    if (val && dialog.returnValue === "ok") done(val[0] + ":" + String(val[1]).padStart(2, "0"));
  }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  wheels.forEach(w => w.init());
  ready = true; show();
  if (input) { input.focus(); input.select(); }
}
