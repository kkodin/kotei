"use strict";

// Scroll, tap, or use arrow keys to choose each part of the time.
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
  const parts = String(value || "").split(":");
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
    }
    function move(i) {
      wheel.scrollTop = Math.min(count - 1, Math.max(0, i)) * step;
      mark();
    }
    wheel.addEventListener("scroll", mark, { passive: true });
    wheel.addEventListener("keydown", event => {
      if (!["ArrowUp", "ArrowDown", "Home", "End"].includes(event.key)) return;
      event.preventDefault();
      move({ ArrowUp: index - 1, ArrowDown: index + 1, Home: 0, End: count - 1 }[event.key]);
    });
    const group = document.createElement("div");
    group.innerHTML = "<span>" + label + "</span>";
    group.append(wheel);
    body.append(group);
    return { init: () => move(index), read: () => { mark(); return index; } };
  });
  let val;
  form.addEventListener("submit", event => {
    if (event.submitter?.value === "ok") val = wheels.map(w => w.read());
  });
  dialog.addEventListener("close", () => {
    dialog.remove();
    if (val && dialog.returnValue === "ok") done(val[0] + ":" + String(val[1]).padStart(2, "0"));
  }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  wheels.forEach(w => w.init());
}
