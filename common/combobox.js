/* 工事総合管理共通：入力済みの値を消さずに、全候補から選び直す。
   input[list] を拡張する。候補を開く操作は常に全件、文字を編集したときだけ絞り込む。
   候補の元は既存の datalist。会社などの条件による元の絞り込みは維持する。 */
window.HX = window.HX || {};
(function (HX) {
  if (HX.combobox) return;
  const fields = new WeakMap();
  let active = null, sequence = 0, picking = false;
  const normalize = s => String(s || "").normalize("NFKC").toLocaleLowerCase("ja");
  const enabled = x => !x.input.disabled && !x.input.readOnly && x.input.isConnected;
  function close() {
    if (!active) return;
    const x = active; active = null;
    x.input.setAttribute("aria-expanded", "false"); x.button.setAttribute("aria-expanded", "false");
    x.input.removeAttribute("aria-activedescendant");
    if (typeof x.popup.hidePopover === "function" && x.popup.matches(":popover-open")) x.popup.hidePopover();
    x.popup.remove();
  }
  function position() {
    if (!active) return;
    const x = active, dialog = x.input.closest("dialog");
    if (!enabled(x) || (dialog && !dialog.open)) return close();
    const r = x.wrap.getBoundingClientRect(), vv = window.visualViewport;
    const width = vv ? vv.width : innerWidth, height = vv ? vv.height : innerHeight;
    const offsetX = vv ? vv.offsetLeft : 0, offsetY = vv ? vv.offsetTop : 0;
    const w = Math.max(0, Math.min(Math.max(r.width, 220), width - 16));
    x.popup.style.width = w + "px";
    x.popup.style.left = Math.max(offsetX + 8, Math.min(r.left, offsetX + width - w - 8)) + "px";
    const below = offsetY + height - r.bottom - 8, above = r.top - offsetY - 8;
    const up = below < 150 && above > below;
    x.popup.style.maxHeight = Math.max(0, Math.min(300, up ? above : below)) + "px";
    x.popup.style.top = (up ? r.top - Math.min(x.popup.scrollHeight, Math.max(0, Math.min(300, above))) : r.bottom + 2) + "px";
  }
  function mark(x, index) {
    x.index = index;
    x.popup.querySelectorAll('[role="option"]').forEach((el, i) => {
      el.setAttribute("aria-selected", String(i === index)); el.classList.toggle("on", i === index);
    });
    const chosen = x.popup.querySelectorAll('[role="option"]')[index];
    if (chosen) { x.input.setAttribute("aria-activedescendant", chosen.id); chosen.scrollIntoView({block:"nearest"}); }
    else x.input.removeAttribute("aria-activedescendant");
  }
  function render(x, query = "") {
    const list = document.getElementById(x.listId), seen = new Set(), q = normalize(query);
    x.values = [...(list?.options || [])].filter(o => {
      if (o.disabled || !o.value || seen.has(o.value)) return false;
      seen.add(o.value); return !q || normalize(o.value + " " + o.label).includes(q);
    }).map(o => ({value:o.value,label:o.label || o.value}));
    x.popup.replaceChildren();
    for (const [i, item] of x.values.entries()) {
      const option = document.createElement("div");
      option.id = x.popup.id + "-" + i; option.setAttribute("role", "option"); option.dataset.index = i;
      option.textContent = item.label; option.title = item.label; x.popup.append(option);
    }
    if (!x.values.length) {
      const empty = document.createElement("div"); empty.className = "hx-combo-empty";
      empty.textContent = "一致する候補がありません。文字を直すか、▾で全候補を表示できます。"; x.popup.append(empty);
    }
    mark(x, x.values.findIndex(item => item.value === x.input.value)); position();
  }
  function open(x, query = "") {
    if (!enabled(x)) return;
    if (active !== x) {
      close(); active = x;
      (x.input.closest("dialog") || document.body).append(x.popup);
      if (typeof x.popup.showPopover === "function") x.popup.showPopover();
      x.input.setAttribute("aria-expanded", "true"); x.button.setAttribute("aria-expanded", "true");
    }
    render(x, query);
  }
  function pick(x, index) {
    const item = x.values[index]; if (!item) return;
    const changed = x.input.value !== item.value;
    close(); picking = true;
    try {
      x.input.value = item.value;
      if (changed) { x.input.dispatchEvent(new Event("input", {bubbles:true})); x.input.dispatchEvent(new Event("change", {bubbles:true})); }
      // タッチで候補を選んだだけでは、文字入力のキーボードを呼び出さない。
      if (x.button.isConnected) x.button.focus({preventScroll:true});
    } finally { picking = false; }
  }
  function enhance(root = document) {
    const inputs = [...(root.querySelectorAll?.("input[list]") || [])];
    if (root.matches?.("input[list]")) inputs.unshift(root);
    for (const input of inputs) {
      const listId = input.getAttribute("list"); if (!listId) continue;
      input.removeAttribute("list");
      if (fields.has(input)) { fields.get(input).listId = listId; continue; }
      const wrap = document.createElement("span"), button = document.createElement("button"), popup = document.createElement("div");
      wrap.className = "hx-combo-field";
      if (input.style.width) { wrap.style.width = input.style.width; input.style.width = "100%"; }
      input.before(wrap); wrap.append(input, button);
      button.type = "button"; button.className = "hx-combo-toggle"; button.textContent = "▾";
      const label = input.getAttribute("aria-label") || input.closest("label")?.firstChild?.textContent?.trim() || input.name || input.dataset.k || "入力欄";
      button.setAttribute("aria-label", label + "の候補をすべて表示");
      button.setAttribute("aria-haspopup", "listbox"); button.setAttribute("aria-expanded", "false");
      popup.className = "hx-combo-popup"; popup.id = "hx-combo-" + (++sequence); popup.setAttribute("role", "listbox");
      popup.setAttribute("aria-label", label + "の候補"); popup.setAttribute("popover", "manual");
      input.setAttribute("role", "combobox"); input.setAttribute("aria-autocomplete", "list");
      input.setAttribute("aria-haspopup", "listbox"); input.setAttribute("aria-controls", popup.id); input.setAttribute("aria-expanded", "false");
      button.setAttribute("aria-controls", popup.id);
      const x = {input,wrap,button,popup,listId,values:[],index:-1}; fields.set(input,x); fields.set(button,x);
      button.disabled = input.disabled || input.readOnly;
      input.addEventListener("focus", () => { if (!picking) open(x); });
      input.addEventListener("click", () => { if (!picking) open(x); });
      input.addEventListener("input", () => { if (!picking) open(x, input.value); });
      button.addEventListener("pointerdown", e => { e.preventDefault(); });
      button.addEventListener("click", e => { e.preventDefault(); e.stopPropagation(); button.focus({preventScroll:true}); open(x); });
      popup.addEventListener("pointerdown", e => { if (e.target.closest('[role="option"]')) e.preventDefault(); });
      popup.addEventListener("click", e => { const option=e.target.closest('[role="option"]'); if(option) { e.preventDefault(); pick(x,+option.dataset.index); } });
      // フォーム外のタッチ移動を止める既存処理へ伝えず、候補一覧の中は指でスクロールする。
      popup.addEventListener("touchmove", e => e.stopPropagation(), {passive:true});
    }
  }
  document.addEventListener("focusin", e => { if (e.target.matches?.("input[list]")) { enhance(e.target); if (!picking) open(fields.get(e.target)); } });
  document.addEventListener("keydown", e => {
    const x = fields.get(e.target) || (active?.button === e.target ? active : null);
    if (!x || e.isComposing || e.keyCode === 229) return;
    if (e.key === "ArrowDown" || e.key === "ArrowUp" || e.key === "F4") {
      e.preventDefault(); e.stopImmediatePropagation();
      if (active !== x || e.altKey || e.key === "F4") open(x);
      else if(x.values.length) mark(x, x.index < 0 ? (e.key === "ArrowUp" ? x.values.length - 1 : 0) : (x.index + (e.key === "ArrowUp" ? -1 : 1) + x.values.length) % x.values.length);
    } else if(active === x && e.key === "Enter") { e.preventDefault();e.stopImmediatePropagation();pick(x,x.index); }
    else if(active === x && e.key === "Escape") { e.preventDefault(); e.stopImmediatePropagation(); close(); }
    else if(active === x && e.key === "Tab") close();
  }, true);
  document.addEventListener("pointerdown", e => { if (active && !active.wrap.contains(e.target) && !active.popup.contains(e.target)) close(); },true);
  document.addEventListener("focusin", e => { if(active && !active.wrap.contains(e.target) && !active.popup.contains(e.target)) close(); });
  document.addEventListener("close", e => { if(active && e.target.contains(active.input)) close(); },true);
  window.addEventListener("blur",close); window.addEventListener("resize",position);
  document.addEventListener("scroll",e=>{if(active && !active.popup.contains(e.target)) position();},true);
  window.visualViewport?.addEventListener("resize",position); window.visualViewport?.addEventListener("scroll",position);
  const observer=new MutationObserver(()=>{enhance();if(active && (!enabled(active) || (active.input.closest("dialog") && !active.input.closest("dialog").open))) close();});
  observer.observe(document.documentElement,{childList:true,subtree:true,attributes:true,attributeFilter:["open"]}); enhance();
  HX.combobox = {enhance,close};
})(window.HX);
