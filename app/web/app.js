/* Таблица: локальный просмотр и правка xlsx/csv */
"use strict";

const ROW_H = 27, HEAD_H = 31, PAGE = 200, RN_W = 46;
const $ = (s) => document.querySelector(s);

const S = {
  meta: null, sheet: null, cols: [], kinds: {}, widths: {}, visible: null,
  filters: {}, q: "", sort: { col: null, dir: "asc" }, sorts: [], formats: {},
  total: 0, sums: {}, fx: {}, pages: new Map(), gen: 0,
  sel: { r: 0, c: 0 }, anchor: null, editing: null,
  hideEmpty: false, filterCol: null, filterState: null,
  row0: 1,          // номер первой строки данных в Excel
};

/* ------------------------------------------------------------------ api */
async function api(path, opts = {}) {
  const r = await fetch(path, opts);
  const j = await r.json().catch(() => ({ error: "нечитаемый ответ" }));
  if (!r.ok || j.error) throw new Error(j.error || ("HTTP " + r.status));
  return j;
}
const jpost = (path, body) => api(path, {
  method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body),
});

/* ------------------------------------------------------------- формат */
const nfRu = new Intl.NumberFormat("ru-RU", { maximumFractionDigits: 2 });
const nfInt = new Intl.NumberFormat("ru-RU");
function fmtDate(s) {
  if (typeof s !== "string") return s;
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}.${m[2]}.${m[1]}` : s;
}
function cellText(v, kind, fmt) {
  if (v === null || v === undefined || v === "") return { t: "—", cls: "null" };
  if (typeof v === "number") {
    if (fmt === "int") return { t: nfInt.format(Math.round(v)), cls: v < 0 ? "num neg" : "num" };
    if (fmt === "money") return { t: nf2.format(v) + " ₽", cls: v < 0 ? "num neg" : "num" };
    if (fmt === "pct") return { t: nfRu.format(v) + "%", cls: v < 0 ? "num neg" : "num" };
  }
  if (kind === "num" && typeof v === "number") {
    return { t: Number.isInteger(v) ? nfInt.format(v) : nfRu.format(v), cls: v < 0 ? "num neg" : "num" };
  }
  if (fmt === "date" || kind === "date") return { t: fmtDate(String(v)), cls: "" };
  if (typeof v === "boolean") return { t: v ? "ИСТИНА" : "ЛОЖЬ", cls: "" };
  return { t: String(v), cls: "" };
}
const colLetter = (i) => {
  let s = "", n = i + 1;
  while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
};
const nf2 = new Intl.NumberFormat("ru-RU", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const cellRef = (r, c) => colLetter(c) + (r + S.row0);

/* --------------------------------------------------------------- boot */
const IS_MAC = /mac/i.test(navigator.platform || "") || /Macintosh|Mac OS X/i.test(navigator.userAgent || "");

/* На Windows показываем Ctrl вместо ⌘ — иначе подсказки врут. */
function adaptKeys(root) {
  if (IS_MAC) return;
  const fix = (s) => s.replace(/⇧⌘/g, "Ctrl+Shift+").replace(/⌘/g, "Ctrl+");
  const walker = document.createTreeWalker(root || document.body, NodeFilter.SHOW_TEXT);
  const nodes = [];
  while (walker.nextNode()) nodes.push(walker.currentNode);
  nodes.forEach((n) => { if (n.nodeValue && n.nodeValue.includes("⌘")) n.nodeValue = fix(n.nodeValue); });
  (root || document.body).querySelectorAll("[title],[placeholder]").forEach((el) => {
    if (el.title && el.title.includes("⌘")) el.title = fix(el.title);
    if (el.placeholder && el.placeholder.includes("⌘")) el.placeholder = fix(el.placeholder);
  });
}

function showFileName() {
  const name = (S.meta && S.meta.name) || "";
  const el = $("#fname");
  el.textContent = (name || "Таблица") + (S.meta && S.meta.dirty ? " •" : "");
  el.title = ((S.meta && S.meta.path) || name) + (S.meta && S.meta.dirty ? " — есть несохранённые правки" : "");
}

async function boot() {
  S.meta = await api("/api/meta");
  showFileName();
  renderTabs();
  await setSheet(S.meta.active || S.meta.sheets[0].name);
  wireEvents();
  adaptKeys();
  checkHermes();
  const st = await api("/api/progress").catch(() => ({}));
  if (S.meta.preview || st.loading) waitForLoad();
}

/* Пока идёт полный разбор, показываем первые строки и ждём готовности. */
async function waitForLoad() {
  const startedOn = S.sheet;
  for (let i = 0; i < 1200; i++) {
    await new Promise((r) => setTimeout(r, 250));
    let st;
    try { st = await api("/api/progress"); } catch (e) { continue; }
    if (st.error) { toast("Ошибка загрузки: " + st.error); return; }
    if (st.loading) continue;
    S.meta = await api("/api/meta");
    showFileName();
    renderTabs();
    // если человек не переключал лист сам, идём туда, где данные, а не в шапку отчёта
    const target = S.sheet === startedOn ? (S.meta.active || S.sheet) : S.sheet;
    await setSheet(target || S.meta.sheets[0].name);
    renderStatus();
    toast("Файл загружен полностью");
    return;
  }
}

function renderTabs() {
  const box = $("#tabs");
  box.innerHTML = "";
  S.meta.sheets.forEach((sh) => {
    const d = document.createElement("div");
    d.className = "tab" + (sh.name === S.sheet ? " active" : "");
    d.textContent = sh.name;
    d.title = `${sh.name}: ${sh.rows.toLocaleString("ru-RU")} строк`;
    d.onclick = () => setSheet(sh.name);
    box.appendChild(d);
  });
}

async function setSheet(name) {
  S.sheet = name;
  const sh = S.meta.sheets.find((s) => s.name === name);
  S.cols = sh.cols;
  S.row0 = sh.row0 || 1;
  S.kinds = {};
  sh.cols.forEach((c) => (S.kinds[c.name] = c.kind));
  S.widths = loadWidths();
  S.visible = null;
  S.filters = {}; S.q = ""; S.sort = { col: null, dir: "asc" }; S.sorts = [];
  S.formats = loadFormats();
  S.sel = { r: 0, c: 0 }; S.anchor = null;
  $("#q").value = "";
  renderTabs(); renderChips();
  renderHead();
  await reload();
  $("#cellref").textContent = cellRef(0, 0);
}

function fmtKey() { return "fmt:" + ((S.meta && S.meta.path) || "") + ":" + S.sheet; }

function cellsWord(n) {
  const a = Math.abs(n) % 100, b = a % 10;
  if (a > 10 && a < 20) return "ячеек";
  if (b === 1) return "ячейка";
  if (b >= 2 && b <= 4) return "ячейки";
  return "ячеек";
}

function currentFormats() {
  return Object.keys(S.formats).length ? { [S.sheet]: { ...S.formats } } : {};
}

function loadFormats() {
  try { return JSON.parse(localStorage.getItem(fmtKey()) || "{}"); } catch (e) { return {}; }
}

function saveFormats() {
  try { localStorage.setItem(fmtKey(), JSON.stringify(S.formats)); } catch (e) { /* приватный режим */ }
}

function setFormat(fmt) {
  const c = S.cols[S.sel.c];
  if (!c) return;
  if (fmt === "auto") delete S.formats[c.name];
  else S.formats[c.name] = fmt;
  saveFormats();
  render();
  toast(fmt === "auto" ? `Формат «${c.name}»: как есть` : `Формат «${c.name}»: ${FMT_LABELS[fmt]}`);
}

const FMT_LABELS = { auto: "как есть", int: "целое", money: "деньги", pct: "процент", date: "дата", text: "текст" };

function loadWidths() {
  const key = "w:" + S.meta.path + ":" + S.sheet;
  let saved = {};
  try { saved = JSON.parse(localStorage.getItem(key) || "{}"); } catch (e) { saved = {}; }
  const out = {};
  S.cols.forEach((c, i) => {
    out[i] = saved[i] || defaultWidth(c, i);
  });
  return out;
}
function defaultWidth(c, i) {
  const nameW = Math.min(300, 28 + c.name.length * 7.4);
  if (c.kind === "num") return Math.max(92, nameW);
  if (c.kind === "date") return Math.max(108, nameW);
  return Math.max(110, nameW);
}
function saveWidth(c, w) {
  const key = "w:" + S.meta.path + ":" + S.sheet;
  const saved = {};
  Object.keys(S.widths).forEach((i) => {
    const d = defaultWidth(S.cols[i], i);
    if (S.widths[i] !== d) saved[i] = S.widths[i];
  });
  localStorage.setItem(key, JSON.stringify(saved));
}
const wcol = (i) => S.widths[i] || defaultWidth(S.cols[i], i);
const visCols = () => S.visible || S.cols.map((c, i) => i);
const totalWidth = () => visCols().reduce((a, i) => a + wcol(i), 0) + RN_W;

/* --------------------------------------------------------- загрузка */
function params(offset, limit) {
  const p = new URLSearchParams();
  p.set("sheet", S.sheet);
  p.set("offset", offset); p.set("limit", limit);
  if (S.sorts.length) p.set("sorts", JSON.stringify(S.sorts));
  else if (S.sort.col !== null) { p.set("sort", S.sort.col); p.set("dir", S.sort.dir); }
  if (S.q) p.set("q", S.q);
  p.set("f", JSON.stringify(S.filters));
  return p.toString();
}

async function reload() {
  S.pages.clear();
  S.gen++;
  const g = S.gen;
  const j = await api("/api/rows?" + params(0, PAGE));
  if (g !== S.gen) return;
  S.total = j.total; S.sums = j.sums; S.fx = j.fx || {};
  S.pages.set(0, j.rows);
  document.getElementById("sheet").scrollTop = 0;
  renderHead();
  render();
}

async function ensurePage(offset) {
  if (S.pages.has(offset)) return;
  const g = S.gen;
  S.pages.set(offset, null);
  try {
    const j = await api("/api/rows?" + params(offset, PAGE));
    if (g !== S.gen) return;
    S.total = j.total; S.sums = j.sums;
    Object.assign(S.fx, j.fx || {});
    S.pages.set(offset, j.rows);
  } catch (e) {
    S.pages.delete(offset);
    toast("Не удалось загрузить строки: " + e.message);
  }
}
const rowOf = (r) => {
  const off = Math.floor(r / PAGE) * PAGE;
  const page = S.pages.get(off);
  return page ? page[r - off] : null;
};

/* --------------------------------------------------------- отрисовка */
function startRenameHeader(h, i) {
  const c = S.cols[i];
  const nm = h.querySelector(".nm");
  if (!nm) return;
  const input = document.createElement("input");
  input.className = "hrename";
  input.value = c.name;
  nm.replaceWith(input);
  input.focus();
  input.select();
  let done = false;
  const finish = async (commit) => {
    if (done) return;
    done = true;
    const val = input.value.trim();
    if (!commit || !val || val === c.name) { renderHead(); return; }
    try {
      const res = await jpost("/api/rename", { sheet: S.sheet, col: i, name: val });
      const oldName = c.name, newName = res.name;
      S.cols[i].name = newName;
      if (S.filters[oldName]) { S.filters[newName] = S.filters[oldName]; delete S.filters[oldName]; }
      S.sorts = S.sorts.map((s) => (s.col === oldName ? { ...s, col: newName } : s));
      if (S.sort.col === oldName) S.sort = { ...S.sort, col: newName };
      if (S.meta) S.meta.dirty = res.dirty;
      showFileName();
      renderChips();
      await reload();
    } catch (err) {
      toast("Не удалось переименовать: " + err.message);
      renderHead();
    }
  };
  input.addEventListener("blur", () => finish(true));
  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Enter") { e.preventDefault(); input.blur(); }
    else if (e.key === "Escape") { e.preventDefault(); finish(false); }
  });
}

function renderHead() {
  const head = $("#head");
  head.style.width = totalWidth() + "px";
  head.innerHTML = "";
  const corner = document.createElement("div");
  corner.className = "corner"; corner.style.width = RN_W + "px";
  head.appendChild(corner);
  visCols().forEach((i) => {
    const c = S.cols[i];
    const h = document.createElement("div");
    h.className = "hc";
    const sortIdx = S.sorts.findIndex((s) => s.col === c.name);
    if (sortIdx >= 0 || S.sort.col === c.name) h.classList.add("sorted");
    if (S.sel.c === i) h.classList.add("chl");
    h.style.width = wcol(i) + "px";
    h.title = c.name;
    h.oncontextmenu = (e) => {
      e.preventDefault();
      S.sel = { r: S.sel.r, c: i };
      S.anchor = null;
      renderHead();
      showCtx(e.clientX, e.clientY, [
        { label: "Переименовать столбец…", run: () => startRenameHeader(h, i) },
        { label: "Скопировать название", run: () => copyText(c.name) },
        { sep: true },
        { label: "Сортировать по возрастанию", run: () => toggleSort(i, "asc") },
        { label: "Сортировать по убыванию", run: () => toggleSort(i, "desc") },
        { label: "Фильтр по значениям", run: () => openFilter(i) },
        { sep: true },
        { label: "Вставить столбец слева", run: () => structuralOp("insert-col") },
        { label: "Вставить столбец справа", run: () => structuralOp("insert-col-right") },
        { label: "Удалить столбец", run: () => structuralOp("delete-col") },
      ]);
    };
    const nm = document.createElement("span"); nm.className = "nm"; nm.textContent = c.name;
    h.appendChild(nm);
    const active = sortIdx >= 0 ? S.sorts[sortIdx] : (S.sort.col === c.name ? S.sort : null);
    if (active) {
      const a = document.createElement("span"); a.className = "arr";
      a.textContent = (active.dir === "asc" ? "▲" : "▼") + (S.sorts.length > 1 && sortIdx >= 0 ? String(sortIdx + 1) : "");
      h.appendChild(a);
    }
    const f = document.createElement("span");
    f.className = "flt" + (S.filters[c.name] ? " on" : "");
    f.innerHTML = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M3 5h18l-7 8v6l-4 2v-8z"/></svg>';
    f.onclick = (e) => { e.stopPropagation(); openFilter(i); };
    h.appendChild(f);
    const rz = document.createElement("div");
    rz.className = "resizer";
    rz.addEventListener("mousedown", (e) => { e.stopPropagation(); startResize(e, i); });
    h.appendChild(rz);
    h.addEventListener("click", (e) => {
      if (e.shiftKey) { e.preventDefault(); toggleSort(i); return; }
      selectCell(0, i, false, true);
    });
    h.addEventListener("dblclick", (e) => { e.preventDefault(); startRenameHeader(h, i); });
    head.appendChild(h);
  });
}

function render() {
  const sheet = $("#sheet");
  const total = S.total;
  const spacer = $("#spacer");
  spacer.style.width = totalWidth() + "px";
  spacer.style.height = Math.max(HEAD_H + total * ROW_H, sheet.clientHeight) + "px";
  const body = $("#body");
  body.style.top = HEAD_H + "px";

  const y = Math.max(0, sheet.scrollTop - HEAD_H);
  const first = Math.max(0, Math.floor(y / ROW_H) - 4);
  const vis = Math.ceil(sheet.clientHeight / ROW_H) + 10;
  const last = Math.min(total, first + vis);

  const missing = [];
  for (let p = Math.floor(first / PAGE) * PAGE; p <= last; p += PAGE) {
    if (!S.pages.has(p)) missing.push(p);
  }
  if (missing.length) {
    const g = S.gen;
    Promise.all(missing.map((p) => ensurePage(p))).then(() => { if (g === S.gen) render(); });
  }

  const frag = document.createDocumentFragment();
  const [r1, r2] = selRange();
  visCols().forEach(() => {});
  for (let r = first; r < last; r++) {
    const data = rowOf(r);
    const row = document.createElement("div");
    row.className = "row" + (r % 2 ? " alt" : "");
    row.style.top = (r * ROW_H) + "px";
    const rn = document.createElement("div");
    rn.className = "rn" + (r >= r1 && r <= r2 ? " hl" : "");
    rn.textContent = r + S.row0;
    rn.oncontextmenu = (e) => {
      e.preventDefault();
      S.sel = { r, c: S.sel.c };
      S.anchor = null;
      showCtx(e.clientX, e.clientY, [
        { label: "Вставить строку выше", run: () => structuralOp("insert-row") },
        { label: "Вставить строку ниже", run: () => structuralOp("insert-row-below") },
        { label: "Удалить строку", run: () => structuralOp("delete-rows") },
      ]);
    };
    row.appendChild(rn);
    if (data) {
      visCols().forEach((ci) => {
        const kind = S.cols[ci].kind;
        const d = cellText(data[ci], kind, S.formats[S.cols[ci].name]);
        const cell = document.createElement("div");
        let cls = "c" + (d.cls ? " " + d.cls : "");
        if (r >= r1 && r <= r2 && ci >= Math.min(S.anchor ? S.anchor.c : S.sel.c, S.sel.c)
            && ci <= Math.max(S.anchor ? S.anchor.c : S.sel.c, S.sel.c)) cls += " inrange";
        if (r === S.sel.r && ci === S.sel.c) cls += " sel";
        cell.className = cls;
        cell.style.width = wcol(ci) + "px";
        cell.textContent = d.t;
        cell.dataset.r = r; cell.dataset.c = ci;
        if (d.t.length > 22) cell.title = d.t;
        row.appendChild(cell);
      });
    }
    frag.appendChild(row);
  }
  body.replaceChildren(frag);
  renderStatus();
}

function selRange() {
  const a = S.anchor || S.sel;
  return [Math.min(a.r, S.sel.r), Math.max(a.r, S.sel.r)];
}

function renderStatus() {
  const el = $("#status");
  if (S.meta && S.meta.preview) {
    const shown = (S.total || 0).toLocaleString("ru-RU");
    el.innerHTML = `<span>Загружается… показаны первые <b>${shown}</b> строк</span>` +
      `<span>${cellRef(S.sel.r, S.sel.c)}</span>`;
    return;
  }
  const sum = sumOfSelection();
  const shown = S.total === (S.meta.sheets.find((s) => s.name === S.sheet) || {}).rows
    ? `<b>${S.total.toLocaleString("ru-RU")}</b> строк`
    : `<b>${S.total.toLocaleString("ru-RU")}</b> из ${S.meta.sheets.find((s) => s.name === S.sheet).rows.toLocaleString("ru-RU")}`;
  let extra = "";
  if (sum !== null) extra = ` · сумма: <b>${nfRu.format(sum)}</b>`;
  const ref = wholeColumn() ? `${colLetter(S.sel.c)}:${colLetter(S.sel.c)}` : cellRef(S.sel.r, S.sel.c);
  el.innerHTML = `<span>${shown}</span><span>${ref}${extra}</span>`;
}

function sumOfSelection() {
  const c = S.sel.c;
  const name = S.cols[c] && S.cols[c].name;
  if (!name || !S.sums || S.sums[name] === undefined || S.sums[name] === null) return null;
  const [r1, r2] = selRange();
  const whole = r1 === 0 && r2 === Math.max(0, S.total - 1) && (S.anchor && S.anchor.c === S.sel.c);
  return whole ? S.sums[name] : null;
}

/* --------------------------------------------------------- выделение */
function selectCell(r, c, extend = false, wholeCol = false) {
  r = Math.max(0, Math.min(S.total - 1, r));
  c = Math.max(0, Math.min(S.cols.length - 1, c));
  if (extend) {
    // начало диапазона — та ячейка, откуда тянули
    if (!S.anchor) S.anchor = { r: S.sel.r, c: S.sel.c };
    S.sel = { r, c };
  } else {
    S.sel = { r, c };
    S.anchor = wholeCol ? { r: 0, c } : null;
    if (wholeCol) { S.sel = { r: Math.max(0, S.total - 1), c }; S.anchor = { r: 0, c }; }
  }
  highlightColumn();
  syncFx();
  ensureVisible();
  render();
}

function highlightColumn() {
  document.querySelectorAll("#head .hc").forEach((h, idx) => {
    h.classList.toggle("chl", visCols()[idx] === S.sel.c);
  });
}

function wholeColumn() {
  return S.anchor && S.anchor.c === S.sel.c && S.anchor.r === 0 && S.sel.r === Math.max(0, S.total - 1);
}

function syncFx() {
  $("#cellref").textContent = wholeColumn() ? `${colLetter(S.sel.c)}:${colLetter(S.sel.c)}` : cellRef(S.sel.r, S.sel.c);
  const key = `${S.sel.r},${S.sel.c}`;
  const f = S.fx[key];
  if (f) { $("#fxinput").value = f; return; }
  const row = rowOf(S.sel.r);
  const v = row ? row[S.sel.c] : "";
  $("#fxinput").value = v === null || v === undefined ? "" : String(v);
}

function ensureVisible() {
  const sheet = $("#sheet");
  const top = HEAD_H + S.sel.r * ROW_H;
  const bottom = top + ROW_H;
  if (top < sheet.scrollTop + HEAD_H) sheet.scrollTop = top - HEAD_H;
  else if (bottom > sheet.scrollTop + sheet.clientHeight) sheet.scrollTop = bottom - sheet.clientHeight;
  let x = RN_W;
  for (const i of visCols()) {
    if (i === S.sel.c) break;
    x += wcol(i);
  }
  const w = wcol(S.sel.c);
  if (x < sheet.scrollLeft + RN_W) sheet.scrollLeft = x - RN_W;
  else if (x + w > sheet.scrollLeft + sheet.clientWidth) sheet.scrollLeft = x + w - sheet.clientWidth + 2;
}

/* ------------------------------------------------------------- правка */
function startEdit(r, c, initial) {
  const cur = rowOf(r);
  const has = S.fx[`${r},${c}`];
  const value = initial !== undefined ? initial : (has || (cur && cur[c] != null ? String(cur[c]) : ""));
  const ed = document.createElement("input");
  ed.className = "editor";
  let x = RN_W;
  for (const i of visCols()) { if (i === c) break; x += wcol(i); }
  ed.style.left = x + "px";
  ed.style.top = (HEAD_H + r * ROW_H) + "px";
  ed.style.width = wcol(c) + 2 + "px";
  ed.style.height = ROW_H + "px";
  ed.value = value;
  $("#spacer").appendChild(ed);
  ed.focus();
  if (initial === undefined) ed.select();
  else ed.setSelectionRange(ed.value.length, ed.value.length);
  S.editing = { r, c, el: ed };

  let done = false;
  const finish = async (commit, move) => {
    if (done) return;
    done = true;
    const val = ed.value;
    ed.remove();
    S.editing = null;
    if (commit) await commitEdit(r, c, val);
    if (move) {
      if (move === "down") selectCell(r + 1, c);
      else if (move === "right") selectCell(r, c + 1);
    }
    render();
  };
  ed.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); finish(true, "down"); }
    else if (e.key === "Tab") { e.preventDefault(); finish(true, e.shiftKey ? null : "right"); }
    else if (e.key === "Escape") { e.preventDefault(); finish(false, null); }
  });
  ed.addEventListener("blur", () => finish(true, null));
}

async function commitEdit(r, c, value) {
  if (S.meta && S.meta.preview) { toast("Файл ещё загружается — правка недоступна"); return; }
  const name = S.cols[c].name;
  const input = $("#fxinput");
  try {
    await jpost("/api/edit", { sheet: S.sheet, row: r, col: c, value });
    const metaRows = await refreshDirtyFlag();
    S.pages.clear();
    S.fx = {};
    const j = await api("/api/rows?" + params(Math.floor(r / PAGE) * PAGE, PAGE));
    S.total = j.total; S.sums = j.sums; S.fx = j.fx || {};
    S.pages.set(Math.floor(r / PAGE) * PAGE, j.rows);
    render();
    if (S.sel.r === r && S.sel.c === c) syncFx();
    if (metaRows) renderStatus();
  } catch (e) {
    toast("Не сохранилось: " + e.message);
  }
}

async function refreshDirtyFlag() {
  const m = await api("/api/meta");
  S.meta = m;
  showFileName();
  return true;
}

/* ------------------------------------------------------------ фильтры */
async function openFilter(c) {
  hideCtx();
  S.filterCol = c;
  const name = S.cols[c].name;
  $("#fpName").textContent = name;
  const pop = $("#popFilter");
  const head = $("#head");
  const sheetBox = $("#sheet").getBoundingClientRect();
  pop.classList.add("show");
  pop.style.position = "fixed";
  const hc = head.children[visCols().indexOf(c) + 1];
  if (hc) {
    const r = hc.getBoundingClientRect();
    const left = Math.max(8, Math.min(r.left, window.innerWidth - 340));
    pop.style.left = left + "px";
    pop.style.top = (r.bottom + 6) + "px";
  }
  $("#fpSearch").value = "";
  const cf = S.filters[name];
  $("#fpContains").value = cf && cf.op === "contains" ? String(cf.v ?? "") : "";
  $("#fpVals").innerHTML = '<div style="padding:10px;color:#9aa0a6">загрузка…</div>';
  const d = await api(`/api/distinct?sheet=${encodeURIComponent(S.sheet)}&col=${encodeURIComponent(name)}`);
  S.filterState = buildFilterState(name, c, d);
  renderFilterList();
}

function buildFilterState(name, c, data) {
  const cur = S.filters[name];
  const kind = S.cols[c].kind;
  const vals = data.values.map((v) => ({ v: v.values, n: v.counts }));
  const total = data.total;
  const useRange = kind === "num" && total > 400;
  const selected = new Set((cur && cur.op === "in" ? cur.v : vals.map((x) => x.v)).map(String));
  return { name, c, kind, vals, total, useRange, selected, allOn: !cur, mode: useRange ? "range" : "list" };
}

function renderFilterList() {
  const st = S.filterState;
  if (!st) return;
  const box = $("#fpVals");
  box.innerHTML = "";
  if (st.kind === "num") {
    const modeRow = document.createElement("div");
    modeRow.className = "quick";
    modeRow.innerHTML = `<span data-mode="list">список значений</span><span data-mode="range">диапазон</span>`;
    modeRow.onclick = (e) => {
      const m = e.target.dataset.mode;
      if (!m) return;
      st.mode = m;
      renderFilterList();
    };
    box.appendChild(modeRow);
    if (st.mode === "range") {
      const cur = S.filters[st.name];
      const back = document.createElement("div");
      back.className = "quick";
      back.innerHTML = `<span data-mode="list">список значений</span>`;
      back.style.paddingLeft = "10px";
      box.appendChild(back);
      back.onclick = (e) => { if (e.target.dataset.mode) { st.mode = "list"; renderFilterList(); } };
      const lo = cur && cur.op === "between" ? cur.v[0] : "";
      const hi = cur && cur.op === "between" ? cur.v[1] : "";
      const rg = document.createElement("div");
      rg.className = "rangebox";
      const attr = (v) => escapeHtml(String(v ?? "")).replace(/"/g, "&quot;");
      rg.innerHTML = `<input id="rgLo" placeholder="от" value="${attr(lo)}"><input id="rgHi" placeholder="до" value="${attr(hi)}">`;
      box.appendChild(rg);
      $("#fpInfo").textContent = "числовой диапазон";
      return;
    }
  }
  const q = ($("#fpSearch").value || "").toLowerCase();
  const list = st.vals.filter((x) => String(x.v ?? "(пусто)").toLowerCase().includes(q));
  list.slice(0, 400).forEach((x) => {
    const isEmpty = x.v === null || x.v === "";
    const label = document.createElement("label");
    label.className = "v" + (isEmpty ? " empty" : "");
    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.checked = st.selected.has(String(x.v));
    cb.onchange = () => {
      if (cb.checked) st.selected.add(String(x.v));
      else st.selected.delete(String(x.v));
      st.allOn = false;
      updateFilterInfo();
    };
    const n = document.createElement("span");
    n.className = "n"; n.textContent = isEmpty ? "(пусто)" : String(x.v);
    const cnt = document.createElement("span");
    cnt.className = "cnt"; cnt.textContent = nfInt.format(x.n);
    label.append(cb, n, cnt);
    box.appendChild(label);
  });
  if (list.length > 400) {
    const more = document.createElement("div");
    more.className = "meta";
    more.style.padding = "6px 10px";
    more.textContent = `показаны первые 400 из ${list.length} — уточните поиск`;
    box.appendChild(more);
  }
  updateFilterInfo();
}

function updateFilterInfo() {
  const st = S.filterState;
  const info = $("#fpInfo");
  if (!st || st.mode === "range") return;
  info.textContent = st.allOn ? `все значения (${st.total})` : `выбрано ${st.selected.size} из ${st.vals.length}`;
}

async function applyFilter() {
  const st = S.filterState;
  if (!st) return;
  if (st.mode === "range") {
    const lo = $("#rgLo").value.trim(), hi = $("#rgHi").value.trim();
    if (!lo && !hi) delete S.filters[st.name];
    else S.filters[st.name] = { op: "between", v: [lo || null, hi || null] };
  } else {
    const all = st.vals.length === st.selected.size;
    if (all) delete S.filters[st.name];
    else S.filters[st.name] = { op: "in", v: [...st.selected].map((s) => (s === "null" ? null : s)) };
  }
  $("#popFilter").classList.remove("show");
  renderChips();
  await reload();
}

function renderChips() {
  const bar = $("#chipbar");
  const names = Object.keys(S.filters);
  if (!names.length) { bar.classList.remove("show"); bar.innerHTML = ""; return; }
  bar.classList.add("show");
  bar.innerHTML = "";
  names.forEach((n) => {
    const f = S.filters[n];
    const chip = document.createElement("span");
    chip.className = "chip";
    let text = n + ": ";
    if (f.op === "in") text += f.v.length > 3 ? `${f.v.slice(0, 3).join(", ")} +${f.v.length - 3}` : f.v.map((x) => (x === null || x === "" ? "(пусто)" : x)).join(", ");
    else if (f.op === "between") text += `${f.v[0] ?? "…"} – ${f.v[1] ?? "…"}`;
    else if (f.op === "contains") text += `содержит «${f.v}»`;
    chip.textContent = text;
    const x = document.createElement("i");
    x.textContent = "✕";
    x.title = "Убрать фильтр";
    x.onclick = async () => { delete S.filters[n]; renderChips(); await reload(); };
    chip.appendChild(x);
    bar.appendChild(chip);
  });
  const reset = document.createElement("span");
  reset.className = "chip";
  reset.style.background = "#fff";
  reset.style.color = "#5f6368";
  reset.textContent = "сбросить все";
  reset.onclick = async () => { S.filters = {}; renderChips(); await reload(); };
  bar.appendChild(reset);
}

/* --------------------------------------------------------- ширина */
function startResize(e, c) {
  const x0 = e.clientX, w0 = wcol(c);
  document.body.style.cursor = "col-resize";
  const move = (ev) => {
    S.widths[c] = Math.max(56, Math.min(700, w0 + ev.clientX - x0));
    const idx = visCols().indexOf(c);
    const h = $("#head").children[idx + 1];
    if (h) h.style.width = S.widths[c] + "px";
    render();
  };
  const up = () => {
    document.removeEventListener("mousemove", move);
    document.removeEventListener("mouseup", up);
    document.body.style.cursor = "";
    saveWidth(c, S.widths[c]);
    renderHead();
  };
  document.addEventListener("mousemove", move);
  document.addEventListener("mouseup", up);
}

/* --------------------------------------------------------- Hermes */
let asking = false;
async function askHermes(question) {
  if (asking || !question.trim()) return;
  asking = true;
  $("#bSend").disabled = true;
  const body = $("#dbody");
  const q = document.createElement("div");
  q.className = "bubble user";
  q.textContent = question;
  body.appendChild(q);
  const thinking = document.createElement("div");
  thinking.className = "bubble bot";
  thinking.innerHTML = `<div class="steps">
      <div class="step done"><div class="dot"></div><div>Передал схему таблицы (${S.cols.length} столбцов, ${S.total.toLocaleString("ru-RU")} строк)</div></div>
      <div class="step done"><div class="dot"></div><div>Условия и вопрос отправлены Hermes</div></div>
      <div class="step run"><div class="dot"></div><div>Считаю локально…</div></div>
    </div>`;
  body.appendChild(thinking);
  body.scrollTop = body.scrollHeight;
  try {
    const res = await jpost("/api/ask", {
      question, sheet: S.sheet, filters: S.filters, q: S.q,
    });
    thinking.remove();
    const card = document.createElement("div");
    card.className = "bubble bot";
    if (res.error) {
      card.innerHTML = `<p>Не получилось: ${escapeHtml(res.error)}</p>`;
    } else {
      const chips = (res.filters || []).map((f) => {
        const vals = f.values || f.v || [];
        const shown = Array.isArray(vals) ? vals.slice(0, 3).join(", ") + (vals.length > 3 ? "…" : "") : vals;
        return `<span class="c">${escapeHtml(f.col)}: ${escapeHtml(String(shown))}</span>`;
      }).join("");
      card.innerHTML = `
        <p>${escapeHtml(res.answer || "Готово")}</p>
        ${chips ? `<div class="cond">${chips}</div>` : ""}
        ${res.value !== undefined && res.value !== null ? `<div class="big">${escapeHtml(fmtAnswer(res.value))}</div>` : ""}
        <div class="meta">${res.rows ? nfInt.format(res.rows) + " строк · " : ""}${res.elapsed ? res.elapsed + " с" : ""}</div>
        <div class="acts">
          ${res.filters && res.filters.length ? '<button class="btn primary" data-act="apply">Применить фильтр</button>' : ""}
          <button class="btn" data-act="copy">Скопировать</button>
        </div>
        <div class="privacy">Считалось локально · модель видела схему, не данные</div>`;
      card.querySelectorAll("[data-act]").forEach((b) => {
        b.onclick = () => {
          if (b.dataset.act === "apply") applyHermesFilters(res.filters);
          else copyText(String(res.value ?? res.answer ?? ""));
        };
      });
    }
    body.appendChild(card);
    body.scrollTop = body.scrollHeight;
  } catch (e) {
    thinking.remove();
    const err = document.createElement("div");
    err.className = "bubble bot";
    err.innerHTML = `<p>Ошибка: ${escapeHtml(e.message)}</p>`;
    body.appendChild(err);
  } finally {
    asking = false;
    $("#bSend").disabled = false;
  }
}

function fmtAnswer(v) {
  if (typeof v === "number") return nfRu.format(v);
  return String(v);
}
function escapeHtml(s) {
  return String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
}

async function applyHermesFilters(filters) {
  filters.forEach((f) => {
    if (f.op === "in") S.filters[f.col] = { op: "in", v: f.values || f.v || [] };
    else if (f.op === "between") S.filters[f.col] = { op: "between", v: f.values || f.v || [null, null] };
    else if (f.op === "contains") S.filters[f.col] = { op: "contains", v: f.value || f.v };
  });
  renderChips();
  await reload();
  toast("Фильтр применён");
}

/* --------------------------------------------------------- буфер */
async function copySelection() {
  const [r1, r2] = selRange();
  const a = S.anchor || S.sel;
  const c1 = Math.min(a.c, S.sel.c), c2 = Math.max(a.c, S.sel.c);
  const limit = Math.min(r2 - r1 + 1, 5000);
  const j = await api("/api/rows?" + params(r1, limit));
  const lines = j.rows.map((row) => row.slice(c1, c2 + 1).map((v) => (v === null ? "" : v)).join("\t"));
  copyText(lines.join("\n"));
  toast(`Скопировано: ${lines.length}×${c2 - c1 + 1}`);
}

async function pasteAt(r, c) {
  let text = "";
  try {
    text = await navigator.clipboard.readText();
  } catch (e) {
    toast("Нет доступа к буферу — разрешите вставку");
    return;
  }
  if (!text) return;
  const rows = text.replace(/\r/g, "").split("\n").filter((l, i, arr) => !(l === "" && i === arr.length - 1))
    .map((l) => l.split("\t"));
  const res = await jpost("/api/edit-batch", { sheet: S.sheet, row: r, col: c, rows });
  toast(`Вставлено: ${res.applied} ${cellsWord(res.applied)}`);
  S.pages.clear();
  await reload();
}

/* Замена по всему листу: правила простые — подстрока, регистр по желанию. */
function openReplace() {
  if (S.meta && S.meta.preview) { toast("Файл ещё загружается"); return; }
  const pop = $("#popReplace");
  pop.classList.add("show");
  $("#rFind").focus();
}

async function runReplace() {
  const find = $("#rFind").value;
  if (!find) { toast("Введите, что искать"); return; }
  const payload = {
    sheet: S.sheet, find, replace: $("#rRep").value, case: $("#rCase").checked,
  };
  let res = await jpost("/api/replace", payload);
  if (res.too_many) {
    toast(`Слишком много совпадений: ${nfInt.format(res.too_many)} при пределе ${nfInt.format(res.limit)} — сузьте поиск`);
    return;
  }
  if (res.need_confirm) {
    const ok = await askConfirm(
      `Совпадений: ${nfInt.format(res.need_confirm)}. Заменить все? Это одна операция отмены.`, "Заменить");
    if (!ok) return;
    res = await jpost("/api/replace", { ...payload, force: true });
  }
  $("#popReplace").classList.remove("show");
  S.pages.clear();
  await reload();
  if (S.meta) S.meta.dirty = res.dirty;
  showFileName();
  if (res.same) {
    toast("Искать и заменять — одно и то же");
    return;
  }
  if (res.changed) {
    toast(`Заменено: ${res.changed} ${cellsWord(res.changed)}` + (res.skipped ? ` · пропущено ${res.skipped}` : ""));
  } else if (res.skipped) {
    toast(`Найдено чисел: ${res.skipped} — замена должна быть числом`);
  } else {
    toast("Совпадений нет");
  }
}

/* Простое подтверждение в приложении: confirm() в webview не показывается. */
function askConfirm(text, yes = "Продолжить") {
  return new Promise((resolve) => {
    const modal = $("#modal");
    $("#mtext").textContent = text;
    $("#mYes").textContent = yes;
    const done = (v) => { modal.classList.remove("show"); resolve(v); };
    $("#mYes").onclick = () => done(true);
    $("#mNo").onclick = () => done(false);
    modal.classList.add("show");
  });
}

/* ------------------------------------------------- контекстное меню */
function hideCtx() {
  const el = $("#ctx");
  if (el) el.classList.remove("show");
}

function showCtx(x, y, items) {
  $("#popFilter").classList.remove("show");
  const el = $("#ctx");
  el.innerHTML = "";
  items.forEach((it) => {
    if (it.sep) { const d = document.createElement("div"); d.className = "sep"; el.appendChild(d); return; }
    const b = document.createElement("button");
    b.textContent = it.label;
    b.onclick = (ev) => { ev.stopPropagation(); hideCtx(); it.run(); };
    el.appendChild(b);
  });
  el.classList.add("show");
  el.style.left = Math.min(x, window.innerWidth - 240) + "px";
  el.style.top = Math.min(y, window.innerHeight - 20 - items.length * 32) + "px";
}

document.addEventListener("click", hideCtx);
document.addEventListener("keydown", (e) => { if (e.key === "Escape") hideCtx(); });

const STRUCT_WARN = "Структурное изменение перезаписывает лист целиком при сохранении: " +
  "оформление, объединённые ячейки и диаграммы могут не сохраниться. Продолжить?";

async function structuralOp(kind) {
  if (S.meta && S.meta.preview) { toast("Файл ещё загружается"); return; }
  const a = S.anchor || S.sel;
  const r1 = Math.min(a.r, S.sel.r), r2 = Math.max(a.r, S.sel.r);
  const c1 = Math.min(a.c, S.sel.c), c2 = Math.max(a.c, S.sel.c);
  const plan = {
    "insert-row": { url: "/api/insert-rows", body: { at: r1, count: 1 }, msg: "Строка вставлена" },
    "delete-rows": { url: "/api/delete-rows", body: { at: r1, count: r2 - r1 + 1 }, msg: `Удалено строк: ${r2 - r1 + 1}` },
    "insert-col": { url: "/api/insert-cols", body: { at: c1, count: 1 }, msg: "Столбец вставлен" },
    "insert-row-below": { url: "/api/insert-rows", body: { at: r2 + 1, count: 1 }, msg: "Строка вставлена" },
    "insert-col-right": { url: "/api/insert-cols", body: { at: c2 + 1, count: 1 }, msg: "Столбец вставлен" },
    "delete-col": { url: "/api/delete-cols", body: { at: c1, count: c2 - c1 + 1 }, msg: `Удалено столбцов: ${c2 - c1 + 1}` },
  }[kind];
  if (!plan) return;
  if (!(await askConfirm(STRUCT_WARN, "Продолжить"))) return;
  try {
    const res = await jpost(plan.url, { sheet: S.sheet, ...plan.body });
    S.meta = await api("/api/meta");
    await setSheet(S.sheet);
    toast(plan.msg);
    renderStatus();
  } catch (e) {
    toast("Не получилось: " + e.message);
  }
}

/* Заполнить вниз/вправо: значение крайней ячейки размножается по выделению. */
async function fillSelection(dir) {
  if (S.meta && S.meta.preview) { toast("Файл ещё загружается"); return; }
  const a = S.anchor || S.sel;
  const r1 = Math.min(a.r, S.sel.r), r2 = Math.max(a.r, S.sel.r);
  const c1 = Math.min(a.c, S.sel.c), c2 = Math.max(a.c, S.sel.c);
  if (r1 === r2 && c1 === c2) { toast("Выделите диапазон: откуда тянуть и куда"); return; }
  const j = await api("/api/rows?" + params(r1, r2 - r1 + 1));
  const block = j.rows || [];
  if (!block.length) return;
  const rows = [];
  if (dir === "down") {
    const src = block[0];
    for (let i = 1; i < block.length; i++) rows.push(src.slice(c1, c2 + 1));
    const res = await jpost("/api/edit-batch", { sheet: S.sheet, row: r1 + 1, col: c1, rows });
    toast(`Заполнено вниз: ${res.applied} ${cellsWord(res.applied)}`);
  } else {
    for (const row of block) {
      const value = row[c1];
      rows.push(new Array(c2 - c1 + 1).fill(value));
    }
    const res = await jpost("/api/edit-batch", { sheet: S.sheet, row: r1, col: c1, rows });
    toast(`Заполнено вправо: ${res.applied} ${cellsWord(res.applied)}`);
  }
  S.pages.clear();
  await reload();
}

function copyText(text) {
  navigator.clipboard.writeText(text).catch(() => {
    const ta = document.createElement("textarea");
    ta.value = text; document.body.appendChild(ta); ta.select();
    document.execCommand("copy"); ta.remove();
  });
}

/* ------------------------------------------------------------- файл */
async function saveDoc(asCopy) {
  let path = null;
  if (asCopy) {
    const base = S.meta.path.replace(/\.(xlsx|xlsm|xls)$/i, "");
    path = prompt("Сохранить как (путь к файлу):", base + " (копия).xlsx");
    if (!path) return;
  }
  const res = await jpost("/api/save", path ? { path, formats: currentFormats() } : { formats: currentFormats() });
  S.meta = await api("/api/meta");
  showFileName();
  toast("Сохранено: " + res.saved);
}

async function openFile(file) {
  const buf = await file.arrayBuffer();
  const res = await fetch("/api/open-upload?name=" + encodeURIComponent(file.name), {
    method: "POST", headers: { "Content-Type": "application/octet-stream" }, body: buf,
  });
  const j = await res.json();
  if (j.error) { toast("Не открылось: " + j.error); return; }
  S.meta = j;
  showFileName();
  renderTabs();
  await setSheet(S.meta.active || S.meta.sheets[0].name);
  toast("Открыт: " + S.meta.name);
}

/* --------------------------------------------------------- события */
function wireEvents() {
  const ta = $("#askText");
  const grow = () => {
    ta.style.height = "auto";
    ta.style.height = Math.min(ta.scrollHeight, 220) + "px";
  };
  ta.addEventListener("input", grow);
  ta.addEventListener("focus", grow);

  const savedW = Number(localStorage.getItem("drawerW") || 0);
  if (savedW) document.body.style.setProperty("--drawer-w", savedW + "px");
  $("#drawerGrip").addEventListener("mousedown", (e) => {
    e.preventDefault();
    const startX = e.clientX;
    const startW = $("#drawer").getBoundingClientRect().width;
    document.body.style.cursor = "col-resize";
    const move = (ev) => {
      const w = Math.max(320, Math.min(760, startW - (ev.clientX - startX)));
      document.body.style.setProperty("--drawer-w", w + "px");
    };
    const up = () => {
      document.removeEventListener("mousemove", move);
      document.removeEventListener("mouseup", up);
      document.body.style.cursor = "";
      localStorage.setItem("drawerW", String(Math.round($("#drawer").getBoundingClientRect().width)));
    };
    document.addEventListener("mousemove", move);
    document.addEventListener("mouseup", up);
  });

  $("#bAsk").onclick = () => toggleDrawer(true);
  $("#bCloseDrawer").onclick = () => toggleDrawer(false);
  const send = () => {
    const text = ta.value;
    if (!text.trim()) return;
    askHermes(text);
    ta.value = "";
    ta.style.height = "34px";
    ta.focus();
  };
  $("#bSend").onclick = send;
  ta.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      send();
    }
  });

  $("#bUndo").onclick = () => doUndo();
  $("#bRedo").onclick = () => doRedo();
  $("#bSave").onclick = () => saveDoc(false);
  $("#rCancel").onclick = () => $("#popReplace").classList.remove("show");
  $("#rAll").onclick = () => runReplace();
  $("#rFind").addEventListener("keydown", (e) => { if (e.key === "Enter") runReplace(); });
  $("#rRep").addEventListener("keydown", (e) => { if (e.key === "Enter") runReplace(); });
  $("#bMenu").onclick = (e) => { e.stopPropagation(); $("#menu").classList.toggle("show"); };
  document.addEventListener("click", () => $("#menu").classList.remove("show"));
  $("#menu").addEventListener("click", (e) => {
    const act = e.target.closest("button")?.dataset.act;
    if (!act) return;
    $("#menu").classList.remove("show");
    if (act === "open") $("#filepick").click();
    else if (act === "save") saveDoc(false);
    else if (act === "saveas") saveDoc(true);
    else if (act === "export-csv") location.href = "/api/export?" + params(0, 1) + "&format=csv";
    else if (act === "export-tsv") location.href = "/api/export?" + params(0, 1) + "&format=tsv";
    else if (act === "hideempty") { S.hideEmpty = !S.hideEmpty; applyVisibility(); }
    else if (act === "replace") openReplace();
    else if (act === "insert-row") structuralOp("insert-row");
    else if (act === "delete-rows") structuralOp("delete-rows");
    else if (act === "insert-col") structuralOp("insert-col");
    else if (act === "delete-col") structuralOp("delete-col");
    else if (act === "fill-down") fillSelection("down");
    else if (act === "fill-right") fillSelection("right");
    else if (act === "keys") toggleKeys();
    else if (act && act.startsWith("fmt-")) setFormat(act.slice(4));
  });

  $("#filepick").addEventListener("change", (e) => {
    if (e.target.files[0]) openFile(e.target.files[0]);
    e.target.value = "";
  });

  const sheet = $("#sheet");
  sheet.addEventListener("scroll", () => requestAnimationFrame(render), { passive: true });
  sheet.addEventListener("dragover", (e) => e.preventDefault());
  sheet.addEventListener("drop", (e) => {
    e.preventDefault();
    if (e.dataTransfer.files[0]) openFile(e.dataTransfer.files[0]);
  });

  $("#q").addEventListener("input", debounce(async () => { S.q = $("#q").value.trim(); await reload(); }, 280));

  $("#fxinput").addEventListener("keydown", async (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      await commitEdit(S.sel.r, S.sel.c, $("#fxinput").value);
      selectCell(S.sel.r + 1, S.sel.c);
    } else if (e.key === "Escape") {
      syncFx();
      $("#fxinput").blur();
    }
  });

  $("#fpSearch").addEventListener("input", debounce(renderFilterList, 120));
  $("#fpContains").addEventListener("keydown", async (e) => {
    if (e.key !== "Enter" || !S.filterState) return;
    e.preventDefault();
    const st = S.filterState;
    const v = $("#fpContains").value.trim();
    if (v) S.filters[st.name] = { op: "contains", v };
    else if (S.filters[st.name] && S.filters[st.name].op === "contains") delete S.filters[st.name];
    renderChips();
    await reload();
  });
  $("#fpApply").onclick = applyFilter;
  $("#fpReset").onclick = async () => {
    if (S.filterState) delete S.filters[S.filterState.name];
    $("#popFilter").classList.remove("show");
    renderChips();
    await reload();
  };
  $("#fpAsc").onclick = () => setSort("asc");
  $("#fpDesc").onclick = () => setSort("desc");
  document.querySelector("#popFilter .quick").addEventListener("click", (e) => {
    const q = e.target.dataset.q;
    if (!q || !S.filterState) return;
    const st = S.filterState;
    if (q === "all") { st.selected = new Set(st.vals.map((x) => String(x.v))); st.allOn = true; }
    if (q === "none") { st.selected = new Set(); st.allOn = false; }
    if (q === "inv") { st.vals.forEach((x) => { const k = String(x.v); st.selected.has(k) ? st.selected.delete(k) : st.selected.add(k); }); st.allOn = false; }
    renderFilterList();
  });

  document.addEventListener("mousedown", (e) => {
    if (!e.target.closest("#popFilter") && !e.target.closest("#head")) $("#popFilter").classList.remove("show");
    if (!e.target.closest("#popKeys") && !e.target.closest("#bMenu")) $("#popKeys").classList.remove("show");
  });

  document.addEventListener("keydown", onKey);
  document.addEventListener("copy", (e) => { /* оставляем системное поведение */ });
  bootDone();
}

function bootDone() {
  showFileName();
}

async function setSort(dir) {
  const c = S.filterCol;
  if (c === null) return;
  const name = S.cols[c].name;
  const only = S.sorts.length === 1 && S.sorts[0].col === name;
  S.sorts = (only && S.sorts[0].dir === dir) ? [] : [{ col: name, dir }];
  S.sort = { col: null, dir: "asc" };
  $("#popFilter").classList.remove("show");
  await reload();
  renderHead();
}

/* Shift+клик по заголовку: добавить колонку в сортировку или перевернуть её. */
async function toggleSort(i, dir) {
  const name = S.cols[i].name;
  const at = S.sorts.findIndex((s) => s.col === name);
  if (dir) {
    S.sorts = [{ col: name, dir }];
    S.sort = { col: null, dir: "asc" };
    await reload();
    renderHead();
    return;
  }
  if (at >= 0) {
    if (S.sorts[at].dir === "asc") S.sorts[at].dir = "desc";
    else S.sorts.splice(at, 1);
  } else {
    S.sorts.push({ col: name, dir: "asc" });
  }
  S.sort = { col: null, dir: "asc" };
  await reload();
  renderHead();
}

function applyVisibility() {
  if (!S.hideEmpty) { S.visible = null; }
  else {
    S.visible = S.cols.map((c, i) => i).filter((i) => (S.cols[i].nonnull || 0) > 0);
  }
  renderHead(); render();
}

async function checkHermes() {
  try {
    const j = await api("/api/hermes");
    S.hermes = j;
    const ask = document.getElementById("bAsk");
    if (ask) ask.style.display = j.ok ? "" : "none";
    const chip = document.querySelector(".dh .model");
    if (chip) {
      chip.textContent = j.ok ? "DeepSeek Flash" : "Hermes недоступен";
      chip.style.background = j.ok ? "" : "#fdecea";
      chip.style.color = j.ok ? "" : "#b3261e";
      chip.title = j.ok ? (j.path || "") : (j.error || "");
    }
    const home = document.getElementById("askHome");
    let warn = document.getElementById("hermesWarn");
    if (!j.ok && home) {
      if (!warn) {
        warn = document.createElement("div");
        warn.id = "hermesWarn";
        warn.className = "bubble bot";
        warn.style.borderColor = "#f3c2bd";
        warn.innerHTML = `<p style="color:#b3261e;margin:0 0 6px"><b>Hermes CLI не найден</b></p>
          <div class="meta">Приложение ищет <code>hermes</code> в PATH, затем в типовых местах
          (<code>~/.hermes/hermes-agent/.hermes/bin</code>, <code>/opt/homebrew/bin</code>, <code>~/.local/bin</code>).
          Поставьте Hermes или добавьте путь к бинарнику в PATH — панель заработает без перезапуска.</div>`;
        home.prepend(warn);
      }
    } else if (warn) {
      warn.remove();
    }
  } catch (e) { /* не критично */ }
}

function toggleDrawer(on) {
  document.body.classList.toggle("drawer-open", on);
  if (on) checkHermes();
  if (on) setTimeout(() => {
    const ta = $("#askText");
    ta.focus();
    ta.style.height = "auto";
    ta.style.height = Math.min(ta.scrollHeight, 220) + "px";
  }, 60);
}
function toggleKeys() {
  const p = $("#popKeys");
  p.classList.toggle("show");
  if (p.classList.contains("show")) {
    const r = $("#bMenu").getBoundingClientRect();
    p.style.position = "fixed";
    p.style.left = Math.max(8, r.right - 360) + "px";
    p.style.top = (r.bottom + 6) + "px";
  }
}

async function doUndo() {
  const res = await jpost("/api/undo", {});
  if (!res.changed) return;
  await refreshDirtyFlag();
  S.pages.clear();
  await reload();
  toast(res.changed && res.changed.count > 1 ? `Отменено: ${res.changed.count} ${cellsWord(res.changed.count)}` : "Отменено");
}
async function doRedo() {
  const res = await jpost("/api/redo", {});
  if (!res.changed) return;
  await refreshDirtyFlag();
  S.pages.clear();
  await reload();
  toast(res.changed && res.changed.count > 1 ? `Повторено: ${res.changed.count} ${cellsWord(res.changed.count)}` : "Повторено");
}

/* -------------------------------------------------------- клавиатура */
function onKey(e) {
  const meta = e.metaKey || e.ctrlKey;
  const tag = (e.target.tagName || "").toLowerCase();
  const inField = tag === "input" || tag === "textarea";

  if (meta && e.key === "/") { e.preventDefault(); toggleKeys(); return; }
  if (meta && e.key.toLowerCase() === "k") {
    e.preventDefault();
    if (S.hermes && S.hermes.ok) toggleDrawer(true);
    return;
  }
  if (meta && e.key.toLowerCase() === "f") { e.preventDefault(); $("#q").focus(); $("#q").select(); return; }
  if (meta && e.key.toLowerCase() === "s") { e.preventDefault(); saveDoc(e.shiftKey); return; }
  if (meta && e.key.toLowerCase() === "o") { e.preventDefault(); $("#filepick").click(); return; }
  if (meta && e.key.toLowerCase() === "z") { e.preventDefault(); e.shiftKey ? doRedo() : doUndo(); return; }
  if (e.key === "Escape") {
    $("#popKeys").classList.remove("show");
    $("#popFilter").classList.remove("show");
    if (inField && e.target.id !== "fxinput") e.target.blur();
    return;
  }
  if (inField) return;

  if (meta && e.key.toLowerCase() === "h") { e.preventDefault(); openReplace(); return; }
  if (meta && e.key.toLowerCase() === "d") { e.preventDefault(); fillSelection("down"); return; }
  if (meta && e.key.toLowerCase() === "r") { e.preventDefault(); fillSelection("right"); return; }
  if (meta && e.key.toLowerCase() === "c") { e.preventDefault(); copySelection(); return; }
  if (meta && e.key.toLowerCase() === "v") { e.preventDefault(); pasteAt(S.sel.r, S.sel.c); return; }
  if (meta && e.key.toLowerCase() === "a") {
    e.preventDefault();
    S.anchor = { r: 0, c: 0 };
    S.sel = { r: Math.max(0, S.total - 1), c: S.cols.length - 1 };
    render(); return;
  }

  const ctrlTab = e.ctrlKey && e.key === "Tab";
  if (ctrlTab) {
    e.preventDefault();
    const names = S.meta.sheets.map((s) => s.name);
    const i = names.indexOf(S.sheet);
    const next = names[(i + (e.shiftKey ? names.length - 1 : 1)) % names.length];
    setSheet(next);
    return;
  }

  if (e.key === "F2") { e.preventDefault(); startEdit(S.sel.r, S.sel.c); return; }
  if (e.key === "Enter") { e.preventDefault(); startEdit(S.sel.r, S.sel.c); return; }
  if (e.key === "Tab") {
    e.preventDefault();
    selectCell(S.sel.r, S.sel.c + (e.shiftKey ? -1 : 1), e.shiftKey ? true : false);
    return;
  }
  if (e.key === "Backspace" || e.key === "Delete") {
    e.preventDefault();
    commitEdit(S.sel.r, S.sel.c, "");
    return;
  }
  const step = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowRight: [0, 1], ArrowLeft: [0, -1] }[e.key];
  if (step) {
    e.preventDefault();
    if (meta) {
      if (e.key === "ArrowDown") return selectCell(S.total - 1, S.sel.c, e.shiftKey);
      if (e.key === "ArrowUp") return selectCell(0, S.sel.c, e.shiftKey);
      if (e.key === "ArrowRight") return selectCell(S.sel.r, S.cols.length - 1, e.shiftKey);
      if (e.key === "ArrowLeft") return selectCell(S.sel.r, 0, e.shiftKey);
    }
    if (e.shiftKey && !S.anchor) S.anchor = { r: S.sel.r, c: S.sel.c };
    if (!e.shiftKey) S.anchor = null;
    selectCell(S.sel.r + step[0], S.sel.c + step[1], e.shiftKey);
    return;
  }
  if (e.key === "PageDown") { e.preventDefault(); selectCell(S.sel.r + 20, S.sel.c, e.shiftKey); return; }
  if (e.key === "PageUp") { e.preventDefault(); selectCell(S.sel.r - 20, S.sel.c, e.shiftKey); return; }
  if (e.key === "Home") { e.preventDefault(); selectCell(meta ? 0 : S.sel.r, 0, e.shiftKey); return; }
  if (e.key === "End") { e.preventDefault(); selectCell(meta ? S.total - 1 : S.sel.r, S.cols.length - 1, e.shiftKey); return; }

  if (e.key.length === 1 && !meta) {
    e.preventDefault();
    startEdit(S.sel.r, S.sel.c, e.key);
  }
}

/* ------------------------------------------------------------- утилиты */
function debounce(fn, ms) {
  let t;
  return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); };
}
let toastTimer = null;
function toast(msg) {
  const t = $("#toast");
  t.textContent = msg;
  t.classList.add("on");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove("on"), 1800);
}

/* --------------------------------------------------------------- grid */
$("#sheet").addEventListener("mousedown", (e) => {
  const cell = e.target.closest(".c");
  if (!cell) return;
  const r = +cell.dataset.r, c = +cell.dataset.c;
  if (e.shiftKey && S.sel) { S.anchor = S.anchor || { r: S.sel.r, c: S.sel.c }; selectCell(r, c, true); }
  else { S.anchor = null; selectCell(r, c); }
});
$("#sheet").addEventListener("dblclick", (e) => {
  const cell = e.target.closest(".c");
  if (!cell) return;
  startEdit(+cell.dataset.r, +cell.dataset.c);
});

boot().catch((e) => {
  document.body.innerHTML = `<div style="padding:24px;font:14px -apple-system">Не удалось запустить: ${escapeHtml(String(e.message || e))}</div>`;
});