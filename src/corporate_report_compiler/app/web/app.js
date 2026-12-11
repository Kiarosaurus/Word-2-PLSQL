"use strict";

// Ventana de trabajo del compilador. Toda la lógica de reportes vive en Python
// (window.pywebview.api); aquí solo se muestra y se piden acciones.

const $ = (id) => document.getElementById(id);

function el(tag, attrs, ...children) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(attrs || {})) {
    if (value === undefined || value === null || value === false) continue;
    if (key.startsWith("on")) node.addEventListener(key.slice(2), value);
    else if (key === "class") node.className = value;
    else node.setAttribute(key, value === true ? "" : value);
  }
  for (const child of children.flat()) {
    if (child === undefined || child === null || child === false) continue;
    node.append(child instanceof Node ? child : String(child));
  }
  return node;
}

// Resalta únicamente la referencia al Page Item; conserva el texto circundante y el que se copia.
function pageItemParts(value, inCode = false) {
  const source = String(value ?? "");
  const pattern = /(?<![A-Z0-9_$#]):?P(?:\d+|XX)?_[A-Z][A-Z0-9_$#]*/gi;
  const parts = [];
  let start = 0;
  for (const match of source.matchAll(pattern)) {
    if (match.index > start) parts.push(source.slice(start, match.index));
    parts.push(el("span", { class: `page-item-ref${inCode ? " in-code" : ""}` }, match[0]));
    start = match.index + match[0].length;
  }
  if (start < source.length) parts.push(source.slice(start));
  return parts;
}

// Marcadores, binds, archivos, CONSULTA.COLUMNA y nombres indicados como tales.
const PROBLEM_CODE_PATTERN = new RegExp([
  /\{\{[^{}\n]+\}\}|`[^`\n]+`/.source,
  /(?<![A-Za-z0-9_$#]):[A-Za-z][\w$#]*/.source,
  /(?<![A-Za-z0-9_$#])[\w.-]+\.(?:sql|docx|rdf|xml)\b/.source,
  /(?<![A-Za-z0-9_$#])[\w.-]+\.report\.json\b/.source,
  /(?<![A-Za-z0-9_$#])[A-Z][A-Z0-9_$#]*(?:\.[A-Z][A-Z0-9_$#]*)+/.source,
  /(?<![A-Za-z0-9_$#])[A-Za-z][A-Za-z0-9]*_[A-Za-z0-9_$#]+/.source,
  /\b(?:[Cc]onsulta|[Tt]abla|[Cc]olumna|[Cc]ampo|[Aa]lias|[Pp]arámetro)\s+([A-Z][A-Z0-9_$#]*(?:\.[A-Z][A-Z0-9_$#]*)*)/.source,
  /\b(?:FIELD|COLUMN|GROUP|SUM|AVG|COUNT|KEEP|SELECT|JOIN|WHERE|FROM|CASE|WHEN|THEN|ELSE|END|OVER|PARTITION BY|ORDER BY|GROUP BY)\b/.source,
].join("|"), "g");

// Fragmentos de código dentro de los diagnósticos. Se conserva el texto circundante.
function problemCodeParts(value) {
  const source = String(value ?? "");
  const parts = [];
  let start = 0;
  for (const match of source.matchAll(PROBLEM_CODE_PATTERN)) {
    const name = match[1] || match[0];
    const at = match.index + (match[1] ? match[0].lastIndexOf(name) : 0);
    if (at > start) parts.push(source.slice(start, at));
    parts.push(el("code", { class: /^:?P(?:\d+|XX)?_[A-Z][A-Z0-9_$#]*$/i.test(name)
      ? "page-item-ref" : "problem-code-ref" }, name));
    start = at + name.length;
  }
  if (start < source.length) parts.push(source.slice(start));
  return parts;
}

const state = {
  projects: [],
  project: null,          // detalles del proyecto abierto
  exporting: false,       // «Exportar todos los packages» en curso: muestra su progreso
  validation: null,       // último resultado (validar o compilar)
  validating: false,
  failure: null,          // error al validar
  compiled: null,         // último resultado de Compilar (hasta que cambie un archivo)
  tab: "problems",
  sql: { path: null, saved: "", stamp: null, outside: false },
  open: new Set(),        // versiones con la lista de cambios desplegada
  review: null,           // revisión del SQL de todo el proyecto (sintaxis y coherencia con el Word)
  preview: { mode: "normal", shown: null, visibility: [], scroll: null, request: 0 }, // datos de ejemplo y reglas activadas
  markers: null,          // paleta de marcadores: catálogo del modo y columnas de cada consulta
  markersAt: null,
  live: { path: null, text: null, issues: [] },   // revisión del texto que se está escribiendo
};

class UserError extends Error {}

async function call(name, ...args) {
  const result = await window.pywebview.api[name](...args);
  if (result && result.error) throw new UserError(result.error);
  return result;
}

async function run(action) {
  try {
    return await action();
  } catch (error) {
    await ask({ title: "No se pudo completar", body: [el("p", {}, error.message || String(error))],
                buttons: [{ label: "Aceptar", value: true, primary: true }] });
    return undefined;
  }
}

// ------------------------------------------------------------------ diálogo, avisos y portapapeles
let closeModal = null;

// body puede ser una función que recibe finish: así un botón dentro del cuerpo también cierra el diálogo.
function ask({ title, body = [], buttons, dismiss = true }) {
  return new Promise((resolve) => {
    const finish = (value) => {
      $("modal").hidden = true;
      closeModal = null;
      resolve(value);
    };
    $("modal-title").textContent = title;
    $("modal-body").replaceChildren(...(typeof body === "function" ? body(finish) : body));
    $("modal-buttons").replaceChildren(...(buttons || []).map((button) => el("button", {
      class: [button.primary ? "primary" : "", button.danger ? "danger" : ""].join(" ").trim() || undefined,
      onclick: () => finish(button.value),
    }, button.label)));
    closeModal = dismiss ? () => finish(null) : null;
    $("modal").hidden = false;
    const focus = $("modal-body").querySelector("input") || $("modal-buttons").querySelector(".primary");
    if (focus) focus.focus();
  });
}

function busy(title, text) {
  ask({ title, body: [el("div", { class: "status" }, el("span", { class: "spinner" }), text)], buttons: [],
        dismiss: false });
  return () => { $("modal").hidden = true; closeModal = null; };
}

let toastTimer = null;
function toast(text) {
  $("toast").textContent = text;
  $("toast").hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { $("toast").hidden = true; }, 3200);
}

async function copyText(text, done = "Copiado.") {
  try {
    await navigator.clipboard.writeText(text);
  } catch {
    const area = el("textarea", {}, text);
    document.body.append(area);
    area.select();
    document.execCommand("copy");
    area.remove();
  }
  toast(done);
}

// Para buscar sin distinguir mayúsculas ni tildes: «credito» encuentra «CRÉDITO».
const plain = (text) => String(text).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
const plural = (count, one, many) => `${count} ${count === 1 ? one : many}`;
const seconds = (value) => `${String(value).replace(".", ",")} s`;

// ------------------------------------------------------------------ biblioteca
async function showLibrary() {
  if (!(await leaveSql()) || !(await leaveWord())) return;
  if (state.project && state.tab === "preview") await previewWindowMode(false);
  if (state.project) await call("close_project");
  state.project = null;
  state.tab = "problems";
  $("project").hidden = true;
  $("library").hidden = false;
  const data = await call("library");
  state.projects = data.projects;
  $("root").textContent = data.root;
  $("root").title = data.root;
  renderLibrary();
  $("filter").focus();
}

// Orden de la biblioteca (se recuerda): dentro de cada grupo; el ejemplo va siempre al final, aparte.
const SORTS = {
  page: byPage,
  name: (a, b) => (a.code || a.name).localeCompare(b.code || b.name, "es") || byPage(a, b),
  recent: (a, b) => (b.modified_ts || 0) - (a.modified_ts || 0) || byPage(a, b),
  state: (a, b) => STATE_ORDER.indexOf(a.state) - STATE_ORDER.indexOf(b.state) || byPage(a, b),
};
const STATE_ORDER = ["changed", "new", "valid"];       // primero lo que tiene trabajo pendiente
// El botón junto al orden lo invierte; dice el orden que hay ahora (normal, invertido).
const SORT_LABELS = {
  page: ["Página 1 → 9", "Página 9 → 1"],
  name: ["A → Z", "Z → A"],
  recent: ["Más recientes primero", "Más antiguos primero"],
  state: ["Pendientes primero", "Válidos primero"],
};
function sortReversed() {
  try { return localStorage.getItem("library.sortReverse") === "1"; } catch (error) { return false; }
}

function renderSortDirection() {
  const labels = SORT_LABELS[$("sort").value] || SORT_LABELS.page;
  const reversed = sortReversed();
  $("sort-dir").textContent = labels[reversed ? 1 : 0];
  $("sort-dir").title = `Cambiar a: ${labels[reversed ? 0 : 1]}`;
}

function renderLibrary() {
  const query = plain($("filter").value.trim());
  const order = SORTS[$("sort").value] || byPage;
  const sort = sortReversed() ? (a, b) => order(b, a) : order;
  const matches = state.projects.filter((item) => !query || plain(item.id).includes(query));
  const demo = matches.filter((item) => item.demo);
  const list = matches.filter((item) => !item.demo);
  const box = $("projects");
  box.replaceChildren();
  const last = localStorage.getItem("last");
  const recent = !query && state.projects.find((item) => item.id === last);
  if (recent) {
    box.append(el("div", { class: "group-title" }, "Último abierto"), projectItem(recent));
  }
  if (!list.length) {
    box.append(el("p", { class: "empty" }, state.projects.some((item) => !item.demo) ? "Ningún proyecto coincide." :
      "Todavía no hay proyectos. Cree uno desde un Word o abra el ejemplo."));
  }
  const groups = new Map();
  for (const item of list) {
    const group = item.group === "." ? "" : item.group;
    if (!groups.has(group)) groups.set(group, []);
    groups.get(group).push(item);
  }
  for (const [group, items] of [...groups].sort(([a], [b]) => (a === "" ? -1 : b === "" ? 1 : a.localeCompare(b)))) {
    box.append(el("div", { class: "group-title" }, group || "En la carpeta principal"));
    for (const item of items.sort(sort)) box.append(projectItem(item));
  }
  if (demo.length) {
    box.append(el("div", { class: "group-title demo" }, "Ejemplo de referencia"));
    for (const item of demo) box.append(projectItem(item));
  }
}

// «P31 EJ_MATERIALES Control de…»: la página en su columna, el código y la descripción tal como en la carpeta.
function projectTitle(item) {
  if (!item.standard) return [el("span", { class: "page-tag" }), el("span", { class: "report-code" }, item.name)];
  return [el("span", { class: "page-tag" }, item.page ? `P${item.page}` : ""),
          el("span", { class: "report-code" }, item.code),
          item.description ? el("span", { class: "desc" }, item.description) : null];
}

function projectItem(item) {
  const open = el("button", { class: `project-item${item.demo ? " demo" : ""}`, title: item.id,
                              onclick: () => run(() => openProject(item.id)) },
    el("span", { class: `dot ${item.state}` }),
    el("span", { class: "name" }, ...projectTitle(item), item.demo ? el("span", { class: "demo-tag" }, "Demo") : null),
    el("span", { class: "state" }, sentence(item.state_text) + "." + (item.modified ? ` Modificado el ${item.modified}.` : "")
      + (item.has_word ? "" : " Falta el Word.")),
    item.page_mismatch ? el("span", { class: "state mismatch" }, item.page_mismatch) : null);
  if (item.demo) return open;                       // el ejemplo se vuelve a crear solo: no se borra
  return el("div", { class: "project-row" }, open,
    el("button", { class: "row-delete", title: `Borrar ${item.name}`, "aria-label": `Borrar ${item.name}`,
                   onclick: () => run(() => deleteProject(item.id)) }, "Borrar"));
}

// Borrar un proyecto: dos confirmaciones (la segunda pide escribir el código del reporte).
async function deleteProject(id) {
  if (state.project?.id === id && state.project.demo) {
    // El botón está también en el ejemplo, para que se vea como en cualquier proyecto; pero no se borra.
    await ask({ title: "El ejemplo no se puede borrar",
                body: [el("p", {}, "Este es el proyecto de demostración: sirve de referencia y se vuelve a crear solo. "
                                   + "En tus proyectos, este botón los envía a la Papelera de reciclaje.")],
                buttons: [{ label: "Entendido", value: true, primary: true }] });
    return;
  }
  const info = await call("delete_info", id);
  const word = info.word || {};
  const first = await ask({
    title: "Borrar el proyecto",
    body: [
      el("p", {}, `Se borrará la carpeta «${info.name}» con todo lo que contiene: el Word, el SQL, los archivos ` +
        `generados y ${plural(info.versions, "versión guardada", "versiones guardadas")} ` +
        `(${plural(info.files, "archivo", "archivos")}, ${versionSize(info.size)}).`),
      el("p", { class: "muted" }, info.folder),
      word.open ? el("p", { class: "dt-warn" }, `${word.name} está abierto en Word: se cerrará` +
        (word.unsaved ? " sin guardar sus cambios." : ".")) : null,
      el("p", {}, "La carpeta va a la Papelera de reciclaje de Windows: se puede recuperar de ahí mientras no se vacíe."),
    ],
    buttons: [{ label: "Cancelar", value: null }, { label: "Sí, borrar…", value: true, danger: true }],
  });
  if (!first) return;
  const input = el("input", { type: "text", autocomplete: "off", spellcheck: "false", class: "confirm-code" });
  const second = ask({
    title: "Confirmar el borrado",
    body: [el("p", {}, "Para confirmar, escriba el código del reporte: ", el("strong", {}, info.code)), input],
    buttons: [{ label: "Cancelar", value: null }, { label: "Borrar el proyecto", value: true, danger: true }],
  });
  const confirm = $("modal-buttons").lastElementChild;
  confirm.classList.add("delete-project");
  confirm.disabled = true;
  input.addEventListener("input", () => { confirm.disabled = plain(input.value.trim()) !== plain(info.code); });
  input.addEventListener("keydown", (event) => { if (event.key === "Enter" && !confirm.disabled) confirm.click(); });
  if (!(await second)) return;

  const inside = state.project && state.project.id === id;
  if (inside && state.tab === "preview") await previewWindowMode(false);
  const done = busy("Borrar el proyecto", `Borrando «${info.name}»…`);
  let result;
  try {
    result = await call("delete_project", id, true);
  } finally { done(); }
  if (localStorage.getItem("last") === id) localStorage.removeItem("last");
  if (inside) {
    state.project = null;                           // ya no existe: volver sin preguntar por el Word ni el SQL
    state.sql = { path: null, saved: "", stamp: null, outside: false };
  }
  await showLibrary();
  toast(result.recycled ? `«${result.name}» se envió a la Papelera de reciclaje.` : `«${result.name}» se borró.`);
}

// Por número de página; los que no la tienen, al final; y después por código.
function byPage(a, b) {
  const pa = a.page ? Number(a.page) : Infinity;
  const pb = b.page ? Number(b.page) : Infinity;
  if (pa !== pb) return pa - pb;
  return (a.code || a.name).localeCompare(b.code || b.name, "es");
}

function sentence(text) {
  return text ? text.charAt(0).toUpperCase() + text.slice(1) : "";
}

// La hoja del reporte a escala: tamaño, orientación y área de impresión (márgenes).
function renderSheet(page) {
  const mark = $("p-sheet");
  const paper = mark.querySelector(".paper");
  paper.replaceChildren();
  if (!page) {
    mark.classList.add("sheet-pending");
    paper.style.width = "20px";
    paper.style.height = "26px";
    mark.title = "Formato de hoja pendiente";
    mark.setAttribute("aria-label", mark.title);
    return;
  }
  mark.classList.remove("sheet-pending");
  const scale = 32 / Math.max(page.w, page.h);
  paper.style.width = `${Math.round(page.w * scale)}px`;
  paper.style.height = `${Math.round(page.h * scale)}px`;
  const area = el("span", { class: "area" });
  area.style.left = `${page.ml * scale}px`;
  area.style.right = `${page.mr * scale}px`;
  area.style.top = `${page.mt * scale}px`;
  area.style.bottom = `${page.mb * scale}px`;
  paper.append(area);
  const size = page.name || `${Math.round(page.w)} × ${Math.round(page.h)} mm`;
  const label = page.name && page.name.length <= 5 ? page.name : "PDF";
  paper.append(el("span", { class: `sheet-size${label.length > 3 ? " long" : ""}` }, label));
  mark.title = `${size} ${page.landscape ? "horizontal" : "vertical"}; hoja de ${Math.round(page.w)} × ${Math.round(page.h)} mm; márgenes ${page.mt}, ${page.mb}, ${page.ml} y ${page.mr} mm`;
  mark.setAttribute("aria-label", mark.title);
}

// ------------------------------------------------------------------ proyecto
async function openProject(id) {
  if (!(await leaveSql()) || !(await leaveWord())) return;
  enterProject(await call("open_project", id));
}

function enterProject(details) {
  state.project = details;
  state.validation = null;
  state.failure = null;
  state.compiled = null;
  state.validating = true;
  state.sql = { path: null, saved: "", stamp: null, outside: false };
  state.open.clear();
  state.review = null;
  state.live = { path: null, text: null, issues: [] };
  const initialMode = localStorage.getItem("previewDefaultMode") || "normal";
  state.preview.mode = ["normal", "estres", "extremo"].includes(initialMode) ? initialMode : "normal";
  for (const button of document.querySelectorAll(".segmented button")) {
    button.classList.toggle("active", button.dataset.mode === state.preview.mode);
  }
  state.preview.shown = null;
  state.preview.visibility = [];
  state.preview.scroll = null;
  state.preview.request += 1;
  setPreviewBusy(false);
  $("preview-frame").onload = null;
  state.markers = null;
  state.markersAt = null;
  $("mk-list").replaceChildren();
  $("preview-frame").srcdoc = "";
  $("preview-state").textContent = "";
  localStorage.setItem("last", details.id);
  $("library").hidden = true;
  $("project").hidden = false;
  renderTitle(details);
  renderSheet(null);
  $("open-word").disabled = !details.docx;
  $("sql-text").value = "";
  $("marks").textContent = "";
  fillSqlFiles();
  renderStatus();
  renderProblems();
  renderVersions(details.versions);
  renderProjectTab();
  state.names = null;
  renderNames();
  run(refreshNames);
  selectTab("problems");
  run(() => call("validate"));
}

function renderTitle(details) {
  $("p-name").replaceChildren(...(details.standard && details.page ? [el("span", { class: "page-tag" }, `P${details.page}`)] : []),
    details.standard ? details.code : details.name);
  $("p-name").title = details.folder;
  $("p-desc").textContent = details.standard ? details.description : "";
  $("p-desc").hidden = !(details.standard && details.description);
  $("p-desc").title = details.description || "";
  $("p-desc").parentElement.classList.toggle("has-desc", !$("p-desc").hidden);
}

function selectTab(name) {
  const previous = state.tab;
  state.tab = name;
  for (const button of document.querySelectorAll(".tabs button")) {
    button.classList.toggle("active", button.dataset.tab === name);
  }
  for (const tab of ["problems", "sql", "preview", "markers", "versions", "project", "settings"]) $(`tab-${tab}`).hidden = tab !== name;
  if (name === "markers") run(() => loadMarkers());
  if (name === "sql" && !state.sql.path && state.project.sql.length) run(() => openSql(state.project.sql[0].path));
  if (name === "preview") run(() => loadPreview());
  if (previous !== name && (previous === "preview" || name === "preview")) {
    run(() => previewWindowMode(name === "preview"));
  }
  if (name === "project") run(loadAdmin);
  if (name === "settings") run(loadImages);
}

function renderStatus() {
  const box = $("status");
  box.className = "status";
  const word = state.project && state.project.docx_name;
  if (state.validating) {
    box.replaceChildren(el("span", { class: "spinner" }), el("span", { class: "summary" }, "Validando…"),
      el("span", { class: "detail" }, state.changed ? `cambió ${state.changed}` : ""));
    return;
  }
  if (state.failure) {
    box.classList.add("bad");
    box.replaceChildren(el("span", { class: "summary" }, state.failure));
    return;
  }
  const result = state.validation;
  if (!result) {
    box.replaceChildren(el("span", { class: "detail" }, "Sin validar todavía."));
    return;
  }
  if (result.page !== undefined) renderSheet(result.page);
  let summary;
  if (result.errors) {
    box.classList.add("bad");
    summary = plural(result.errors, "error", "errores") +
      (result.warnings ? ` y ${plural(result.warnings, "advertencia", "advertencias")}` : "");
  } else if (result.warnings) {
    box.classList.add("warn");
    summary = `Sin errores, ${plural(result.warnings, "advertencia", "advertencias")}`;
  } else {
    box.classList.add("ok");
    summary = "Sin errores";
  }
  const sqlErrors = state.review ? state.review.errors : 0;
  let detail = `${result.compiled !== undefined ? "Compilado" : "Validado"} a las ${result.at} en ${seconds(result.elapsed)}.`;
  if (sqlErrors) {
    detail = `El SQL tiene ${plural(sqlErrors, "error", "errores")}: Oracle lo rechazaría. ` + detail;
    if (!result.errors) { box.classList.remove("ok"); box.classList.add("warn"); }
  }
  if (word) detail += ` Se vuelve a validar al guardar ${word}.`;
  box.replaceChildren(el("span", { class: "summary" }, summary), el("span", { class: "detail" }, detail));
}

// Consulta o constante que el Word usa y el proyecto no tiene: se agregan con el mismo Word.
const SYNC_CODES = new Set(["LAYOUT-PROJECT-040", "LAYOUT-PROJECT-042"]);

async function syncProject() {
  if (!(await confirmWordSaved("agrega al proyecto"))) return;
  const result = await call("sync_project");
  if (!result.changed) {
    toast("El proyecto ya tiene todo lo que pide el Word.");
    return;
  }
  const body = result.lines.map((line) => el("p", {}, line));
  if (result.constants.length) {
    body.push(el("p", {}, `Escriba el texto real de ${result.constants.join(", ")} en "constants" del ` +
      ".report.json: hasta entonces valen su propio nombre."));
  }
  if (result.queries.length) {
    body.push(el("p", {}, `Complete el SQL de ${result.queries.join(", ")} en la pestaña SQL.`));
    refreshSqlList();
  }
  await ask({ title: "Proyecto actualizado", body, buttons: [{ label: "Aceptar", value: true, primary: true }] });
}

// ------------------------------------------------------------------ Word a la izquierda
// La ventana queda pegada al borde derecho y Word ocupa todo lo que queda a su izquierda.
function dockWanted() { return localStorage.getItem("dockWord") !== "0"; }
function previewExpandWanted() { return localStorage.getItem("previewMaximize") !== "0"; }

let previewWindowTask = Promise.resolve();
function previewWindowMode(expanded) {
  if (expanded && !previewExpandWanted()) return Promise.resolve({expanded: false, docked: state.docked});
  const docked = state.docked;
  previewWindowTask = previewWindowTask.catch(() => {}).then(async () => {
    const result = await call("preview_window_mode", expanded, docked);
    state.docked = Boolean(result.docked);
    return result;
  });
  return previewWindowTask;
}

async function dockWord(wait = 0, quiet = true) {
  try {
    const result = await call("word_dock", wait);
    state.docked = Boolean(result.docked);
    if (state.docked && state.tab === "preview") await previewWindowMode(true);
    if (!quiet && !result.docked) toast("Abra el Word del proyecto («Abrir Word») para acomodarlo.");
  } catch (error) {
    if (!quiet) throw error;
  }
}

// La corrección en palabras: «agregue {{TABLE_HEADER_REPEAT:Q}} justo antes de «A»» en lugar de «cambie A por {{TABLE_HEADER_REPEAT:Q}}A».
function fixSentence(item) {
  const text = item.change || `cambie ${item.written} por ${item.fix}`;
  return text.charAt(0).toUpperCase() + text.slice(1);
}

function diagnosticCodeBlock(code) {
  const block = el("pre", { class: "diagnostic-code" });
  block.innerHTML = highlightSql(String(code)).slice(0, -1); // highlightSql agrega un salto final para el editor.
  return block;
}

function issueMessageParts(item) {
  if (!["LAYOUT-REPORTS-020", "LAYOUT-REPORTS-021"].includes(item.code) || !item.detail?.code) {
    return item.message;
  }
  const normalized = item.detail.code.trim().replace(/\s+/g, " ");
  const limit = item.code === "LAYOUT-REPORTS-020" ? 400 : 300;
  const excerpt = normalized.slice(0, limit) + (normalized.length > limit ? " …" : "");
  if (!item.message.endsWith(excerpt)) return item.message;
  return item.message.slice(0, -excerpt.length).replace(/:\s*$/, ".");
}

function issueCard(item) {
  const error = item.severity === "ERROR";
  const card = el("article", { class: `issue ${error ? "error" : "warning"}` },
    el("div", { class: "head" }, el("span", { class: "sev" }, error ? "Error" : "Advertencia"), el("code", {}, item.code)),
    el("p", { class: "msg" }, problemCodeParts(issueMessageParts(item))));
  if (item.fix) {
    card.append(el("p", { class: "solution" }, el("b", {}, "Qué hacer: "), problemCodeParts(fixSentence(item)), "."),
      el("p", { class: "before-after" },
        el("span", { class: "label" }, "Antes"), el("span", { class: "mark" }, problemCodeParts(item.written)),
        el("span", { class: "label" }, "Después"), el("span", { class: "mark fixed" }, problemCodeParts(item.fix))));
  } else if (item.suggestion) {
    card.append(el("p", { class: "solution" }, el("b", {}, "Solución: "), problemCodeParts(item.suggestion)));
  }
  const where = el("div", { class: "where" });
  if (item.file) {
    where.append(el("button", { class: "link", onclick: () => run(() => openSql(item.file, true)) },
      `Abrir ${item.file}`));
  } else if (item.where) {
    where.append(el("span", {}, item.where));
  } else if (item.location) {
    where.append(el("span", {}, item.location.split(/[\\/]/).pop()));
  }
  if (DBLINK_CODES.has(item.code)) where.append(...dblinkButtons(item));
  if (item.code === "LAYOUT-REPORTS-016") {
    where.append(el("button", { class: "link", onclick: () => selectTab("project") }, "Ir a Tablas y funciones"));
  }
  if (SYNC_CODES.has(item.code)) {
    where.append(el("button", { title: "Crea lo que falta en el proyecto",
      onclick: () => run(syncProject) }, "Agregar al proyecto lo que pide el Word"));
  }
  if (item.origin && item.origin.part && state.project && state.project.docx) {
    where.append(el("button", { class: "link", title: "Selecciona el lugar en el Word abierto",
      onclick: () => run(async () => {
        const result = await call("word_go", item.origin);
        if (dockWanted() && !state.docked) await dockWord();     // la primera vez: Word a la izquierda
        if (result && result.found === "approx") {
          toast("Lugar aproximado: el Word cambió desde la última validación. Guarde (Ctrl+S) para actualizar la lista.");
        }
      }) }, "Ir al lugar en Word"));
  }
  const text = item.origin && item.origin.text;
  if (text && !item.fix) {
    where.append(el("button", { class: "link", title: "Para buscarlo en Word con Ctrl+B",
      onclick: () => copyText(text.replace(/\.\.\.$/, ""), "Texto copiado: búsquelo en Word con Ctrl+B.") },
      "Copiar el texto"));
  }
  if (item.detail) {
    where.append(el("button", { class: "link", title: "Código, referencias resueltas, reglas que ya aplica la tabla y opciones",
      onclick: () => run(() => showDetail(item)) }, "Ver detalle"));
  }
  if (item.fix) {
    where.append(el("button", { class: "link", onclick: () => copyText(item.written, "Marcador copiado: búsquelo en Word con Ctrl+B.") },
      "Copiar el marcador"),
      el("button", { class: "link", onclick: () => copyText(item.fix, "Corrección copiada.") }, "Copiar la corrección"));
  }
  if (where.childNodes.length) card.append(where);
  return card;
}

// Detalle de los disparadores del RDF: primero el efecto y las opciones; después las referencias y el código.
async function showDetail(item) {
  const detail = item.detail;
  const section = (title, ...content) => [el("h4", { class: "dt-title" }, title), ...content];
  const list = (items) => el("ul", {}, items.map((text) => el("li", {}, problemCodeParts(text))));
  const references = detail.references.length
    ? detail.references.map((ref) => el("div", { class: "dt-ref", style: `margin-left: ${ref.depth * 14}px` },
        problemCodeParts(`:${ref.name}`), " ", problemCodeParts(ref.text),
        ref.code ? el("details", { class: "dt-formula" },
          el("summary", {}, `Ver cálculo de :${ref.name}`), diagnosticCodeBlock(ref.code)) : null))
    : [el("p", {}, "No usa referencias :X.")];
  const reason = el("input", { type: "text", placeholder: "Ej.: ya corregí el Word; este caso no ocurre" });
  const scope = { constante: "valores comunes a todo el reporte", total: "un total de la consulta",
    grupo: "datos de cada grupo", fila: "datos de cada fila", "no determinado": "referencias que requieren revisión" };
  const placeTitle = item.code === "LAYOUT-REPORTS-021" ? "Dónde aparece en el Word" : "Reglas actuales del Word";
  const body = [
    el("p", { class: "dt-meta" }, el("b", {}, problemCodeParts(detail.object)),
      detail.query === "—" ? "" : [" · consulta ", el("code", { class: "problem-code-ref" }, detail.query)],
      detail.group === "—" ? "" : [" · grupo ", el("code", { class: "problem-code-ref" }, detail.group)]),
    el("p", { class: "dt-meta" }, `La condición depende de ${scope[detail.scope] || detail.scope_text}.`),
    detail.previous_review ? el("p", { class: "dt-warn" },
      "Este aviso se había marcado como revisado, pero el disparador cambió en el RDF.") : null,
    ...section("Qué ocurre en este reporte", el("p", {}, problemCodeParts(detail.ignored))),
    ...section("Qué puede hacer", list(detail.options.slice(0, -1))),
    ...section(placeTitle, list(detail.applied)),
    ...section("Datos que usa la condición", ...references,
      detail.externals.length ? el("p", {}, "Funciones de la base: ", el("code", {}, detail.externals.join(", "))) : null),
    ...section("Código original del RDF", diagnosticCodeBlock(detail.code)),
    el("p", { class: "dt-review-help" }, problemCodeParts(detail.options.at(-1))),
    el("label", {}, "¿Por qué lo marca como revisado?"), reason,
  ].filter(Boolean);
  const name = detail.review_name || detail.object.split(" ").pop();
  for (;;) {
    const pending = ask({ title: `Disparador ${name} del RDF`, body, buttons: [
      { label: "Cerrar", value: null },
      { label: "Copiar el detalle", value: "copy" },
      { label: "Marcar revisado", value: "review", primary: true },
    ] });
    $("modal-body").parentElement.scrollTop = 0;      // ask() enfoca el motivo, al final: se lee desde arriba
    const choice = await pending;
    if (choice === "copy") {
      await copyText(item.detail_text || detail.code, "Detalle copiado.");
      continue;
    }
    if (choice !== "review") return;
    if (!reason.value.trim()) {
      toast("Escriba el motivo: queda en el .report.json junto a la huella del disparador.");
      continue;
    }
    const result = await call("review_trigger", name, detail.fingerprint, reason.value.trim());
    toast(result.changed
      ? `${name} marcado revisado. Si el RDF cambia, el aviso vuelve.`
      : `${name} ya estaba revisado con ese motivo.`);
    return;
  }
}

function compiledNotice(result) {
  if (!result.compiled) {
    return el("div", { class: "notice bad" }, el("h3", {}, "No se compiló"),
      "Corrija los errores de abajo y vuelva a compilar. No se generó una nueva salida.");
  }
  // Compiló, pero hay algo que hará fallar el reporte o que todavía es provisional: aviso amarillo.
  const sqlErrors = state.review ? state.review.errors : 0;
  let title = `Compilado sin errores (${seconds(result.elapsed)})`;
  let caution = null;
  if (result.accepted_sql) {
    title = "Compilado con errores del SQL aceptados";
    caution = "Se compiló de todos modos: revise abajo las advertencias SQL-REV antes de instalar. " +
      "Si el Word usa una columna que la consulta no devuelve, el reporte fallará en APEX.";
  } else if (sqlErrors) {
    title = `Compilado, pero el SQL tiene ${plural(sqlErrors, "error", "errores")}`;
    caution = "Oracle lo rechazará al instalar o al generar el reporte: vea «Revisión del SQL» abajo.";
  } else if (result.pending) {
    title = "Compilado, pero el SQL o las constantes son provisionales";
    caution = "El package consultaría la tabla de ejemplo o imprimiría textos provisionales: vea las advertencias de abajo.";
  }
  const version = result.version && result.version.valid
    ? `La versión guardada del ${result.version.label} quedó marcada como válida.`
    : null;
  const steps = el("div", { class: "apx-summary" }, "…");
  fillStepsSummary(steps);
  return el("div", { class: `notice ${caution ? "warn" : "ok"}` },
    el("h3", {}, title),
    caution ? el("div", {}, caution) : null,
    version ? el("div", {}, version) : null,
    result.version_warning ? el("div", {}, result.version_warning) : null,
    steps,
    el("ul", {}, result.artifacts.map((path) => el("li", { class: "code" }, path))),
    el("div", { class: "buttons" },
      el("button", { class: "primary", onclick: () => run(showApexSteps) }, "Paso a paso para APEX"),
      el("button", { onclick: () => run(copyProcess) }, "Copiar el proceso APEX"),
      el("button", { onclick: () => run(() => call("open_folder")) }, "Abrir la carpeta")));
}

function renderProblems() {
  const box = $("tab-problems");
  box.replaceChildren();
  const result = state.validation;
  const count = $("count");
  count.className = "count";
  count.textContent = "";
  if (state.compiled) box.append(compiledNotice(state.compiled));
  if (!result) {
    box.append(el("p", { class: "muted" }, state.failure || "Validando el proyecto…"));
    return;
  }
  if (result.errors) { count.textContent = result.errors; count.classList.add("bad"); }
  else if (result.warnings) { count.textContent = result.warnings; count.classList.add("warn"); }
  if (!result.items.length) {
    const sqlErrors = state.review && state.review.errors;
    box.append(sqlErrors
      ? el("div", { class: "clean partial" }, el("strong", {}, "El Word está bien"),
          "Falta corregir el SQL (abajo): Oracle lo rechazaría al instalar el package.")
      : el("div", { class: "clean" }, el("strong", {}, "Sin problemas"), "El Word y el SQL están listos para compilar."));
  }
  const fixes = result.items.filter((item) => item.fix).length;
  if (fixes > 1) {
    box.append(el("div", { class: "fix-all" }, el("span", {}, `${fixes} problemas tienen una corrección inequívoca.`),
      el("button", { onclick: () => run(() => applyAllFixes(fixes)) }, "Aplicar todas al Word")));
  }
  for (const item of result.items) box.append(issueCard(item));
  renderReview(box);
  renderSqlProblems();
}

// Revisión del SQL (aparte del compilador: ayuda, nunca impide compilar).
function reviewCard(path, issue) {
  const error = issue.severity === "error";
  const card = el("article", { class: `issue ${error ? "error" : "warning"}` },
    el("div", { class: "head" }, el("span", { class: "sev" }, error ? "Error de SQL" : "Aviso de SQL"),
      el("code", {}, issue.code)),
    el("p", { class: "msg" }, problemCodeParts(issue.message)));
  if (issue.suggestion) card.append(el("p", { class: "solution" }, el("b", {}, "Sugerencia: "), problemCodeParts(issue.suggestion)));
  if (path !== null) {
    card.append(el("div", { class: "where" }, el("button", { class: "link",
      onclick: () => run(() => goToIssue(path, issue)) }, `${path.split("/").pop()}, línea ${issue.line}`)));
  } else {
    card.style.cursor = "pointer";
    card.addEventListener("click", () => selectRange(issue));
  }
  return card;
}

function renderReview(box) {
  const review = state.review;
  if (!review) return;
  const count = review.errors + review.warnings;
  box.append(el("div", { class: "review-head" }, "Revisión del SQL",
    el("span", {}, count ? plural(count, "observación", "observaciones") : "sin observaciones")));
  if (!review.available) {
    box.append(el("p", { class: "sql-review-state" }, "La revisión de sintaxis no está disponible en este equipo " +
      "(falta sqlfluff): vuelva a abrir con «Abrir compilador.bat» para instalarla. Mientras tanto solo se " +
      "revisa la coherencia con el Word."));
  }
  if (review.coherence === "none") {
    box.append(el("p", { class: "sql-review-state" }, "No se revisó la coherencia con el Word porque la plantilla " +
      "tiene errores: corríjalos y se revisará. La sintaxis sí se revisó."));
  } else if (review.coherence === "stale") {
    box.append(el("p", { class: "sql-review-state" }, "La coherencia con el Word se revisó contra la última " +
      "validación correcta: la plantilla tiene errores ahora."));
  }
  if (review.failed) {
    box.append(el("p", { class: "sql-review-state" }, review.failed));
  }
  for (const file of review.files) for (const issue of file.issues) box.append(reviewCard(file.path, issue));
}

async function goToIssue(path, issue) {
  await openSql(path, true);
  if (state.sql.path === path) selectRange(issue);
}

// Selecciona en el editor el lugar de una observación y lo deja a la vista.
function selectRange(issue) {
  const area = sqlText();
  const lines = area.value.split("\n");
  let start = 0;
  for (let index = 0; index < issue.line - 1 && index < lines.length; index += 1) start += lines[index].length + 1;
  start += Math.max(0, issue.column - 1);
  area.focus();
  area.setSelectionRange(start, Math.min(area.value.length, start + Math.max(1, issue.length)));
  const lineHeight = parseFloat(getComputedStyle(area).lineHeight) || 18.75;
  area.scrollTop = Math.max(0, (issue.line - 1) * lineHeight - area.clientHeight / 3);
  syncScroll();
}

function renderProjectTab() {
  const project = state.project;
  $("p-folder").textContent = project.folder;
  $("p-docx").textContent = project.docx || "No se encontró el Word del proyecto.";
  $("p-code").textContent = project.code;
  $("p-description").value = project.standard ? project.description : "";
  $("p-items-page").textContent = project.items_page
    ? `La página sale de los Page Items del proyecto (P${project.items_page}_…). Se cambia abajo, en Page Items.`
    : "Los Page Items todavía no tienen número de página (PXX_…): la carpeta va sin página hasta que lo tengan.";
  updateNamePreview();
  if (state.tab === "project") run(loadAdmin);
}

let namePreviewTimer = null;
function updateNamePreview() {
  clearTimeout(namePreviewTimer);
  namePreviewTimer = setTimeout(() => run(async () => {
    if (!state.project) return;
    const { name } = await call("project_name", $("p-description").value);
    const same = name === state.project.name;
    $("p-new-name").textContent = same ? "La carpeta ya tiene este nombre." : `La carpeta pasará a llamarse «${name}».`;
    $("p-rename").disabled = same;
  }), 150);
}

async function renameProject() {
  if (!(await leaveSql())) return;
  const word = await wordMustClose("Para cambiar el nombre de la carpeta Word debe soltar el archivo");
  if (!word) return;
  const done = busy("Cambiar el nombre", "Cambiando el nombre de la carpeta…");
  let result;
  try {
    result = await call("rename_project", $("p-description").value, word.close, word.save);
  } finally { done(); }
  if (!result.renamed) return;
  state.project = Object.assign(state.project, result.details);
  localStorage.setItem("last", result.details.id);
  renderTitle(result.details);
  renderProjectTab();
  run(() => call("validate"));                     // la vista previa y la revisión del SQL vuelven a empezar
  toast(`Carpeta renombrada: ${result.details.name}.` + (result.reopen ? " Abriendo el Word otra vez…" : ""));
}

async function compileProject() {
  if (!(await leaveSql())) return;
  if (!(await confirmWordSaved("compila"))) return;
  const button = $("compile");
  button.disabled = true;
  button.textContent = "Compilando…";
  try {
    let result = await call("compile", false);
    if (!result.compiled && result.sql_blocked && await acceptSqlErrors(result)) {
      button.textContent = "Compilando…";
      result = await call("compile", true);
    }
    state.compiled = result;
    state.validation = result;
    state.failure = null;
    state.validating = false;
    selectTab("problems");
    renderStatus();
    renderProblems();
    renderVersions((await call("versions")).versions);
  } finally {
    button.disabled = false;
    button.textContent = "Compilar";
  }
}

// Lo único que detiene la compilación es la coherencia del SQL con el Word. La revisión no ejecuta la
// consulta y puede equivocarse (una vista, una columna que agrega un sinónimo): la persona decide.
async function acceptSqlErrors(result) {
  const errors = result.items.filter((item) => item.severity === "ERROR");
  const choice = await ask({
    title: "El SQL no coincide con el Word",
    body: [
      el("p", {}, `La revisión encontró ${plural(errors.length, "error", "errores")} en el SQL:`),
      el("ul", {}, errors.slice(0, 5).map((item) =>
        el("li", {}, `${item.location ? item.location + ": " : ""}${item.message}`))),
      el("p", {}, "Si el SQL es correcto, puede compilar de todos modos: los errores quedan como advertencias " +
        "y la versión no cuenta como válida. Si no, cancele y corríjalo."),
    ],
    buttons: [{ label: "Cancelar", value: null },
              { label: "Compilar de todos modos", value: "accept", danger: true }],
  });
  return choice === "accept";
}

async function copyProcess() {
  const { text } = await call("process_text");
  await copyText(text, "Proceso APEX copiado: péguelo en el proceso de la página.");
}

// ------------------------------------------------------------------ exportar todos los packages
// Primero se revisan todos los proyectos (con progreso); el aviso dice cuáles no entrarían y deja abrir
// cualquiera. Solo con «Aceptar» se elige dónde guardar el .sql.
function exportProgress(event) {
  if (!state.exporting) return;
  const text = event.done < event.total
    ? `Revisando ${event.done + 1} de ${event.total}: ${event.name}`
    : "Preparando la lista…";
  if (!$("export-status")) {
    ask({ title: "Exportar todos los packages", dismiss: false, buttons: [],
          body: [el("div", { class: "status" }, el("span", { class: "spinner" }), el("span", { id: "export-status" }, text))] });
  } else {
    $("export-status").textContent = text;
  }
}

async function exportPackages() {
  state.exporting = true;
  let result;
  try {
    result = await call("check_exports");
  } finally {
    state.exporting = false;
    if ($("export-status")) { $("modal").hidden = true; closeModal = null; }
  }
  const count = result.exported.length;
  const row = (item, detail, finish) => el("li", { class: "export-row" },
    el("div", {}, el("strong", {}, item.name), el("p", { class: "muted" }, detail)),
    el("button", { onclick: () => finish({ open: item.id }), title: "Cerrar este aviso y abrir el proyecto" }, "Abrir"));
  const lead = !result.total
    ? "Todavía no hay proyectos para exportar (la demo no se incluye)."
    : !count ? `Ninguno de los ${plural(result.total, "proyecto", "proyectos")} compila sin errores: no hay nada que exportar.`
    : result.failed.length
      ? `Se exportarían ${count} de ${plural(result.total, "proyecto", "proyectos")}. Los demás no se imprimirían: ábralos para corregirlos o acepte para exportar solo los que están bien.`
      : `Los ${plural(result.total, "proyecto", "proyectos")} compilan sin errores: se exportarán todos.`;
  const choice = await ask({
    title: "Exportar todos los packages",
    body: (finish) => [
      el("p", {}, lead),
      el("p", { class: "muted" }, `Revisados en ${seconds(result.elapsed)}, sin cambiar los archivos de los proyectos.`),
      result.failed.length ? el("h3", {}, `No se exportarán (${result.failed.length})`) : null,
      result.failed.length ? el("ul", { class: "export-list" }, ...result.failed.map((item) => row(item, item.reason, finish))) : null,
      count ? el("details", { open: result.failed.length ? undefined : "" },
        el("summary", {}, `Se exportarán (${count})`),
        el("ul", { class: "export-list" }, ...result.exported.map((item) => row(item, `Package ${item.package}`, finish)))) : null,
    ].filter(Boolean),
    buttons: [{ label: "Cancelar", value: null },
              ...(count ? [{ label: `Aceptar y guardar ${plural(count, "package", "packages")}…`, value: { save: true }, primary: true }] : [])],
  });
  if (choice && choice.open) { await goToProject(choice.open); return; }
  if (!choice || !choice.save) return;

  const key = "fileDialog.export.directory";
  let directory = null;
  try { directory = localStorage.getItem(key); } catch (error) { /* sin almacenamiento */ }
  const saved = await call("save_exports", directory);
  if (saved.cancelled) return;
  try { localStorage.setItem(key, saved.directory); } catch (error) { /* sin almacenamiento */ }
  const next = await ask({
    title: "Packages exportados",
    body: [el("p", {}, `Se ${saved.count === 1 ? "guardó" : "guardaron"} ${plural(saved.count, "package", "packages")} en un solo archivo:`),
           el("p", { class: "muted" }, saved.path),
           el("p", {}, "Ejecútelo en SQL Workshop > SQL Scripts. Al final trae una consulta para comprobar que todos quedaron VALID.")],
    buttons: [{ label: "Mostrar el archivo", value: true }, { label: "Cerrar", value: null, primary: true }],
  });
  if (next) await call("show_export");
}

// Abre otro proyecto con los mismos avisos que volver a Proyectos (SQL sin guardar, Word abierto).
async function goToProject(id) {
  if (state.project && state.project.id === id) { selectTab("problems"); return; }
  await showLibrary();
  if (!state.project) await openProject(id);
}

// ------------------------------------------------------------------ avisos desde Python
window.app = {
  receive(event) {
    if (event.type === "closing") { run(() => confirmClose(event)); return; }
    if (event.type === "export-progress") { exportProgress(event); return; }
    if (!state.project || (event.project && event.project !== state.project.id)) return;
    if (event.type === "validating") {
      state.validating = true;
      renderStatus();
    } else if (event.type === "validated") {
      state.validating = false;
      state.failure = null;
      state.changed = null;
      state.validation = event.result;
      renderStatus();
      renderProblems();
      run(refreshNames);
      if (state.tab === "preview") run(() => loadPreview(true));
    } else if (event.type === "review-failed") {
      // La revisión anterior ya no es actual: se avisa en su cabecera en lugar de mostrarla como vigente.
      state.review = { errors: 0, warnings: 0, available: true, files: [], failed: event.message };
      renderStatus();
      renderProblems();
    } else if (event.type === "reviewed") {
      state.review = event.result;
      renderStatus();
      renderProblems();
      if (!sqlDirty()) showLiveIssues(currentReviewIssues());
    } else if (event.type === "changed") {
      state.compiled = null;
      state.changed = event.files.map((path) => path.split("/").pop()).join(", ");
      if (state.sql.path && event.files.includes(state.sql.path)) sqlChangedOutside();
      if (event.files.some((path) => path.endsWith(".sql"))) {
        refreshSqlList();
        // Las consultas y columnas de Insertar se leen de los .sql: se rehacen al editarlos o agregarlos.
        state.markersAt = null;
        if (state.tab === "markers") run(() => loadMarkers(true));
        if (state.tab === "project") run(loadAdmin);
      }
      const news = [
        ...(event.registered || []).map((item) => `consulta ${item.name} (${item.file})`),
        ...(event.filters || []).map((item) => `filtro :${item.name} (Page Item ${item.item})`),
      ];
      if (news.length) toast(`Agregado al proyecto: ${news.join(", ")}.`);
      renderStatus();
    } else if (event.type === "error") {
      state.validating = false;
      state.failure = event.message;
      renderStatus();
      renderProblems();
    }
  },
};

// ------------------------------------------------------------------ marcadores e inserción en Word
const MARKER_ORDER = ["valor", "total", "fila", "grupo", "página", "sistema", "región", "visibilidad", "columnas"];
// Nombre que se muestra cuando el interno se presta a confusión («columnas» no son las del SQL).
const CATEGORY_LABEL = { "columnas": "Tablas lado a lado" };
const MARKER_FORMATS = {
  number: [["999,990", "Entero · 1,234"], ["999,990.00", "Dos decimales · 1,234.50"],
           ["999,990.000", "Tres decimales · 1,234.500"], ["TM9", "Sin ceros adicionales"]],
  date: [["DD/MM/YYYY", "Día/mes/año · 05/12/2026"], ["YYYY-MM-DD", "ISO · 2026-12-05"],
         ["DD-MON-YYYY", "Mes abreviado · 05-DIC-2026"], ["DD/MM/YY", "Año corto · 05/12/26"]],
  datetime: [["DD/MM/YYYY HH24:MI", "Fecha y hora · 05/12/2026 09:30"],
             ["DD/MM/YYYY HH24:MI:SS", "Con segundos · 05/12/2026 09:30:00"],
             ["YYYY-MM-DD HH24:MI", "ISO · 2026-12-05 09:30"]],
};

function updateMarkerFormat(changeType = false) {
  const type = $("mk-format-type").value;
  const choice = $("mk-format-choice");
  const options = MARKER_FORMATS[type] || [];
  const keep = changeType ? "" : choice.value;
  choice.replaceChildren(el("option", { value: "" }, "Elija un formato"),
    ...options.map(([mask, label]) => el("option", { value: mask }, label)));
  choice.value = options.some(([mask]) => mask === keep) ? keep : "";
  $("mk-format-choice-label").hidden = !options.length;
  $("mk-custom-label").hidden = type !== "custom";
  $("mk-mask").value = type === "custom" ? $("mk-custom-mask").value.trim() : choice.value;
  renderMarkers();
}

async function loadMarkers(force = false) {
  const at = state.validation ? state.validation.at : "";
  if (!force && state.markers && state.markersAt === at) return;
  state.markers = await call("marker_palette");
  state.markersAt = at;
  const queries = Object.keys(state.markers.queries);
  const select = $("mk-query");
  const keep = select.value;
  select.replaceChildren(...queries.map((name) => el("option", { value: name }, name)));
  if (queries.includes(keep)) select.value = keep;
  select.disabled = !queries.length;
  fillMarkerColumns();
  renderMarkers();
}

const CALC_LABELS = { formula: "columna calculada", total: "total con nombre", report: "dato del reporte" };

function fillMarkerColumns() {
  const query = $("mk-query").value;
  const all = (state.markers && state.markers.queries[query]) || [];
  const calculated = (state.markers && state.markers.calculated) || {};
  const aliases = (state.markers && state.markers.aliases) || {};
  for (const [id, empty] of [["mk-column", null], ["mk-group", "Sin grupo"]]) {
    const select = $(id);
    const keep = select.value;
    // Se agrupa por columnas del SELECT; los cálculos (y las fórmulas y totales de Reports) se insertan como valores.
    const columns = id === "mk-group"
      ? all.filter((name) => !calculated[`${query}.${name}`] && !(aliases[`${query}.${name}`] && !aliases[`${query}.${name}`].group))
      : all;
    const options = columns.map((name) => {
      const kind = calculated[`${query}.${name}`];
      const alias = aliases[`${query}.${name}`];
      return el("option", { value: name },
        kind ? `${name} (${CALC_LABELS[kind]})` : alias ? `${name} (en Reports: ${alias.reports})` : name);
    });
    if (empty) options.unshift(el("option", { value: "" }, empty));
    select.replaceChildren(...options);
    if (columns.includes(keep)) select.value = keep;
    select.disabled = !columns.length;
  }
  $("mk-block").disabled = !all.length || query === "REPORTE";   // REPORTE no es una consulta: no arma tablas
}

// Lo que se insertará con la consulta, columna y formato elegidos (el servidor arma el definitivo).
function markerPreview(spec) {
  const query = $("mk-query").value, column = $("mk-column").value, mask = $("mk-mask").value.trim();
  const pair = query && column ? `${query}.${column}` : "";
  const name = { none: null, query, qualified: pair, name: pair }[spec.argument];   // undefined: se completa a mano
  if (name === undefined || spec.grammar === "directive") return { text: spec.example, ready: true };
  if (name === "") return { text: spec.example, ready: false };
  if (spec.grammar === "variant") return { text: spec.example.replace("CONSULTA.COLUMNA", name), ready: true };
  const format = spec.mask === "no" ? "" : mask ? `|${mask}` : spec.mask === "required" ? "|Rótulo:" : "";
  return { text: `{{${spec.kind}${name === null ? "" : `:${name}`}${format}}}`, ready: true };
}

function renderMarkers() {
  const box = $("mk-list");
  box.replaceChildren();
  if (!state.markers) return;
  const byCategory = new Map();
  for (const spec of state.markers.catalog) {
    if (!byCategory.has(spec.category)) byCategory.set(spec.category, []);
    byCategory.get(spec.category).push(spec);
  }
  const order = [...byCategory.keys()].sort((a, b) => (MARKER_ORDER.indexOf(a) + 99) % 99 - (MARKER_ORDER.indexOf(b) + 99) % 99);
  for (const category of order) {
    box.append(el("div", { class: "mk-category" }, CATEGORY_LABEL[category] || sentence(category)));
    for (const help of MARKER_HELP[category] || []) box.append(help());
    for (const spec of byCategory.get(category)) {
      const shown = markerPreview(spec);
      const notes = [spec.zone_text, spec.argument_help].filter(Boolean).join(" ");
      if (spec.popup) {          // marcadores con variantes u opciones: se eligen en su ventana
        box.append(el("div", { class: "mk-row" },
          el("span", { class: "mk-name" }, el("code", {}, POPUPS[spec.popup].label), exampleButton(spec)),
          el("span", { class: "summary" }, spec.summary, el("span", { class: "mk-notes" }, POPUPS[spec.popup].notes)),
          el("span", { class: "actions" },
            el("button", { title: "Ver las variantes, copiarlas o insertarlas en Word",
                           onclick: () => run(() => POPUPS[spec.popup].open(spec)) }, "Ver más"))));
        continue;
      }
      box.append(el("div", { class: `mk-row${shown.ready ? "" : " unready"}` },
        el("span", { class: "mk-name" }, el("code", {}, shown.text), exampleButton(spec)),
        el("span", { class: "summary" }, spec.summary, notes ? el("span", { class: "mk-notes" }, notes) : null),
        el("span", { class: "actions" },
          el("button", { class: "link", title: "Copiar el marcador", onclick: () => run(async () => {
            const result = await call("marker_text", spec.kind, $("mk-query").value, $("mk-column").value, $("mk-mask").value);
            await copyText(result.text, `Copiado: ${result.text}`);
          }) }, "Copiar"),
          spec.insert_pair ? el("button", { class: "link", title: `Inserta ${spec.example} y ${spec.pair}, con el cursor en el medio`,
            onclick: () => run(async () => {
              const result = await call("word_pair", spec.kind);
              toast(`Insertado en Word: ${result.inserted}`);
            }) }, "Insertar par") : null,
          el("button", { title: "Insertar en el Word donde está el cursor", onclick: () => run(() => insertMarker(spec)) },
            "Insertar"))));
    }
  }
}

// ------------------------------------------------------------------ ejemplo de un marcador (?)
// El ejemplo lo dibuja el compilador con su lector y su motor de vista previa: el recorte del PDF es
// lo que imprime el reporte. Llega como HTML con sus estilos y se monta en una raíz Shadow DOM.
function exampleButton(spec) {
  if (!spec.has_example) return null;
  return el("button", { class: "mk-example", title: "Ver un ejemplo: cómo se escribe en el Word y cómo sale en el PDF",
                        "aria-label": `Ejemplo de ${spec.kind}`, onclick: () => run(() => openExample(spec.kind)) }, "?");
}

// El Word y el PDF a la misma escala, la mayor que entre en su panel (como si se vieran al mismo zoom).
// Una sola escala para todos los ejemplos: el ancho del cuerpo de la hoja (142 mm con la columna de las
// llamadas) ocupa el panel. Así la letra del Word y del PDF mide lo mismo en todos los marcadores.
const EXAMPLE_WIDTH_MM = 142;
function fitExample(root) {
  const boxes = Array.from(root.querySelectorAll(".fit"));
  const room = Math.min(...boxes.map((box) => box.parentElement.clientWidth - 30));
  if (room < 80) return;
  const scale = Math.min(1.5, Math.max(0.6, room / (EXAMPLE_WIDTH_MM * 96 / 25.4)));
  boxes.forEach((box) => { box.style.zoom = scale; });
}

// Una sola ventana: «Ver también» cambia el ejemplo en el lugar, sin abrir otra encima.
async function openExample(kind) {
  const box = el("div", { class: "example" });
  let root = null;
  const refit = () => { if (root) fitExample(root); };
  const show = async (name) => {
    const data = await call("marker_example", name);
    const stage = el("div", { class: "example-stage" });
    root = stage.attachShadow({ mode: "open" });
    root.innerHTML = data.html;
    box.replaceChildren(
      el("p", { class: "example-lead" }, data.description),
      stage,
      el("div", { class: "example-notes" },
        el("div", {}, el("h3", {}, "Cuándo usarlo"), el("p", {}, data.use)),
        el("div", {}, el("h3", {}, "Error frecuente"), el("p", {}, data.mistake))),
      ...(data.related?.length ? [el("p", { class: "example-related" }, "Ver también:",
        ...data.related.map((other) => el("button", { class: "chip", onclick: () => run(() => show(other)) }, other)))] : []));
    $("modal-title").textContent = data.title;
    $("modal-body").parentElement.scrollTop = 0;
    requestAnimationFrame(refit);
  };
  await show(kind);
  $("modal").classList.add("example");
  window.addEventListener("resize", refit);
  await openPopup($("modal-title").textContent, () => [box]);
  window.removeEventListener("resize", refit);
  $("modal").classList.remove("example");
}

async function insertMarker(spec) {
  const args = [spec.kind, $("mk-query").value, $("mk-column").value, $("mk-mask").value];
  await insertChecked((force) => call("word_marker", ...args, force));
}

// ------------------------------------------------------------------ imágenes de APEX
// El catálogo (Ajustes) guarda copias locales de Static Application Files para verlas en Word y en
// Vista previa. Al insertar, la imagen se elige en una ventana con el catálogo; el PDF usa el archivo de APEX.
const images = {
  list: [], loaded: false,
  form: { name: "", wrap: localStorage.getItem("image.wrap") || "inline",
          width: Number(localStorage.getItem("image.width")) || 40, height: 20, ratio: 0 },
};

function sizeText(bytes) {
  return bytes >= 1048576 ? `${(bytes / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

function imageNameProblem(name) {
  if (!name) return "Elija una imagen o escriba el nombre exacto del archivo en Static Application Files.";
  if (/[\r\n]/.test(name)) return "El nombre del archivo no puede tener saltos de línea.";
  if (!name.includes("{{") && !/\.(jpe?g|png)$/i.test(name)) return "Use un archivo JPG o PNG: el nombre termina en .jpg, .jpeg o .png.";
  return "";
}

function imageThumb(item) {
  return el("span", { class: "thumb" }, el("img", { src: item.url, alt: "" }));
}

function imageMeta(item) {
  return el("span", { class: "meta" }, `${item.pixels[0]} × ${item.pixels[1]} px · ${sizeText(item.bytes)}`);
}

async function loadImages() {
  images.list = (await call("image_catalog")).images;
  images.loaded = true;
  renderImageSettings();
  return images.list;
}

function renderImageSettings() {
  const count = images.list.length;
  $("images-count").textContent = count ? `${count} ${count === 1 ? "imagen" : "imágenes"} en la librería.`
    : "Aún no hay imágenes en la librería.";
  if (images.grid) fillImageLibrary(images.grid, images.pick);
}

// La librería se abre en una ventana. Cada acción cierra la ventana (pick) y, al terminar, vuelve a abrirse.
function fillImageLibrary(grid, pick) {
  grid.replaceChildren(...(images.list.length ? images.list.map((item) => el("div", { class: "image-tile" },
    imageThumb(item), el("code", {}, item.name), imageMeta(item),
    el("span", { class: "tile-actions" },
      el("button", { class: "link", onclick: () => pick({ action: "rename", name: item.name }) }, "Renombrar"),
      el("button", { class: "link", title: "Abrir en Paint; al guardar, la imagen se actualiza aquí",
                     onclick: () => pick({ action: "edit", name: item.name }) }, "Editar"),
      el("button", { class: "link", title: "Cambiar la imagen por otro archivo, con el mismo nombre",
                     onclick: () => pick({ action: "replace", name: item.name }) }, "Reemplazar"),
      el("button", { class: "link danger", onclick: () => pick({ action: "delete", name: item.name }) }, "Eliminar"))))
    : [el("p", { class: "empty" }, "Aún no hay imágenes. Pulse «Agregar imágenes…» y elija sus copias de los archivos de Static Application Files.")]));
}

async function openImageLibrary() {
  await loadImages();
  for (;;) {
    $("modal").classList.add("images");
    let choice;
    try {
      choice = await ask({ title: "Librería de imágenes de APEX", body: (finish) => {
        images.grid = el("div", { class: "image-grid library" });
        images.pick = finish;
        fillImageLibrary(images.grid, finish);
        return [el("p", { class: "hint" }, "Copias de los archivos de Static Application Files, para verlas en Word y en Vista previa. El PDF siempre usa el archivo de APEX."),
                images.grid];
      }, buttons: [{ label: "Agregar imágenes…", value: { action: "add" } }, { label: "Cerrar", value: null, primary: true }] });
    } finally {
      $("modal").classList.remove("images");
      images.grid = null;
      images.pick = null;
    }
    if (!choice) return;
    try {
      if (choice.action === "add") await addImages();
      if (choice.action === "rename") await renameImage(choice.name);
      if (choice.action === "replace") await replaceImage(choice.name);
      if (choice.action === "delete") await deleteImage(choice.name);
      if (choice.action === "edit") {
        await call("image_edit", choice.name);
        toast("Edite y guarde en Paint: al volver a esta ventana, la imagen se actualiza.");
      }
    } catch (error) {
      toast(error.message || String(error));
    }
  }
}

async function addImages() {
  const result = await call("image_add");
  if (!result.paths.length) return;
  let added = result.added.length;
  if (result.exists.length) {
    const taken = new Set(result.exists.map((name) => name.toLowerCase()));
    const again = await ask({ title: "Ya están en el catálogo", body: [
      el("p", {}, "Ya hay imágenes con estos nombres:"),
      el("ul", {}, ...result.exists.map((name) => el("li", {}, el("code", {}, name)))),
      el("p", { class: "hint" }, "Puede reemplazarlas por los archivos elegidos o dejar las que están.")],
      buttons: [{ label: "Dejar las que están", value: null }, { label: "Reemplazarlas", value: true, primary: true }] });
    if (again) {
      const paths = result.paths.filter((path) => taken.has(path.split(/[\\/]/).pop().toLowerCase()));
      const second = await call("image_add_again", paths);
      added += second.added.length;
      result.failed.push(...second.failed);
    }
  }
  await loadImages();
  if (result.failed.length) {
    await ask({ title: "Algunas imágenes no se agregaron", body: [el("ul", {}, ...result.failed.map((text) => el("li", {}, text)))],
                buttons: [{ label: "Aceptar", value: true, primary: true }] });
  }
  if (added) toast(`${added} ${added === 1 ? "imagen agregada" : "imágenes agregadas"} al catálogo.`);
}

async function renameImage(name) {
  const input = el("input", { type: "text", value: name, autocomplete: "off" });
  const choice = await ask({ title: "Cambiar el nombre", body: [
    el("p", {}, "Escriba el nombre exacto que tiene el archivo en Static Application Files, con su extensión."), input,
    el("p", { class: "hint" }, "Las imágenes que ya están en un Word conservan el nombre anterior en su Texto alternativo.")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Cambiar el nombre", value: true, primary: true }] });
  const value = input.value.trim();
  if (!choice || value === name) return;
  await call("image_rename", name, value);
  await loadImages();
  toast(`Ahora se llama ${value}.`);
}

async function replaceImage(name) {
  const result = await call("image_replace", name);
  if (!result.replaced) return;
  await loadImages();
  toast(`Se cambió la imagen de ${name}.`);
}

async function deleteImage(name) {
  const choice = await ask({ title: "Eliminar la imagen", body: [
    el("p", {}, "Se quita ", el("code", {}, name), " del catálogo de esta computadora."),
    el("p", { class: "hint" }, "No se borra de APEX ni de los Word: el PDF la sigue usando. En Vista previa se verá su nombre.")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Eliminar", value: true, danger: true }] });
  if (!choice) return;
  await call("image_delete", name);
  await loadImages();
  toast(`${name} se quitó del catálogo.`);
}

// Ventana de Insertar: el catálogo para elegir, o el nombre escrito a mano (por ejemplo, con un {{FIELD:…}}).
function imagePicker(finish) {
  const form = images.form;
  const round = (value) => Math.round(value * 10) / 10;
  const name = el("input", { type: "text", value: form.name, placeholder: "logo.jpg", autocomplete: "off" });
  const wrap = el("select", {}, ...[["inline", "En línea con el texto"], ["front", "Delante del texto (sello)"],
    ["behind", "Detrás del texto (fondo)"]].map(([value, text]) => el("option", { value, selected: value === form.wrap }, text)));
  const width = el("input", { type: "number", min: 1, max: 400, step: 0.5, value: form.width });
  const height = el("input", { type: "number", min: 1, max: 400, step: 0.5, value: form.height });
  const note = el("p", { class: "hint" });
  const mark = () => {
    const found = images.list.find((item) => item.name === form.name);
    tiles.forEach((tile, index) => tile.classList.toggle("chosen", images.list[index] === found));
    if (found) form.ratio = found.pixels[1] / found.pixels[0];
    else form.ratio = 0;
    note.textContent = found ? "En Word se verá esta imagen, en su proporción."
      : form.name ? "No está en el catálogo: en Word se verá un recuadro gris en su lugar."
      : "Elija una imagen (doble clic la inserta) o escriba el nombre exacto del archivo en APEX.";
  };
  const choose = (item) => {
    form.name = item.name;
    name.value = item.name;
    mark();
    form.height = round(form.width * form.ratio);
    height.value = form.height;
  };
  const tiles = images.list.map((item) => el("button", { type: "button", class: "image-tile", title: item.name,
    onclick: () => choose(item), ondblclick: () => { choose(item); finish("insert"); } },
    imageThumb(item), el("code", {}, item.name), imageMeta(item)));
  name.addEventListener("input", () => { form.name = name.value.trim(); mark(); });
  wrap.addEventListener("change", () => { form.wrap = wrap.value; });
  width.addEventListener("input", () => {
    form.width = Number(width.value);
    if (form.ratio && form.width > 0) { form.height = round(form.width * form.ratio); height.value = form.height; }
  });
  height.addEventListener("input", () => {
    form.height = Number(height.value);
    if (form.ratio && form.height > 0) { form.width = round(form.height / form.ratio); width.value = form.width; }
  });
  mark();
  return el("div", { class: "image-picker" },
    tiles.length ? el("div", { class: "image-grid" }, ...tiles)
      : el("p", { class: "empty" }, "Aún no hay imágenes en el catálogo. Agréguelas en Ajustes → Imágenes de APEX para verlas aquí, o escriba el nombre del archivo."),
    el("div", { class: "pick" }, el("label", {}, "Archivo en APEX", name), el("label", {}, "Ubicación", wrap),
      el("label", {}, "Ancho (mm)", width), el("label", {}, "Alto (mm)", height)),
    note);
}

async function insertStaticImage() {
  if (!images.loaded) await loadImages();
  const form = images.form;
  for (;;) {
    $("modal").classList.add("images");
    let choice;
    try {
      choice = await ask({ title: "Insertar una imagen de APEX", body: (finish) => [imagePicker(finish)], buttons: [
        { label: "Cancelar", value: null }, { label: "Copiar texto alternativo", value: "copy" },
        { label: "Insertar en Word", value: "insert", primary: true }] });
    } finally {
      $("modal").classList.remove("images");
    }
    if (!choice) return;
    const bad = imageNameProblem(form.name)
      || (!(form.width >= 1 && form.width <= 400 && form.height >= 1 && form.height <= 400) ? "El ancho y el alto van de 1 a 400 mm." : "");
    if (bad) { toast(bad); continue; }
    if (choice === "copy") { await copyText(`static:${form.name}`, `Texto alternativo copiado: static:${form.name}`); return; }
    localStorage.setItem("image.wrap", form.wrap);
    localStorage.setItem("image.width", String(form.width));
    const result = await call("word_image", form.name, form.width, form.height, form.wrap, "");
    toast(result.named
      ? `La imagen seleccionada en Word ahora usa ${form.name} de APEX. Guarde con Ctrl+S.`
      : `Imagen insertada en Word con el archivo ${form.name} de APEX. Ajústela si hace falta y guarde con Ctrl+S.`);
    return;
  }
}

// Íconos propios de la ayuda (SVG en línea, sin recursos externos).
const HELP_ICONS = {
  apex: '<svg viewBox="0 0 24 24"><path d="M7 18h10a4 4 0 0 0 .6-7.95A6 6 0 0 0 6.1 9.1 4.5 4.5 0 0 0 7 18Z" fill="#e6edf7" stroke="#24508f" stroke-width="1.6"/><path d="M12 15V9m-2.6 2.6L12 9l2.6 2.6" fill="none" stroke="#24508f" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  library: '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2" fill="#f4f1fb" stroke="#6b4fbb" stroke-width="1.6"/><circle cx="9" cy="10" r="1.8" fill="#6b4fbb"/><path d="m4.5 17.5 5-5 3.5 3.5 2.5-2.5 4 4" fill="none" stroke="#6b4fbb" stroke-width="1.6" stroke-linejoin="round"/></svg>',
  word: '<svg viewBox="0 0 24 24"><path d="M6 3h8l5 5v13H6Z" fill="#fff" stroke="#2b579a" stroke-width="1.5"/><path d="M14 3v5h5" fill="none" stroke="#2b579a" stroke-width="1.5"/><rect x="2.5" y="9" width="11" height="10" rx="1.5" fill="#2b579a"/><path d="m4.6 11.5 1.3 5 1.5-4 1.5 4 1.3-5" fill="none" stroke="#fff" stroke-width="1.3" stroke-linejoin="round"/></svg>',
  pdf: '<svg viewBox="0 0 24 24"><path d="M6 3h8l5 5v13H6Z" fill="#fff" stroke="#b3261e" stroke-width="1.5"/><path d="M14 3v5h5" fill="none" stroke="#b3261e" stroke-width="1.5"/><rect x="2.5" y="11" width="13" height="7" rx="1.5" fill="#b3261e"/><text x="9" y="16.6" text-anchor="middle" font-family="Segoe UI, sans-serif" font-size="5.2" font-weight="700" fill="#fff">PDF</text></svg>',
  done: '<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="#2d6a3e"/><path d="m7.5 12.3 3 3 6-6.3" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>',
};

function helpIcon(name) {
  const span = el("span", { class: "help-icon", "aria-hidden": "true" });
  span.innerHTML = HELP_ICONS[name];
  return span;
}

// Ruta de menús: «A» → «B» → «C», con flechas.
function menuPath(...parts) {
  return el("span", { class: "menu-path" }, parts.flatMap((part, index) =>
    index ? [el("span", { class: "menu-arrow" }, "→"), el("span", { class: "ui-name" }, part)]
      : [el("span", { class: "ui-name" }, part)]));
}

// Pasos numerados con el estilo de la ayuda del Word. step: {phase, num, done, icon, title, text, tip, warn, extra}.
function guideSteps(steps) {
  const items = [];
  steps.forEach((step) => {
    if (step.phase) items.push(el("li", { class: "step-phase" }, step.phase));
    items.push(el("li", { class: "step" + (step.done ? " done" : "") },
      el("span", { class: "step-num" + (step.done ? " done" : "") }, step.num),
      el("div", { class: "step-body" },
        el("div", { class: "step-title" }, step.icon ? helpIcon(step.icon) : null, step.title,
          step.done ? el("span", { class: "step-badge" }, helpIcon("done"), "Ya hecho") : null),
        step.text ? el("p", { class: "step-text" }, ...[].concat(step.text).map((part) =>
          typeof part === "string" ? richText(part) : part)) : null,
        step.extra || null,
        step.tip ? el("p", { class: "step-note tip" }, el("b", {}, "Consejo. "), richText(step.tip)) : null,
        step.warn ? el("p", { class: "step-note warn" }, el("b", {}, "Importante. "), richText(step.warn)) : null)));
  });
  return el("ol", { class: "stepper" }, items);
}

// Una hoja en miniatura con renglones grises y la imagen de ejemplo en línea, delante o detrás.
function wrapDemo(kind, picture, title, text) {
  // picture(kind): la imagen de ejemplo para esa ubicación.
  const line = (width) => el("span", { class: "wd-line", style: `width:${width}%` });
  const lines = [line(92), line(78), line(88), line(64), line(84)];
  const page = el("div", { class: `wd-page wd-${kind}` });
  if (kind === "inline") {
    page.append(lines[0], el("div", { class: "wd-row" }, line(30), picture(kind), line(30)), lines[2], lines[3]);
  } else {
    page.append(...lines, el("div", { class: "wd-float" }, picture(kind)));
  }
  return el("figure", { class: "wd-card" }, page,
    el("figcaption", {}, el("b", {}, title), el("span", {}, text)));
}

async function showStaticImageHelp() {
  if (!images.loaded) await loadImages().catch(() => {});
  // De ejemplo, la imagen de la librería con la proporción más parecida a un logo (3:2); delante del
  // texto, un PNG (suele ser un sello con fondo transparente) si hay alguno.
  const shape = (item) => Math.abs(Math.log((item.pixels[0] / Math.max(item.pixels[1], 1)) / 1.5));
  const photos = images.list.filter((item) => !/\.png$/i.test(item.name));
  const sample = [...(photos.length ? photos : images.list)].sort((a, b) => shape(a) - shape(b))[0];
  const seal = images.list.find((item) => /\.png$/i.test(item.name)) || sample;
  const picture = (kind) => {
    const item = kind === "front" ? seal : sample;
    return item ? el("img", { src: item.url, alt: item.name }) : el("span", { class: "wd-placeholder" }, "logo.jpg");
  };
  const libraryCard = sample
    ? el("figure", { class: "img-example" }, imageThumb(sample),
        el("figcaption", {}, el("code", { class: "inline" }, sample.name), imageMeta(sample),
          el("span", { class: "meta" }, "Ejemplo tomado de su librería.")))
    : el("p", { class: "help-fig-off" }, "Cuando agregue imágenes a la librería, aquí verá una de ejemplo.");
  const closeAnd = (action) => () => { $("modal-buttons").querySelector("button").click(); run(action); };
  const steps = [
    { phase: "Antes de empezar", num: 0, done: true, title: "El motor de imágenes ya está instalado",
      text: "El esquema de APEX tiene `rpt_pdf`, `rpt_layout` y `rpt_zlib.sql` (este último hace falta para los **PNG**). " +
        "No tiene que hacer nada más." },
    { phase: "En APEX", num: 1, icon: "apex", title: "Suba la imagen a Static Application Files",
      text: ["En su aplicación, abra ",
        menuPath("Shared Components", "Static Application Files", "Create File"),
        richText(", elija el `.jpg` o `.png` y pulse «Create».")],
      warn: "Anote el **nombre exacto**: cuentan las mayúsculas, los espacios y la extensión. `Logo.JPG` no es `logo.jpg`." },
    { phase: "En esta ventana", num: 2, icon: "library", title: "Guarde una copia en la librería",
      text: ["Abra ", menuPath("Ajustes", "Abrir la librería de imágenes…", "Agregar imágenes…"),
        richText(" y use **el mismo nombre** que en APEX.")],
      extra: el("div", {}, libraryCard,
        el("div", { class: "step-actions" }, el("button", { onclick: closeAnd(openImageLibrary) }, "Abrir la librería de imágenes…"))),
      tip: "La copia solo sirve para verla en Word y en «Vista previa». **Nunca pasa al PDF**: el PDF siempre usa el archivo de APEX." },
    { phase: "En Word", num: 3, icon: "word", title: "Ponga el cursor donde va la imagen",
      text: "En el Word del reporte, haga clic en la **celda** o el **párrafo** donde quiere el logo, la firma o el sello." },
    { num: 4, icon: "word", title: "Inserte la imagen",
      text: ["En la pestaña «Insertar» de esta ventana, pulse ", el("span", { class: "ui-name" }, "Insertar…"),
        richText(" junto a «Imagen estática de APEX». Elija la imagen, el **ancho y alto en mm** y la **ubicación**, y pulse " +
          "«Insertar en Word». Guarde el Word con [[Ctrl]]+[[S]].")],
      tip: "¿La imagen ya está en el Word? Selecciónela y pulse «Insertar…»: solo se le asigna el archivo de APEX, sin cambiar su tamaño." },
    { num: 5, title: "Elija la ubicación",
      text: "Así queda cada una en la hoja:",
      extra: el("div", { class: "wd-demos" },
        wrapDemo("inline", picture, "En línea con el texto", "Va dentro del renglón. En una celda se achica para caber, nunca se agranda."),
        wrapDemo("front", picture, "Delante del texto", "Un sello sobre una firma. Queda centrada en la columna, arriba de su párrafo."),
        wrapDemo("behind", picture, "Detrás del texto", "Un fondo o una marca de agua, debajo de las letras.")),
      tip: "Puede moverla en Word. Para que el PDF la ponga en el mismo lugar, su posición debe ser respecto de " +
        "**Columna, Margen o Página** (horizontal) y **Párrafo, Margen o Página** (vertical). " +
        "En el encabezado se repite en cada hoja; dentro de `{{KEEP}}` o `{{REPORT_BOTTOM}}` sigue esas reglas." },
    { phase: "En el PDF", num: 6, icon: "pdf", title: "Compile y genere el PDF en APEX",
      text: "Pulse «Compilar», instale el package y genere el reporte. APEX busca el archivo **por su nombre** en " +
        "Static Application Files de esta aplicación.",
      extra: el("div", { class: "img-missing" },
        el("div", { class: "img-missing-box" }, "no_existe.jpg"),
        el("p", {}, richText("Si APEX **no tiene** un archivo con ese nombre, el PDF muestra el nombre en un recuadro gris " +
          "punteado, para que se note y se corrija. «Vista previa» lo muestra igual si la librería no tiene la copia."))) },
  ];
  await openPopup("Imagen estática de APEX", () => [
    el("p", { class: "lead" }, "Un logo, una firma o un sello: el Word decide el **tamaño** y el **lugar**; APEX pone la imagen."
      .split(/(\*\*[^*]+\*\*)/).filter(Boolean).map((part) => part.startsWith("**") ? el("b", {}, part.slice(2, -2)) : part)),
    el("div", { class: "img-help" }, guideSteps(steps)),
    el("p", { class: "step-note tip" }, el("b", {}, "Un dato en el nombre. "),
      richText("El nombre puede cambiar según el reporte, por ejemplo `firma_{{FIELD:EMPLEADO.CODIGO}}.jpg`: cada empleado " +
        "usa su propia firma. Suba a APEX un archivo por cada valor.")),
  ]);
}

async function insertChecked(insert) {
  let result = await insert(false);
  if (!result.inserted && result.warning) {
    const choice = await ask({ title: "El cursor no está en su lugar", body: [el("p", {}, result.warning),
      el("p", { class: "hint" }, "Mueva el cursor en Word y vuelva a pulsar «Insertar», o insértelo igual.")],
      buttons: [{ label: "Cancelar", value: null }, { label: "Insertar de todos modos", value: true, primary: true }] });
    if (!choice) return;
    result = await insert(true);
  }
  toast(`Insertado en Word: ${result.inserted}`);
}

// ------------------------------------------------------------------ ventanas «Ver más» de la paleta
// La ventana queda abierta hasta «Cerrar»: se puede copiar o insertar varios marcadores seguidos.
function openPopup(title, build) {
  return new Promise((resolve) => {
    const finish = () => { $("modal").hidden = true; closeModal = null; resolve(); };
    $("modal-title").textContent = title;
    $("modal-body").replaceChildren(...build());
    $("modal-buttons").replaceChildren(el("button", { class: "primary", onclick: finish }, "Cerrar"));
    closeModal = finish;
    $("modal").hidden = false;
  });
}

function popupLine(text, summary, note) {
  const code = el("code", {}, text);
  const warn = el("span", { class: "mk-warn" });
  const line = el("div", { class: "mk-row" }, code,
    el("span", { class: "summary" }, summary, note ? el("span", { class: "mk-notes" }, note) : null),
    el("span", { class: "actions" },
      el("button", { class: "link", title: "Copiar el marcador",
                     onclick: () => run(() => copyText(code.textContent, `Copiado: ${code.textContent}`)) }, "Copiar"),
      el("button", { title: "Insertar en el Word donde está el cursor (la ventana sigue abierta)",
                     onclick: () => insertFromPopup(line) }, "Insertar")),
    warn);
  line.code = code;
  line.warn = warn;
  return line;
}

// Inserta sin cerrar la ventana: el aviso del cursor y los errores se muestran en la misma línea
// (otro diálogo reemplazaría a esta ventana).
async function insertFromPopup(line, force = false) {
  const text = line.code.textContent;
  line.warn.replaceChildren();
  try {
    const result = await call("word_text", text, force);
    if (!result.inserted && result.warning) {
      line.warn.replaceChildren(`${result.warning} Mueva el cursor en Word y vuelva a pulsar «Insertar», o `,
        el("button", { class: "link", onclick: () => insertFromPopup(line, true) }, "insértelo igual"), ".");
      return;
    }
    toast(`Insertado en Word: ${result.inserted}`);
  } catch (error) {
    line.warn.textContent = error.message || String(error);
  }
}

// Actualiza el marcador armado de una ventana; un error se muestra en la misma línea (sin otro diálogo).
async function liveText(line, build) {
  const note = line.querySelector(".summary");
  try {
    line.code.textContent = (await build()).text;
    line.classList.remove("unready");
    note.textContent = "Listo para copiar o insertar.";
  } catch (error) {
    line.classList.add("unready");
    note.textContent = error.message || String(error);
  }
}

async function openGroupEnd() {
  const found = await call("group_end_options");
  const keys = [...new Set(found.tables.flatMap((table) => table.groups.map((group) => group.name)))];
  const picked = $("mk-query").value && $("mk-column").value ? `${$("mk-query").value}.${$("mk-column").value}` : "";
  if (picked && !keys.includes(picked)) keys.push(picked);
  await openPopup("Cierres de grupo", () => {
    const body = [el("p", { class: "hint" },
      "Escriba los cierres debajo del detalle. En grupos anidados, empiece por el más interno y elija " +
      "si el grupo siguiente empieza en otra hoja en cada nivel.")];
    body.push(el("div", { class: "mk-category" }, "En el Word guardado"));
    if (!found.tables.length) {
      body.push(el("p", { class: "hint" }, "Ninguna tabla tiene filas GROUP todavía. Arme el cierre abajo."));
    }
    for (const table of found.tables) {
      body.push(el("p", { class: "mk-table" }, `Tabla ${table.table}`, table.title ? ` · ${table.title}` : "",
        el("br"), "Grupos: ", table.groups.length ? table.groups.map((group) => el("code", {}, group.text)) : "ninguno"));
      for (const end of table.ends) {
        body.push(popupLine(end.text, "Ya está en esta tabla.",
          "Cópielo para el párrafo que cierra lo que sigue a la tabla (debe ser el mismo marcador)."));
      }
      for (const suggestion of table.suggested) {
        const summary = suggestion.includes("NO_BREAK") ? "El grupo siguiente sigue en la misma hoja."
          : "El grupo siguiente empieza en una hoja nueva.";
        body.push(popupLine(suggestion, summary));
      }
    }
    body.push(el("div", { class: "mk-category" }, "Armar un cierre"));
    const name = el("select", {}, ...keys.map((key) => el("option", { value: key }, key)));
    const typeOf = el("select", {},
      el("option", { value: "no_break" }, "Sin salto de hoja (NO_BREAK)"),
      el("option", { value: "break" }, "Cada grupo en hoja nueva"));
    const line = popupLine("", "");
    const update = () => {
      line.hidden = !name.value;
      if (name.value) liveText(line, () => call("group_end_text", name.value, typeOf.value));
    };
    for (const input of [name, typeOf]) input.addEventListener("change", update);
    body.push(el("div", { class: "mk-build" },
      el("label", {}, "Grupo que se cierra", name), el("label", {}, "Tipo", typeOf)));
    if (!keys.length) body.push(el("p", { class: "hint" }, "Elija una consulta y una columna arriba de la lista."));
    body.push(line);
    update();
    return body;
  });
}

// Formatos de TO_CHAR para la fecha y hora de generación (ejemplo: 05/12/2026 09:30).
const GENERATED_AT_FORMATS = [
  ["", "Fecha y hora (predeterminado)", "05/12/2026 09:30"],
  ["DD/MM/YYYY", "Solo la fecha", "05/12/2026"],
  ["HH24:MI", "Solo la hora", "09:30"],
  ["HH24:MI:SS", "Hora con segundos", "09:30:00"],
  ["DD/MM/YYYY HH24:MI:SS", "Fecha y hora con segundos", "05/12/2026 09:30:00"],
  ["HH:MI AM", "Hora de 12 horas", "09:30 AM"],
  ["DD-MON-YYYY", "Fecha con el mes abreviado", "05-DIC-2026 (el mes sale en el idioma de la base)"],
];

async function openGeneratedAt() {
  await openPopup("Fecha y hora de generación (GENERATED_AT)", () => {
    const body = [el("p", { class: "hint" },
      "Es el momento en que APEX genera el reporte: no use un parámetro para «Fecha» u «Hora» de impresión. " +
      "Para una fecha de corte o la fecha de un dato, use FIELD o COLUMN con su parámetro o columna.")];
    for (const [mask, label, example] of GENERATED_AT_FORMATS) {
      body.push(popupLine(mask ? `{{GENERATED_AT|${mask}}}` : "{{GENERATED_AT}}", label, `Ejemplo: ${example}`));
    }
    body.push(el("div", { class: "mk-category" }, "Otro formato"));
    const mask = el("input", { type: "text", placeholder: "Formato de Oracle, por ejemplo DD/MM/YY", autocomplete: "off" });
    const line = popupLine("{{GENERATED_AT}}", "Con el formato escrito.");
    mask.addEventListener("input", () => liveText(line, () => call("generated_at_text", mask.value)));
    body.push(el("label", {}, "Formato (DD, MM, YYYY, HH24, MI, SS…)", mask), line);
    return body;
  });
}

const POPUPS = {
  group_end: { label: "Cierres de grupo", open: openGroupEnd,
               notes: "Muestra los grupos del Word y permite elegir si cada cierre salta de hoja." },
  generated_at: { label: "{{GENERATED_AT|formato}}", open: openGeneratedAt,
                  notes: "Elija si muestra fecha, hora o ambas, y en qué formato." },
};

// Marcadores que se confunden entre sí: qué hace cada uno, en una tabla corta desplegable.
function helpTable(question, headings, rows, note) {
  return el("details", { class: "mk-help" }, el("summary", {}, question),
    el("table", {}, el("tr", {}, ...headings.map((text) => el("th", {}, text))),
      ...rows.map((cells) => el("tr", {}, ...cells.map((text, i) => el("td", {}, i ? text : el("code", {}, text)))))),
    note ? el("p", { class: "hint" }, note) : null);
}

function groupRowsHelp() {
  return helpTable("¿Qué fila de grupo uso?", ["Marcador", "Cuándo se imprime", "Para qué"], [
    ["GROUP", "Una vez, cada vez que cambia el valor.", "El título de cada grupo (fecha, cuenta…)."],
    ["GROUP_REPEAT", "Como GROUP, y además arriba de cada hoja donde sigue el grupo.", "Un título que no debe perderse al cortar la hoja."],
  ]);
}

function groupEndHelp() {
  return helpTable("¿Qué cierre de grupo uso?", ["Marcador", "Qué pasa al terminar cada grupo", "Úselo para"], [
    ["(ninguno)", "Nada: las filas debajo del detalle salen una sola vez, al final de la tabla.", "El total general de la tabla."],
    ["GROUP_END_NO_BREAK", "Imprime sus filas (subtotales) y el grupo siguiente sigue en la misma hoja.", "Subtotales por cuenta, mes o tipo, todo seguido."],
    ["GROUP_END_BREAK", "Imprime sus filas y el grupo siguiente empieza en una hoja nueva.", "Una hoja por grupo: comprobantes, una por cliente."],
    ["GROUP_BOTTOM", "En la tabla que sigue, con el cierre de grupo: esa tabla va al pie de la hoja de cada grupo.", "Firmas al pie de cada comprobante."],
  ], "La marca va en la primera fila después del detalle, junto al texto de esa fila (por ejemplo " +
     "«{{GROUP_END_NO_BREAK:Q.CTA}}Subtotal»). Los SUM de esas filas suman solo el grupo que termina. " +
     "En grupos anidados, cierre del más interno al más externo. El total general va en una fila sin marca " +
     "debajo del último cierre y sale una vez, al final; con un solo GROUP_END_BREAK, lo de abajo se repite " +
     "en cada grupo, así que ahí va entre el detalle y el cierre.");
}

function headerRowsHelp() {
  return helpTable("¿Qué fila de títulos uso?", ["Marcador", "Cuándo se imprime", "Para qué"], [
    ["TABLE_HEADER_REPEAT", "Al inicio de la tabla y arriba de cada hoja donde la tabla sigue.", "Los títulos de las columnas."],
    ["TABLE_HEADER", "Una sola vez, al inicio de la tabla.", "Un título que no debe repetirse."],
  ], "Sin marca, las filas antes del detalle se repiten en cada hoja como TABLE_HEADER_REPEAT (aviso LAYOUT-INFER-002).");
}

function totalsHelp() {
  return helpTable("¿Qué suma un SUM?", ["Dónde está", "Qué suma"], [
    ["Fila de grupo (GROUP)", "Las filas del grupo que empieza."],
    ["Fila de cierre de grupo", "Las filas del grupo que termina."],
    ["Fila debajo del detalle, sin cierre", "Toda la tabla."],
    ["Fila de detalle", "Nada: ahí va COLUMN (aviso LAYOUT-TOKEN-005)."],
  ]);
}

const MARKER_HELP = { "grupo": [groupRowsHelp, groupEndHelp], "fila": [headerRowsHelp], "total": [totalsHelp] };

async function insertBlock() {
  const result = await call("word_block", $("mk-query").value, $("mk-group").value, $("mk-totals").checked);
  toast(result.tables ? "Tabla insertada en Word. Ajústela y guarde con Ctrl+S." : "Bloque insertado en Word.");
}

// ------------------------------------------------------------------ vista previa
// Se dibuja desde el layout de la última validación correcta: guardar el Word la actualiza sola.
function setPreviewBusy(busy) {
  $("preview-busy").hidden = !busy;
  $("preview-frame").setAttribute("aria-busy", String(busy));
}

async function loadPreview(force = false) {
  const key = `${state.preview.mode}|${state.validation ? state.validation.at : ""}|${state.preview.visibility.join(",")}`;
  if (!force && state.preview.shown === key) return;
  const request = ++state.preview.request;
  setPreviewBusy(true);
  const label = $("preview-state");
  label.className = "muted";
  label.textContent = "Preparando la vista previa…";
  let page;
  try {
    page = await call("preview", state.preview.mode, state.preview.visibility);
  } catch (error) {
    if (request !== state.preview.request) return;
    setPreviewBusy(false);
    label.className = "stale";
    label.textContent = error.message;
    throw error;
  }
  if (request !== state.preview.request) return;
  state.preview.shown = key;
  const frame = $("preview-frame");
  const position = state.preview.scroll;
  frame.onload = () => {
    if (request !== state.preview.request) return;
    if (position !== null) {
      const saved = typeof position === "number" ? {scroll: position} : position;
      frame.contentWindow.restorePreviewPosition?.(saved);
      if (!frame.contentWindow.restorePreviewPosition) frame.contentWindow.scrollTo(0, saved.scroll);
    }
    if (state.preview.scroll === position) state.preview.scroll = null;
    requestAnimationFrame(() => setPreviewBusy(false));
    label.className = page.stale ? "stale" : "muted";
    label.textContent = page.stale ? `Hay errores: se muestra la última validación correcta (${page.at})`
                                   : `Según la validación de las ${page.at}`;
  };
  frame.srcdoc = page.html;
}

window.addEventListener("message", event => {
  if (event.source !== $("preview-frame").contentWindow) return;
  const message = event.data;
  if (message?.type === "preview-visibility") {
    if (message.mode !== state.preview.mode || !Array.isArray(message.visibility)) return;
    state.preview.visibility = message.visibility;
    state.preview.scroll = Number.isFinite(message.scroll) ? message.scroll : null;
    run(() => loadPreview(true));
  } else if (message?.type === "preview-field") {
    run(async () => {
      setPreviewBusy(true);
      try {
        await call("set_preview_field", message.field, message.kind, message.textStyle,
                   message.numberStyle, message.dateStyle);
      } catch (error) { setPreviewBusy(false); throw error; }
      state.preview.scroll = message.position && Number.isFinite(message.position.scroll)
        ? message.position : (Number.isFinite(message.scroll) ? message.scroll : null);
      await loadPreview(true);
    });
  } else if (message?.type === "preview-borders") {
    run(async () => {
      setPreviewBusy(true);
      state.preview.scroll = message.position && Number.isFinite(message.position.scroll)
        ? message.position : (Number.isFinite(message.scroll) ? message.scroll : null);
      try {
        await call("set_borders", message.edits, message.revision);
      } catch (error) {
        setPreviewBusy(false);
        loadPreview(true).catch(() => {});      // la página vuelve a quedar editable
        throw error;
      }
    });
  } else if (message?.type === "preview-layout-edit") {
    run(async () => {
      setPreviewBusy(true);
      state.preview.scroll = message.position && Number.isFinite(message.position.scroll)
        ? message.position : (Number.isFinite(message.scroll) ? message.scroll : null);
      try {
        await call("edit_preview_layout", message.path, message.action, message.payload, message.revision);
      } catch (error) { setPreviewBusy(false); throw error; }
    });
  }
});

function setPreviewMode(mode) {
  if (state.preview.mode === mode) return;
  setPreviewBusy(true);
  state.preview.mode = mode;
  state.preview.scroll = null;
  for (const button of document.querySelectorAll(".segmented button")) {
    button.classList.toggle("active", button.dataset.mode === mode);
  }
  run(() => loadPreview(true));
}

// ------------------------------------------------------------------ colores del SQL
const SQL_KEYWORDS = new Set(`select from where and or not in is null like between exists group by order having
union all intersect minus distinct as on join inner left right full outer cross natural using case when then else
end with connect start prior level rownum rowid asc desc nulls first last over partition into values insert update
delete merge set create or replace function procedure package body begin declare return is if elsif loop for while
exit cursor open fetch close commit rollback type table varchar2 varchar number date char integer pls_integer
boolean default constant exception raise others sysdate systimestamp true false any some escape offset rows only
cast within keep dense_rank range unbounded preceding following current row of nocopy out bulk collect forall
pragma subtype record rowtype view index sequence dual`.split(/\s+/));
const SQL_FUNCTIONS = new Set(`nvl nvl2 decode to_char to_date to_number trunc round substr instr length upper lower
trim ltrim rtrim lpad rpad replace sum count avg min max coalesce greatest least abs mod floor ceil sign power sqrt
add_months months_between last_day next_day extract listagg row_number rank lag lead initcap concat chr ascii
regexp_replace regexp_substr regexp_like regexp_instr nullif translate to_timestamp numtodsinterval sys_context
first_value last_value ratio_to_report stddev variance median`.split(/\s+/));
const SQL_TOKEN = new RegExp([
  /(--[^\n]*|\/\*[\s\S]*?(?:\*\/|$))/.source,        // 1 comentario
  /('(?:[^']|'')*'?)/.source,                           // 2 texto
  /("[^"\n]*"?)/.source,                               // 3 "identificador"
  /(:[A-Za-z][\w$#]*)/.source,                         // 4 :parámetro / :COLUMNA de Reports
  /(@[A-Za-z][\w$#.]*)/.source,                        // 5 @dblink
  /(\b\d+(?:\.\d+)?(?:[eE][+-]?\d+)?\b)/.source,          // 6 número
  /([A-Za-z_][\w$#]*)/.source,                         // 7 palabra
].join("|"), "g");

function escapeHtml(text) {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function highlightSql(text) {
  let html = "";
  let last = 0;
  for (const match of text.matchAll(SQL_TOKEN)) {
    html += escapeHtml(text.slice(last, match.index));
    last = match.index + match[0].length;
    let kind = match[1] ? "c" : match[2] ? "s" : match[3] ? "q"
      : match[4] ? /^:P(?:\d+|XX)?_[A-Z][A-Z0-9_$#]*$/i.test(match[0]) ? "p" : "b"
      : match[5] ? "l" : match[6] ? "n" : "";
    if (match[7]) {
      const word = match[7].toLowerCase();
      if (SQL_FUNCTIONS.has(word) && /^\s*\(/.test(text.slice(last, last + 40))) kind = "f";
      else if (SQL_KEYWORDS.has(word)) kind = "k";
    }
    html += kind ? `<span class="tk-${kind}">${escapeHtml(match[0])}</span>` : escapeHtml(match[0]);
  }
  return html + escapeHtml(text.slice(last)) + "\n";
}

let highlightFrame = 0;
function updateHighlight(now = false) {
  const paint = () => {
    highlightFrame = 0;
    $("highlight").innerHTML = highlightSql(sqlText().value);
    syncScroll();
  };
  if (now) { cancelAnimationFrame(highlightFrame); paint(); }
  else if (!highlightFrame) highlightFrame = requestAnimationFrame(paint);
}

function syncScroll() {
  for (const id of ["highlight", "marks"]) {
    $(id).scrollTop = sqlText().scrollTop;
    $(id).scrollLeft = sqlText().scrollLeft;
  }
  $("gutter").scrollTop = sqlText().scrollTop;
}

// ------------------------------------------------------------------ revisión del SQL en el editor
function currentReviewIssues() {
  const file = state.review && state.review.files.find((entry) => entry.path === state.sql.path);
  return file ? file.issues : [];
}

// Subrayado ondulado en el lugar exacto (capa transparente con el mismo texto) y marca en la línea.
function paintMarks() {
  const text = sqlText().value;
  const issues = state.live.path === state.sql.path ? state.live.issues : [];
  const lines = text.split("\n");
  const starts = [];
  let offset = 0;
  for (const line of lines) { starts.push(offset); offset += line.length + 1; }
  const ranges = issues.map((issue) => {
    const line = Math.min(Math.max(issue.line, 1), lines.length) - 1;
    const begin = Math.min(starts[line] + Math.max(0, issue.column - 1), starts[line] + lines[line].length);
    let end = Math.min(begin + Math.max(1, issue.length), starts[line] + lines[line].length);
    if (end <= begin) end = begin;                       // al final de la línea: se marca solo la línea
    return { begin, end, kind: issue.severity === "error" ? "error" : "aviso" };
  }).filter((range) => range.end > range.begin).sort((a, b) => a.begin - b.begin);
  let html = "";
  let last = 0;
  for (const range of ranges) {
    if (range.begin < last) continue;                    // superpuestos: basta el primero
    html += escapeHtml(text.slice(last, range.begin)) +
      `<span class="sq-${range.kind}">${escapeHtml(text.slice(range.begin, range.end))}</span>`;
    last = range.end;
  }
  $("marks").innerHTML = html + escapeHtml(text.slice(last)) + "\n";
  updateGutter(true);
  syncScroll();
}

function showLiveIssues(issues, text = sqlText().value) {
  state.live = { path: state.sql.path, text, issues };
  paintMarks();
  renderSqlProblems();
}

let reviewTimer = 0;
let reviewTurn = 0;
function scheduleReview(delay = 600) {
  clearTimeout(reviewTimer);
  reviewTimer = setTimeout(reviewNow, delay);
}

async function reviewNow() {
  const path = state.sql.path;
  if (!path) return;
  const text = sqlText().value;
  const turn = ++reviewTurn;
  let result;
  try {
    result = await window.pywebview.api.review_sql(path, text);
  } catch (error) {
    return;                                               // la revisión es una ayuda: sin aviso
  }
  if (turn !== reviewTurn || result.error || state.sql.path !== path) return;
  if (sqlText().value !== text) return;                   // ya cambió: viene otra revisión
  showLiveIssues(result.issues, text);
}

function diffView(diff, empty) {
  const pre = el("pre", { class: "diff" });
  for (const line of (diff || empty).split("\n")) {
    const kind = line.startsWith("+++") || line.startsWith("---") || line.startsWith("@@") ? "meta"
      : line.startsWith("+") ? "add" : line.startsWith("-") ? "del" : "";
    pre.append(kind ? el("span", { class: kind }, line) : line + "\n");
  }
  return pre;
}

// Cerrar la ventana con un SQL sin guardar, o con el Word del proyecto sin guardar: Python cancela el
// cierre y pregunta aquí. Primero el SQL (se pierde al cerrar), después el Word (queda abierto en Word).
async function confirmClose(event = {}) {
  if (sqlDirty()) {
    const choice = await ask({
      title: "SQL sin guardar",
      body: [el("p", {}, `${state.sql.path} tiene cambios sin guardar. Si cierra sin guardarlos, se pierden.`)],
      buttons: [{ label: "Cancelar", value: null }, { label: "Cerrar sin guardar", value: "discard", danger: true },
                { label: "Guardar el SQL", value: "save", primary: true }],
    });
    if (!choice) return;
    if (choice === "save" && !(await saveSql())) return;
    if (choice === "discard") {
      sqlText().value = state.sql.saved;
      updateSqlState();
    }
  }
  if (event.word) {
    const choice = await ask({
      title: "Word sin guardar",
      body: [el("p", {}, `${event.word} tiene cambios sin guardar en Word. La ventana valida y compila lo que está ` +
                "guardado, así que esos cambios todavía no se revisaron."),
             el("p", {}, "Si cierra sin guardar, el Word sigue abierto con sus cambios: nada se pierde.")],
      buttons: [{ label: "Cancelar", value: null }, { label: "Cerrar sin guardar el Word", value: "keep" },
                { label: "Guardar el Word y cerrar", value: "save", primary: true }],
    });
    if (!choice) return;
    if (choice === "save") await call("word_save");
  }
  await call("close_window");
}

// Antes de compilar: lo que se compila es lo guardado. Si el Word tiene cambios sin guardar, preguntar.
async function confirmWordSaved(action) {
  const word = await call("word_state");
  if (!word.unsaved) return true;
  const choice = await ask({
    title: "Word sin guardar",
    body: [el("p", {}, `${word.name} tiene cambios sin guardar en Word. Se ${action} lo último guardado, sin esos cambios.`)],
    buttons: [{ label: "Cancelar", value: null }, { label: `Usar lo guardado`, value: "saved" },
              { label: "Guardar el Word y seguir", value: "save", primary: true }],
  });
  if (!choice) return false;
  if (choice === "save") await call("word_save");
  return true;
}

// Antes de dejar el proyecto (volver a la biblioteca o abrir otro): el Word sigue abierto en Word,
// pero lo no guardado no se validó. Se ofrece guardarlo, como al cerrar la ventana.
async function leaveWord() {
  if (!state.project) return true;
  const word = await call("word_state");
  if (!word.unsaved) return true;
  const choice = await ask({
    title: "Word sin guardar",
    body: [el("p", {}, `${word.name} tiene cambios sin guardar en Word. La ventana valida y compila lo que está ` +
              "guardado, así que esos cambios todavía no se revisaron."),
           el("p", {}, "Si sale sin guardar, el Word sigue abierto con sus cambios: nada se pierde.")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Salir sin guardar el Word", value: "keep" },
              { label: "Guardar el Word y salir", value: "save", primary: true }],
  });
  if (!choice) return false;
  if (choice === "save") await call("word_save");
  return true;
}

// Antes de reemplazar el Word en la carpeta (restaurar) o de renombrar la carpeta: Word debe soltar el archivo.
async function wordMustClose(reason) {
  const word = await call("word_state");
  if (!word.open) return { close: false, save: false };
  const body = [el("p", {}, `${word.name} está abierto en Word. ${reason}, así que se cierra en Word y se vuelve a abrir al terminar.`)];
  if (word.unsaved) body.push(el("p", {}, "Tiene cambios sin guardar: guárdelos o descártelos."));
  const buttons = [{ label: "Cancelar", value: null }];
  if (word.unsaved) {
    buttons.push({ label: "Descartar los cambios del Word", value: "discard", danger: true },
                 { label: "Guardar el Word y seguir", value: "save", primary: true });
  } else {
    buttons.push({ label: "Cerrar el Word y seguir", value: "close", primary: true });
  }
  const choice = await ask({ title: "Word abierto", body, buttons });
  if (!choice) return null;
  return { close: true, save: choice === "save" };
}

// ------------------------------------------------------------------ SQL
const sqlText = () => $("sql-text");
const sqlDirty = () => state.sql.path !== null && sqlText().value !== state.sql.saved;

function fillSqlFiles() {
  const select = $("sql-file");
  select.replaceChildren(...state.project.sql.map((file) =>
    el("option", { value: file.path },
       file.calc ? `Cálculo: ${file.calc}` : file.formula ? `Fórmula de Reports: ${file.name}` : file.name)));
  if (!state.project.sql.length) select.append(el("option", { value: "" }, "El proyecto no tiene SQL editable"));
  if (state.sql.path) select.value = state.sql.path;
  const disabled = state.project.disabled_queries || [];
  $("sql-disabled").hidden = !disabled.length;
  $("sql-disabled-file").replaceChildren(...disabled.map((item) =>
    el("option", { value: item.name }, item.name)));
  updateSqlState();
}

async function refreshSqlList() {
  const details = await call("details");
  state.project.sql = details.sql;
  state.project.disabled_queries = details.disabled_queries;
  fillSqlFiles();
}

async function createSqlQuery() {
  const input = el("input", { type: "text", placeholder: "Ej.: VENTAS_MENSUALES", maxlength: "30" });
  const choice = await ask({ title: "Añadir consulta SQL",
    body: [el("p", {}, "Nombre de la consulta:"), input,
           el("p", { class: "hint" }, "Se crea en el proyecto y se abre aquí para editarla.")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Añadir", value: true, primary: true }] });
  if (!choice || !(await leaveSql())) return;
  const result = await call("create_query", input.value);
  await refreshSqlList();
  await openSql(result.path);
  renderVersions(result.versions);
  state.markersAt = null;
  toast(`Consulta ${result.name} añadida. Edite y guarde su SQL.`);
}

async function removeSqlQuery() {
  const file = state.project.sql.find((item) => item.path === state.sql.path);
  if (file && file.calc) return removeCalculation(file.calc);
  if (!file || !file.query) return;
  const choice = await ask({ title: file.custom ? "Eliminar consulta" : "Desactivar consulta",
    body: [el("p", {}, file.custom
      ? `Se eliminarán ${file.query} y su archivo SQL.`
      : `${file.query} dejará de participar en el proyecto. Su SQL se conservará para reactivarla.`),
      el("p", { class: "hint" }, SAVE_FIRST)],
    buttons: [{ label: "Cancelar", value: null },
              { label: file.custom ? "Eliminar" : "Desactivar", value: true, danger: true }] });
  if (!choice || !(await leaveSql())) return;
  const result = await call("remove_query", file.path);
  state.sql = { path: null, saved: "", stamp: null, outside: false };
  sqlText().value = "";
  $("marks").textContent = "";
  await refreshSqlList();
  if (state.project.sql.length) await openSql(state.project.sql[0].path);
  else { updateGutter(true); updateHighlight(true); updateSqlState(); renderSqlBase(); }
  renderVersions(result.versions);
  state.markersAt = null;
  toast(result.removed ? `Consulta ${result.name} eliminada.` : `Consulta ${result.name} desactivada.`);
}

async function activateSqlQuery() {
  const name = $("sql-disabled-file").value;
  if (!name || !(await leaveSql())) return;
  const result = await call("activate_query", name);
  await refreshSqlList();
  await openSql(result.path);
  renderVersions(result.versions);
  state.markersAt = null;
  toast(`Consulta ${name} reactivada.`);
}

async function openSql(path, show = false) {
  if (path !== state.sql.path && !(await leaveSql())) {
    $("sql-file").value = state.sql.path || "";
    return;
  }
  const file = await call("read_sql", path);
  state.sql = { path, saved: file.text, stamp: file.stamp, outside: false };
  sqlText().value = file.text;
  sqlText().scrollTop = 0;
  sqlText().scrollLeft = 0;
  $("sql-file").value = path;
  updateGutter(true);
  updateHighlight(true);
  updateSqlState();
  showLiveIssues(currentReviewIssues(), file.text);
  scheduleReview(0);
  renderSqlBase();
  if (show) selectTab("sql");
}

let reportedUnsaved = null;
function reportUnsaved() {
  const unsaved = sqlDirty() ? state.sql.path : null;
  if (unsaved !== reportedUnsaved) {
    reportedUnsaved = unsaved;
    window.pywebview.api.set_unsaved(unsaved);
  }
}

function updateSqlState() {
  reportUnsaved();
  const label = $("sql-state");
  const dirty = sqlDirty();
  label.className = dirty ? "dirty" : "muted";
  label.textContent = state.sql.outside ? "Cambió fuera de esta ventana" : dirty ? "Sin guardar" : "";
  $("sql-save").disabled = !dirty;
  $("sql-revert").disabled = !dirty && !state.sql.outside;
  const file = state.project && state.project.sql.find((item) => item.path === state.sql.path);
  $("sql-remove").disabled = !file || !(file.query || file.calc);
  $("sql-remove").textContent = file && file.calc ? "Quitar cálculo" : file && file.custom ? "Eliminar" : "Desactivar";
}

let gutterLines = 0;
function updateGutter(force = false) {
  const lines = sqlText().value.split("\n").length;
  if (force || lines !== gutterLines) {
    gutterLines = lines;
    const marked = new Map();
    const issues = state.live.path === state.sql.path ? state.live.issues : [];
    for (const issue of issues) {
      if (!marked.has(issue.line) || issue.severity === "error") marked.set(issue.line, issue);
    }
    $("gutter").replaceChildren(...Array.from({ length: lines }, (_, index) => {
      const issue = marked.get(index + 1);
      const number = String(index + 1) + (index + 1 < lines ? "\n" : "");
      return issue ? el("span", { class: issue.severity === "error" ? "ln-error" : "ln-aviso", title: issue.message }, number)
                   : document.createTextNode(number);
    }));
  }
  syncScroll();
}

function renderSqlProblems() {
  const box = $("sql-problems");
  const items = (state.validation && state.validation.items || []).filter((item) => item.file && item.file === state.sql.path);
  const review = state.live.path === state.sql.path ? state.live.issues : [];
  box.replaceChildren(...review.map((issue) => reviewCard(null, issue)), ...items.map(issueCard));
}

async function saveSql(force = false) {
  if (!state.sql.path) return true;
  const text = sqlText().value;
  const saved = await call("save_sql", state.sql.path, text, state.sql.stamp, force);
  if (saved.conflict) {
    const choice = await ask({
      title: "El archivo cambió",
      body: [el("p", {}, saved.message), el("p", {}, "¿Guardar de todos modos lo que escribió aquí, o recargar el archivo?")],
      buttons: [{ label: "Cancelar", value: null }, { label: "Recargar el archivo", value: "reload" },
                { label: "Guardar lo mío", value: "force", primary: true }],
    });
    if (choice === "force") return saveSql(true);
    if (choice === "reload") { await openSql(state.sql.path); }
    return false;
  }
  state.sql.saved = text;
  state.sql.stamp = saved.stamp;
  state.sql.outside = false;
  updateSqlState();
  toast(`${state.sql.path.split("/").pop()} guardado. Validando…`);
  return true;
}

async function sqlChangedOutside() {
  if (!sqlDirty()) {
    await openSql(state.sql.path);
    toast(`${state.sql.path.split("/").pop()} cambió fuera de esta ventana: se recargó.`);
  } else {
    state.sql.outside = true;
    updateSqlState();
  }
}

// Antes de salir del archivo (o del proyecto): guardar o descartar lo no guardado.
async function leaveSql() {
  if (!sqlDirty()) return true;
  const choice = await ask({
    title: "Cambios sin guardar",
    body: [el("p", {}, `Hay cambios sin guardar en ${state.sql.path}.`)],
    buttons: [{ label: "Cancelar", value: null }, { label: "Descartar los cambios", value: "discard", danger: true },
              { label: "Guardar el SQL", value: "save", primary: true }],
  });
  if (choice === "save") return saveSql();
  if (choice === "discard") {
    sqlText().value = state.sql.saved;
    updateGutter(true);
    updateHighlight(true);
    updateSqlState();
    return true;
  }
  return false;
}

// ------------------------------------------------------------------ versión base del SQL
function renderSqlBase() {
  const box = $("sql-base");
  const base = state.project && state.project.base;
  const path = state.sql.path;
  if (!path) { box.replaceChildren(); return; }
  if (!base) {
    box.replaceChildren(el("span", { class: "label" }, "Este proyecto no se migró de Oracle Reports: no tiene versión base."));
    return;
  }
  if (!base.files.includes(path)) {
    if (path.includes("/")) {
      box.replaceChildren(el("span", { class: "label" },
        "Ajuste de fórmula hecho después de la migración: en la versión base se usa la función del .rdf."),
        el("button", { onclick: () => run(() => backToBase(path, true)) }, "Volver a la base"));
    } else {
      box.replaceChildren(el("span", { class: "label" }, "Consulta agregada después de la migración: no está en la versión base."));
    }
    return;
  }
  box.replaceChildren(
    el("span", { class: "label", title: base.reason }, el("b", {}, "Versión base: "), `${base.reason} (${base.label})`),
    el("button", { onclick: () => run(() => compareWithBase(path)) }, "Comparar con la base"),
    el("button", { onclick: () => run(() => backToBase(path)) }, "Volver a la base"));
}

async function compareWithBase(path) {
  const pending = sqlDirty() ? [el("p", { class: "hint" }, "Se compara lo guardado; los cambios sin guardar no se incluyen.")] : [];
  const { diff } = await call("diff_base", path);
  await ask({ title: `${path.split("/").pop()} frente a la versión base`,
    body: [...pending, diffView(diff, "Igual a la versión base.")],
    buttons: [{ label: "Cerrar", value: true, primary: true }] });
}

async function backToBase(path, adjustment = false) {
  const choice = await ask({ title: "Volver a la versión base",
    body: [el("p", {}, adjustment ? `Se quita ${path.split("/").pop()}: la fórmula vuelve a usar la función del .rdf.`
                                  : `${path.split("/").pop()} volverá a como quedó en la migración.`),
           el("p", { class: "hint" }, SAVE_FIRST),
           sqlDirty() ? el("p", {}, "Los cambios sin guardar de este archivo se descartan.") : null],
    buttons: [{ label: "Cancelar", value: null }, { label: "Volver a la base", value: true, primary: true }] });
  if (!choice) return;
  const restored = await call("restore_base", path);
  state.sql.saved = sqlText().value;                       // ya no hay nada que preguntar al recargar
  if (restored.removed.includes(path)) {
    state.sql = { path: null, saved: "", stamp: null, outside: false };
    sqlText().value = "";
    $("marks").textContent = "";
    await refreshSqlList();
    if (state.project.sql.length) await openSql(state.project.sql[0].path);
  } else {
    await openSql(path);
  }
  renderVersions(restored.versions);
  toast(restored.written.length || restored.removed.length ? "Volvió a la versión base. Validando…"
                                                            : "Ya era igual a la versión base.");
}

async function allBackToBase() {
  const choice = await ask({ title: "Volver todo el SQL a la versión base",
    body: [el("p", {}, "Todas las consultas y fórmulas de la versión base volverán a como quedaron en la migración, " +
             "y los ajustes de fórmulas hechos después se quitan. Las consultas agregadas después no se tocan."),
           el("p", { class: "hint" }, SAVE_FIRST)],
    buttons: [{ label: "Cancelar", value: null }, { label: "Volver todo a la base", value: true, primary: true }] });
  if (!choice || !(await leaveSql())) return;
  const restored = await call("restore_base");
  state.sql.saved = sqlText().value;
  await refreshSqlList();
  const keep = state.sql.path && state.project.sql.some((file) => file.path === state.sql.path);
  state.sql = keep ? state.sql : { path: null, saved: "", stamp: null, outside: false };
  if (keep) await openSql(state.sql.path);
  else if (state.project.sql.length) await openSql(state.project.sql[0].path);
  renderVersions(restored.versions);
  const count = restored.written.length + restored.removed.length;
  toast(count ? `${plural(count, "archivo volvió", "archivos volvieron")} a la versión base.`
              : "El SQL ya era igual a la versión base.");
}

function renderBaseCard() {
  const box = $("base-card");
  const base = state.project.base;
  if (!base) {
    box.replaceChildren();                                  // proyecto no migrado de Oracle Reports
    return;
  }
  const changes = el("div", {});
  box.replaceChildren(el("article", { class: "version base" },
    el("div", { class: "top" }, el("span", { class: "when" }, "Versión base del SQL"),
      el("span", { class: "badge base" }, "Permanente")),
    el("div", { class: "reason" }, `${base.reason}. ${base.label}, ${plural(base.files.length, "archivo", "archivos")}.`),
    el("div", { class: "size" }, `Espacio: ${versionSize(base.size)}`),
    base.note ? el("div", { class: "note" }, `Descripción: ${base.note}`) : null,
    el("div", { class: "buttons" },
      el("button", { onclick: () => run(() => toggleChanges(base, changes, false, true)) }, "Ver cambios"),
      el("button", { onclick: () => run(() => describeVersion(base)) },
        base.note ? "Editar descripción" : "Añadir descripción"),
      el("button", { onclick: () => run(allBackToBase) }, "Volver todo el SQL a la base")),
    changes));
}

function insertTab(event) {
  if (event.key !== "Tab" || event.ctrlKey || event.altKey) return;
  event.preventDefault();
  const area = sqlText();
  area.setRangeText("    ", area.selectionStart, area.selectionEnd, "end");
  area.dispatchEvent(new Event("input"));
}

// ------------------------------------------------------------------ versiones
function versionSize(bytes) {
  const units = ["B", "KB", "MB", "GB"];
  let value = Math.max(0, Number(bytes) || 0);
  let unit = 0;
  while (value >= 1024 && unit < units.length - 1) { value /= 1024; unit += 1; }
  return `${new Intl.NumberFormat("es-PE", { maximumFractionDigits: 1 }).format(value)} ${units[unit]}`;
}

function renderVersions(versions) {
  state.project.versions = versions;
  renderBaseCard();
  const box = $("versions");
  box.replaceChildren();
  if (!versions.length) {
    box.append(el("p", { class: "empty" }, "Este proyecto todavía no tiene versiones."));
    return;
  }
  for (const version of versions) {
    const badge = version.valid === true ? ["valid", "Válida"] : version.valid === false ? ["invalid", "Con errores"]
      : ["", "Sin compilar"];
    const changes = el("div", {});
    const card = el("article", { class: `version${version.permanent ? " permanent" : ""}` },
      el("div", { class: "top" }, el("span", { class: "when" }, version.label),
        el("span", { class: `badge ${badge[0]}` }, badge[1]),
        version.permanent ? el("span", { class: "badge base" }, "Permanente") : null),
      el("div", { class: "reason" }, version.reason),
      el("div", { class: "size" }, `Espacio: ${versionSize(version.size)}`),
      version.note ? el("div", { class: "note" }, `Descripción: ${version.note}`) : null,
      el("div", { class: "buttons" },
        el("button", { onclick: () => run(() => toggleChanges(version, changes)) }, "Ver cambios"),
        el("button", { onclick: () => run(() => restoreVersion(version)) }, "Restaurar"),
        el("button", { onclick: () => run(() => describeVersion(version)) },
          version.note ? "Editar descripción" : "Añadir descripción"),
        el("button", { onclick: () => run(() => changeVersionProtection(version)) },
          version.permanent ? "Quitar permanencia" : "Hacer permanente"),
        version.permanent ? null : el("button", { class: "danger",
          onclick: () => run(() => removeVersion(version)) }, "Eliminar")),
      changes);
    box.append(card);
    if (state.open.has(version.id)) run(() => toggleChanges(version, changes, true));
  }
}

async function describeVersion(version) {
  const input = el("input", { type: "text", maxlength: "200", value: version.note || "",
    placeholder: "Para reconocer esta versión más adelante" });
  const choice = await ask({ title: "Descripción de la versión",
    body: [el("p", {}, `Versión del ${version.label}.`), input],
    buttons: [{ label: "Cancelar", value: null }, { label: "Guardar descripción", value: true, primary: true }] });
  if (!choice) return;
  const result = await call("describe_version", version.id, input.value);
  state.project.base = result.base;
  renderVersions(result.versions);
  toast("Descripción guardada.");
}

async function changeVersionProtection(version) {
  if (version.permanent) {
    const choice = await ask({ title: "Quitar permanencia",
      body: [el("p", {}, `La versión del ${version.label} volverá a la rotación de copias recientes. ` +
        "Podrá eliminarla y la herramienta podría hacerlo al guardar otras versiones.")],
      buttons: [{ label: "Cancelar", value: null }, { label: "Quitar permanencia", value: true }] });
    if (!choice) return;
  }
  const result = await call("mark_version_permanent", version.id, !version.permanent);
  renderVersions(result.versions);
  toast(version.permanent ? "La versión dejó de ser permanente." : "La versión quedó permanente.");
}

async function removeVersion(version) {
  const onlyValid = version.valid === true && !state.project.versions.some((item) =>
    item.id !== version.id && item.valid === true);
  const choice = await ask({ title: "Eliminar versión",
    body: [el("p", {}, `Se eliminará la copia del ${version.label} (${versionSize(version.size)}).`),
      version.note ? el("p", {}, `Descripción: ${version.note}`) : null,
      onlyValid ? el("p", { class: "dt-warn" },
        "Es la única copia marcada como válida. Si la elimina, no quedará una versión validada para restaurar.") : null,
      el("p", {}, "Esta copia no se podrá restaurar después de eliminarla.")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Eliminar versión", value: true, danger: true }] });
  if (!choice) return;
  const result = await call("delete_saved_version", version.id);
  state.open.delete(version.id);
  renderVersions(result.versions);
  toast(`Versión eliminada. Espacio liberado: ${versionSize(result.freed)}.`);
}

async function toggleChanges(version, box, keep = false, base = false) {
  if (box.childNodes.length && !keep) {
    box.replaceChildren();
    state.open.delete(version.id);
    return;
  }
  if (!base) state.open.add(version.id);
  const { changes } = base ? await call("compare_base") : await call("compare", version.id);
  if (!changes.length) {
    box.replaceChildren(el("p", { class: "hint" }, base ? "El SQL actual es igual a la versión base."
                                                         : "El proyecto actual es igual a esta versión."));
    return;
  }
  const list = el("ul", { class: "changes" });
  for (const change of changes) {
    const diff = el("div", {});
    const name = change.generated ? el("span", { class: "code" }, change.path)
      : el("button", { class: "link code", onclick: () => run(() => toggleDiff(version, change.path, diff, base)) },
           change.path);
    let status = change.status + (change.generated ? ", se rehace al compilar" : "");
    if (base && change.status === "solo ahora") {
      status = change.path.split("/").length > 2 ? "ajuste posterior (la base usa la función del .rdf)"
                                                  : "agregada después de la migración";
    }
    list.append(el("li", {}, name, el("span", { class: "status-text" }, status)), diff);
  }
  box.replaceChildren(el("p", { class: "hint" }, base ? "Diferencias entre la versión base y el SQL actual:"
                                                     : "Diferencias entre esta versión y el proyecto actual:"), list);
}

async function toggleDiff(version, path, box, base = false) {
  if (box.childNodes.length) { box.replaceChildren(); return; }
  if (base && !path.startsWith("generado/")) return;
  const { diff } = base ? await call("diff_base", path.slice("generado/".length))
                        : await call("diff", version.id, path);
  box.replaceChildren(diffView(diff, "Sin diferencias de texto."));
}

// Las versiones solo se crean con «Guardar versión»: antes de un cambio grande se recuerda.
const SAVE_FIRST = "Si quiere poder volver a como está ahora, guarde antes una versión en «Versiones».";

async function restoreVersion(version) {
  if (!(await leaveSql())) return;
  const choice = await ask({
    title: "Restaurar versión",
    body: [el("p", {}, `El proyecto volverá a la versión del ${version.label} (${version.reason}).`),
           el("p", {}, "El estado actual no se guarda como versión: si quiere conservarlo, cancele y use antes " +
             "«Guardar versión». La versión de origen permanece intacta.")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Restaurar", value: true, primary: true }],
  });
  if (!choice) return;
  const word = await wordMustClose("Restaurar reemplaza el Word de la carpeta");
  if (!word) return;
  if (word.close) await call("word_close", word.save);
  const restored = await call("restore", version.id);
  if (word.close) await call("open_word");
  state.project.sql = restored.details.sql;
  fillSqlFiles();
  if (state.sql.path) await openSql(state.sql.path).catch(() => {});
  state.open.clear();
  renderVersions(restored.versions);
  toast(`Restaurada la versión del ${restored.restored.label}. Validando…`);
}

async function saveVersion() {
  const note = $("note").value;
  const saved = await call("save_version", note);
  $("note").value = "";
  renderVersions(saved.versions);
  toast(saved.version ? `Versión guardada: ${saved.version.label}.` : "El proyecto no tiene archivos para guardar.");
}

// ------------------------------------------------------------------ crear proyectos
function pageInput(value) {
  return el("input", { type: "text", id: "page", value: value || "", maxlength: "6", placeholder: "XX",
                       autocomplete: "off" });
}

function descriptionInput(value) {
  return el("input", { type: "text", id: "description", value: value || "", maxlength: "80", autocomplete: "off",
                       placeholder: "Por ejemplo: Control de materiales de préstamos" });
}

function descriptionFields(value) {
  return [el("label", { for: "description" }, "Descripción (opcional)"), descriptionInput(value),
    el("p", { class: "hint" }, "Va en el nombre de la carpeta, después de la página y el código: " +
      "«P31 - EJ_MATERIALES - Control de materiales». Sin descripción queda «P31 - EJ_MATERIALES».")];
}

async function pickFile(picker, history = picker) {
  const key = `fileDialog.${history}.directory`;
  let directory = null;
  try { directory = localStorage.getItem(key); } catch (error) { /* sin almacenamiento */ }
  const picked = await call(picker, directory);
  if (picked.path && picked.directory) {
    try { localStorage.setItem(key, picked.directory); } catch (error) { /* sin almacenamiento */ }
  }
  return picked;
}

// Reporte original opcional: con él, los marcadores se resuelven con el Modelo de Datos de Reports
// (lo mismo que «proyecto crear --word … --reports …» en la línea de comandos).
function reportsField() {
  const input = el("input", { type: "text", id: "reports", value: "", readonly: "readonly",
                              placeholder: "Ninguno", autocomplete: "off" });
  const pick = el("button", { type: "button", onclick: () => run(async () => {
    const picked = await pickFile("pick_rdf");
    if (picked.path) input.value = picked.path;
  }) }, "Examinar…");
  const clear = el("button", { type: "button", class: "link", onclick: () => { input.value = ""; } }, "Quitar");
  return [el("label", { for: "reports" }, "Reporte original (.rdf, .rex o .xml, opcional)"),
    el("div", { class: "row" }, input, pick, clear),
    el("p", { class: "hint" }, "Con el reporte de Oracle Reports, el proyecto toma sus consultas, fórmulas y parámetros.")];
}

async function targetWordClosed(path) {
  const word = await call("target_word_state", path);
  if (!word.open) return true;
  const body = [el("p", {}, `${word.name} está abierto en Word. Volver a cargarlo reemplaza ese archivo, así que ` +
    "se cierra en Word antes de seguir.")];
  if (word.unsaved) body.push(el("p", {}, "Tiene cambios sin guardar: guárdelos o descártelos."));
  const buttons = [{ label: "Cancelar", value: null }];
  if (word.unsaved) {
    buttons.push({ label: "Descartar los cambios del Word", value: "discard", danger: true },
                 { label: "Guardar el Word y seguir", value: "save", primary: true });
  } else {
    buttons.push({ label: "Cerrar el Word y seguir", value: "close", primary: true });
  }
  const choice = await ask({ title: "Word abierto", body, buttons });
  if (!choice) return false;
  await call("close_target_word", path, choice === "save");
  return true;
}

function creationNote(created) {
  return created.note ? [el("p", { class: "hint" }, created.note)] : [];
}

function diagnosticsList(items) {
  return el("div", {}, items.map(issueCard));
}

// ------------------------------------------------------------------ ayuda: cómo hacer el Word
// Dos caminos: migrar un reporte de Oracle Reports (capturas + prompt de plantillas) o crear uno
// nuevo desde cero (prompt que conversa, propone y entrega el Word y las consultas).
// Las imágenes de ejemplo son figuras de la documentación de Oracle (demo HR, datos ficticios): se
// muestran desde docs.oracle.com, no se copian a la instalación. Sin internet, se ve el enlace.
const ORACLE_DOC = "https://docs.oracle.com/middleware/12213/formsandreports/build-reports/orbr_graphics003.htm";
const ORACLE_IMG = "https://docs.oracle.com/middleware/12213/formsandreports/build-reports/img/";

// En los textos: [[tecla]] es una tecla, «Botón» el nombre de un botón o una opción y `x` un archivo o código.
const HELP_PATHS = {
  rdf: {
    tab: "Tengo el reporte en Oracle Reports",
    sub: "Migrar un .rdf: la IA dibuja el Word a partir de capturas",
    prompt: "rdf",
    steps: [
      { phase: "En Oracle Reports Builder", title: "Capture el diseño (Layout Model)",
        text: "Abra el .rdf y vaya a «Paper Layout». Acerque el zoom hasta que se lean los nombres de los campos " +
          "(`F_…`) y capture con [[Windows]] + [[Mayús]] + [[S]].",
        tip: "Si el reporte es grande, haga varias capturas: arriba, el detalle y los totales.",
        figure: ["orbrgraphics_lay.gif", "Así se ve el Paper Layout (ejemplo de la documentación de Oracle)."] },
      { title: "Capture el reporte impreso, con datos",
        text: "Ejecute el reporte (vista previa o PDF) y capture una hoja.",
        warn: "Tape los datos personales antes de enviarla: la IA solo necesita ver la forma.",
        figure: ["orbrgraphics_border.gif", "El mismo reporte ya impreso (ejemplo de la documentación de Oracle)."] },
      { phase: "En la IA (ChatGPT, Claude, Copilot…)", title: "Pegue el prompt y adjunte las capturas",
        text: "Use una IA que acepte imágenes y pueda ejecutar código.", action: "prompt" },
      { title: "Diga cómo debe comportarse (opcional)",
        text: "Al final del mensaje escriba lo que quiera, por ejemplo: “una hoja por cliente”, “los títulos solo " +
          "al inicio”, “ocultar filas en cero”, “firmas al pie de la última hoja”." },
      { phase: "En Word", title: "Revise los marcadores de color",
        text: "Descargue el .docx y ábralo. Verde indica confianza alta, amarillo media y violeta baja. " +
          "Revise los nombres en el Layout Model. El resaltado rojo del compilador señala errores de grupos.",
        warn: "Al terminar, ponga todos los marcadores en negro: el dato se imprime con el color de su marcador." },
      { phase: "En esta ventana", title: "Cree el proyecto con el Word y el .rdf",
        text: "«Nuevo desde Word…», elija el .docx y, en «Reporte original», el .rdf. Escriba la página de APEX.",
        tip: "Con el .rdf, el proyecto toma solo las consultas, fórmulas, parámetros y máscaras.", action: "new" },
      { title: "Revise, compile y publique",
        text: "Corrija lo que marque «Problemas» (cada aviso dice cómo), mire la «Vista previa», pulse «Compilar» " +
          "y siga «Paso a paso para APEX»." },
    ],
  },
  nuevo: {
    tab: "Es un reporte nuevo",
    sub: "Desde cero: la IA pregunta, propone y entrega el Word y el SQL",
    prompt: "nuevo",
    steps: [
      { phase: "Antes de empezar", title: "Reúna lo que necesita",
        text: "Para qué es el reporte, qué filtros elige el usuario (fechas, códigos…) y la estructura de las " +
          "tablas de donde salen los datos.",
        tip: "Sirve pegar un DESCRIBE, el CREATE TABLE o un SELECT que ya use. Un dibujo, un Excel o un reporte " +
          "parecido ayudan como referencia." },
      { phase: "En la IA (ChatGPT, Claude, Copilot…)", title: "Pegue el prompt y cuente su reporte",
        text: "Al final del prompt describa con sus palabras qué quiere ver y dónde, y pegue la estructura de " +
          "sus tablas.", action: "prompt" },
      { title: "Responda sus preguntas y revise el plan",
        text: "La IA le propone las consultas con su SQL, los filtros y qué va en cada parte de la hoja. Pida " +
          "cambios hasta que esté conforme y dígale que lo genere." },
      { title: "Descargue el Word y los SQL",
        text: "Un .docx y un archivo `q_<consulta>.sql` por cada consulta." },
      { phase: "En esta ventana", title: "Cree el proyecto con el Word",
        text: "«Nuevo desde Word…», elija el .docx (sin reporte original) y escriba la página de APEX.",
        action: "new" },
      { title: "Ponga los SQL de la IA",
        text: "Copie los `q_*.sql` en la carpeta `generado` del proyecto («Abrir la carpeta», en «Proyecto»), " +
          "reemplazando los provisionales, o pegue cada SELECT en la pestaña «SQL».",
        tip: "La ventana los reconoce sola: los `:P_…` del SQL se agregan como filtros (Page Items)." },
      { title: "Revise, compile y publique",
        text: "Corrija lo que marque «Problemas», mire la «Vista previa», pulse «Compilar» y siga " +
          "«Paso a paso para APEX»." },
    ],
  },
};

// [[tecla]] -> <kbd>, «Botón» -> nombre resaltado, `archivo` -> código, **texto** -> negrita; el resto, texto.
function richText(text) {
  return String(text).split(/(\[\[[^\]]+\]\]|«[^»]+»|`[^`]+`|\*\*[^*]+\*\*)/).filter(Boolean).flatMap((part) =>
    part.startsWith("[[") ? el("kbd", {}, part.slice(2, -2))
      : part.startsWith("**") ? el("b", {}, part.slice(2, -2))
      : part.startsWith("«") ? el("span", { class: "ui-name" }, part.slice(1, -1))
      : part.startsWith("`") ? el("code", { class: "inline" }, pageItemParts(part.slice(1, -1), true))
      : pageItemParts(part));
}

function helpFigure([file, caption]) {
  const img = el("img", { src: ORACLE_IMG + file, alt: caption, loading: "lazy" });
  const figure = el("figure", { class: "help-fig", title: "Clic para agrandar" }, img,
    el("figcaption", {}, caption, " ", el("button", { class: "link", onclick: (event) => {
      event.stopPropagation(); run(() => call("open_url", ORACLE_DOC)); } }, "Ver en la documentación")));
  figure.addEventListener("click", () => figure.classList.toggle("zoom"));
  img.addEventListener("error", () => img.replaceWith(el("div", { class: "help-fig-off" },
    "Sin internet no se puede mostrar el ejemplo.")));
  return figure;
}

function helpSection(key) {
  const path = HELP_PATHS[key];
  const copy = (button) => run(async () => {
    const { text } = await call("ai_prompt", path.prompt);
    await copyText(text, "Prompt copiado: péguelo en la IA.");
    button.textContent = "✓ Prompt copiado";
    button.classList.add("done");
  });
  const action = (kind) => {
    if (kind === "prompt") {
      const button = el("button", { class: "primary", onclick: () => copy(button) }, "Copiar el prompt");
      return button;
    }
    return el("button", { class: "primary", onclick: () => {
      $("modal-buttons").querySelector("button").click(); run(newFromDocx); } }, "Nuevo desde Word…");
  };
  const items = [];
  path.steps.forEach((step, index) => {
    if (step.phase) items.push(el("li", { class: "step-phase" }, step.phase));
    items.push(el("li", { class: "step" },
      el("span", { class: "step-num" }, index + 1),
      el("div", { class: "step-body" },
        el("div", { class: "step-title" }, step.title),
        el("p", { class: "step-text" }, richText(step.text)),
        step.tip ? el("p", { class: "step-note tip" }, el("b", {}, "Consejo. "), richText(step.tip)) : null,
        step.warn ? el("p", { class: "step-note warn" }, el("b", {}, "Importante. "), richText(step.warn)) : null,
        step.figure ? helpFigure(step.figure) : null,
        step.action ? el("div", { class: "step-actions" }, action(step.action)) : null)));
  });
  return el("ol", { class: "stepper" }, items);
}

async function showWordHelp(start = "rdf") {
  const body = el("div", { class: "help-path" });
  const tabs = el("div", { class: "help-choice", role: "tablist" });
  const select = (key) => {
    tabs.querySelectorAll("button").forEach((button) => {
      const active = button.dataset.key === key;
      button.classList.toggle("active", active);
      button.setAttribute("aria-selected", active ? "true" : "false");
    });
    body.replaceChildren(helpSection(key));
  };
  tabs.append(...Object.entries(HELP_PATHS).map(([key, path]) =>
    el("button", { "data-key": key, role: "tab", onclick: () => select(key) },
      el("span", { class: "choice-title" }, path.tab), el("span", { class: "choice-sub" }, path.sub))));
  select(start);
  await openPopup("¿Cómo hago el Word del reporte?", () => [
    el("div", { class: "buttons" },
      el("button", { onclick: () => run(() => call("open_documentation", "manual")) }, "Abrir el manual ilustrado"),
      el("button", { onclick: () => run(() => call("open_documentation", "ia")) }, "Abrir la guía para IA")),
    el("p", { class: "lead" }, "Elija su caso y siga los pasos en orden."), tabs, body]);
}

async function newFromDocx() {
  const picked = await pickFile("pick_docx");
  if (!picked.path) return;
  const replaces = picked.replaces || [];
  const body = [el("p", {}, `Se creará el proyecto a partir de ${picked.name}.`),
    el("label", { for: "page" }, "Página APEX de los filtros (P42_…)"), pageInput(picked.page),
    el("p", { class: "hint" }, "Déjelo vacío para usar XX y cambiarlo después."),
    ...descriptionFields(picked.description), ...reportsField()];
  if (replaces.length) {
    body.push(el("p", {}, "Ya existe un proyecto con ese nombre. Se reemplazarán estos archivos (no se guardan como versión):"),
      el("ul", {}, replaces.map((path) => el("li", { class: "code" }, path))));
  }
  const choice = await ask({ title: "Nuevo proyecto desde Word", body,
    buttons: [{ label: "Cancelar", value: null }, { label: replaces.length ? "Volver a cargar el Word" : "Crear", value: true, primary: true }] });
  if (!choice) return;
  const page = $("page").value;
  const description = $("description").value;
  const reports = $("reports").value;
  // Volver a cargar reemplaza el Word de la carpeta: Word tiene que soltarlo antes.
  if (replaces.length && !(await targetWordClosed(picked.path))) return;
  const done = busy("Nuevo proyecto desde Word", "Leyendo el Word y creando el proyecto…");
  let created;
  try {
    created = await call("new_from_docx", picked.path, page, replaces.length > 0, description, reports);
  } finally { done(); }
  await afterCreation(created, [...creationNote(created), ...(created.summary ? [el("pre", {}, created.summary)] : [])]);
}

async function replaceWord() {
  const picked = await pickFile("pick_docx", "replace_word");
  if (!picked.path) return;
  const choice = await ask({ title: "Reemplazar el Word del proyecto",
    body: [el("p", {}, `Se usará ${picked.name} como nueva plantilla de este proyecto.`),
      el("p", {}, "Las consultas SQL, los Page Items y los ajustes existentes se conservan."),
      el("p", { class: "hint" }, SAVE_FIRST),
      el("p", { class: "hint" }, "El Word nuevo se revisa antes de sustituir el actual. Si tiene errores, no se reemplaza.")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Reemplazar Word", value: true, primary: true }] });
  if (!choice || !(await leaveSql())) return;
  const word = await wordMustClose("Reemplazar la plantilla cambia el archivo del proyecto");
  if (!word) return;
  const done = busy("Reemplazar Word", "Revisando el Word nuevo…");
  let result;
  try { result = await call("replace_word", picked.path, word.close, word.save); } finally { done(); }
  if (!result.replaced) {
    await ask({ title: "No se reemplazó el Word", body: [el("ul", {}, result.errors.map((error) => el("li", {}, error))),
      result.reopen_warning ? el("p", {}, result.reopen_warning) : null],
      buttons: [{ label: "Aceptar", value: true, primary: true }] });
    return;
  }
  enterProject(result.details);
  toast(result.reopen_warning || "Word actualizado.");
}

async function afterCreation(created, extra) {
  if (!created.created) {
    await ask({ title: "No se creó el proyecto", body: [diagnosticsList(created.items)],
                buttons: [{ label: "Aceptar", value: true, primary: true }] });
    return;
  }
  enterProject(created.project);
  await ask({ title: "Proyecto creado",
    body: [el("p", {}, "Abra el Word con «Abrir Word» y edítelo: cada vez que lo guarde, esta ventana lo valida."),
           ...extra],
    buttons: [{ label: "Aceptar", value: true, primary: true }] });
}

// ------------------------------------------------------------------ administrar (Page Items, orígenes y objetos locales)
// Page Items, esquema y DB link de tablas y funciones, objetos locales e instrucciones para APEX.
async function loadAdmin() {
  if (!state.project) return;
  const items = await call("page_items");
  const sources = await call("sources");
  const calcs = await call("calculations");
  $("admin").replaceChildren(itemsSection(items), calcSection(calcs), sourcesSection(sources), localSection(sources.local));
}

// ------------------------------------------------------------------ cálculos
// Columnas calculadas (CUOTAS.SALDO), datos del reporte (REPORTE.PERIODO) y totales con nombre.
const CALC_TYPES = [["NUMBER", "Un número"], ["VARCHAR2", "Un texto"], ["DATE", "Una fecha"]];
const CALC_FUNCTIONS = [["SUM", "Suma"], ["COUNT", "Cantidad (cuántas filas tienen valor)"], ["AVG", "Promedio"],
                        ["MIN", "Mínimo"], ["MAX", "Máximo"]];

function calcHelp(open = false) {
  const row = (want, use, word) => el("tr", {}, el("td", {}, want), el("td", {}, use), el("td", {}, el("code", {}, word)));
  return el("details", { class: "mk-help", ...(open ? { open: "" } : {}) },
    el("summary", {}, "¿Qué cálculo necesito?"),
    el("table", {},
      el("tr", {}, el("th", {}, "Si quiere…"), el("th", {}, "Cree"), el("th", {}, "Y en el Word escriba")),
      row("una cuenta con los datos de cada fila (saldo = total − pagado)", "una columna calculada de esa consulta",
          "{{COLUMN:CUOTAS.SALDO}}"),
      row("un valor que se calcula una sola vez (un porcentaje general, un texto armado con parámetros)",
          "un dato del reporte (REPORTE)", "{{FIELD:REPORTE.PERIODO}}"),
      row("sumar, contar o promediar una columna y usar el resultado en otra cuenta", "un total con nombre",
          "{{FIELD:CUOTAS.TOTAL_PAGADO}}"),
      row("un saldo que va sumando fila a fila", "un total con nombre, acumulado", "{{COLUMN:CUOTAS.ACUMULADO}}")),
    el("p", {}, "Si solo quiere el total al pie de una tabla, no necesita un cálculo: use ",
       el("code", {}, "{{SUM:CUOTAS.MONTO}}"), " en la fila de totales."));
}

function calcSection(data) {
  const rows = data.items.map((item) => el("tr", {},
    el("td", {}, el("code", {}, item.key)),
    el("td", {}, (item.kind === "total" ? "Total: " : item.owner === data.report ? "Dato del reporte: "
                 : "Columna calculada: ") + item.text),
    el("td", { class: "calc-actions" },
      el("button", { onclick: () => run(() => editCalculation(item)) },
         item.kind === "total" ? "Cambiar" : "Escribir la cuenta"),
      el("button", { class: "danger", onclick: () => run(() => removeCalculation(item.key)) }, "Quitar"))));
  return el("section", { class: "card admin" },
    el("h2", {}, "Cálculos"),
    el("p", { class: "lead" }, "Cuentas que hace el reporte además del SQL. En el Word se usan como cualquier columna."),
    el("p", { class: "hint" }, "Una columna calculada se calcula en cada fila de su consulta; un dato del reporte, una " +
      "sola vez; un total con nombre suma, cuenta o promedia una columna."),
    calcHelp(),
    data.items.length
      ? el("table", { class: "admin-table" },
          el("tr", {}, el("th", {}, "Nombre"), el("th", {}, "Qué es"), el("th", {}, "")), ...rows)
      : el("p", { class: "muted" }, "Este proyecto todavía no tiene cálculos."),
    el("div", { class: "row" }, el("button", { onclick: () => run(newCalculation) }, "+ Nuevo cálculo")));
}

// El formulario del diálogo: cada cambio queda en spec; se vuelve a dibujar al cambiar el tipo o la consulta.
function calcForm(data, spec, editing) {
  const box = el("div", { class: "calc-form" });
  const queries = Object.keys(data.queries);
  const draw = () => {
    const total = spec.kind === "total";
    if (total && spec.owner === data.report) spec.owner = queries[0] || "";
    const owners = total ? queries : [...queries, data.report];
    const ownFormulas = data.items.filter((item) => item.kind === "formula" && item.owner === spec.owner)
      .map((item) => item.name);
    const columns = [...(data.queries[spec.owner] || []), ...ownFormulas];
    const preview = el("p", { class: "calc-preview" });
    const showPreview = () => {
      const key = `${spec.owner}.${spec.name || (total ? "TOTAL_PAGADO" : "SALDO")}`;
      preview.replaceChildren("En el Word: ", el("code", {}, `{{FIELD:${key}}}`),
        ...(spec.owner === data.report ? [" (en cualquier lugar del documento)."]
          : [" o, en la fila que se repite de una tabla de ", spec.owner, ", ", el("code", {}, `{{COLUMN:${key}}}`), "."]));
    };
    const kind = (value, title, text) => el("label", { class: "calc-kind" },
      el("input", { type: "radio", name: "calc-kind", value, ...(spec.kind === value ? { checked: "" } : {}),
                    ...(editing ? { disabled: "" } : {}),
                    onchange: () => { spec.kind = value; draw(); } }),
      el("span", {}, el("b", {}, title), el("br"), text));
    const name = el("input", { type: "text", value: spec.name, maxlength: "30", placeholder: total ? "TOTAL_PAGADO" : "SALDO",
                               autocomplete: "off", spellcheck: "false", ...(editing ? { disabled: "" } : {}),
                               oninput: () => { name.value = name.value.toUpperCase().replace(/[^A-Z0-9_$#]/g, "");
                                                spec.name = name.value; showPreview(); } });
    const owner = el("select", { onchange: () => { spec.owner = owner.value; spec.column = ""; spec.restart = []; draw(); },
                                 ...(editing ? { disabled: "" } : {}) },
      ...owners.map((query) => el("option", { value: query, ...(query === spec.owner ? { selected: "" } : {}) },
        query === data.report ? "REPORTE: una sola vez para todo el reporte" : `${query}: en cada fila de ${query}`)));
    const parts = [
      kind("formula", "Una cuenta propia", "Por ejemplo, saldo = total − pagado. Se escribe en PL/SQL, como en una consulta."),
      kind("total", "Un total con nombre", "Suma, cantidad, promedio, mínimo o máximo de una columna; puede ir acumulando fila a fila."),
      el("label", {}, total ? "Recorre la consulta" : "Se calcula", owner),
      el("label", {}, "Nombre", name),
    ];
    if (!total) {
      const type = el("select", { onchange: () => { spec.type = type.value; } },
        ...CALC_TYPES.map(([value, label]) => el("option", { value, ...(value === spec.type ? { selected: "" } : {}) }, label)));
      parts.push(el("label", {}, "El resultado es", type),
        el("p", { class: "hint" }, spec.owner === data.report
          ? "Un dato del reporte lee parámetros, constantes y totales con nombre (no columnas: no tiene una fila)."
          : `Lee las columnas de la misma fila de ${spec.owner || "la consulta"} con dos puntos: `,
          ...(spec.owner === data.report ? [] : [el("code", {}, ":" + ((data.queries[spec.owner] || [])[0] || "MONTO")), "."]),
          " Al crearlo se abre su archivo en la pestaña SQL con un ejemplo: escriba la cuenta y guarde."));
    } else {
      if (!columns.includes(spec.column)) spec.column = columns[0] || "";
      const fn = el("select", { onchange: () => { spec.function = fn.value; } },
        ...CALC_FUNCTIONS.map(([value, label]) => el("option", { value, ...(value === spec.function ? { selected: "" } : {}) }, label)));
      const column = el("select", { onchange: () => { spec.column = column.value; } },
        ...columns.map((name) => el("option", { value: name, ...(name === spec.column ? { selected: "" } : {}) },
          ownFormulas.includes(name) ? `${name} (calculada)` : name)));
      const running = el("input", { type: "checkbox", ...(spec.running ? { checked: "" } : {}),
                                    onchange: () => { spec.running = running.checked; if (!spec.running) spec.restart = []; draw(); } });
      parts.push(el("label", {}, "Función", fn), el("label", {}, "De la columna", column),
        el("label", { class: "check" }, running, " Acumulado: en cada fila muestra lo que lleva hasta esa fila"));
      if (spec.running) {
        // Casi siempre una columna (el año, la cuenta...); el .report.json admite varias.
        const restart = el("select", { onchange: () => { spec.restart = restart.value ? [restart.value] : []; } },
          el("option", { value: "" }, "Nunca: acumula hasta el final del reporte"),
          ...(data.queries[spec.owner] || []).map((name) => el("option",
            { value: name, ...(spec.restart[0] === name ? { selected: "" } : {}) }, `Cuando cambia ${name}`)));
        parts.push(el("label", {}, "Vuelve a cero", restart));
      } else {
        parts.push(el("p", { class: "hint" }, "Sin acumular, el total vale lo de la tabla o el grupo donde lo ponga en el Word, como ",
          el("code", {}, "{{SUM}}"), "."));
      }
    }
    parts.push(preview);
    box.replaceChildren(...parts);
    showPreview();
  };
  draw();
  return box;
}

async function calculationDialog(data, editing = null) {
  const first = Object.keys(data.queries)[0] || data.report;
  const spec = editing
    ? { kind: editing.kind, owner: editing.owner, name: editing.name, type: editing.type, function: editing.function,
        column: editing.column, running: editing.running, restart: [...editing.restart] }
    : { kind: "formula", owner: first, name: "", type: "NUMBER", function: "SUM", column: "", running: false, restart: [] };
  for (;;) {
    const choice = await ask({ title: editing ? `Cambiar ${editing.key}` : "Nuevo cálculo",
      body: [calcForm(data, spec, Boolean(editing)), ...(editing ? [] : [calcHelp()])],
      buttons: [{ label: "Cancelar", value: null }, { label: editing ? "Guardar" : "Crear", value: true, primary: true }] });
    if (!choice) return null;
    try {
      return editing ? await call("update_total", editing.key, spec) : await call("create_calculation", spec);
    } catch (error) {
      await ask({ title: "Revise el cálculo", body: [el("p", {}, error.message || String(error))],
                  buttons: [{ label: "Volver", value: true, primary: true }] });
    }
  }
}

async function calculationsChanged(result) {
  renderVersions(result.versions);
  state.markersAt = null;
  await refreshSqlList();
  if (!$("tab-project").hidden) await loadAdmin();
}

async function newCalculation() {
  const data = await call("calculations");
  if (!Object.keys(data.queries).length) {
    toast("Primero agregue una consulta: los cálculos usan sus columnas.");
    return;
  }
  const result = await calculationDialog(data);
  if (!result) return;
  await calculationsChanged(result);
  if (result.path) {
    if (!(await leaveSql())) return;
    selectTab("sql");
    await openSql(result.path);
    toast(`${result.key} creado. Reemplace NULL por la cuenta y guarde (Ctrl+S).`);
  } else {
    toast(`${result.key} creado. Insértelo en el Word desde la pestaña Insertar.`);
  }
}

async function editCalculation(item) {
  if (item.kind !== "total") {
    if (!(await leaveSql())) return;
    selectTab("sql");
    await openSql(item.file);
    return;
  }
  const result = await calculationDialog(await call("calculations"), item);
  if (result) {
    await calculationsChanged(result);
    toast(`${result.key} cambiado.`);
  }
}

async function removeCalculation(key) {
  const choice = await ask({ title: "Quitar cálculo",
    body: [el("p", {}, `Se quitará ${key} del proyecto (y su archivo, si tiene).`),
           el("p", {}, "Si el Word todavía lo usa, la validación lo marcará.")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Quitar", value: true, danger: true }] });
  if (!choice) return;
  const file = state.project.sql.find((item) => item.calc === key);
  if (file && state.sql.path === file.path) {
    state.sql = { path: null, saved: "", stamp: null, outside: false };
    sqlText().value = "";
  }
  const result = await call("remove_calculation", key);
  await calculationsChanged(result);
  if (!state.sql.path && state.project.sql.length) await openSql(state.project.sql[0].path);
  toast(`${result.key} quitado.`);
}

function itemsSection(data) {
  const rows = data.items.map((item) => {
    const input = el("input", { type: "text", value: item.item, "data-item": item.item, autocomplete: "off",
                                spellcheck: "false" });
    return el("tr", {}, el("td", {}, input), el("td", {}, item.use + (item.note ? ` (${item.note})` : "")));
  });
  const page = el("input", { type: "text", id: "items-page", maxlength: "6", value: data.page && data.page !== "XX" ? data.page : "",
                             placeholder: "40", autocomplete: "off" });
  return el("section", { class: "card admin" },
    el("h2", {}, "Page Items"),
    el("p", { class: "lead" }, "Los campos de la página de APEX que el reporte lee (parámetros, formato, orientación)."),
    el("p", { class: "hint" }, "Los nombres se cambian en el .report.json, los SQL y el proceso APEX, y después se " +
      "recompila. Cree o renombre los mismos items en la página de APEX."),
    data.items.length
      ? el("table", { class: "admin-table" }, el("tr", {}, el("th", {}, "Item"), el("th", {}, "Para qué")), ...rows)
      : el("p", { class: "muted" }, "El proyecto no declara Page Items."),
    el("div", { class: "row" },
      el("label", { for: "items-page" }, "Página"), page,
      el("button", { onclick: () => run(() => changeItems(page.value, null)) }, "Cambiar la página"),
      el("button", { onclick: () => run(() => changeItems("", renamedItems())) }, "Renombrar los cambiados")));
}

function renamedItems() {
  const renames = {};
  for (const input of document.querySelectorAll("#admin input[data-item]")) {
    const value = input.value.trim().toUpperCase();
    if (value && value !== input.dataset.item) renames[input.dataset.item] = value;
  }
  return renames;
}

async function changeItems(page, renames) {
  if (!page && !(renames && Object.keys(renames).length)) {
    toast(page === "" && renames === null ? "Escriba la página nueva." : "No cambió ningún nombre.");
    return;
  }
  if (!(await leaveSql())) return;
  const word = await wordMustClose("Si cambia la página, la carpeta se renombra y Word debe soltar el archivo");
  if (!word) return;
  const done = busy("Page Items", "Renombrando los Page Items…");
  let result;
  try { result = await call("change_items", page, renames, word.close, word.save); } finally { done(); }
  state.project = Object.assign(state.project, result.details);
  localStorage.setItem("last", result.details.id);
  renderTitle(result.details);
  renderProjectTab();
  const lines = Object.entries(result.renamed).map(([old, now]) => el("li", { class: "code" }, `${old} → ${now}`));
  const body = [el("ul", {}, lines),
    el("p", {}, "Cree o renombre esos Page Items en la página de APEX y compile para actualizar el proceso.")];
  if (result.folder) body.push(el("p", { class: "hint" }, `La carpeta pasó a llamarse «${result.folder}».`));
  if (result.folder_error) body.push(el("p", { class: "hint" }, `La carpeta no se renombró: ${result.folder_error}`));
  await ask({ title: "Page Items renombrados", body, buttons: [{ label: "Aceptar", value: true, primary: true }] });
  if (result.reopen) run(() => call("open_word"));
}

function sourcesSection(data) {
  const schema = el("input", { type: "text", value: data.schema || "", placeholder: "ORIGEN", autocomplete: "off" });
  const link = el("input", { type: "text", value: data.link || "", placeholder: "DL_ORIGEN", autocomplete: "off" });
  const prefix = el("select", {}, el("option", { value: "auto" }, "automático"),
    el("option", { value: "schema" }, "esquema"), el("option", { value: "package" }, "paquete"));
  const local = new Set((data.local || []).map((name) => name.toUpperCase()));
  const list = (kind, entries) => el("div", { class: "src-list" }, entries.length
    ? entries.map((entry) => el("label", { class: "check", title: entry.places.join(", ") },
        el("input", { type: "checkbox", "data-kind": kind, value: entry.name }),
        el("code", {}, entry.name), " ",
        el("span", { class: "muted" }, Object.keys(entry.forms).join(", "))))
    : [el("p", { class: "muted" }, kind === "tables" ? "Sin tablas." : "Sin funciones.")]);
  const controls = (kind, entries) => {
    const listing = list(kind, entries);
    const boxes = [...listing.querySelectorAll('input[type="checkbox"]')];
    const bulk = boxes.filter((box) => !local.has(box.value.toUpperCase()));
    const selectAll = el("input", { type: "checkbox", disabled: bulk.length ? null : "" });
    const apply = el("button", { class: "primary", disabled: "",
      onclick: () => run(() => applySources(kind, schema.value, link.value, prefix.value)) },
    "Aplicar a seleccionadas (0)");
    const update = () => {
      const count = boxes.filter((box) => box.checked).length;
      apply.textContent = `Aplicar a seleccionadas (${count})`;
      apply.disabled = count === 0;
      selectAll.checked = bulk.length > 0 && bulk.every((box) => box.checked);
      selectAll.indeterminate = bulk.some((box) => box.checked) && !selectAll.checked;
    };
    selectAll.addEventListener("change", () => {
      for (const box of bulk) box.checked = selectAll.checked;
      update();
    });
    listing.addEventListener("change", update);
    const hasLocal = bulk.length !== boxes.length;
    return [el("label", { class: "check src-select-all" }, selectAll,
      hasLocal ? "Seleccionar todas (excepto objetos locales)" : "Seleccionar todas"), listing,
    el("div", { class: "row" },
      kind === "functions" ? el("label", {}, "Prefijo actual como") : null,
      kind === "functions" ? prefix : null,
      apply,
      kind === "functions" ? el("button", { title: "Vuelve a escribir la llamada como en el .rdf",
        onclick: () => run(() => setSources("functions", "restore", schema.value, link.value, prefix.value)) },
      "Restaurar desde el RDF") : null)];
  };
  return el("section", { class: "card admin" },
    el("h2", {}, "Tablas y funciones"),
    el("p", { class: "lead" }, "Cómo llega APEX a cada tabla y función: ESQUEMA.NOMBRE@DBLINK."),
    el("p", { class: "hint" }, "Marque las que cambia. Los valores que aparecen escritos son " +
      "los que ya usa el resto del reporte. Un campo vacío deja esa parte del nombre sin esquema o sin DB link."),
    el("div", { class: "row" }, el("label", {}, "Esquema"), schema, el("label", {}, "DB link"), link),
    el("h3", {}, "Tablas (FROM)"), ...controls("tables", data.tables),
    el("h3", {}, "Funciones"), ...controls("functions", data.functions));
}

async function applySources(kind, schema, link, prefix) {
  const names = [...document.querySelectorAll(`#admin input[data-kind="${kind}"]:checked`)].map((box) => box.value);
  const what = kind === "tables" ? ["tabla", "tablas"] : ["función", "funciones"];
  if (!names.length) { toast("Marque al menos una."); return; }
  const form = `${schema.trim() ? schema.trim().toUpperCase() + "." : ""}NOMBRE${link.trim() ? "@" + link.trim().toUpperCase() : ""}`;
  const choice = await ask({ title: `Aplicar a ${plural(names.length, what[0], what[1])}`,
    body: [el("p", {}, `Se aplicará esta forma a ${plural(names.length, what[0], what[1])}: `,
      el("code", {}, form), "."),
      el("p", {}, el("code", {}, names.join(", "))),
      el("p", { class: "hint" }, SAVE_FIRST)],
    buttons: [{ label: "Cancelar", value: null }, { label: "Aplicar", value: true, primary: true }] });
  if (!choice) return;
  await setSources(kind, "set", schema, link, prefix, names);
}

async function setSources(kind, action, schema, link, prefix, chosen = null) {
  const names = chosen || [...document.querySelectorAll(`#admin input[data-kind="${kind}"]:checked`)].map((box) => box.value);
  if (!names.length) { toast("Marque al menos una."); return; }
  if (!(await leaveSql())) return;
  const done = busy("Tablas y funciones", "Cambiando el SQL…");
  let result;
  try { result = await call("set_sources", kind, names, schema, link, action, prefix); } finally { done(); }
  await loadAdmin();
  run(refreshSqlList);
  toast(result.files.length
    ? `Cambiado en ${result.files.map((file) => file.name).join(", ")}.`
    : "No había nada que cambiar.");
}

function localSection(local) {
  const input = el("input", { type: "text", placeholder: "OBTENER_NOMBRE", autocomplete: "off", spellcheck: "false" });
  return el("section", { class: "card admin" },
    el("h2", {}, "Objetos locales"),
    el("p", { class: "lead" }, "Tablas o funciones que están en el esquema de APEX a propósito."),
    el("p", { class: "hint" }, "El compilador no les exige el DB link del resto del reporte (local_objects)."),
    el("div", { class: "chips" }, local.length
      ? local.map((name) => el("span", { class: "chip" }, el("code", {}, name),
          el("button", { class: "link", title: `Quitar ${name}`, onclick: () => run(() => setLocal([], [name])) }, "×")))
      : [el("span", { class: "muted" }, "Ninguno.")]),
    el("div", { class: "row" }, input,
      el("button", { onclick: () => run(() => setLocal([input.value], [])) }, "Agregar")));
}

async function setLocal(add, remove) {
  if (!add.some((name) => name.trim()) && !remove.length) { toast("Escriba el nombre."); return; }
  const result = await call("set_local_objects", add, remove);
  await loadAdmin();
  toast(result.changed ? "Objetos locales actualizados." : "No había nada que cambiar.");
}

// ------------------------------------------------------------------ paso a paso para APEX
// Qué pasos marcó la persona y con qué huella: {proyecto: {paso: huella}}; los de «una vez por esquema»
// van en "*" (sirven para todos los proyectos). Si la huella del paso cambió (otro package, otro proceso),
// el paso vuelve a pendiente y se avisa que hay que repetirlo.
const STEPS_KEY = "apexSteps";
const SCHEMA_STEPS = "*";

function stepMarks() {
  try { return JSON.parse(localStorage.getItem(STEPS_KEY)) || {}; } catch { return {}; }
}

function stepBucket(project, step) { return step.scope === "schema" ? SCHEMA_STEPS : project; }

function stepState(project, step) {
  const saved = (stepMarks()[stepBucket(project, step)] || {})[step.id];
  if (saved === undefined) return "todo";
  return saved === step.key ? "done" : "changed";
}

function markStep(project, step, done) {
  const marks = stepMarks();
  const bucket = stepBucket(project, step);
  marks[bucket] = marks[bucket] || {};
  if (done) marks[bucket][step.id] = step.key; else delete marks[bucket][step.id];
  localStorage.setItem(STEPS_KEY, JSON.stringify(marks));
}

// El progreso cuenta solo los pasos del reporte: los de «una vez por esquema» van aparte, en el paso 0.
const mainSteps = (data) => data.steps.filter((step) => step.scope !== "schema");
const schemaSteps = (data) => data.steps.filter((step) => step.scope === "schema");

function stepsProgress(data) {
  const steps = mainSteps(data);
  const states = steps.map((step) => stepState(data.project, step));
  return { done: states.filter((value) => value === "done").length, total: states.length,
           changed: steps.filter((step, index) => states[index] === "changed"),
           next: steps.find((step, index) => states[index] !== "done") };
}

const STEP_BADGE = { done: "Hecho", changed: "Cambió: repítalo", todo: "" };

function stepCard(data, step, number, refresh) {
  const status = stepState(data.project, step);
  const box = el("input", { type: "checkbox", title: "Marcar como hecho", checked: status === "done" });
  box.addEventListener("click", (event) => event.stopPropagation());
  box.addEventListener("change", () => { markStep(data.project, step, box.checked); refresh(step.id); });
  // Las líneas con sangría (archivos, nombres) van dentro de la instrucción anterior.
  const lines = [];
  for (const line of step.do) {
    if (line.startsWith("   ") && lines.length) lines[lines.length - 1].append(el("code", { class: "sub" }, pageItemParts(line.trim(), true)));
    else lines.push(el("li", {}, pageItemParts(line)));
  }
  const actions = [
    ...step.copy.map((item) => el("button", {
      onclick: () => run(() => copyText(item.text, `${item.label.replace(/^Copiar /, "")}: copiado.`)) }, item.label)),
    step.open ? el("button", { onclick: () => run(() => call("open_sql_folder", step.open)) }, "Abrir la carpeta") : null,
  ];
  return el("details", { class: `apx-step ${status}`, "data-step": step.id },
    el("summary", {}, box, el("span", { class: "apx-num" }, number), el("span", { class: "apx-title" }, step.title),
      el("span", { class: "apx-scope" }, step.scope_text),
      STEP_BADGE[status] ? el("span", { class: `apx-badge ${status}` }, STEP_BADGE[status]) : null),
    el("div", { class: "apx-body" },
      el("p", { class: "apx-why" }, pageItemParts(step.why)),
      el("ol", {}, lines),
      step.check ? el("div", { class: "apx-check" },
        el("div", { class: "apx-check-head" }, "Para comprobarlo, en SQL Workshop > SQL Commands:",
          el("button", { class: "link", onclick: () => run(() => copyText(step.check, "Consulta copiada.")) }, "Copiar")),
        el("pre", {}, pageItemParts(step.check, true))) : null,
      actions.some(Boolean) ? el("div", { class: "buttons" }, actions) : null,
      el("div", { class: "buttons apx-next" },
        el("button", { class: status === "done" ? "" : "primary", onclick: () => {
          markStep(data.project, step, status !== "done"); refresh(status === "done" ? step.id : null); } },
          status === "done" ? "Desmarcar" : "Hecho: siguiente paso"))));
}

const DISPOSITIONS = [
  ["viewer", "Se ve en una pestaña nueva (recomendado)",
   "Botón con Dynamic Action y proceso Ajax Callback; el visor RPT_VISOR entrega el PDF con su nombre y lo borra a los 10 minutos."],
  ["attachment", "Se descarga como archivo",
   "Botón Submit Page y proceso en Processing que devuelve el PDF. No necesita RPT_VISOR ni ORDS."],
  ["inline", "Se abre en la misma pestaña",
   "Como «Se descarga», pero el navegador lo muestra en vez de guardarlo: la página de APEX queda atrás."],
];

function dispositionPicker(current, changed) {
  const select = el("select", { id: "apx-disposition" },
    DISPOSITIONS.map(([value, label]) => el("option", { value, selected: value === current }, label)));
  const note = el("p", { class: "hint" });
  const describe = () => { note.textContent = DISPOSITIONS.find(([value]) => value === select.value)[2]; };
  describe();
  select.addEventListener("change", () => run(async () => {
    const result = await call("set_disposition", select.value);
    describe();
    toast(result.changed ? "Guardado. Compile para actualizar apex_process.sql." : "Sin cambios.");
    await changed();
  }));
  return el("div", { class: "apx-mode" }, el("label", { for: "apx-disposition" }, "Al pulsar el botón en APEX, el PDF:"),
    select, note);
}

async function showApexSteps() {
  let data = await call("apex_steps");
  if (!data.steps.length) throw new UserError("El proyecto tiene errores: corríjalos para ver los pasos de APEX.");
  const list = el("div", { class: "apx-list" });
  const zero = el("div");
  const head = el("div", { class: "apx-head" });
  let zeroOpen = false;
  const render = (open) => {
    const progress = stepsProgress(data);
    const target = open || (progress.next && progress.next.id);
    const card = (step, number) => {
      const node = stepCard(data, step, number, render);
      if (step.id === target) node.open = true;
      return node;
    };
    // Paso 0: lo que se instala una sola vez por esquema. Plegado: casi siempre ya está hecho.
    const once = schemaSteps(data);
    const states = once.map((step) => stepState(data.project, step));
    const zeroBox = el("details", { class: "apx-zero" },
      el("summary", {}, el("span", { class: "apx-num" }, "0"),
        el("span", { class: "apx-title" }, "Preparar el esquema (una sola vez)"),
        el("span", { class: "apx-scope" }, "Si otros reportes ya funcionan en ese esquema, ya está hecho"),
        states.includes("changed") ? el("span", { class: "apx-badge changed" }, "Cambió: repítalo")
          : states.every((value) => value === "done") ? el("span", { class: "apx-badge done" }, "Hecho") : null),
      el("div", { class: "apx-zero-body" }, once.map((step, index) => card(step, `0.${index + 1}`))));
    zeroBox.open = zeroOpen || once.some((step) => step.id === open);
    zeroBox.addEventListener("toggle", () => { zeroOpen = zeroBox.open; });
    zero.replaceChildren(...(once.length ? [zeroBox] : []));
    list.replaceChildren(...mainSteps(data).map((step, index) => card(step, index + 1)));
    head.replaceChildren(
      el("div", { class: "apx-progress" }, el("span", { style: `width:${100 * progress.done / progress.total}%` })),
      el("p", {}, progress.done === progress.total
        ? "Todo listo: el reporte está publicado en APEX. Si vuelve a compilar, aquí se marca lo que haya que repetir."
        : `${plural(progress.done, "paso hecho", "pasos hechos")} de ${progress.total}. ` +
          "Marque cada paso al terminarlo; lo marcado se recuerda para este proyecto."),
      progress.changed.length ? el("p", { class: "apx-warn" },
        "Desde que los marcó cambió: " + progress.changed.map((step) => step.title).join(", ") +
        ". Repítalos para que APEX use lo nuevo.") : "");
    const opened = list.querySelector("details[open]") || zero.querySelector(".apx-step[open]");
    if (opened && open !== undefined) opened.scrollIntoView({ block: "nearest" });
  };
  render();
  const reload = async () => { data = await call("apex_steps"); render(); };
  await openPopup("Llevar el reporte a APEX: paso a paso", () => [
    el("p", { class: "lead" }, "Los pasos en orden, para APEX 24.2. Cada paso dice qué hacer, dónde y qué copiar."),
    data.disposition ? dispositionPicker(data.disposition, reload) : null,
    head, zero, list,
    el("details", { class: "apx-help" }, el("summary", {}, "Si algo falla"),
      el("pre", { class: "guide" }, data.troubleshooting.join("\n"))),
    el("div", { class: "buttons" },
      el("button", { class: "link", onclick: () => run(() => copyText(data.guide, "Instrucciones copiadas.")) },
        "Copiar todo como texto (para enviarlo por correo)")),
  ].filter(Boolean));
  if (state.compiled) renderProblems();
}

// Resumen del paso a paso en el aviso de «Compilado»: lo que falta o hay que repetir.
async function fillStepsSummary(box) {
  try {
    const data = await call("apex_steps");
    if (!data.steps.length) return;
    const progress = stepsProgress(data);
    let text;
    if (progress.changed.length) {
      text = "Para que APEX use lo nuevo, repita: " + progress.changed.map((step) => step.title).join(", ") + ".";
    } else if (progress.done === progress.total) {
      text = "En APEX todo está al día.";
    } else if (progress.done === 0) {
      text = `Para usarlo en APEX hay ${progress.total} pasos: el primero es «${progress.next.title}».`;
    } else {
      text = `APEX: ${progress.done} de ${progress.total} pasos hechos; sigue «${progress.next.title}».`;
    }
    box.textContent = text;
  } catch {
    box.textContent = "Instale el package actualizado y el proceso en APEX.";
  }
}

// Las correcciones inequívocas de los marcadores, todas de una vez (el Word se reemplaza; antes, una versión).
async function applyAllFixes(count) {
  const pending = (state.validation ? state.validation.items : []).filter((item) => item.fix);
  const choice = await ask({ title: "Aplicar las correcciones al Word",
    body: [el("p", {}, `El compilador va a escribir en el Word ${plural(count, "cambio", "cambios")}:`),
      el("ul", {}, pending.map((item) => el("li", {}, fixSentence(item), item.where ? el("span", { class: "muted" }, ` (${item.where})`) : null))),
      el("p", { class: "hint" }, "Son los mismos que muestra cada tarjeta. " + SAVE_FIRST)],
    buttons: [{ label: "Cancelar", value: null }, { label: "Aplicar", value: true, primary: true }] });
  if (!choice) return;
  const word = await wordMustClose("Las correcciones se escriben en el Word");
  if (!word) return;
  const done = busy("Aplicar las correcciones", "Corrigiendo el Word…");
  let result;
  try { result = await call("apply_fixes", word.close, word.save); } finally { done(); }
  if (!result.fixed.length) { toast("No quedaba nada que corregir."); return; }
  await ask({ title: "Word corregido",
    body: [el("ul", {}, result.fixed.map((fix) => el("li", {}, fixSentence(fix))))],
    buttons: [{ label: "Aceptar", value: true, primary: true }] });
  if (result.reopen) run(() => call("open_word"));
}

// ------------------------------------------------------------------ Word: nombres del SQL o de Reports
// Un Word migrado usa los nombres del diseño de Reports (F_96, CF_SALDO); el interruptor los cambia por
// CONSULTA.NOMBRE y de vuelta. Solo aparece en proyectos que vienen de un .rdf.
async function refreshNames() {
  const project = state.project && state.project.id;
  const names = await call("names_view");
  if (!state.project || state.project.id !== project) return;
  state.names = names;
  renderNames();
}

function renderNames() {
  const names = state.names || { available: false, reports: 0, sql: 0 };
  const toSql = names.available && names.reports > 0;
  const toReports = names.available && names.sql > 0;
  const button = $("names-view");
  button.hidden = !toSql && !toReports;
  button.dataset.target = toReports ? "reports" : "sql";
  button.textContent = toReports ? "Nombres de Reports" : "Nombres del SQL";
  button.title = toReports
    ? "Vuelve a escribir en el Word los nombres del diseño de Reports (F_96, CF_SALDO)"
    : "Cambia en el Word los nombres del diseño de Reports (F_96, CF_SALDO) por los de las consultas (CUOTAS.NRO_CUOTA)";
  $("menu-names-sql").hidden = !toSql;
  $("menu-names-reports").hidden = !toReports;
}

async function switchNames(target) {
  const names = state.names || { reports: 0, sql: 0 };
  const toSql = target === "sql";
  const example = (from, to) => el("li", {}, el("code", {}, from), " → ", el("code", {}, to));
  const body = toSql ? [
    el("p", {}, `El Word tiene ${plural(names.reports, "marcador", "marcadores")} con nombres del diseño de Reports. ` +
      "Se cambian por el nombre de su consulta, el mismo que ve en la pestaña SQL:"),
    el("ul", { class: "names-examples" },
      example("{{FIELD:F_96}}", "{{FIELD:CUOTAS.NRO_CUOTA|999,990.00}}"),
      example("{{COLUMN:CF_SALDO}}", "{{COLUMN:CUOTAS.SALDO}}"),
      example("{{FIELD:CF_PERIODO}}", "{{FIELD:REPORTE.PERIODO}}")),
    el("p", { class: "hint" }, "El formato del campo queda escrito. Las fórmulas y los totales de Reports reciben " +
      "un nombre propio bajo su consulta, o bajo REPORTE si se calculan una sola vez; esos nombres valen también " +
      "en los marcadores que escriba después (los muestra Insertar)."),
    el("p", { class: "hint" }, "El reporte no cambia: cada marcador recuerda su nombre de Reports, y el compilador " +
      "comprueba que el PDF salga igual antes de tocar el Word. Con «Nombres de Reports» vuelve a como estaba."),
  ] : [
    el("p", {}, `${plural(names.sql, "marcador vuelve", "marcadores vuelven")} a su nombre del diseño de Reports, ` +
      "como estaban antes de «Nombres del SQL»."),
    el("p", { class: "hint" }, "Lo que haya escrito nuevo con nombres del SQL se queda así: sigue valiendo. " +
      "Si cambió un marcador por otro dato, también se queda como lo dejó."),
  ];
  const choice = await ask({ title: toSql ? "Ver nombres del SQL en el Word" : "Ver nombres de Reports en el Word",
    body, buttons: [{ label: "Cancelar", value: null },
                    { label: toSql ? "Cambiar a nombres del SQL" : "Volver a nombres de Reports", value: true, primary: true }] });
  if (!choice) return;
  const word = await wordMustClose("Los nombres se cambian en el Word");
  if (!word) return;
  const done = busy(toSql ? "Nombres del SQL" : "Nombres de Reports", "Cambiando los nombres y comprobando el reporte…");
  let result;
  try { result = await call("switch_names", target, word.close, word.save); } finally { done(); }
  await refreshNames();
  if (!result.changed) {
    toast("No había marcadores que cambiar.");
  } else {
    const parts = [el("p", {}, `Se cambiaron ${plural(result.changed, "marcador", "marcadores")}. El reporte sale igual.`)];
    if (result.added.length) {
      parts.push(el("p", {}, "Nombres nuevos para fórmulas, totales y columnas que Reports llamaba distinto:"),
        el("table", { class: "admin-table names-added" },
          el("thead", {}, el("tr", {}, el("th", {}, "En el Word"), el("th", {}, "En Reports"))),
          el("tbody", {}, ...result.added.map((item) =>
            el("tr", {}, el("td", {}, el("code", {}, item.name)), el("td", {}, el("code", {}, item.reports)))))));
    }
    if (result.kept.length) {
      parts.push(el("p", {}, `Se quedaron como estaban (${result.kept.length}):`),
                 el("ul", {}, ...result.kept.map((text) => el("li", {}, text))));
    }
    await ask({ title: toSql ? "Word con nombres del SQL" : "Word con nombres de Reports", body: parts,
                buttons: [{ label: "Aceptar", value: true, primary: true }] });
  }
  state.markersAt = null;
  if (result.reopen) run(() => call("open_word"));
}

// LAYOUT-DBLINK-001/002: el nombre y el DB link salen del mensaje («La tabla X se usa sin DB link … usa @L.»).
const DBLINK_CODES = new Set(["LAYOUT-DBLINK-001", "LAYOUT-DBLINK-002"]);

function dblinkButtons(item) {
  const name = (item.message.match(/^La (?:tabla|función) (\S+) se usa sin DB link/) || [])[1];
  if (!name) return [];
  const kind = item.code === "LAYOUT-DBLINK-001" ? "tables" : "functions";
  const links = [...item.message.matchAll(/@([A-Z0-9_$#.]+?)(?=[ ,.]|$)/gi)].map((match) => match[1]);
  const unique = [...new Set(links)];
  const buttons = [];
  if (unique.length === 1) {
    buttons.push(el("button", { title: "Escribe el DB link en el SQL",
      onclick: () => run(async () => {
        const result = await call("set_sources", kind, [name], "", unique[0], "set", "auto");
        run(refreshSqlList);
        toast(result.files.length ? `${name} ahora usa @${unique[0]}.` : "No había nada que cambiar.");
      }) }, `Poner @${unique[0]}`));
  }
  buttons.push(el("button", { class: "link", title: "Lo agrega a local_objects: el compilador ya no le exige DB link",
    onclick: () => run(async () => {
      await call("set_local_objects", [name], []);
      toast(`${name} es local: ya no se le exige DB link.`);
    }) }, "Es local a propósito"));
  return buttons;
}

// ------------------------------------------------------------------ eventos
function bind() {
  $("filter").addEventListener("input", renderLibrary);
  try { $("sort").value = localStorage.getItem("library.sort") || "page"; } catch (error) { /* sin almacenamiento */ }
  $("sort").addEventListener("change", () => {
    try { localStorage.setItem("library.sort", $("sort").value); } catch (error) { /* sin almacenamiento */ }
    renderSortDirection();
    renderLibrary();
  });
  renderSortDirection();
  $("sort-dir").addEventListener("click", () => {
    try { localStorage.setItem("library.sortReverse", sortReversed() ? "0" : "1"); } catch (error) { /* sin almacenamiento */ }
    renderSortDirection();
    renderLibrary();
  });
  $("delete-project").addEventListener("click", () => run(() => deleteProject(state.project.id)));
  $("export-packages").addEventListener("click", () => run(exportPackages));
  $("new-docx").addEventListener("click", () => run(newFromDocx));
  $("new-help").addEventListener("click", () => run(() => showWordHelp()));
  $("back").addEventListener("click", () => run(showLibrary));
  $("open-word").addEventListener("click", () => run(async () => {
    await call("open_word");
    toast("Abriendo el Word. Al guardarlo (Ctrl+S) se valida solo.");
    if (dockWanted()) await dockWord(20);
  }));
  $("dock-word").addEventListener("click", () => run(() => dockWord(0, false)));
  $("replace-word").addEventListener("click", () => run(replaceWord));
  $("names-view").addEventListener("click", () => run(() => switchNames($("names-view").dataset.target)));
  const wordMenu = document.querySelector(".word-menu");
  for (const button of wordMenu.querySelectorAll("[data-word-action]")) {
    button.addEventListener("click", () => {
      wordMenu.open = false;
      $(button.dataset.wordAction).click();
    });
  }
  for (const [id, target] of [["menu-names-sql", "sql"], ["menu-names-reports", "reports"]]) {
    $(id).addEventListener("click", () => { wordMenu.open = false; run(() => switchNames(target)); });
  }
  document.addEventListener("click", (event) => { if (!wordMenu.contains(event.target)) wordMenu.open = false; });
  $("dock-auto").checked = dockWanted();
  $("dock-auto").addEventListener("change", (event) => localStorage.setItem("dockWord", event.target.checked ? "1" : "0"));
  $("preview-maximize").checked = previewExpandWanted();
  $("preview-maximize").addEventListener("change", (event) => {
    localStorage.setItem("previewMaximize", event.target.checked ? "1" : "0");
    if (state.project && state.tab === "preview") run(() => previewWindowMode(event.target.checked));
  });
  $("preview-default-mode").value = localStorage.getItem("previewDefaultMode") || "normal";
  $("preview-default-mode").addEventListener("change", (event) =>
    localStorage.setItem("previewDefaultMode", event.target.value));
  $("compile").addEventListener("click", () => run(compileProject));
  $("open-folder").addEventListener("click", () => run(() => call("open_folder")));
  $("p-description").addEventListener("input", updateNamePreview);
  $("p-rename").addEventListener("click", () => run(renameProject));
  $("copy-process").addEventListener("click", () => run(copyProcess));
  $("apex-guide").addEventListener("click", () => run(showApexSteps));
  for (const button of document.querySelectorAll(".tabs button")) {
    button.addEventListener("click", () => selectTab(button.dataset.tab));
  }
  $("sql-file").addEventListener("change", (event) => run(() => openSql(event.target.value)));
  $("sql-new").addEventListener("click", () => run(createSqlQuery));
  $("sql-calc").addEventListener("click", () => run(newCalculation));
  $("sql-remove").addEventListener("click", () => run(removeSqlQuery));
  $("sql-activate").addEventListener("click", () => run(activateSqlQuery));
  $("sql-save").addEventListener("click", () => run(() => saveSql()));
  $("sql-revert").addEventListener("click", () => run(() => openSql(state.sql.path).then(() => toast("Cambios descartados."))));
  sqlText().addEventListener("input", () => {
    updateGutter(); updateHighlight(); updateSqlState();
    // Mientras se escribe, las marcas viejas se mueven con el texto: se quitan hasta la próxima revisión.
    if (state.live.issues.length) { state.live = { path: state.sql.path, text: null, issues: [] }; paintMarks(); }
    scheduleReview();
  });
  sqlText().addEventListener("scroll", syncScroll);
  sqlText().addEventListener("keydown", insertTab);
  $("save-version").addEventListener("click", () => run(saveVersion));
  $("mk-query").addEventListener("change", () => { fillMarkerColumns(); renderMarkers(); });
  $("mk-column").addEventListener("change", renderMarkers);
  $("mk-format-type").addEventListener("change", () => updateMarkerFormat(true));
  $("mk-format-choice").addEventListener("change", () => updateMarkerFormat());
  $("mk-custom-mask").addEventListener("input", () => updateMarkerFormat());
  updateMarkerFormat(true);
  $("mk-block").addEventListener("click", () => run(insertBlock));
  $("mk-image-insert").addEventListener("click", () => run(insertStaticImage));
  $("images-open").addEventListener("click", () => run(openImageLibrary));
  // Al volver de Paint (Editar), la librería abierta muestra la imagen guardada.
  window.addEventListener("focus", () => { if (images.grid) run(loadImages); });
  $("mk-image-help").addEventListener("click", () => run(showStaticImageHelp));
  for (const button of document.querySelectorAll(".segmented button")) {
    button.addEventListener("click", () => setPreviewMode(button.dataset.mode));
  }
  $("preview-open").addEventListener("click", () => run(async () => {
    await call("open_preview", state.preview.mode);
    toast("Vista previa abierta: se actualiza sola al guardar el Word o el SQL.");
  }));
  $("note").addEventListener("keydown", (event) => { if (event.key === "Enter") run(saveVersion); });
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && closeModal) { closeModal(); return; }
    if (event.key === "Enter" && !$("modal").hidden && event.target.tagName === "INPUT") {
      const primary = $("modal-buttons").querySelector(".primary");
      if (primary) { event.preventDefault(); primary.click(); }
      return;
    }
    const zoomStep = zoomKey(event);
    if (zoomStep !== null) {
      event.preventDefault();
      run(() => changeZoom(zoomStep));
      return;
    }
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s" && state.project && state.tab === "sql") {
      event.preventDefault();
      run(() => saveSql());
    }
  });
}

// ------------------------------------------------------------------ zoom (Ctrl+, Ctrl−, Ctrl+0)
// Ctrl+ / Ctrl− / Ctrl+0 (también los del teclado numérico) -> +1 / −1 / 0; otra tecla -> null.
function zoomKey(event) {
  if (!(event.ctrlKey || event.metaKey) || event.altKey) return null;
  if (event.key === "+" || event.key === "=" || event.code === "NumpadAdd") return 1;
  if (event.key === "-" || event.code === "NumpadSubtract") return -1;
  if (event.key === "0" || event.code === "Numpad0") return 0;
  return null;
}

async function changeZoom(step) {
  const { zoom } = await call("zoom", step);
  if (zoom === null) return;
  localStorage.setItem("ui.zoom", String(zoom));
  toast(`Zoom: ${zoom} %${zoom === 100 ? "" : " · Ctrl+0 vuelve al 100 %"}`);
}

// El zoom se recuerda entre sesiones; Ctrl+rueda del mouse lo cambia el propio control, así que se
// vuelve a leer cuando la ventana cambia de tamaño (eso pasa también al hacer zoom).
function restoreZoom() {
  const saved = Number(localStorage.getItem("ui.zoom"));
  if (saved && saved !== 100) run(() => call("zoom", null, "main", saved / 100));
  let timer = null;
  window.addEventListener("resize", () => {
    clearTimeout(timer);
    timer = setTimeout(() => window.pywebview.api.zoom().then(({ zoom }) => {
      if (zoom) localStorage.setItem("ui.zoom", String(zoom));
    }).catch(() => {}), 400);
  });
}

window.addEventListener("pywebviewready", () => {
  bind();
  restoreZoom();
  run(showLibrary);
});
