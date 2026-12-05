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

const state = {
  projects: [],
  project: null,          // detalles del proyecto abierto
  validation: null,       // último resultado (validar o compilar)
  validating: false,
  failure: null,          // error al validar
  compiled: null,         // último resultado de Compilar (hasta que cambie un archivo)
  tab: "problems",
  sql: { path: null, saved: "", stamp: null, outside: false },
  open: new Set(),        // versiones con la lista de cambios desplegada
  review: null,           // revisión del SQL de todo el proyecto (sintaxis y coherencia con el Word)
  preview: { mode: "normal", shown: null },     // vista previa: datos de ejemplo y validación que muestra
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

function ask({ title, body = [], buttons, dismiss = true }) {
  return new Promise((resolve) => {
    $("modal-title").textContent = title;
    $("modal-body").replaceChildren(...body);
    const finish = (value) => {
      $("modal").hidden = true;
      closeModal = null;
      resolve(value);
    };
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

const plural = (count, one, many) => `${count} ${count === 1 ? one : many}`;
const seconds = (value) => `${String(value).replace(".", ",")} s`;

// ------------------------------------------------------------------ biblioteca
async function showLibrary() {
  if (!(await leaveSql())) return;
  if (state.project) await call("close_project");
  state.project = null;
  $("project").hidden = true;
  $("library").hidden = false;
  const data = await call("library");
  state.projects = data.projects;
  $("root").textContent = data.root;
  $("root").title = data.root;
  renderLibrary();
  $("filter").focus();
}

function renderLibrary() {
  const query = $("filter").value.trim().toLowerCase();
  const list = state.projects.filter((item) => !query || item.id.toLowerCase().includes(query));
  const box = $("projects");
  box.replaceChildren();
  const last = localStorage.getItem("last");
  const recent = !query && state.projects.find((item) => item.id === last);
  if (recent) {
    box.append(el("div", { class: "group-title" }, "Último abierto"), projectItem(recent));
  }
  if (!list.length) {
    box.append(el("p", { class: "empty" }, state.projects.length ? "Ningún proyecto coincide." :
      "Todavía no hay proyectos. Cree uno desde un Word o desde Oracle Reports."));
    return;
  }
  const groups = new Map();
  for (const item of list) {
    const group = item.group === "." ? "" : item.group;
    if (!groups.has(group)) groups.set(group, []);
    groups.get(group).push(item);
  }
  for (const [group, items] of [...groups].sort(([a], [b]) => (a === "" ? -1 : b === "" ? 1 : a.localeCompare(b)))) {
    box.append(el("div", { class: "group-title" }, group || "En la carpeta principal"));
    for (const item of items.sort(byPage)) box.append(projectItem(item));
  }
}

// «P39 PSR308Y Situación de…»: la página en su columna, el código y la descripción tal como en la carpeta.
function projectTitle(item) {
  if (!item.standard) return [el("span", { class: "page-tag" }), el("span", { class: "report-code" }, item.name)];
  return [el("span", { class: "page-tag" }, item.page ? `P${item.page}` : ""),
          el("span", { class: "report-code" }, item.code),
          item.description ? el("span", { class: "desc" }, item.description) : null];
}

function projectItem(item) {
  return el("button", { class: "project-item", title: item.id, onclick: () => run(() => openProject(item.id)) },
    el("span", { class: `dot ${item.state}` }),
    el("span", { class: "name" }, ...projectTitle(item)),
    el("span", { class: "kind" }, item.mode === "layout" ? "PDF" : "Tabla"),
    el("span", { class: "state" }, sentence(item.state_text) + "." + (item.modified ? ` Modificado el ${item.modified}.` : "")
      + (item.has_word ? "" : " Falta el Word.")));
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
  const layout = state.project && state.project.mode === "layout";
  if (!page) {
    mark.classList.add("empty");
    paper.style.width = "20px";
    paper.style.height = "26px";
    $("p-mode").textContent = layout ? "PDF (layout)" : "Tabla (APEX_DATA_EXPORT)";
    mark.title = "";
    return;
  }
  mark.classList.remove("empty");
  const scale = 28 / Math.max(page.w, page.h);
  paper.style.width = `${Math.round(page.w * scale)}px`;
  paper.style.height = `${Math.round(page.h * scale)}px`;
  const area = el("span", { class: "area" });
  area.style.left = `${page.ml * scale}px`;
  area.style.right = `${page.mr * scale}px`;
  area.style.top = `${page.mt * scale}px`;
  area.style.bottom = `${page.mb * scale}px`;
  paper.append(area);
  const size = page.name || `${Math.round(page.w)} × ${Math.round(page.h)} mm`;
  $("p-mode").textContent = `PDF en ${size} ${page.landscape ? "horizontal" : "vertical"}`;
  mark.title = `Hoja de ${Math.round(page.w)} × ${Math.round(page.h)} mm; márgenes ${page.mt}, ${page.mb}, ${page.ml} y ${page.mr} mm`;
}

// ------------------------------------------------------------------ proyecto
async function openProject(id) {
  if (!(await leaveSql())) return;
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
  state.preview.shown = null;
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
  selectTab("problems");
  run(() => call("validate"));
}

function renderTitle(details) {
  $("p-name").replaceChildren(...(details.standard && details.page ? [el("span", { class: "page-tag" }, `P${details.page}`)] : []),
    details.standard ? details.code : details.name);
  $("p-name").title = details.folder;
  $("p-desc").textContent = details.standard ? details.description : "";
  $("p-desc").hidden = !(details.standard && details.description);
}

function selectTab(name) {
  state.tab = name;
  for (const button of document.querySelectorAll(".tabs button")) {
    button.classList.toggle("active", button.dataset.tab === name);
  }
  for (const tab of ["problems", "sql", "preview", "markers", "versions", "project"]) $(`tab-${tab}`).hidden = tab !== name;
  if (name === "markers") run(() => loadMarkers());
  if (name === "sql" && !state.sql.path && state.project.sql.length) run(() => openSql(state.project.sql[0].path));
  if (name === "preview") run(() => loadPreview());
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

function issueCard(item) {
  const error = item.severity === "ERROR";
  const card = el("article", { class: `issue ${error ? "error" : "warning"}` },
    el("div", { class: "head" }, el("span", { class: "sev" }, error ? "Error" : "Advertencia"), el("code", {}, item.code)),
    el("p", { class: "msg" }, item.message));
  if (item.fix) {
    card.append(el("p", { class: "solution" }, el("b", {}, "Corrección: "), "en el Word cambie ",
      el("span", { class: "mark" }, item.written), " por ", el("span", { class: "mark" }, item.fix), "."));
  } else if (item.suggestion) {
    card.append(el("p", { class: "solution" }, el("b", {}, "Solución: "), item.suggestion));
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
  if (item.origin && item.origin.part && state.project && state.project.docx) {
    where.append(el("button", { class: "link", title: "Selecciona el lugar en el Word abierto",
      onclick: () => run(async () => { await call("word_go", item.origin); }) }, "Ir al lugar en Word"));
  }
  const text = item.origin && item.origin.text;
  if (text && !item.fix) {
    where.append(el("button", { class: "link", title: "Para buscarlo en Word con Ctrl+B",
      onclick: () => copyText(text.replace(/\.\.\.$/, ""), "Texto copiado: búsquelo en Word con Ctrl+B.") },
      "Copiar el texto"));
  }
  if (item.fix) {
    where.append(el("button", { class: "link", onclick: () => copyText(item.written, "Marcador copiado: búsquelo en Word con Ctrl+B.") },
      "Copiar el marcador"),
      el("button", { class: "link", onclick: () => copyText(item.fix, "Corrección copiada.") }, "Copiar la corrección"));
  }
  if (where.childNodes.length) card.append(where);
  return card;
}

function compiledNotice(result) {
  if (!result.compiled) {
    return el("div", { class: "notice bad" }, el("h3", {}, "No se compiló"),
      "Corrija los errores de abajo y vuelva a compilar. No se generó una nueva salida.");
  }
  return el("div", { class: "notice ok" },
    el("h3", {}, `Compilado sin errores (${seconds(result.elapsed)})`),
    result.version ? el("div", {}, `Versión válida guardada: ${result.version.label}.`) : null,
    result.version_warning ? el("div", {}, result.version_warning) : null,
    el("div", {}, "Instale el package actualizado y el proceso en APEX."),
    el("ul", {}, result.artifacts.map((path) => el("li", { class: "code" }, path))),
    el("div", { class: "buttons" },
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
    el("p", { class: "msg" }, issue.message));
  if (issue.suggestion) card.append(el("p", { class: "solution" }, el("b", {}, "Sugerencia: "), issue.suggestion));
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
    ? `La página sale de los Page Items del proyecto (P${project.items_page}_…). Se cambia en la ventana clásica.`
    : "Los Page Items todavía no tienen número de página (PXX_…): la carpeta va sin página hasta que lo tengan.";
  updateNamePreview();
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
    const result = await call("compile");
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

async function copyProcess() {
  const { text } = await call("process_text");
  await copyText(text, "Proceso APEX copiado: péguelo en el proceso de la página.");
}

// ------------------------------------------------------------------ avisos desde Python
window.app = {
  receive(event) {
    if (event.type === "closing") { run(() => confirmClose(event)); return; }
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
      if (state.tab === "preview") run(() => loadPreview(true));
    } else if (event.type === "reviewed") {
      state.review = event.result;
      renderStatus();
      renderProblems();
      if (!sqlDirty()) showLiveIssues(currentReviewIssues());
    } else if (event.type === "changed") {
      state.compiled = null;
      state.changed = event.files.map((path) => path.split("/").pop()).join(", ");
      if (state.sql.path && event.files.includes(state.sql.path)) sqlChangedOutside();
      if (event.files.some((path) => path.endsWith(".sql"))) refreshSqlList();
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

function fillMarkerColumns() {
  const columns = (state.markers && state.markers.queries[$("mk-query").value]) || [];
  for (const [id, empty] of [["mk-column", null], ["mk-group", "Sin grupo"]]) {
    const select = $(id);
    const keep = select.value;
    const options = columns.map((name) => el("option", { value: name }, name));
    if (empty) options.unshift(el("option", { value: "" }, empty));
    select.replaceChildren(...options);
    if (columns.includes(keep)) select.value = keep;
    select.disabled = !columns.length;
  }
  $("mk-block").disabled = !columns.length;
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
  if (state.markers.stale) {
    box.append(el("p", { class: "hint" }, "El proyecto tiene errores: las columnas son de la última validación correcta, si la hay."));
  }
  const byCategory = new Map();
  for (const spec of state.markers.catalog) {
    if (!byCategory.has(spec.category)) byCategory.set(spec.category, []);
    byCategory.get(spec.category).push(spec);
  }
  const order = [...byCategory.keys()].sort((a, b) => (MARKER_ORDER.indexOf(a) + 99) % 99 - (MARKER_ORDER.indexOf(b) + 99) % 99);
  for (const category of order) {
    box.append(el("div", { class: "mk-category" }, sentence(category)));
    for (const spec of byCategory.get(category)) {
      const shown = markerPreview(spec);
      box.append(el("div", { class: `mk-row${shown.ready ? "" : " unready"}` },
        el("code", {}, shown.text),
        el("span", { class: "summary" }, spec.summary),
        el("span", { class: "actions" },
          el("button", { class: "link", title: "Copiar el marcador", onclick: () => run(async () => {
            const result = await call("marker_text", spec.kind, $("mk-query").value, $("mk-column").value, $("mk-mask").value);
            await copyText(result.text, `Copiado: ${result.text}`);
          }) }, "Copiar"),
          el("button", { title: "Insertar en el Word donde está el cursor", onclick: () => run(async () => {
            const result = await call("word_marker", spec.kind, $("mk-query").value, $("mk-column").value, $("mk-mask").value);
            toast(`Insertado en Word: ${result.inserted}`);
          }) }, "Insertar"))));
    }
  }
}

async function insertBlock() {
  const result = await call("word_block", $("mk-query").value, $("mk-group").value, $("mk-totals").checked);
  toast(result.tables ? "Tabla insertada en Word. Ajústela y guarde con Ctrl+S." : "Bloque insertado en Word.");
}

// ------------------------------------------------------------------ vista previa
// Se dibuja desde el layout de la última validación correcta: guardar el Word la actualiza sola.
async function loadPreview(force = false) {
  const key = `${state.preview.mode}|${state.validation ? state.validation.at : ""}`;
  if (!force && state.preview.shown === key) return;
  const label = $("preview-state");
  label.className = "muted";
  label.textContent = "Preparando la vista previa…";
  let page;
  try {
    page = await call("preview", state.preview.mode);
  } catch (error) {
    label.className = "stale";
    label.textContent = error.message;
    throw error;
  }
  state.preview.shown = key;
  $("preview-frame").srcdoc = page.html;
  label.className = page.stale ? "stale" : "muted";
  label.textContent = page.stale ? `Hay errores: se muestra la última validación correcta (${page.at})`
                                 : `Según la validación de las ${page.at}`;
}

function setPreviewMode(mode) {
  state.preview.mode = mode;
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
    let kind = match[1] ? "c" : match[2] ? "s" : match[3] ? "q" : match[4] ? "b" : match[5] ? "l" : match[6] ? "n" : "";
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
    el("option", { value: file.path }, file.formula ? `Fórmula de Reports: ${file.name}` : file.name)));
  if (!state.project.sql.length) select.append(el("option", { value: "" }, "El proyecto no tiene SQL editable"));
  if (state.sql.path) select.value = state.sql.path;
  updateSqlState();
}

async function refreshSqlList() {
  const details = await call("details");
  state.project.sql = details.sql;
  fillSqlFiles();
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
    buttons: [{ label: "Cancelar", value: null }, { label: "Descartar", value: "discard", danger: true },
              { label: "Guardar", value: "save", primary: true }],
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
           el("p", {}, "Antes se guarda una versión del proyecto, así que puede deshacerlo desde «Versiones»."),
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
           el("p", {}, "Antes se guarda una versión del proyecto, así que puede deshacerlo.")],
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
    el("div", { class: "buttons" },
      el("button", { onclick: () => run(() => toggleChanges(base, changes, false, true)) }, "Ver cambios"),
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
    const card = el("article", { class: "version" },
      el("div", { class: "top" }, el("span", { class: "when" }, version.label),
        el("span", { class: `badge ${badge[0]}` }, badge[1])),
      el("div", { class: "reason" }, version.reason),
      version.note ? el("div", { class: "note" }, `«${version.note}»`) : null,
      el("div", { class: "buttons" },
        el("button", { onclick: () => run(() => toggleChanges(version, changes)) }, "Ver cambios"),
        el("button", { onclick: () => run(() => restoreVersion(version)) }, "Restaurar")),
      changes);
    box.append(card);
    if (state.open.has(version.id)) run(() => toggleChanges(version, changes, true));
  }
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

async function restoreVersion(version) {
  if (!(await leaveSql())) return;
  const choice = await ask({
    title: "Restaurar versión",
    body: [el("p", {}, `El proyecto volverá a la versión del ${version.label} (${version.reason}).`),
           el("p", {}, "Antes se guarda el estado actual como otra versión, así que puede deshacerlo.")],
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
                       placeholder: "Por ejemplo: Situación de saldos de préstamos" });
}

function descriptionFields(value) {
  return [el("label", { for: "description" }, "Descripción (opcional)"), descriptionInput(value),
    el("p", { class: "hint" }, "Va en el nombre de la carpeta, después de la página y el código: " +
      "«P39 - PSR308Y - Situación de saldos». Sin descripción queda «P39 - PSR308Y».")];
}

function creationNote(created) {
  return created.note ? [el("p", { class: "hint" }, created.note)] : [];
}

function diagnosticsList(items) {
  return el("div", {}, items.map(issueCard));
}

async function newFromDocx() {
  const picked = await call("pick_docx");
  if (!picked.path) return;
  const replaces = picked.replaces || [];
  const body = [el("p", {}, `Se creará el proyecto a partir de ${picked.name}.`),
    el("label", { for: "page" }, "Número de página APEX de los filtros"), pageInput(picked.page),
    el("p", { class: "hint" }, "Déjelo vacío para usar XX y cambiarlo después."),
    ...descriptionFields(picked.description)];
  if (replaces.length) {
    body.push(el("p", {}, "Ya existe un proyecto con ese nombre. Se reemplazarán estos archivos; antes se guarda una versión del proyecto:"),
      el("ul", {}, replaces.map((path) => el("li", { class: "code" }, path))));
  }
  const choice = await ask({ title: "Nuevo proyecto desde Word", body,
    buttons: [{ label: "Cancelar", value: null }, { label: replaces.length ? "Reemplazar" : "Crear", value: true, primary: true }] });
  if (!choice) return;
  const page = $("page").value;
  const description = $("description").value;
  const done = busy("Nuevo proyecto desde Word", "Leyendo el Word y creando el proyecto…");
  let created;
  try { created = await call("new_from_docx", picked.path, page, replaces.length > 0, description); } finally { done(); }
  await afterCreation(created, [...creationNote(created), ...(created.summary ? [el("pre", {}, created.summary)] : [])]);
}

async function newFromRdf() {
  const picked = await call("pick_rdf");
  if (!picked.path) return;
  const choice = await ask({ title: "Nuevo proyecto desde Oracle Reports",
    body: [el("p", {}, `Se creará el proyecto y su Word inicial a partir de ${picked.name}.`),
      el("label", { for: "page" }, "Número de página APEX de los filtros"), pageInput(""),
      el("p", { class: "hint" }, "Déjelo vacío para usar XX y cambiarlo después."),
      ...descriptionFields("")],
    buttons: [{ label: "Cancelar", value: null }, { label: "Crear", value: true, primary: true }] });
  if (!choice) return;
  const page = $("page").value;
  const description = $("description").value;
  const done = busy("Nuevo proyecto desde Oracle Reports", "Convirtiendo el reporte y creando el Word inicial…");
  let created;
  try { created = await call("new_from_rdf", picked.path, page, description); } finally { done(); }
  const findings = created.findings || [];
  await afterCreation(created, [...creationNote(created), ...(findings.length ? [el("p", {}, "Revise a mano:"),
    el("ul", {}, findings.map((text) => el("li", {}, text)))] : [])]);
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

// ------------------------------------------------------------------ eventos
function bind() {
  $("filter").addEventListener("input", renderLibrary);
  $("new-docx").addEventListener("click", () => run(newFromDocx));
  $("new-rdf").addEventListener("click", () => run(newFromRdf));
  $("classic").addEventListener("click", () => run(() => call("classic")));
  $("classic-2").addEventListener("click", () => run(() => call("classic")));
  $("back").addEventListener("click", () => run(showLibrary));
  $("open-word").addEventListener("click", () => run(async () => {
    await call("open_word");
    toast("Abriendo el Word. Al guardarlo (Ctrl+S) se valida solo.");
  }));
  $("compile").addEventListener("click", () => run(compileProject));
  $("open-folder").addEventListener("click", () => run(() => call("open_folder")));
  $("p-description").addEventListener("input", updateNamePreview);
  $("p-rename").addEventListener("click", () => run(renameProject));
  $("copy-process").addEventListener("click", () => run(copyProcess));
  for (const button of document.querySelectorAll(".tabs button")) {
    button.addEventListener("click", () => selectTab(button.dataset.tab));
  }
  $("sql-file").addEventListener("change", (event) => run(() => openSql(event.target.value)));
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
  $("mk-mask").addEventListener("input", renderMarkers);
  $("mk-block").addEventListener("click", () => run(insertBlock));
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
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s" && state.project && state.tab === "sql") {
      event.preventDefault();
      run(() => saveSql());
    }
  });
}

window.addEventListener("pywebviewready", () => {
  bind();
  run(showLibrary);
});
