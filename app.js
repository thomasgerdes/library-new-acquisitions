/* Library New Acquisitions Newsletter – turns the monthly catalogue export into an
   APA-formatted email newsletter. Everything runs in the browser. */
"use strict";

/* ---------- Settings ---------- */

const SUBJECT_PREFIX = "[Library Info] ";
const HEADING_PREFIX = "New Acquisitions ";
const FONT = "Aptos,Arial,Helvetica,sans-serif";
const GREY = "#767676";
const LINK = "#1A73E8";
const RUN = `font-family:${FONT};font-size:11pt;`;
const MONTHS = ["January", "February", "March", "April", "May", "June", "July",
  "August", "September", "October", "November", "December"];

const REQUIRED_COLUMNS = ["Verfasser_ohne_GND", "Verfasser_GND", "WeitereVerf_ohne_GND",
  "WeitereVerf_GND", "SonstPers_ohne_GND", "SonstPers_GND", "Titel+Zusatz", "Verlag",
  "Jahr", "Standort+Signatur+AUI", "DOI", "URL"];

const PUBLISHERS = {
  "C.H.Beck": "C.H. Beck",
  "Routledge, Taylor & Francis Group": "Routledge",
  "Fischer-Taschenbuch-Verl.": "Fischer Taschenbuch",
};
const PARTICLES = new Set(["von", "van", "der", "den", "de", "du", "del", "zu", "zur", "la", "le", "da", "di"]);
const ARTICLES = new Set(["the", "a", "an", "der", "die", "das", "ein", "eine", "le", "la", "les", "el", "los", "las"]);
const SKIPPED_ROLES = /übersetzer|gefeiert|vorwort|nachwort|einleitung|illustrator|fotograf/i;

/* ---------- Reading files ---------- */

async function readSpreadsheet(file) {
  const buf = new Uint8Array(await file.arrayBuffer());
  const isZip = buf[0] === 0x50 && buf[1] === 0x4b;
  if (isZip) return readXlsx(buf);
  return parseCsv(new TextDecoder("utf-8").decode(buf));
}

async function unzip(buf) {
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error("The file is not a valid Excel file.");
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  const files = {};
  for (let n = 0; n < count; n++) {
    const method = view.getUint16(p + 10, true);
    const size = view.getUint32(p + 20, true);
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    const local = view.getUint32(p + 42, true);
    const name = new TextDecoder().decode(buf.subarray(p + 46, p + 46 + nameLen));
    files[name] = { method, size, local };
    p += 46 + nameLen + extraLen + commentLen;
  }
  return async (name) => {
    const f = files[name];
    if (!f) return null;
    const start = f.local + 30 + view.getUint16(f.local + 26, true) + view.getUint16(f.local + 28, true);
    const data = buf.subarray(start, start + f.size);
    if (f.method === 0) return new TextDecoder().decode(data);
    const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return await new Response(stream).text();
  };
}

function xml(text) { return new DOMParser().parseFromString(text, "application/xml"); }
function tags(node, name) { return Array.from(node.getElementsByTagNameNS("*", name)); }

async function readXlsx(buf) {
  const get = await unzip(buf);
  const wb = xml(await get("xl/workbook.xml"));
  const firstSheet = tags(wb, "sheet")[0];
  if (!firstSheet) throw new Error("The Excel file contains no worksheet.");
  const rid = firstSheet.getAttribute("r:id") ||
    firstSheet.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
  const rels = xml(await get("xl/_rels/workbook.xml.rels"));
  const rel = tags(rels, "Relationship").find(r => r.getAttribute("Id") === rid);
  let target = rel.getAttribute("Target").replace(/^\//, "");
  if (!target.startsWith("xl/")) target = "xl/" + target;
  const sstText = await get("xl/sharedStrings.xml");
  const shared = sstText ? tags(xml(sstText), "si").map(si =>
    tags(si, "t").filter(t => t.parentNode.localName !== "rPh").map(t => t.textContent).join("")) : [];
  const sheet = xml(await get(target));
  const rows = [];
  for (const row of tags(sheet, "row")) {
    const r = [];
    let next = 0;
    for (const c of tags(row, "c")) {
      const ref = c.getAttribute("r");
      const col = ref ? colIndex(ref) : next;
      next = col + 1;
      const type = c.getAttribute("t");
      const v = tags(c, "v")[0];
      let value = "";
      if (type === "s") value = shared[Number(v?.textContent)] ?? "";
      else if (type === "inlineStr") value = tags(c, "t").map(t => t.textContent).join("");
      else if (v) value = v.textContent;
      r[col] = value;
    }
    rows.push(Array.from(r, x => (x ?? "").toString()));
  }
  return rows;
}

function colIndex(ref) {
  const letters = ref.match(/^[A-Z]+/)[0];
  let n = 0;
  for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64;
  return n - 1;
}

function parseCsv(text) {
  text = text.replace(/^﻿/, "");
  const firstLine = text.split(/\r?\n/, 1)[0];
  const sep = (firstLine.match(/;/g) || []).length >= (firstLine.match(/,/g) || []).length ? ";" : ",";
  const rows = [];
  let row = [], field = "", quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') { field += '"'; i++; }
      else if (ch === '"') quoted = false;
      else field += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === sep) { row.push(field); field = ""; }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(field); rows.push(row); row = []; field = "";
    } else field += ch;
  }
  if (field || row.length) { row.push(field); rows.push(row); }
  return rows;
}

/* ---------- Turning rows into entries ---------- */

function fixName(n) {
  n = n.replace(/\*[^*]*\*/g, "").replace(/\[[^\]]*\]/g, "").replace(/^[\s;]+|[\s;]+$/g, "");
  const m = n.match(/^(.*?),\s*(.*?)\$c(\S+)/);
  return m ? `${m[3]} ${m[1]}, ${m[2]}` : n;
}

function personsLinked(raw) {
  const out = [];
  const re = /([^;[\]]+?)\s*;\s*ID:\s*gnd\/[0-9Xx-]+\s*(?:\[([^\]]*)\])?/g;
  for (const m of raw.matchAll(re)) out.push({ name: fixName(m[1]), role: (m[2] || "").trim() });
  return out;
}

function personsPlain(raw) {
  const out = [];
  for (const piece of raw.split(";")) {
    const m = piece.match(/^\s*([^[\]]*?)\s*(?:\[([^\]]*)\])?\s*$/);
    if (m && m[1].trim()) out.push({ name: fixName(m[1]), role: (m[2] || "").trim() });
  }
  return out;
}

function classify(role, fallback) {
  if (!role) return fallback;
  if (/vorwort|nachwort|einleitung/i.test(role)) return "skip";
  if (/^(verfasser|autor|author)/i.test(role)) return "author";
  if (/^(herausgeber|hrsg|hg\b|editor)/i.test(role)) return "editor";
  if (SKIPPED_ROLES.test(role)) return "skip";
  return "unknown";
}

function cleanTitle(t) {
  t = t.replace(/\s*;\s*\[.*\]\s*$/, "").replace(/\s+\/\s+.*$/, "").trim();
  t = t.replace(/\s+:\s*/g, ": ");
  return t.replace(/(: ["'„“‘([]*)(\p{L})/gu, (_, pre, ch) => pre + ch.toUpperCase());
}

function cleanPublisher(p) {
  p = p.trim().replace(/[,;:\s]+$/, "");
  if (PUBLISHERS[p]) return PUBLISHERS[p];
  return p.replace(/\bUniv\./g, "University").replace(/\s+(Verlag|Verl\.)$/, "");
}

function ordinal(n) {
  const s = ["th", "st", "nd", "rd"], v = n % 100;
  return n + (s[(v - 20) % 10] || s[v] || s[0]);
}

function edition(a) {
  const m = a.match(/^\s*(\d+)\.?\s*(?:[^0-9]*?)(aufl|ed\b|edition)/i);
  return m && Number(m[1]) >= 2 ? `${ordinal(Number(m[1]))} ed.` : "";
}

function volume(v) {
  const m = v.match(/(?:vol\.?|volume|bd\.?|band)\s*(\S+)/i);
  return m ? `Vol. ${m[1]}` : v.trim();
}

function normaliseDoi(d) {
  d = d.trim().replace(/^doi:\s*/i, "").replace(/^https?:\/\/(dx\.)?doi\.org\//i, "");
  return d ? "https://doi.org/" + d : "";
}

function rowsToEntries(rows) {
  const header = rows[0].map(h => h.trim());
  const missing = REQUIRED_COLUMNS.filter(c => !header.includes(c));
  if (missing.length) {
    throw new Error("This file does not look like the expected export. Missing columns: " + missing.join(", "));
  }
  const entries = [];
  rows.slice(1).forEach((cells, i) => {
    if (!cells.some(c => c && c.trim())) return;
    const col = name => (cells[header.indexOf(name)] || "").trim();
    const notes = [];
    const pers = (base, fallback) => [...personsPlain(col(base + "_ohne_GND")), ...personsLinked(col(base + "_GND"))]
      .map(p => ({ ...p, kind: classify(p.role, fallback), base }));
    const all = [...pers("Verfasser", "author"), ...pers("WeitereVerf", "author"), ...pers("SonstPers", "missing")];
    const seen = new Set(), authors = [], editors = [];
    for (const p of all) {
      const key = norm(p.name);
      if (seen.has(key)) continue;
      seen.add(key);
      if (p.kind === "author") authors.push(p.name);
      else if (p.kind === "editor") editors.push(p.name);
      else if (p.kind === "missing") { editors.push(p.name); notes.push(`No role given for ${p.name} – treated as editor.`); }
      else if (p.kind === "unknown") notes.push(`Unrecognised role “${p.role}” for ${p.name} – left out.`);
    }

    let title = cleanTitle(col("Titel+Zusatz"));
    let extra = "";
    if (!title) {
      const series = col("GesamttitelMBW").split(";").map(s => s.trim());
      if (series[0]) {
        title = cleanTitle(series[0]);
        if (series[1]) extra = volume(series[1]);
        notes.push("No title in the record – series title used. Check title, volume and editors.");
      }
    }
    const ed = edition(col("Ausgabe"));
    if (ed) extra = extra ? `${extra}, ${ed}` : ed;

    let role = authors.length ? "authors" : editors.length ? "editors" : "none";
    let people = (authors.length ? authors : editors).join("; ");
    const corp = col("Körperschaft3100").replace(/\s*;\s*ID:\s*\S+/g, "").replace(/\[[^\]]*\]/g, "").trim();
    if (role === "none" && corp) {
      role = "corporate"; people = corp;
      notes.push("Corporate body used as author – please check.");
    }

    const hold = col("Standort+Signatur+AUI").match(/SST:\s*(.*?)\s+SIG:\s*(.*?)\s+AUI:/) || [];
    entries.push({
      id: i, role, people, title, extra,
      publisher: cleanPublisher(col("Verlag")),
      year: col("Jahr").replace(/\.0$/, ""),
      location: (hold[1] || "").trim(), callno: (hold[2] || "").trim(),
      doi: normaliseDoi(col("DOI")),
      url: (col("URL").split(";")[0] || "").trim(),
      notes, checked: false,
    });
  });
  return entries;
}

/* ---------- Formatting ---------- */

function norm(s) {
  return s.replace(/ß/g, "ss").normalize("NFKD").replace(/[̀-ͯ]/g, "")
    .toLowerCase().replace(/[^\p{L}\p{N}\s]/gu, " ").replace(/\s+/g, " ").trim();
}

function esc(s) { return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); }
function attr(s) { return esc(s).replace(/"/g, "&quot;"); }
function closing(s) { return /[.?!]$/.test(s) ? s : s + "."; }

function initials(given) {
  const out = [], tail = [];
  for (const tok of given.split(/\s+/).filter(Boolean)) {
    if (PARTICLES.has(tok.toLowerCase())) { tail.push(tok); continue; }
    out.push(tok.split("-").filter(Boolean).map(part => {
      const ch = part.match(/\p{L}/u);
      return ch ? ch[0].toUpperCase() + "." : part;
    }).join("-"));
  }
  return [...out, ...tail].join(" ");
}

function apaPerson(name) {
  const i = name.indexOf(",");
  if (i < 0) return name.trim();
  const surname = name.slice(0, i).trim(), given = name.slice(i + 1).trim();
  return given ? `${surname}, ${initials(given)}` : surname;
}

function apaPeople(names) {
  const n = names.map(apaPerson);
  if (n.length === 1) return n[0];
  if (n.length <= 20) return n.slice(0, -1).join(", ") + ", & " + n[n.length - 1];
  return n.slice(0, 19).join(", ") + ", . . . " + n[n.length - 1];
}

function namesOf(e) { return e.people.split(";").map(s => s.trim()).filter(Boolean); }

function sortKey(e) {
  const names = e.role === "authors" || e.role === "editors" ? namesOf(e) : [];
  let first;
  if (names.length) first = norm(names[0]);
  else if (e.role === "corporate" && e.people.trim()) first = norm(e.people);
  else {
    const words = norm(e.title).split(" ");
    first = (words.length > 1 && ARTICLES.has(words[0]) ? words.slice(1) : words).join(" ");
  }
  return [first, names.slice(1).map(norm).join("|"), e.year, norm(e.title)];
}

function compare(a, b) {
  const ka = sortKey(a), kb = sortKey(b);
  for (let i = 0; i < ka.length; i++) {
    const c = ka[i].localeCompare(kb[i], "en");
    if (c) return c;
  }
  return 0;
}

function entryHtml(e) {
  const span = s => `<span style="${RUN}">${s}</span>`;
  const t = esc(e.title.trim());
  const extra = e.extra.trim() ? ` (${esc(e.extra.trim())})` : "";
  const endTitle = extra || !/[?!]$/.test(e.title.trim()) ? extra + "." : "";
  const year = esc(e.year.trim() || "n.d.");
  const names = namesOf(e);
  let cite;
  if ((e.role === "authors" || e.role === "editors") && names.length) {
    let a = apaPeople(names);
    a = e.role === "editors" ? `${a} (${names.length > 1 ? "Eds." : "Ed."}).` : closing(a);
    cite = `${esc(a)} (${year}). <i>${span(t)}</i>${endTitle} `;
  } else if (e.role === "corporate" && e.people.trim()) {
    cite = `${esc(closing(e.people.trim()))} (${year}). <i>${span(t)}</i>${endTitle} `;
  } else {
    cite = `<i>${span(t)}</i>${endTitle} (${year}). `;
  }
  if (e.publisher.trim()) cite += esc(closing(e.publisher.trim())) + " ";
  let html = span(cite);
  const link = (href, text) =>
    `<a href="${attr(href)}" style="${RUN}color:${LINK};"><span style="${RUN}color:${LINK};">${esc(text)}</span></a>`;
  const grey = text =>
    `<font color="${GREY}"><span style="${RUN}color:${GREY};white-space:nowrap;">${esc(text)}</span></font>`;
  const online = e.location.trim().toLowerCase() === "online";
  const place = `${e.location.trim()} ${e.callno.trim()}`.trim();
  const doi = normaliseDoi(e.doi);
  if (doi) {
    html += link(doi, doi);
    if (!online && place) html += span(" ") + grey(place);
  } else if (online) {
    html += e.url.trim() ? link(e.url.trim(), "Online") : grey("Online");
  } else if (place) {
    html += grey(place);
  }
  return html;
}

function emailHtml(entries, heading) {
  const blank = `<p style="margin:0;"><span style="${RUN}">&nbsp;</span></p>`;
  const out = [`<p style="margin:0 0 14px;"><b><span style="font-family:${FONT};font-size:16pt;">${esc(heading)}</span></b></p>`];
  for (const e of [...entries].sort(compare)) out.push(`<p style="margin:0 0 10px;">${entryHtml(e)}</p>`);
  out.push(blank);
  return `<!doctype html>\n<html lang="en">\n<head>\n<meta charset="utf-8">\n<title>${esc(heading)}</title>\n</head>\n<body>\n<table><tr><td>\n${out.join("\n")}\n</td></tr></table>\n</body>\n</html>\n`;
}

/* ---------- Checks ---------- */

function problems(e) {
  const list = [...e.notes];
  if (!e.title.trim()) list.push("Title is missing.");
  if ((e.role === "authors" || e.role === "editors") && !namesOf(e).length) list.push("No names given.");
  if (e.role === "none") list.push("No author or editor – title is listed first.");
  if (!e.year.trim()) list.push("Year is missing – “n.d.” will be shown.");
  if (!e.publisher.trim()) list.push("Publisher is missing (fine for journal issues).");
  const online = e.location.trim().toLowerCase() === "online";
  if (online && !e.doi.trim() && !e.url.trim()) list.push("Online title without DOI or URL – no link.");
  if (!online && !e.doi.trim() && !(e.location.trim() && e.callno.trim())) list.push("Location or call number is missing.");
  return list;
}

/* ---------- Page ---------- */

const $ = sel => document.querySelector(sel);
let entries = [];

function initDropdowns() {
  const now = new Date();
  const month = $("#month"), year = $("#year");
  MONTHS.forEach((m, i) => month.add(new Option(m, m, false, i === now.getMonth())));
  for (let y = now.getFullYear() - 2; y <= now.getFullYear() + 5; y++) {
    year.add(new Option(String(y), String(y), false, y === now.getFullYear()));
  }
  month.addEventListener("change", updateOutput);
  year.addEventListener("change", updateOutput);
}

function monthLabel() { return `${$("#month").value} ${$("#year").value}`; }

async function handleFile(file) {
  const status = $("#file-status");
  status.className = "status";
  status.textContent = `Reading ${file.name} …`;
  try {
    const rows = await readSpreadsheet(file);
    if (rows.length < 2) throw new Error("The file contains no titles.");
    entries = rowsToEntries(rows);
    status.textContent = `${file.name}: ${entries.length} titles read.`;
    renderReview();
    $("#step-review").hidden = false;
    $("#step-output").hidden = false;
    updateOutput();
    $("#step-review").scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (err) {
    status.className = "status error";
    status.textContent = err.message;
    $("#step-review").hidden = true;
    $("#step-output").hidden = true;
  }
}

const FIELDS = [
  ["people", "Names (Surname, Given; …)", "wide"],
  ["title", "Title", "wide"],
  ["extra", "Edition / volume", ""],
  ["publisher", "Publisher", ""],
  ["year", "Year", "short"],
  ["location", "Location", "short"],
  ["callno", "Call number", ""],
  ["doi", "DOI", ""],
  ["url", "URL (used if no DOI)", ""],
];

function renderReview() {
  const list = $("#review-list");
  list.innerHTML = "";
  for (const e of [...entries].sort(compare)) {
    const card = document.createElement("article");
    card.className = "entry";
    card.dataset.id = e.id;
    const roleOptions = [["authors", "Authors"], ["editors", "Editors"], ["corporate", "Corporate author"], ["none", "No author (title first)"]]
      .map(([v, l]) => `<option value="${v}"${e.role === v ? " selected" : ""}>${l}</option>`).join("");
    card.innerHTML = `
      <div class="entry-head">
        <div class="preview"></div>
        <div class="entry-actions">
          <button type="button" class="link-button toggle">Edit</button>
        </div>
      </div>
      <ul class="problems"></ul>
      <label class="checked-box"><input type="checkbox" class="checked"${e.checked ? " checked" : ""}> Checked</label>
      <div class="fields" hidden>
        <label class="field short-wide">Role<select data-field="role">${roleOptions}</select></label>
        ${FIELDS.map(([f, label, cls]) => `<label class="field ${cls}">${label}<input type="text" data-field="${f}" value="${attr(e[f])}"></label>`).join("")}
      </div>`;
    list.appendChild(card);
    refreshCard(card, e);
    card.querySelector(".toggle").addEventListener("click", ev => {
      const fields = card.querySelector(".fields");
      fields.hidden = !fields.hidden;
      ev.target.textContent = fields.hidden ? "Edit" : "Close";
    });
    card.querySelector(".checked").addEventListener("change", ev => {
      e.checked = ev.target.checked;
      refreshCard(card, e);
      updateSummary();
    });
    card.querySelectorAll("[data-field]").forEach(input => {
      input.addEventListener("input", () => {
        e[input.dataset.field] = input.value;
        refreshCard(card, e);
        updateSummary();
        updateOutput();
      });
    });
  }
  updateSummary();
}

function refreshCard(card, e) {
  card.querySelector(".preview").innerHTML = entryHtml(e);
  const probs = problems(e);
  card.querySelector(".problems").innerHTML = probs.map(p => `<li>${esc(p)}</li>`).join("");
  card.classList.toggle("flagged", probs.length > 0 && !e.checked);
  card.querySelector(".checked-box").hidden = probs.length === 0;
}

function updateSummary() {
  const open = entries.filter(e => problems(e).length && !e.checked).length;
  const total = entries.filter(e => problems(e).length).length;
  $("#review-summary").textContent = total === 0
    ? `${entries.length} titles – no issues found.`
    : `${entries.length} titles – ${open} of ${total} flagged ${total === 1 ? "title needs" : "titles need"} checking.`;
  $("#output-warning").hidden = open === 0;
  $("#output-warning").textContent = open
    ? `${open} flagged ${open === 1 ? "title has" : "titles have"} not been marked as checked yet.` : "";
  const onlyFlagged = $("#only-flagged").checked;
  document.querySelectorAll(".entry").forEach(card => {
    card.hidden = onlyFlagged && !card.classList.contains("flagged");
  });
}

function updateOutput() {
  if (!entries.length) return;
  $("#subject").value = SUBJECT_PREFIX + HEADING_PREFIX + monthLabel();
  $("#email-frame").srcdoc = emailHtml(entries, HEADING_PREFIX + monthLabel());
}

function flash(button, text) {
  const old = button.dataset.label || button.textContent;
  button.dataset.label = old;
  button.textContent = text;
  setTimeout(() => { button.textContent = old; }, 1800);
}

async function copySubject(ev) {
  const text = $("#subject").value;
  try { await navigator.clipboard.writeText(text); }
  catch { $("#subject").select(); document.execCommand("copy"); }
  flash(ev.target, "Copied");
}

async function copyList(ev) {
  const frame = $("#email-frame");
  const doc = frame.contentDocument;
  let ok = false;
  try {
    frame.contentWindow.focus();
    const range = doc.createRange();
    range.selectNodeContents(doc.body);
    const sel = frame.contentWindow.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
    ok = doc.execCommand("copy");
    sel.removeAllRanges();
  } catch { ok = false; }
  if (!ok && navigator.clipboard && window.ClipboardItem) {
    const html = doc.body.innerHTML, text = doc.body.innerText;
    await navigator.clipboard.write([new ClipboardItem({
      "text/html": new Blob([html], { type: "text/html" }),
      "text/plain": new Blob([text], { type: "text/plain" }),
    })]);
    ok = true;
  }
  flash(ev.target, ok ? "Copied" : "Copy failed – select the list and press Ctrl+C");
}

function downloadHtml() {
  const blob = new Blob([emailHtml(entries, HEADING_PREFIX + monthLabel())], { type: "text/html" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `new-acquisitions-${$("#month").value.toLowerCase()}-${$("#year").value}.html`;
  a.click();
  URL.revokeObjectURL(a.href);
}

function init() {
  initDropdowns();
  const input = $("#file"), drop = $("#drop");
  input.addEventListener("change", () => input.files[0] && handleFile(input.files[0]));
  ["dragenter", "dragover"].forEach(t => drop.addEventListener(t, ev => { ev.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach(t => drop.addEventListener(t, ev => { ev.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", ev => ev.dataTransfer.files[0] && handleFile(ev.dataTransfer.files[0]));
  $("#only-flagged").addEventListener("change", updateSummary);
  $("#copy-subject").addEventListener("click", copySubject);
  $("#copy-list").addEventListener("click", copyList);
  $("#download").addEventListener("click", downloadHtml);
  const frame = $("#email-frame");
  frame.addEventListener("load", () => {
    const d = frame.contentDocument;
    if (d && d.body) frame.style.height = d.documentElement.scrollHeight + 24 + "px";
  });
}

if (typeof document !== "undefined") document.addEventListener("DOMContentLoaded", init);
