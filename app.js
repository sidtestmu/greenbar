"use strict";
const $ = (s) => document.querySelector(s);
const store = {
  get(k, d) { try { return JSON.parse(localStorage.getItem("greenbar:" + k)) ?? d; } catch { return d; } },
  set(k, v) { try { localStorage.setItem("greenbar:" + k, JSON.stringify(v)); } catch {} },
};
const S = window.SCENARIO;

/* ---------- readers ---------- */
function parseCsv(text) {
  text = text.replace(/^\uFEFF/, "");
  const rows = []; let row = [], cell = "", quoted = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (c === '"') quoted = false;
      else cell += c;
    } else if (c === '"') quoted = true;
    else if (c === ",") { row.push(cell); cell = ""; }
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      row.push(cell); rows.push(row); row = []; cell = "";
    } else cell += c;
  }
  if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.length > 1 || r[0] !== "");
}
const byTag = (node, name) => [...node.getElementsByTagNameNS("*", name)];
function unzip(buffer) {
  const files = fflate.unzipSync(new Uint8Array(buffer));
  return (path) => files[path] && new DOMParser().parseFromString(fflate.strFromU8(files[path]), "text/xml");
}
function parseXlsx(buffer) {
  const xml = unzip(buffer), book = xml("xl/workbook.xml");
  if (!book) throw new Error("not a workbook");
  const targets = {};
  byTag(xml("xl/_rels/workbook.xml.rels"), "Relationship").forEach((r) => { targets[r.getAttribute("Id")] = r.getAttribute("Target"); });
  const text = (node) => byTag(node, "t").map((t) => t.textContent).join("");
  const sharedXml = xml("xl/sharedStrings.xml"), shared = sharedXml ? byTag(sharedXml, "si").map(text) : [];
  const sheets = {};
  byTag(book, "sheet").forEach((sheet) => {
    const id = sheet.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    const target = targets[id], doc = xml(target.startsWith("/") ? target.slice(1) : "xl/" + target);
    sheets[sheet.getAttribute("name")] = byTag(doc, "row").map((r) => {
      const cells = [];
      byTag(r, "c").forEach((c, i) => {
        const letters = (c.getAttribute("r") || "").replace(/\d/g, "");
        const at = letters ? [...letters].reduce((n, l) => n * 26 + l.charCodeAt(0) - 64, 0) - 1 : i;
        const v = byTag(c, "v")[0], type = c.getAttribute("t");
        cells[at] = type === "s" ? shared[+v.textContent] : type === "inlineStr" ? text(c) : v ? v.textContent : byTag(c, "f")[0] ? "(formula with no saved value)" : "";
      });
      return Array.from(cells, (x) => x ?? "");
    }).filter((r) => r.some((x) => x !== ""));
  });
  return sheets;
}
function parseDocx(buffer) {
  const doc = unzip(buffer)("word/document.xml");
  if (!doc) throw new Error("not a document");
  return byTag(doc, "p").map((p) => byTag(p, "t").map((t) => t.textContent).join("").trim()).filter(Boolean);
}

/* ---------- checks: each returns [{ok, label, detail}] ---------- */
const plural = (n, word) => `${n} ${word}${n === 1 ? "" : "s"}`;
function compareTable(name, got, want, changed, numeric) {
  const out = [], where = name ? `${name} sheet: ` : "";
  if (!got) return [{ ok: false, label: `${where}sheet is missing`, detail: "The original sheet should still be in the file." }];
  const head = got[0] || [];
  const headOk = head.join("\u0001") === want[0].join("\u0001");
  out.push({ ok: headOk, label: `${where}columns are right`, detail: headOk ? "" : `Expected ${want[0].join(", ")}. Found ${head.join(", ") || "nothing"}.` });
  const countOk = got.length === want.length;
  out.push({ ok: countOk, label: `${where}${plural(want.length - 1, "row")}`, detail: countOk ? "" : `Found ${plural(Math.max(got.length - 1, 0), "row")}.` });
  const same = (a, b, col) => a === b || (numeric.includes(col) && a !== "" && a != null && Math.abs(Number(a) - Number(b)) < 0.011);
  const bad = {};
  want[0].forEach((col, c) => {
    const at = head.indexOf(col); bad[col] = [];
    for (let r = 1; r < want.length; r++) {
      const found = at < 0 ? undefined : (got[r] || [])[at];
      if (!same(found, want[r][c], col)) bad[col].push(`${want[r][0]}: expected ${want[r][c] || "blank"}, found ${found === undefined ? "nothing" : found || "blank"}`);
    }
  });
  const tell = (list) => list.length ? list.slice(0, 3).join("; ") + (list.length > 3 ? `; and ${list.length - 3} more` : "") : "";
  changed.forEach((col) => out.push({ ok: !bad[col].length, label: `${where}${col} is right in every row`, detail: tell(bad[col]) }));
  const rest = want[0].filter((c) => !changed.includes(c)).flatMap((c) => bad[c].map((m) => `${c}, ${m}`));
  out.push({ ok: !rest.length, label: `${where}nothing else changed`, detail: tell(rest) });
  return out;
}
async function checkUpload(file) {
  const ext = file.name.split(".").pop().toLowerCase(), want = S.upload;
  if (ext !== want.ext) return [{ ok: false, label: `File is a .${want.ext}`, detail: `You uploaded ${file.name}.` }];
  try {
    if (ext === "csv") return compareTable("", parseCsv(await file.text()), want.tables[""], want.changed, want.numeric);
    if (ext === "xlsx") {
      const sheets = parseXlsx(await file.arrayBuffer());
      return Object.entries(want.tables).flatMap(([n, t]) => compareTable(n, sheets[n], t, t[0].filter((c) => want.changed.includes(c)), want.numeric));
    }
    const got = parseDocx(await file.arrayBuffer()), left = got.join(" ").match(/\[[A-Z_]+\]/g);
    const wrong = want.paragraphs.findIndex((p, i) => p !== got[i]);
    return [
      { ok: !left, label: "No placeholders are left", detail: left ? `Still there: ${left.join(", ")}` : "" },
      { ok: wrong < 0 && got.length === want.paragraphs.length, label: "The letter reads correctly", detail: wrong < 0 ? (got.length === want.paragraphs.length ? "" : "The letter has extra paragraphs.") : `Expected “${want.paragraphs[wrong]}”. Found “${got[wrong] || "nothing"}”.` },
    ];
  } catch (e) {
    return [{ ok: false, label: `File opens as a .${want.ext}`, detail: "The file is damaged, or its extension doesn't match its contents." }];
  }
}
const plain = (v) => v.trim().replace(/^[\[('"]+|[\])'"]+$/g, "").trim();
const asList = (v) => v.split(",").map((x) => plain(x).toLowerCase()).filter((x) => x && x !== "none").sort().join(", ") || "none";
function checkAnswers() {
  return S.fields.map((f) => {
    const typed = $("#" + f.id).value.trim(), label = f.label;
    if (!typed) return { ok: false, label, detail: "This field is empty." };
    if (/\{\{|\}\}/.test(typed)) return { ok: false, label, detail: `The page received ${typed}. The variable name was typed instead of its value.` };
    let ok;
    if (f.type === "number") { const n = plain(typed).replace(/,/g, ""); ok = n !== "" && Math.abs(Number(n) - f.answer) < 0.005; }
    else if (f.type === "list") ok = asList(typed) === asList(f.answer);
    else if (f.type === "bool") ok = { true: "true", yes: "true", false: "false", no: "false" }[plain(typed).toLowerCase()] === f.answer;
    else ok = plain(typed).toLowerCase() === f.answer.toLowerCase();
    return { ok, label, detail: ok ? "" : `Expected ${f.answer}. Received ${typed}.` };
  });
}
function show(checks) {
  const ok = checks.every((c) => c.ok), box = $("#result"), failed = checks.filter((c) => !c.ok).length;
  box.className = ok ? "passed" : "failed";
  $("#verdict").textContent = ok ? "Passed" : "Failed";
  $("#summary").textContent = ok ? `All ${plural(checks.length, "check")} passed.` : `${failed} of ${plural(checks.length, "check")} failed.`;
  $("#checks").replaceChildren(...checks.map((c) => {
    const li = document.createElement("li"), b = document.createElement("b"), body = document.createElement("span");
    li.className = c.ok ? "yes" : "no"; b.textContent = c.ok ? "Pass" : "Fail"; body.textContent = /^[a-z]+ /.test(c.label) && !S.upload?.changed?.some((x) => c.label.startsWith(x)) ? c.label[0].toUpperCase() + c.label.slice(1) : c.label;
    if (c.detail) { const d = document.createElement("span"); d.textContent = c.detail; body.append(d); }
    li.append(b, body); return li;
  }));
  box.hidden = false; box.scrollIntoView({ block: "nearest" });
  const last = store.get("last", {}); last[S.id] = ok ? "Passed" : "Failed"; store.set("last", last);
}
function save(name, text) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([text], { type: "text/csv" })); a.download = name;
  document.body.append(a); a.click(); a.remove();
}

/* ---------- pages ---------- */
if (S) {
  document.querySelectorAll("[data-copy]").forEach((b) => b.addEventListener("click", async () => {
    try { await navigator.clipboard.writeText($("#" + b.dataset.copy).textContent); b.textContent = "Copied"; }
    catch { b.textContent = "Select the text to copy it"; }
  }));
  $("#check-file")?.addEventListener("click", async () => {
    const file = $("#upload").files[0];
    show(file ? await checkUpload(file) : [{ ok: false, label: "A file is chosen", detail: "Choose the file your function returned, then check it." }]);
  });
  $("#answers")?.addEventListener("submit", (e) => { e.preventDefault(); show(checkAnswers()); });
  $("#upload")?.addEventListener("change", () => { $("#result").hidden = true; });

  if (S.stops) {
    $("#download-links").addEventListener("click", () => {
      store.set("stops", []);
      save("links.csv", "name,url\r\n" + S.stops.map((s) => `${s},${new URL(`../stops/${s.toLowerCase()}/`, location.href.split("?")[0])}`).join("\r\n") + "\r\n");
    });
    $("#check-visits").addEventListener("click", () => {
      const seen = store.get("stops", []), extra = seen.filter((s) => !S.stops.includes(s));
      show([...S.stops.map((s) => ({ ok: seen.includes(s), label: `Checked in at ${s}`, detail: seen.includes(s) ? "" : "This page is in the file but wasn't checked in." })),
        { ok: !extra.length, label: "Only pages in the file were checked in", detail: extra.length ? `Not in the file: ${extra.join(", ")}` : "" }]);
    });
  }
  if (S.process) {
    let result = "";
    $("#send").addEventListener("click", async () => {
      const file = $("#invoice-lines").files[0], status = $("#process-status");
      if (!file) { status.textContent = "Choose invoice-lines.csv first."; return; }
      const rows = parseCsv(await file.text());
      if ((rows[0] || []).join() !== "line_id,item,net") { status.textContent = "This isn't invoice-lines.csv. Download it in step 1 and upload it unchanged."; return; }
      $("#send").disabled = true; $("#download-processed").hidden = true; status.textContent = "Processing. This takes about 5 seconds.";
      setTimeout(() => {
        result = "line_id,item,net,gross\r\n" + rows.slice(1).map((r) => {
          const rate = S.process.wrong.includes(r[0]) ? 0 : S.process.tax;
          return [r[0], r[1], r[2], (Number(r[2]) * (1 + rate / 100)).toFixed(2)].join(",");
        }).join("\r\n") + "\r\n";
        $("#send").disabled = false; $("#download-processed").hidden = false; status.textContent = "Processing finished.";
      }, 5000);
    });
    $("#download-processed").addEventListener("click", () => save("invoice-lines-processed.csv", result));
  }
  $("#continue")?.addEventListener("click", () => show([{ ok: false, label: "The test stopped at the failing function", detail: "This button was pressed, so the test carried on after the function failed." }]));
}
if (window.STOP) $("#check-in").addEventListener("click", () => {
  store.set("stops", [...new Set([...store.get("stops", []), window.STOP])]);
  $("#checked").textContent = `Checked in at ${window.STOP}`;
});
document.querySelectorAll("[data-last]").forEach((el) => {
  const v = store.get("last", {})[el.dataset.last];
  if (v) { el.textContent = v; el.classList.add(v.toLowerCase()); }
});
if ($("#progress")) {
  const n = document.querySelectorAll(".last .passed").length, all = document.querySelectorAll("[data-last]").length;
  if (n) { $("#progress").textContent = `${n} of ${all} scenarios passed in this browser`; $("#progress").hidden = false; }
}
$("#clear")?.addEventListener("click", () => { store.set("last", {}); store.set("stops", []); location.reload(); });
