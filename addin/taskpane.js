/* CodeSheet pane - agent spreadsheet for Excel.
   Streaming replies, tool timeline, per-edit permission, range previews, undo. */

const DEFAULT_MAX_ROUNDS = 20;
const DEFAULT_MAX_CELLS = 5000;
const MAX_TOOL_RESULT = 12000;
const PREVIEW_ROWS = 6;
const PREVIEW_COLS = 7;

const state = {
  messages: [],
  model: "first",
  models: [],
  busy: false,
  stop: false,
  controller: null,
  toolsSupported: true,
  temperature: 0.3,
  autoAllow: false,
  extra: "",
  undo: [],
  pending: null,
  maxRounds: 20,
  maxCells: 5000,
  selDefault: true,
  sheets: [],
  history: [],
  version: null,
  notified: false,
  provider: { label: "", baseUrl: "", model: "", hasKey: false, maskedKey: "" },
  ac: { items: [], index: 0, start: 0, open: false }
};

const SYSTEM_BASE = [
  "Kamu CodeSheet, agent spreadsheet di dalam Excel. Kamu mengubah workbook lewat tool.",
  "Tool: list_sheets, used_range, read_range, current_selection, write_values, write_formulas, format_range, autofit_columns, insert_rows, delete_rows, add_sheet.",
  "Aturan: baca range sebelum menimpa isinya. Jangan mengarang data. Kalau user minta tabel, tulis header dan isinya, bukan cuma menyarankan.",
  "Angka sebagai number, bukan teks. Rumus pakai write_formulas dan sintaks Excel regional Inggris (SUM, IF, A1).",
  "Cek used_range dulu kalau ragu batas data; jangan memformat range yang jauh melebihi isi.",
  "Setelah menulis tabel, rapikan lebar kolom dengan autofit_columns supaya angka dan tanggal tidak tampil ####. Kolom uang pakai numberFormat #,##0.",
  "Setelah menulis, sebutkan range dan ringkas isinya dalam satu-dua baris. Bahasa Indonesia, tanpa basa-basi."
].join(" ");

const TOOLS = [
  {
    type: "function",
    function: {
      name: "list_sheets",
      description: "Daftar nama worksheet.",
      parameters: { type: "object", properties: {}, additionalProperties: false }
    }
  },
  {
    type: "function",
    function: {
      name: "used_range",
      description: "Alamat dan ukuran data yang terpakai di satu sheet, plus baris header.",
      parameters: {
        type: "object",
        properties: { sheet: { type: "string" } },
        required: ["sheet"],
        additionalProperties: false
      }
    }
  },
  {
    type: "function",
    function: {
      name: "read_range",
      description: "Baca nilai satu range, misal A1:C20.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          address: { type: "string" }
        },
        required: ["sheet", "address"],
        additionalProperties: false
      }
    }
  },
  {
    type: "function",
    function: {
      name: "current_selection",
      description: "Alamat dan isi seleksi aktif user.",
      parameters: { type: "object", properties: {}, additionalProperties: false }
    }
  },
  {
    type: "function",
    function: {
      name: "write_values",
      description: "Tulis nilai 2D (array of rows) mulai sel kiri-atas.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          address: { type: "string", description: "Sel kiri-atas, misal A1." },
          values: { type: "array", items: { type: "array", items: {} } }
        },
        required: ["sheet", "address", "values"],
        additionalProperties: false
      }
    }
  },
  {
    type: "function",
    function: {
      name: "write_formulas",
      description: "Tulis rumus/nilai 2D mulai sel kiri-atas. String diawali = dianggap rumus.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          address: { type: "string" },
          formulas: { type: "array", items: { type: "array", items: {} } }
        },
        required: ["sheet", "address", "formulas"],
        additionalProperties: false
      }
    }
  },
  {
    type: "function",
    function: {
      name: "format_range",
      description: "Format satu range: bold, italic, fill, numberFormat, align.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          address: { type: "string" },
          bold: { type: "boolean" },
          italic: { type: "boolean" },
          fill: { type: "string", description: "Hex seperti #F2F2F2." },
          numberFormat: { type: "string", description: "Misal #,##0 atau 0.0%." },
          align: { type: "string", enum: ["Left", "Center", "Right"] }
        },
        required: ["sheet", "address"],
        additionalProperties: false
      }
    }
  },
  {
    type: "function",
    function: {
      name: "autofit_columns",
      description: "Sesuaikan lebar kolom dengan isinya. Pakai setelah menulis tabel supaya angka/tanggal tidak tampil ####.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          address: { type: "string", description: "Opsional; kalau kosong, seluruh used range." }
        },
        required: ["sheet"],
        additionalProperties: false
      }
    }
  },
  {
    type: "function",
    function: {
      name: "insert_rows",
      description: "Sisipkan baris kosong di atas nomor baris tertentu.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          row: { type: "number", description: "Nomor baris awal yang digeser, 1-based." },
          count: { type: "number" }
        },
        required: ["sheet", "row"],
        additionalProperties: false
      }
    }
  },
  {
    type: "function",
    function: {
      name: "delete_rows",
      description: "Hapus baris mulai nomor tertentu.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          row: { type: "number" },
          count: { type: "number" }
        },
        required: ["sheet", "row"],
        additionalProperties: false
      }
    }
  },
  {
    type: "function",
    function: {
      name: "add_sheet",
      description: "Tambah worksheet baru.",
      parameters: {
        type: "object",
        properties: { name: { type: "string" } },
        required: ["name"],
        additionalProperties: false
      }
    }
  }
];

const MUTATING = new Set([
  "write_values",
  "write_formulas",
  "format_range",
  "autofit_columns",
  "insert_rows",
  "delete_rows",
  "add_sheet"
]);

const el = {
  log: document.getElementById("log"),
  empty: document.getElementById("empty"),
  input: document.getElementById("input"),
  send: document.getElementById("send"),
  stop: document.getElementById("stop"),
  ctx: document.getElementById("ctx"),
  status: document.getElementById("status"),
  modelSel: document.getElementById("modelSel"),
  modelList: document.getElementById("modelList"),
  gear: document.getElementById("gear"),
  settings: document.getElementById("settings"),
  temp: document.getElementById("temp"),
  autoAllow: document.getElementById("autoAllow"),
  extra: document.getElementById("extra"),
  saveSettings: document.getElementById("saveSettings"),
  conn: document.getElementById("conn"),
  newChat: document.getElementById("newChat"),
  undoBtn: document.getElementById("undoBtn"),
  maxRounds: document.getElementById("maxRounds"),
  maxCells: document.getElementById("maxCells"),
  selDefault: document.getElementById("selDefault"),
  clearHistory: document.getElementById("clearHistory"),
  reloadPane: document.getElementById("reloadPane"),
  autoApprove: document.getElementById("autoApprove"),
  providerPreset: document.getElementById("providerPreset"),
  providerUrl: document.getElementById("providerUrl"),
  providerKey: document.getElementById("providerKey"),
  providerModel: document.getElementById("providerModel"),
  providerTest: document.getElementById("providerTest"),
  providerStatus: document.getElementById("providerStatus"),
  ac: document.getElementById("ac")
};

/* ------------------------------------------------------------------ utils */

const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));

function md(src) {
  const blocks = [];
  let text = String(src).replace(/```[a-zA-Z]*\n([\s\S]*?)```/g, (_m, code) => {
    blocks.push(`<pre><code>${esc(code)}</code></pre>`);
    return `\u0000${blocks.length - 1}\u0000`;
  });
  text = esc(text);
  text = text.replace(/`([^`\n]+)`/g, "<code>$1</code>");
  text = text.replace(/\*\*([^*\n]+)\*\*/g, "<strong>$1</strong>");

  const html = text
    .split(/\n{2,}/)
    .map((par) => {
      const lines = par.split("\n");
      const tableLike = lines.length >= 2 && lines.every((l) => /^\s*\|.*\|\s*$/.test(l));
      if (tableLike) {
        const rows = lines.map((l) => l.trim().replace(/^\||\|$/g, "").split("|").map((c) => c.trim()));
        const hasHead = rows[1].every((c) => /^:?-{2,}:?$/.test(c));
        const head = hasHead ? rows[0] : null;
        const body = hasHead ? rows.slice(2) : rows;
        const th = head ? `<thead><tr>${head.map((c) => `<th>${c}</th>`).join("")}</tr></thead>` : "";
        const tb = `<tbody>${body.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join("")}</tr>`).join("")}</tbody>`;
        return `<table>${th}${tb}</table>`;
      }
      if (lines.length && lines.every((l) => /^\s*[-*]\s+/.test(l))) {
        return `<ul>${lines.map((l) => `<li>${l.replace(/^\s*[-*]\s+/, "")}</li>`).join("")}</ul>`;
      }
      return `<p>${lines.join("<br>")}</p>`;
    })
    .join("");
  return html.replace(/\u0000(\d+)\u0000/g, (_m, i) => blocks[Number(i)]);
}

function scrollDown() {
  el.log.scrollTop = el.log.scrollHeight;
}

function setStatus(text, busy = false) {
  el.status.textContent = text;
  el.status.className = `status${busy ? " busy" : ""}`;
}

function note(text) {
  const div = document.createElement("div");
  div.className = "msg";
  div.innerHTML = `<p style="color:var(--ink-3);font-family:var(--font-mono);font-size:11px">${esc(text)}</p>`;
  el.log.appendChild(div);
  scrollDown();
}

function bubble(role, content) {
  const div = document.createElement("div");
  div.className = `msg ${role}`;
  div.innerHTML = md(content);
  el.log.appendChild(div);
  if (el.empty && el.empty.parentNode) el.empty.remove();
  scrollDown();
  return div;
}

function previewTable(values) {
  if (!Array.isArray(values) || !values.length) return null;
  const rows = values.slice(0, PREVIEW_ROWS).map((r) => (Array.isArray(r) ? r.slice(0, PREVIEW_COLS) : [r]));
  const cols = Math.max(...rows.map((r) => r.length));
  const box = document.createElement("div");
  box.className = "preview";
  const table = document.createElement("table");
  const headRow = document.createElement("tr");
  const corner = document.createElement("th");
  corner.textContent = "";
  headRow.appendChild(corner);
  for (let c = 0; c < cols; c++) {
    const th = document.createElement("th");
    th.textContent = String.fromCharCode(65 + c);
    headRow.appendChild(th);
  }
  table.appendChild(headRow);
  rows.forEach((r, ri) => {
    const tr = document.createElement("tr");
    const th = document.createElement("th");
    th.textContent = String(ri + 1);
    tr.appendChild(th);
    for (let c = 0; c < cols; c++) {
      const td = document.createElement("td");
      const v = r[c];
      td.textContent = v === null || v === undefined ? "" : String(v);
      if (typeof v === "number") td.className = "num";
      tr.appendChild(td);
    }
    table.appendChild(tr);
  });
  box.appendChild(table);
  if (values.length > PREVIEW_ROWS || cols > PREVIEW_COLS) {
    const more = document.createElement("div");
    more.style.cssText = "font:10px var(--font-mono);color:var(--ink-3);padding:3px 6px";
    more.textContent = `… ${values.length} baris`;
    box.appendChild(more);
  }
  return box;
}

/* ------------------------------------------------------------------- UI */

function setBusy(on) {
  state.busy = on;
  el.send.disabled = on;
  el.stop.classList.toggle("hidden", !on);
  el.input.disabled = false;
  if (!on) setStatus("idle");
}

function clearEmpty() {
  if (el.empty && el.empty.parentNode) el.empty.remove();
}

function makeTurn() {
  const turn = document.createElement("div");
  turn.className = "turn";

  const think = document.createElement("details");
  think.className = "think";
  const sum = document.createElement("summary");
  sum.textContent = "berpikir…";
  think.appendChild(sum);
  const steps = document.createElement("div");
  steps.className = "steps";
  think.appendChild(steps);

  const body = document.createElement("div");
  body.className = "body";

  turn.appendChild(think);
  turn.appendChild(body);
  el.log.appendChild(turn);
  clearEmpty();
  scrollDown();
  return { turn, think, sum, steps, body };
}

function addContinueCard(container) {
  const div = document.createElement("div");
  div.className = "msg assistant";
  div.innerHTML =
    '<p style="margin:0 0 8px">batas langkah tercapai — pekerjaan belum tentu selesai.</p>' +
    '<button class="soft" type="button">lanjutkan</button>';
  const btn = div.querySelector("button");
  btn.addEventListener("click", () => {
    if (state.busy) return;
    btn.disabled = true;
    btn.textContent = "melanjutkan…";
    runTurn("lanjutkan pekerjaan sebelumnya sampai selesai. cek dulu hasil yang sudah ditulis sebelum menambah perubahan.");
  });
  container.appendChild(div);
  scrollDown();
}

function addToolCard(container, call) {
  const det = document.createElement("details");
  det.className = "tool";
  det.open = true;
  const sum = document.createElement("summary");
  const args = (() => {
    try {
      return JSON.stringify(JSON.parse(call.arguments || "{}"));
    } catch {
      return call.arguments || "{}";
    }
  })();
  sum.innerHTML = `<span class="pen">✎</span><span class="nm">${esc(call.name)}</span><span class="args">${esc(args.slice(0, 70))}</span><span class="badge">jalan</span>`;
  const inner = document.createElement("div");
  inner.className = "inner";
  det.appendChild(sum);
  det.appendChild(inner);
  container.appendChild(det);
  scrollDown();
  return { det, sum, inner };
}

function finishToolCard(card, result, preview) {
  card.sum.querySelector(".badge").textContent = result.ok ? "ok" : "gagal";
  if (!result.ok) card.det.classList.add("err");
  if (preview) card.inner.appendChild(preview);
  const pre = document.createElement("pre");
  pre.textContent = String(result.text).slice(0, 1600);
  card.inner.appendChild(pre);
}

/* ---------------------------------------------------------- permission */

function askPermission(call, args, container) {
  return new Promise((resolve) => {
    const box = document.createElement("div");
    box.className = "perm";

    const head = document.createElement("div");
    head.className = "ph";
    head.textContent = "izin diperlukan";

    const text = document.createElement("div");
    text.className = "pt";
    text.innerHTML = describeAction(call.name, args);

    const acts = document.createElement("div");
    acts.className = "acts";

    const allow = document.createElement("button");
    allow.className = "allow";
    allow.innerHTML = "Allow <kbd>↵</kbd>";
    const allowAll = document.createElement("button");
    allowAll.innerHTML = "Allow all edits <kbd>⇧↵</kbd>";
    const decline = document.createElement("button");
    decline.innerHTML = "Decline <kbd>esc</kbd>";

    acts.appendChild(allow);
    acts.appendChild(allowAll);
    acts.appendChild(decline);

    box.appendChild(head);
    box.appendChild(text);
    const preview = previewFor(call.name, args);
    if (preview) box.appendChild(preview);
    box.appendChild(acts);

    const host = container || el.log;
    host.appendChild(box);
    scrollDown();

    const done = (value) => {
      state.pending = null;
      box.remove();
      resolve(value);
    };

    allow.onclick = () => done(true);
    allowAll.onclick = () => {
      state.autoAllow = true;
      el.autoAllow.checked = true;
      el.autoApprove.checked = true;
      persistSettings();
      done(true);
    };
    decline.onclick = () => done(false);

    state.pending = { allow, allowAll, decline, box };
  });
}

function describeAction(name, args) {
  if (name === "write_values") {
    const rows = Array.isArray(args.values) ? args.values.length : 0;
    const cols = Array.isArray(args.values) && rows ? Math.max(...args.values.map((r) => (Array.isArray(r) ? r.length : 1))) : 0;
    return `Agent ingin menulis <b>${rows}×${cols}</b> sel di <b>${esc(args.sheet)}!${esc(args.address)}</b>.`;
  }
  if (name === "write_formulas") {
    const rows = Array.isArray(args.formulas) ? args.formulas.length : 0;
    return `Agent ingin menulis <b>${rows} baris</b> rumus di <b>${esc(args.sheet)}!${esc(args.address)}</b>.`;
  }
  if (name === "format_range") return `Agent ingin memformat <b>${esc(args.sheet)}!${esc(args.address)}</b>.`;
  if (name === "autofit_columns") return `Agent ingin merapikan lebar kolom <b>${esc(args.sheet)}${args.address ? `!${esc(args.address)}` : ""}</b>.`;
  if (name === "insert_rows") return `Agent ingin menyisipkan <b>${args.count || 1}</b> baris di <b>${esc(args.sheet)}</b> mulai baris ${args.row}.`;
  if (name === "delete_rows") return `Agent ingin menghapus <b>${args.count || 1}</b> baris di <b>${esc(args.sheet)}</b> mulai baris ${args.row}.`;
  if (name === "add_sheet") return `Agent ingin menambah sheet <b>${esc(args.name)}</b>.`;
  return `Agent ingin menjalankan <b>${esc(name)}</b>.`;
}

function previewFor(name, args) {
  if (name === "write_values") return previewTable(args.values);
  if (name === "write_formulas") return previewTable(args.formulas);
  return null;
}

/* --------------------------------------------------------------- excel */

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function isEditConflict(err) {
  const msg = String((err && (err.message || err.code)) || err);
  return /edit|busy|invalidoperation|generalexception|active cell|menunggu/i.test(msg);
}

async function sheetByName(ctx, name) {
  const sheets = ctx.workbook.worksheets;
  sheets.load("items/name");
  await ctx.sync();
  const want = String(name || "").trim().toLowerCase();
  const hit = sheets.items.find((w) => w.name.toLowerCase() === want);
  if (!hit) throw new Error(`sheet "${name}" tidak ada. ada: ${sheets.items.map((w) => w.name).join(", ")}`);
  return hit;
}

function snapshotCellData(range) {
  return {
    address: range.address,
    formulas: range.formulas.map((r) => r.slice()),
    numberFormat: range.numberFormat.map((r) => r.slice()),
    bold: range.format.font.bold,
    fill: range.format.fill.color
  };
}

function snapshotFormat(range) {
  return {
    address: range.address,
    numberFormat: range.numberFormat.map((r) => r.slice()),
    bold: range.format.font.bold,
    fill: range.format.fill.color
  };
}

function pushUndo(entry) {
  state.undo.push(entry);
  if (state.undo.length > 10) state.undo.shift();
  el.undoBtn.disabled = false;
}

async function undoLast() {
  const entry = state.undo.pop();
  if (!entry) return;
  el.undoBtn.disabled = state.undo.length === 0;
  try {
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(entry.sheet);
      const range = ws.getRange(entry.address);
      if (entry.formulas) range.formulas = entry.formulas;
      range.numberFormat = entry.numberFormat;
      range.format.font.bold = entry.bold;
      if (entry.fill) range.format.fill.color = entry.fill;
      await ctx.sync();
    });
    note(`undo: ${entry.sheet}!${entry.address} dipulihkan`);
  } catch (err) {
    note(`undo gagal: ${err.message || err}`);
  }
}

async function executeTool(name, args) {
  if (typeof Excel === "undefined" || !Excel || !Excel.run) {
    return { ok: false, text: "office.js tidak termuat — tool Excel mati. Tutup pane lalu buka lagi." };
  }
  try {
    const work = async (ctx) => {
      if (name === "list_sheets") {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        return { sheets: sheets.items.map((w) => w.name) };
      }

      if (name === "current_selection") {
        const range = ctx.workbook.getSelectedRange();
        range.load(["address", "rowCount", "columnCount"]);
        await ctx.sync();
        const cells = range.rowCount * range.columnCount;
        if (cells > state.maxCells) {
          return { address: range.address, rowCount: range.rowCount, columnCount: range.columnCount, note: "terlalu besar" };
        }
        range.load("values");
        await ctx.sync();
        return { address: range.address, rowCount: range.rowCount, columnCount: range.columnCount, values: range.values };
      }

      if (name === "used_range") {
        const ws = await sheetByName(ctx, args.sheet);
        const range = ws.getUsedRange();
        range.load(["address", "rowCount", "columnCount"]);
        await ctx.sync();
        const out = { address: range.address, rowCount: range.rowCount, columnCount: range.columnCount };
        const header = range.getRow(0);
        header.load("values");
        await ctx.sync();
        out.header = header.values[0];
        if (range.rowCount <= 12 && range.rowCount * range.columnCount <= 200) {
          range.load("values");
          await ctx.sync();
          out.values = range.values;
        }
        return out;
      }

      if (name === "read_range") {
        const ws = await sheetByName(ctx, args.sheet);
        const range = ws.getRange(String(args.address || ""));
        range.load(["address", "rowCount", "columnCount"]);
        await ctx.sync();
        const cells = range.rowCount * range.columnCount;
        if (cells > state.maxCells) throw new Error(`range ${range.address} = ${cells} sel, batas ${state.maxCells}`);
        range.load("values");
        await ctx.sync();
        return { address: range.address, rowCount: range.rowCount, columnCount: range.columnCount, values: range.values };
      }

      if (name === "write_values" || name === "write_formulas") {
        const ws = await sheetByName(ctx, args.sheet);
        const raw = name === "write_values" ? args.values : args.formulas;
        if (!Array.isArray(raw) || !raw.length) throw new Error("data 2D kosong");
        const grid = raw.map((r) => (Array.isArray(r) ? r : [r]));
        const rows = grid.length;
        const cols = Math.max(...grid.map((r) => r.length));
        if (rows * cols > state.maxCells) throw new Error(`${rows}×${cols} melebihi batas ${state.maxCells}`);

        const anchor = ws.getRange(String(args.address || "")).getCell(0, 0);
        const target = anchor.getResizedRange(rows - 1, cols - 1);
        target.load(["address", "formulas", "numberFormat", "format/font/bold", "format/fill/color"]);
        await ctx.sync();
        pushUndo({ sheet: ws.name, ...snapshotCellData(target) });

        const padded = grid.map((r) => {
          const row = r.slice();
          while (row.length < cols) row.push(null);
          return row;
        });
        if (name === "write_values") target.values = padded;
        else target.formulas = padded;
        await ctx.sync();
        target.format.autofitColumns();
        await ctx.sync();
        return { wrote: `${rows}×${cols}`, at: target.address, kind: name === "write_values" ? "values" : "formulas" };
      }

      if (name === "autofit_columns") {
        const ws = await sheetByName(ctx, args.sheet);
        const target = args.address ? ws.getRange(String(args.address)) : ws.getUsedRange();
        target.format.autofitColumns();
        await ctx.sync();
        return { autofit: args.address || "used range", sheet: ws.name };
      }

      if (name === "format_range") {
        const ws = await sheetByName(ctx, args.sheet);
        const range = ws.getRange(String(args.address || ""));
        range.load(["address", "numberFormat", "format/font/bold", "format/fill/color"]);
        await ctx.sync();
        pushUndo({ sheet: ws.name, ...snapshotFormat(range) });

        if (typeof args.bold === "boolean") range.format.font.bold = args.bold;
        if (typeof args.italic === "boolean") range.format.font.italic = args.italic;
        if (args.fill) range.format.fill.color = args.fill;
        if (args.numberFormat) range.numberFormat = args.numberFormat;
        if (args.align) range.format.horizontalAlignment = args.align;
        await ctx.sync();
        return { formatted: range.address, applied: args };
      }

      if (name === "insert_rows") {
        const ws = await sheetByName(ctx, args.sheet);
        const row = Math.max(1, Number(args.row) || 1);
        const count = Math.max(1, Number(args.count) || 1);
        ws.getRange(`${row}:${row + count - 1}`).insert("Down");
        await ctx.sync();
        return { inserted: count, at: `${ws.name}!${row}` };
      }

      if (name === "delete_rows") {
        const ws = await sheetByName(ctx, args.sheet);
        const row = Math.max(1, Number(args.row) || 1);
        const count = Math.max(1, Number(args.count) || 1);
        ws.getRange(`${row}:${row + count - 1}`).delete("Up");
        await ctx.sync();
        return { deleted: count, at: `${ws.name}!${row}` };
      }

      if (name === "add_sheet") {
        const name2 = String(args.name || "").trim();
        if (!name2) throw new Error("nama sheet kosong");
        ctx.workbook.worksheets.add(name2);
        await ctx.sync();
        return { added: name2 };
      }

      throw new Error(`tool tidak dikenal: ${name}`);
    };

    let out;
    for (let attempt = 0; ; attempt++) {
      const undoMark = state.undo.length;
      try {
        out = await Excel.run(work);
        break;
      } catch (err) {
        state.undo.length = undoMark;
        el.undoBtn.disabled = state.undo.length === 0;
        if (attempt < 5 && isEditConflict(err)) {
          setStatus("sel sedang diedit — menunggu…", true);
          await sleep(400);
          continue;
        }
        throw err;
      }
    }
    return { ok: true, text: JSON.stringify(out).slice(0, MAX_TOOL_RESULT) };
  } catch (err) {
    return { ok: false, text: `error: ${err && err.message ? err.message : err}` };
  }
}

/* ---------------------------------------------------------------- stream */

async function streamModel(messages, onDelta, onReason) {
  const body = { model: state.model, stream: true, messages, temperature: Number(state.temperature) || 0.3 };
  if (state.toolsSupported) {
    body.tools = TOOLS;
    body.tool_choice = "auto";
  }

  state.controller = new AbortController();
  const res = await fetch("/api/chat/completions", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
    signal: state.controller.signal
  });

  if (res.status === 400 && state.toolsSupported) {
    state.toolsSupported = false;
    note("gateway menolak tools — mode chat biasa.");
    return streamModel(messages, onDelta, onReason);
  }
  if (!res.ok) throw new Error(`gateway ${res.status}: ${(await res.text()).slice(0, 300)}`);

  const reader = res.body.getReader();
  const dec = new TextDecoder();
  let buffer = "";
  let text = "";
  let reasoning = "";
  let finish = "";
  const calls = new Map();

  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    buffer += dec.decode(value, { stream: true });

    const lines = buffer.split("\n");
    buffer = lines.pop() || "";

    for (const line of lines) {
      const trimmed = line.trim();
      if (!trimmed.startsWith("data:")) continue;
      const payload = trimmed.slice(5).trim();
      if (!payload || payload === "[DONE]") continue;

      let json;
      try {
        json = JSON.parse(payload);
      } catch {
        continue;
      }
      const choice = json.choices && json.choices[0];
      if (choice && choice.finish_reason) finish = choice.finish_reason;
      const delta = choice && choice.delta;
      if (!delta) continue;

      const reason = delta.reasoning_content || delta.reasoning;
      if (reason) {
        reasoning += reason;
        if (onReason) onReason(reason);
      }
      if (delta.content) {
        text += delta.content;
        onDelta(delta.content);
      }
      if (delta.tool_calls) {
        for (const tc of delta.tool_calls) {
          const idx = tc.index || 0;
          if (!calls.has(idx)) calls.set(idx, { id: "", type: "function", function: { name: "", arguments: "" } });
          const slot = calls.get(idx);
          if (tc.id) slot.id = tc.id;
          if (tc.function && tc.function.name) slot.function.name += tc.function.name;
          if (tc.function && tc.function.arguments) slot.function.arguments += tc.function.arguments;
        }
      }
    }
  }

  return { content: text, reasoning, finish, tool_calls: [...calls.values()].filter((c) => c.function.name) };
}

/* ----------------------------------------------------------------- agent */

async function runTurn(userText) {
  clearEmpty();
  bubble("user", userText);
  state.messages.push({ role: "user", content: userText });

  const view = makeTurn();
  const started = Date.now();
  let stepCount = 0;
  let liveText = null;
  let liveNode = null;
  let raf = 0;

  const flushText = () => {
    if (!liveNode) return;
    liveNode.innerHTML = md(liveText);
  };

  setBusy(true);
  state.stop = false;
  let hitLimit = false;

  try {
    for (let round = 0; round < state.maxRounds; round++) {
      if (state.stop) {
        bubble("assistant", "_dihentikan._");
        break;
      }

      setStatus(round === 0 ? "berpikir…" : `langkah ${round + 1}…`, true);
      liveText = "";
      liveNode = null;

      const reply = await streamModel(
        state.messages,
        (chunk) => {
          if (!liveNode) {
            liveNode = document.createElement("div");
            liveNode.className = "msg assistant";
            view.body.appendChild(liveNode);
          }
          clearTimeout(raf);
          raf = setTimeout(flushText, 60);
        },
        () => {
          view.sum.textContent = "berpikir…";
        }
      );

      flushText();
      const content = reply.content.trim();
      if (reply.finish === "length") {
        bubble("assistant", "_jawaban terpotong batas token provider — kirim `lanjut`._");
      }

      const assistantMsg = {
        role: "assistant",
        content: reply.content || null
      };
      if (reply.tool_calls.length) {
        assistantMsg.tool_calls = reply.tool_calls.map((c, i) => ({
          id: c.id || `call_${Date.now()}_${i}`,
          type: "function",
          function: { name: c.function.name, arguments: c.function.arguments || "{}" }
        }));
      }
      if (content || reply.tool_calls.length) state.messages.push(assistantMsg);

      if (!reply.tool_calls.length) {
        if (!content) {
          if (liveNode) liveNode.remove();
          bubble("assistant", "_model tidak mengirim jawaban — kirim `lanjut`._");
        }
        break;
      }

      for (const call of assistantMsg.tool_calls) {
        const name = call.function.name;
        let args = {};
        try {
          args = JSON.parse(call.function.arguments || "{}");
        } catch {
          args = {};
        }

        const card = addToolCard(view.body, { name, arguments: call.function.arguments });
        stepCount++;
        setStatus(`${name}…`, true);

        let allowed = true;
        if (MUTATING.has(name) && !state.autoAllow) {
          allowed = await askPermission({ name }, args, view.body);
          if (!allowed) {
            const refusal = { ok: false, text: "user menolak perubahan ini. jangan ulangi tanpa izin." };
            finishToolCard(card, refusal, null);
            state.messages.push({ role: "tool", tool_call_id: call.id, content: refusal.text });
            continue;
          }
        }

        const result = await executeTool(name, args);
        finishToolCard(card, result, null);
        if (name === "add_sheet" && result.ok) refreshSheets();
        state.messages.push({
          role: "tool",
          tool_call_id: call.id,
          content: String(result.text).slice(0, MAX_TOOL_RESULT)
        });
        save();
      }

      if (round === state.maxRounds - 1) hitLimit = true;
    }
    if (hitLimit) addContinueCard(view.body);
  } catch (err) {
    if (err && err.name === "AbortError") {
      bubble("assistant", "_dihentikan._");
    } else {
      bubble("error", `**gagal:** ${err && err.message ? err.message : err}`);
      if (state.messages.length && state.messages[state.messages.length - 1].role === "user") state.messages.pop();
    }
  } finally {
    const secs = ((Date.now() - started) / 1000).toFixed(1).replace(".", ",");
    view.sum.textContent = `${stepCount} langkah · ${secs}s`;
    if (!stepCount) view.think.remove();
    setBusy(false);
    save();
    scrollDown();
  }
}

/* ------------------------------------------------------------ lifecycle */

function save() {
  try {
    const trimmed = state.messages
      .filter((m) => m.role !== "system")
      .slice(-40)
      .map((m) => (m.role === "tool" ? { ...m, content: String(m.content).slice(0, 1500) } : m));
    localStorage.setItem("9r-chat", JSON.stringify(trimmed));
  } catch {
    /* ignore quota */
  }
}

function restore() {
  try {
    const raw = localStorage.getItem("9r-chat");
    if (!raw) return;
    const saved = JSON.parse(raw);
    if (!Array.isArray(saved) || !saved.length) return;

    state.messages.push(...saved);
    for (const m of saved) {
      if (m.role === "user") bubble("user", String(m.content).replace(/^\[seleksi aktif\][\s\S]*?\n\n/, ""));
      else if (m.role === "assistant" && m.content) bubble("assistant", m.content);
    }
    note("riwayat dipulihkan — tombol ＋ untuk mulai baru");
  } catch {
    localStorage.removeItem("9r-chat");
  }
}

function persistSettings() {
  try {
    localStorage.setItem(
      "9r-settings",
      JSON.stringify({
        temp: state.temperature,
        autoAllow: state.autoAllow,
        extra: state.extra,
        model: state.model,
        maxRounds: state.maxRounds,
        maxCells: state.maxCells,
        selDefault: state.selDefault
      })
    );
  } catch {
    /* ignore */
  }
}

function loadSettings() {
  try {
    const raw = localStorage.getItem("9r-settings");
    if (!raw) return;
    const s = JSON.parse(raw);
    if (typeof s.temp === "number") state.temperature = s.temp;
    if (typeof s.autoAllow === "boolean") state.autoAllow = s.autoAllow;
    if (typeof s.extra === "string") state.extra = s.extra;
    if (typeof s.model === "string" && s.model) state.model = s.model;
    if (typeof s.maxRounds === "number") state.maxRounds = s.maxRounds === 10 ? DEFAULT_MAX_ROUNDS : Math.min(60, Math.max(1, s.maxRounds));
    if (typeof s.maxCells === "number") state.maxCells = Math.min(50000, Math.max(100, s.maxCells));
    if (typeof s.selDefault === "boolean") state.selDefault = s.selDefault;
  } catch {
    /* ignore */
  }
}

function syncSettingsUI() {
  el.temp.value = String(state.temperature);
  el.autoAllow.checked = state.autoAllow;
  el.extra.value = state.extra;
  el.maxRounds.value = String(state.maxRounds);
  el.maxCells.value = String(state.maxCells);
  el.selDefault.checked = state.selDefault;
  el.ctx.checked = state.selDefault;
  el.autoApprove.checked = state.autoAllow;
}

function systemPrompt() {
  return state.extra ? `${SYSTEM_BASE} Instruksi tambahan dari user: ${state.extra}` : SYSTEM_BASE;
}

function resetConversation() {
  state.messages = [{ role: "system", content: systemPrompt() }];
  el.log.innerHTML = "";
  el.undo.length = 0;
  el.undoBtn.disabled = true;
  localStorage.removeItem("9r-chat");
  location.reload();
}

async function loadModels(force = false) {
  let list = [];
  try {
    const r = await fetch(`/api-models${force ? "?refresh=1" : ""}`);
    const j = await r.json();
    list = Array.isArray(j.models) ? j.models : [];
    if (!list.length && j.model) list = [j.model];
  } catch {
    list = [state.model];
  }
  state.models = [...new Set([state.model, ...list])].filter(Boolean);
  el.modelList.innerHTML = state.models.map((m) => `<option value="${esc(m)}"></option>`).join("");
  el.modelSel.value = state.model;
  return state.models;
}

function hostOf(url) {
  try {
    return new URL(url).host;
  } catch {
    return url || "?";
  }
}

function syncProviderUI() {
  const p = state.provider;
  el.providerUrl.value = p.baseUrl || "";
  el.providerModel.value = p.model || "";
  el.providerKey.value = "";
  el.providerKey.placeholder = p.hasKey ? `tersimpan (${p.maskedKey})` : "sk-…";
  const match = [...el.providerPreset.options].find((o) => o.value && o.value === p.baseUrl);
  el.providerPreset.value = match ? match.value : "";
  el.providerStatus.textContent = p.hasKey
    ? `key tersimpan di server · ${p.label}`
    : "belum ada key — isi untuk provider yang butuh auth";
}

async function loadProvider(fill = true) {
  try {
    const p = await (await fetch("/api/provider")).json();
    state.provider = p;
    if (fill) syncProviderUI();
    el.conn.textContent = `provider ${hostOf(p.baseUrl)}`;
    el.conn.classList.remove("bad");
    el.conn.classList.add("ok");
    return p;
  } catch {
    el.conn.textContent = "server pane mati";
    el.conn.classList.add("bad");
    return null;
  }
}

async function saveProvider() {
  const body = {
    baseUrl: el.providerUrl.value.trim(),
    model: el.providerModel.value.trim()
  };
  const opt = el.providerPreset.selectedOptions[0];
  body.label = opt && opt.value ? opt.textContent : "Custom";
  const key = el.providerKey.value.trim();
  if (key) body.apiKey = key;

  const r = await fetch("/api/provider", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body)
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(j.error || `HTTP ${r.status}`);

  state.provider = j;
  if (j.model) state.model = j.model;
  syncProviderUI();
  el.conn.textContent = `provider ${hostOf(j.baseUrl)}`;
  el.conn.classList.remove("bad");
  el.conn.classList.add("ok");
  return j;
}

const COMMANDS = [
  { label: "/tabel", detail: "buat tabel", insert: "buat tabel " },
  { label: "/ringkas", detail: "ringkas range", insert: "ringkas isi " },
  { label: "/format", detail: "rapikan format", insert: "format range " },
  { label: "/rumus", detail: "tambah rumus", insert: "tambahkan rumus " },
  { label: "/cari", detail: "cari data", insert: "cari " },
  { label: "/undo", detail: "batalkan edit terakhir", action: "undo", insert: "" },
  { label: "/clear", detail: "percakapan baru", action: "new", insert: "" },
  { label: "/settings", detail: "buka pengaturan", action: "settings", insert: "" }
];

function scoreMatch(query, target) {
  if (!query) return 1;
  const q = query.toLowerCase();
  const t = String(target).toLowerCase();
  if (t.startsWith(q)) return 100 - t.length;
  const at = t.indexOf(q);
  if (at >= 0) return 60 - at;
  let j = 0;
  for (const ch of t) {
    if (ch === q[j]) j++;
    if (j === q.length) return 25;
  }
  return 0;
}

function historyPrompts() {
  return state.messages
    .filter((m) => m.role === "user")
    .map((m) => String(m.content).replace(/^\[seleksi aktif\][\s\S]*?\n\n/, ""))
    .filter((t) => t.length > 3 && t.length < 90)
    .slice(-8)
    .reverse();
}

function currentToken(text, caret) {
  const before = text.slice(0, caret);
  const cmd = before.match(/(^|\s)(\/[\w-]*)$/);
  if (cmd) return { kind: "cmd", q: cmd[2].slice(1), start: caret - cmd[2].length, raw: cmd[2] };
  const word = before.match(/(@?[\w.:!-]+)$/);
  if (!word) return null;
  const raw = word[1];
  return { kind: raw.startsWith("@") ? "at" : "word", q: raw.replace(/^@/, ""), start: caret - raw.length, raw };
}

function buildAc() {
  const caret = el.input.selectionStart;
  const text = el.input.value;
  const token = currentToken(text, caret);
  if (!token) return [];

  if (token.kind === "cmd") {
    return COMMANDS.map((c) => ({ ...c, icon: "⌘", score: scoreMatch(token.q, c.label.slice(1)) }))
      .filter((c) => c.score > 0)
      .sort((a, b) => b.score - a.score)
      .slice(0, 8);
  }

  const items = [];
  if (state.sheets.length) {
    for (const s of state.sheets) {
      const score = scoreMatch(token.q, s);
      if (score > 0) items.push({ label: s, insert: `${s}!`, detail: "sheet", icon: "▦", score: score + (token.kind === "at" ? 40 : 0) });
    }
  }
  if (token.q.length >= 3) {
    for (const h of historyPrompts()) {
      const score = scoreMatch(token.q, h);
      if (score > 0) items.push({ label: h, insert: h, detail: "riwayat", icon: "↺", score: score - 5 });
    }
  }
  return items.sort((a, b) => b.score - a.score).slice(0, 8);
}

function renderAc(items) {
  if (!items.length) {
    closeAc();
    return;
  }
  state.ac.items = items;
  state.ac.index = Math.min(state.ac.index, items.length - 1);
  state.ac.open = true;
  el.ac.innerHTML = "";
  items.forEach((item, i) => {
    const row = document.createElement("div");
    row.className = `row${i === state.ac.index ? " sel" : ""}`;
    row.innerHTML = `<span class="ic">${esc(item.icon || "•")}</span><span class="lbl">${esc(item.label)}</span><span class="det">${esc(item.detail || "")}</span>`;
    row.addEventListener("mousedown", (e) => {
      e.preventDefault();
      state.ac.index = i;
      acceptAc();
    });
    el.ac.appendChild(row);
  });
  el.ac.classList.remove("hidden");
}

function closeAc() {
  state.ac.open = false;
  state.ac.items = [];
  state.ac.index = 0;
  el.ac.classList.add("hidden");
}

function moveAc(delta) {
  if (!state.ac.open) return;
  const n = state.ac.items.length;
  if (!n) return;
  state.ac.index = (state.ac.index + delta + n) % n;
  renderAc(state.ac.items);
}

function acceptAc() {
  const item = state.ac.items[state.ac.index];
  if (!item) return closeAc();
  const text = el.input.value;
  const caret = el.input.selectionStart;
  const next = text.slice(0, state.ac.start) + item.insert + text.slice(caret);
  el.input.value = next;
  const pos = state.ac.start + item.insert.length;
  el.input.setSelectionRange(pos, pos);
  el.input.focus();
  closeAc();
  el.input.dispatchEvent(new Event("input"));

  if (!item.action) return;
  if (item.action === "undo") undoLast();
  if (item.action === "new") resetConversation();
  if (item.action === "settings") el.settings.classList.remove("hidden");
}

async function refreshSheets() {
  if (typeof Excel === "undefined" || !Excel || !Excel.run) return;
  try {
    state.sheets = await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets;
      ws.load("items/name");
      await ctx.sync();
      return ws.items.map((w) => w.name);
    });
  } catch {
    /* sheet list is a convenience, not a requirement */
  }
}

function updateAc() {
  const items = buildAc();
  if (!items.length) return closeAc();
  const token = currentToken(el.input.value, el.input.selectionStart);
  if (!token) return closeAc();
  state.ac.start = token.start;
  if (!state.ac.open) state.ac.index = 0;
  renderAc(items);
}

function showReloadBar() {
  if (document.getElementById("reloadBar")) return;
  const div = document.createElement("div");
  div.id = "reloadBar";
  div.className = "msg";
  div.innerHTML =
    '<p style="display:flex;align-items:center;gap:10px;margin:0">kode pane diperbarui' +
    '<button id="reloadNow" class="soft" style="padding:3px 9px">muat ulang</button></p>';
  el.log.appendChild(div);
  document.getElementById("reloadNow").addEventListener("click", () => location.reload());
  scrollDown();
}

async function checkVersion() {
  try {
    const j = await (await fetch("/asset-version")).json();
    if (!state.version) {
      state.version = j.v;
      return;
    }
    if (j.v !== state.version && !state.notified) {
      state.notified = true;
      showReloadBar();
    }
  } catch {
    /* server restarting: try again on the next tick */
  }
}

function wire() {
  el.send.addEventListener("click", () => {
    const text = el.input.value.trim();
    if (!text || state.busy) return;
    el.input.value = "";
    el.input.style.height = "auto";
    closeAc();
    runTurn(text);
  });

  el.input.addEventListener("keydown", (e) => {
    if (state.ac.open) {
      if (e.key === "ArrowDown") {
        e.preventDefault();
        return moveAc(1);
      }
      if (e.key === "ArrowUp") {
        e.preventDefault();
        return moveAc(-1);
      }
      if (e.key === "Tab" || (e.key === "Enter" && !e.shiftKey)) {
        e.preventDefault();
        return acceptAc();
      }
      if (e.key === "Escape") {
        e.preventDefault();
        return closeAc();
      }
    }
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      el.send.click();
    }
  });

  el.input.addEventListener("input", () => {
    el.input.style.height = "auto";
    el.input.style.height = `${Math.min(el.input.scrollHeight, 140)}px`;
    updateAc();
  });

  el.input.addEventListener("blur", () => setTimeout(closeAc, 120));
  el.input.addEventListener("focus", () => refreshSheets());

  el.stop.addEventListener("click", () => {
    state.stop = true;
    if (state.controller) state.controller.abort();
    setStatus("menghentikan…", true);
  });

  el.modelSel.addEventListener("change", () => {
    const value = el.modelSel.value.trim();
    if (value) state.model = value;
    persistSettings();
  });

  el.modelSel.addEventListener("input", () => {
    const value = el.modelSel.value.trim();
    if (value) state.model = value;
  });

  const syncApprove = (value) => {
    state.autoAllow = value;
    el.autoAllow.checked = value;
    el.autoApprove.checked = value;
    persistSettings();
  };
  el.autoApprove.addEventListener("change", () => syncApprove(el.autoApprove.checked));
  el.autoAllow.addEventListener("change", () => syncApprove(el.autoAllow.checked));

  el.gear.addEventListener("click", () => el.settings.classList.toggle("hidden"));

  el.saveSettings.addEventListener("click", async () => {
    state.temperature = Math.min(2, Math.max(0, Number(el.temp.value) || 0.3));
    state.autoAllow = el.autoAllow.checked;
    state.extra = el.extra.value.trim();
    state.maxRounds = Math.min(60, Math.max(1, Math.round(Number(el.maxRounds.value) || DEFAULT_MAX_ROUNDS)));
    state.maxCells = Math.min(50000, Math.max(100, Math.round(Number(el.maxCells.value) || DEFAULT_MAX_CELLS)));
    state.selDefault = el.selDefault.checked;
    state.messages[0] = { role: "system", content: systemPrompt() };
    persistSettings();
    syncSettingsUI();

    if (el.providerUrl.value.trim()) {
      try {
        await saveProvider();
        await loadModels(true);
      } catch (err) {
        note(`provider gagal disimpan: ${err.message}`);
      }
    }

    el.settings.classList.add("hidden");
    closeAc();
    note("pengaturan disimpan");
  });

  el.providerPreset.addEventListener("change", () => {
    if (el.providerPreset.value) el.providerUrl.value = el.providerPreset.value;
  });

  el.providerTest.addEventListener("click", async () => {
    el.providerStatus.textContent = "mengetes…";
    try {
      await saveProvider();
      const list = await loadModels(true);
      el.providerStatus.textContent = list.length
        ? `ok · ${list.length} model`
        : "ok · daftar model kosong, isi model manual";
    } catch (err) {
      el.providerStatus.textContent = `gagal: ${err.message}`;
    }
  });

  el.clearHistory.addEventListener("click", () => {
    if (state.busy) return;
    state.undo.length = 0;
    el.undoBtn.disabled = true;
    localStorage.removeItem("9r-chat");
    note("riwayat dihapus");
  });

  el.reloadPane.addEventListener("click", () => location.reload());

  el.newChat.addEventListener("click", () => {
    if (state.busy) return;
    resetConversation();
  });

  el.undoBtn.addEventListener("click", () => undoLast());

  document.addEventListener("keydown", (e) => {
    if (!state.pending) {
      if (e.key === "Escape" && !el.settings.classList.contains("hidden")) {
        el.settings.classList.add("hidden");
        closeAc();
      }
      return;
    }
    if (e.target === el.input) return;
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      state.pending.allow.click();
    } else if (e.key === "Enter" && e.shiftKey) {
      e.preventDefault();
      state.pending.allowAll.click();
    } else if (e.key === "Escape") {
      e.preventDefault();
      state.pending.decline.click();
    }
  });

  document.querySelectorAll(".suggests button").forEach((b) => {
    b.addEventListener("click", () => {
      el.input.value = b.dataset.p;
      el.input.focus();
      el.input.dispatchEvent(new Event("input"));
    });
  });
}

async function boot() {
  loadSettings();
  wire();
  state.messages = [{ role: "system", content: systemPrompt() }];
  restore();
  syncSettingsUI();

  if (typeof Office !== "undefined" && Office.onReady) {
    await new Promise((resolve) => {
      Office.onReady((info) => {
        if (!info || info.host !== Office.HostType.Excel) bubble("error", "**pane ini cuma jalan di Excel.**");
        resolve();
      });
    });
  }

  if (typeof Excel === "undefined" || !Excel || !Excel.run) {
    bubble("error", "**office.js tidak termuat** — tool Excel mati. Cek koneksi ke `appsforoffice.microsoft.com`, tutup pane, buka lagi.");
  }

  try {
    const p = await loadProvider();
    if (p && !localStorage.getItem("9r-settings") && p.model) state.model = p.model;
  } catch {
    el.conn.textContent = "provider tidak terjangkau";
    el.conn.classList.add("bad");
  }

  loadModels();
  refreshSheets();
  await checkVersion();
  setInterval(checkVersion, 6000);
  setStatus("idle");
}

boot();
