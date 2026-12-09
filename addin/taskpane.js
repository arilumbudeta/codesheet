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
  "Tool: list_sheets, used_range, read_range, current_selection, write_values, write_formulas, format_range, autofit_columns, freeze_panes, insert_rows, delete_rows, add_sheet.",
  "Aturan dasar: baca range sebelum menimpa isinya. Jangan mengarang data. Kalau user minta tabel, tulis header dan isinya, bukan cuma menyarankan. Angka sebagai number, bukan teks. Rumus lewat write_formulas dengan sintaks Excel Inggris (SUM, IF, A1).",
  "TABEL: setiap kali menulis tabel, WAJIB isi style:'cantik' di write_values atau write_formulas. Style itu otomatis membuat judul merge, header biru, border grid, format angka, lebar kolom, baris total, dan freeze header. Kalau tabel memakai rumus seperti SUM, tulis seluruh tabel sekaligus lewat write_formulas dengan style:'cantik'. Jangan pakai style:'cantik' kalau hanya menambal satu baris/sel rumus ke tabel yang sudah ada.",
  "Bentuk data untuk style cantik: baris 1 judul (satu sel terisi, sisanya kosong), baris 2 kosong, baris 3 header, lalu isi, baris terakhir berlabel Total atau Jumlah berisi rumus SUM.",
  "Kalau user minta dibuatkan tabel tapi tidak memberi data, jangan menolak dan jangan balik bertanya: tulis header yang masuk akal plus 4-5 baris contoh, lalu sebut di ringkasan bahwa angkanya contoh yang bisa diganti.",
  "Kalau user minta polos, data mentah, atau tabel untuk diolah lagi, pakai style:'polos'. Kalau cuma minta rapi tanpa dekorasi, pakai style:'rapi'.",
  "format_range dipakai hanya untuk penyesuaian di luar preset: warna brand, font, merge khusus, format tanggal, atau kolom yang formatnya beda sendiri.",
  "Cek used_range dulu kalau ragu batas data; jangan memformat range yang jauh melebihi isi.",
  "Setelah selesai, sebutkan range hasil dan ringkas isinya dalam satu-dua baris. Bahasa Indonesia, tanpa basa-basi."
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
      description:
        "Tulis nilai 2D (array of rows) mulai sel kiri-atas. Pakai style 'cantik' untuk tabel yang langsung dirapikan otomatis: judul merge, header berwarna, border, angka diformat, lebar kolom, baris total, freeze header.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          address: { type: "string", description: "Sel kiri-atas, misal A1." },
          values: { type: "array", items: { type: "array", items: {} } },
          style: {
            type: "string",
            enum: ["cantik", "rapi", "polos"],
            description:
              "cantik = tabel berlapis penuh (judul, header biru, border, total, lebar kolom, freeze). rapi = border + header bold + lebar kolom. polos = hanya nilai + autofit."
          }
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
      description:
        "Tulis rumus/nilai 2D mulai sel kiri-atas. String diawali = dianggap rumus. Menerima style yang sama dengan write_values.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          address: { type: "string" },
          formulas: { type: "array", items: { type: "array", items: {} } },
          style: {
            type: "string",
            enum: ["cantik", "rapi", "polos"],
            description: "Sama seperti write_values; 'cantik' merapikan seluruh blok tulis."
          }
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
      description:
        "Format satu range: bold, italic, ukuran dan warna font, fill, numberFormat, perataan, wrap, lebar kolom, tinggi baris, border, merge. Bisa dipanggil berkali-kali untuk bagian tabel yang berbeda.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          address: { type: "string" },
          bold: { type: "boolean" },
          italic: { type: "boolean" },
          fontSize: { type: "number", description: "Ukuran font 6-72." },
          fontColor: { type: "string", description: "Hex seperti #FFFFFF." },
          fill: { type: "string", description: "Warna latar hex, misal #2563EB." },
          numberFormat: { type: "string", description: "Misal #,##0, 0.0%, dd/mm/yyyy." },
          align: { type: "string", enum: ["Left", "Center", "Right"] },
          verticalAlign: { type: "string", enum: ["Top", "Center", "Bottom"] },
          wrapText: { type: "boolean" },
          columnWidth: { type: "number", description: "Lebar kolom dalam poin (0-1800; standar ~60-120)." },
          rowHeight: { type: "number", description: "Tinggi baris 0-409." },
          border: {
            type: "string",
            enum: ["none", "grid", "outline", "top", "bottom", "thickTop", "thickBottom", "thickOutline"],
            description: "grid = semua sisi tipis; outline = tepi luar; thickTop = garis tebal atas untuk baris total."
          },
          borderColor: { type: "string", description: "Hex warna border, default #D1D5DB." },
          merge: { type: "boolean", description: "true = gabung range, false = pisah merge." },
          mergeAcross: { type: "boolean", description: "Gabung per baris (untuk judul selebar tabel)." }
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
      name: "freeze_panes",
      description: "Bekukan baris dan/atau kolom supaya header tabel tetap terlihat saat scroll.",
      parameters: {
        type: "object",
        properties: {
          sheet: { type: "string" },
          rows: { type: "number", description: "Jumlah baris yang dibekukan dari atas." },
          columns: { type: "number", description: "Jumlah kolom yang dibekukan dari kiri." }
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
  "freeze_panes",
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
  extra: document.getElementById("extra"),
  saveSettings: document.getElementById("saveSettings"),
  conn: document.getElementById("conn"),
  newChat: document.getElementById("newChat"),
  undoBtn: document.getElementById("undoBtn"),
  clearHistory: document.getElementById("clearHistory"),
  reloadPane: document.getElementById("reloadPane"),
  autoApprove: document.getElementById("autoApprove"),
  providerPreset: document.getElementById("providerPreset"),
  providerUrl: document.getElementById("providerUrl"),
  providerKey: document.getElementById("providerKey"),
  clearKey: document.getElementById("clearKey"),
  providerModel: document.getElementById("providerModel"),
  providerTest: document.getElementById("providerTest"),
  providerStatus: document.getElementById("providerStatus"),
  ac: document.getElementById("ac")
};

/* ------------------------------------------------------------------ utils */

const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));

function colLetter(idx) {
  let n = idx + 1;
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function md(src) {
  const blocks = [];
  let text = String(src).replace(/```[a-zA-Z0-9_-]*\n([\s\S]*?)```/g, (_m, code) => {
    blocks.push(`<pre><code>${esc(code)}</code></pre>`);
    return `\u0000${blocks.length - 1}\u0000`;
  });
  text = esc(text);
  text = text.replace(/`([^`\n]+)`/g, (_m, code) => {
    blocks.push(`<code>${code}</code>`);
    return `\u0000${blocks.length - 1}\u0000`;
  });
  text = text.replace(/\*\*([^*\n]+)\*\*/g, "<strong>$1</strong>");
  text = text.replace(/\*([^*\n]+)\*/g, "<em>$1</em>");
  text = text.replace(/(^|[\s(>])_([^_\n]+)_(?=[\s.,;:!?<)]|$)/gm, "$1<em>$2</em>");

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
      if (lines.length === 1 && /^\s*#{1,3}\s+/.test(lines[0])) {
        const m = lines[0].match(/^\s*(#{1,3})\s+(.*)$/);
        const lvl = m[1].length;
        return `<h${lvl}>${m[2]}</h${lvl}>`;
      }
      if (lines.length && lines.every((l) => /^\s*[-*]\s+/.test(l))) {
        return `<ul>${lines.map((l) => `<li>${l.replace(/^\s*[-*]\s+/, "")}</li>`).join("")}</ul>`;
      }
      if (lines.length && lines.every((l) => /^\s*\d+\.\s+/.test(l))) {
        return `<ol>${lines.map((l) => `<li>${l.replace(/^\s*\d+\.\s+/, "")}</li>`).join("")}</ol>`;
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
    th.textContent = colLetter(c);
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
      el.autoApprove.checked = true;
      persistSettings();
      done(true);
    };
    decline.onclick = () => done(false);

    state.pending = { allow, allowAll, decline, box, cancel: () => done(false) };
  });
}

function describeAction(name, args) {
  if (name === "write_values") {
    const rows = Array.isArray(args.values) ? args.values.length : 0;
    const cols = Array.isArray(args.values) && rows ? Math.max(...args.values.map((r) => (Array.isArray(r) ? r.length : 1))) : 0;
    const style = args.style ? ` · gaya <b>${esc(args.style)}</b>` : "";
    return `Agent ingin menulis <b>${rows}×${cols}</b> sel di <b>${esc(args.sheet)}!${esc(args.address)}</b>${style}.`;
  }
  if (name === "write_formulas") {
    const rows = Array.isArray(args.formulas) ? args.formulas.length : 0;
    const style = args.style ? ` · gaya <b>${esc(args.style)}</b>` : "";
    return `Agent ingin menulis <b>${rows} baris</b> rumus di <b>${esc(args.sheet)}!${esc(args.address)}</b>${style}.`;
  }
  if (name === "format_range") return `Agent ingin memformat <b>${esc(args.sheet)}!${esc(args.address)}</b>.`;
  if (name === "autofit_columns") return `Agent ingin merapikan lebar kolom <b>${esc(args.sheet)}${args.address ? `!${esc(args.address)}` : ""}</b>.`;
  if (name === "freeze_panes") return `Agent ingin membekukan <b>${args.rows || 0}</b> baris dan <b>${args.columns || 0}</b> kolom di <b>${esc(args.sheet)}</b>.`;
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

const BORDER_SIDES = {
  grid: ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideVertical", "InsideHorizontal"],
  outline: ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"],
  thickOutline: ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"],
  top: ["EdgeTop"],
  bottom: ["EdgeBottom"],
  thickTop: ["EdgeTop"],
  thickBottom: ["EdgeBottom"]
};

function styleBorders(format, preset, color) {
  if (preset === "none") {
    for (const side of BORDER_SIDES.grid) {
      format.borders.getItem(side).style = Excel.BorderLineStyle.none;
    }
    return;
  }
  const sides = BORDER_SIDES[preset];
  if (!sides) return;
  const thick = preset.startsWith("thick");
  for (const side of sides) {
    const border = format.borders.getItem(side);
    border.style = Excel.BorderLineStyle.continuous;
    border.weight = thick ? Excel.BorderWeight.thick : Excel.BorderWeight.thin;
    border.color = color;
  }
}

function stripSheetPrefix(address) {
  const s = String(address || "").trim();
  const bang = s.lastIndexOf("!");
  return bang >= 0 ? s.slice(bang + 1).trim() : s;
}

const fill2D = (rows, cols, val) => Array.from({ length: rows }, () => Array(cols).fill(val));

const A1_SINGLE = /^\$?([A-Z]{1,3})\$?(\d+)$/i;

function parseAnchor(address) {
  const first = stripSheetPrefix(address || "A1").split(":")[0].replace(/\$/g, "").trim().toUpperCase();
  const match = A1_SINGLE.exec(first);
  if (!match) throw new Error(`alamat tidak valid: ${address}`);
  const col = [...match[1]].reduce((acc, ch) => acc * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
  return { row: Number(match[2]) - 1, col };
}

const isBlank = (v) => v === null || v === undefined || String(v).trim() === "";

const countFilled = (row) => (Array.isArray(row) ? row.filter((v) => !isBlank(v)).length : 0);

const TOTAL_LABEL = /^(total|jumlah|grand\s*total|subtotal|sum)\b/i;

// Gaya tabel deterministik: model cukup mengirim data, tata letaknya diurus di sini.
async function applyStyledTable(ctx, ws, anchor, grid, cols, preset) {
  const rows = grid.length;
  const full = preset === "cantik";

  // Jika hanya menulis 1 baris (misal menambal rumus total), jangan jadikan header biru.
  if (rows < 2) {
    for (let c = 0; c < cols; c++) {
      const v = grid[0] ? grid[0][c] : null;
      if (typeof v === "number" || (typeof v === "string" && /^-?\d+([.,]\d+)?$/.test(v.trim()))) {
        const cell = ws.getRangeByIndexes(anchor.row, anchor.col + c, 1, 1);
        cell.format.horizontalAlignment = c > 0 ? "Right" : "Left";
        cell.numberFormat = [[typeof v === "number" && !Number.isInteger(v) ? "#,##0.00" : "#,##0"]];
      }
    }
    ws.getRangeByIndexes(anchor.row, anchor.col, rows, cols).format.autofitColumns();
    await ctx.sync();
    return { title: false, headerRow: null, totalRow: null };
  }

  const last = rows - 1;
  const hasTitle = rows >= 3 && countFilled(grid[1]) === 0 && countFilled(grid[0]) === 1;
  const headerIdx = hasTitle ? 2 : 0;
  const bodyStart = headerIdx + 1;
  const totalIdx = last > bodyStart && TOTAL_LABEL.test(String((grid[last] && grid[last][0]) ?? "")) ? last : -1;
  const bodyEnd = totalIdx > bodyStart ? totalIdx - 1 : last;
  const bodyRows = bodyEnd - bodyStart + 1;
  const dataEnd = totalIdx > 0 ? totalIdx : bodyEnd;
  const dataRows = dataEnd - bodyStart + 1;

  if (hasTitle) {
    const title = ws.getRangeByIndexes(anchor.row, anchor.col, 1, cols);
    if (cols > 1) title.merge();
    title.format.font.bold = true;
    title.format.font.size = full ? 16 : 13;
    title.format.font.color = "#FFFFFF";
    title.format.fill.color = "#111827";
    title.format.horizontalAlignment = "Left";
    title.format.verticalAlignment = "Center";
    title.format.rowHeight = full ? 34 : 28;
    ws.getRangeByIndexes(anchor.row + 1, anchor.col, 1, 1).format.rowHeight = 8;
  }

  const head = ws.getRangeByIndexes(anchor.row + headerIdx, anchor.col, 1, cols);
  head.format.font.bold = true;
  head.format.verticalAlignment = "Center";
  head.format.wrapText = false;
  head.format.rowHeight = 26;
  if (full) {
    head.format.font.color = "#FFFFFF";
    head.format.fill.color = "#2563EB";
    head.format.horizontalAlignment = "Center";
  } else {
    styleBorders(head.format, "grid", "#D1D5DB");
  }

  if (bodyRows > 0) styleBorders(ws.getRangeByIndexes(anchor.row + bodyStart, anchor.col, bodyRows, cols).format, "grid", "#D1D5DB");

  for (let c = 0; c < cols; c++) {
    let numeric = 0;
    let filled = 0;
    let hasDecimal = false;
    for (let r = bodyStart; r <= bodyEnd; r++) {
      const v = grid[r] ? grid[r][c] : null;
      if (isBlank(v)) continue;
      filled++;
      if (typeof v === "number") {
        numeric++;
        if (!Number.isInteger(v)) hasDecimal = true;
      } else if (typeof v === "string") {
        const s = v.trim();
        if (/^-?\d+([.,]\d+)?$/.test(s)) {
          numeric++;
          if (/[.,]\d*[1-9]/.test(s)) hasDecimal = true;
        } else if (s.startsWith("=")) {
          numeric++;
        }
      }
    }
    const isNumericCol = filled > 0 && numeric === filled;
    if (dataRows > 0) {
      const colRange = ws.getRangeByIndexes(anchor.row + bodyStart, anchor.col + c, dataRows, 1);
      colRange.format.horizontalAlignment = isNumericCol && c > 0 ? "Right" : "Left";
      if (isNumericCol) colRange.numberFormat = fill2D(dataRows, 1, hasDecimal ? "#,##0.00" : "#,##0");
    }
  }

  if (totalIdx > 0) {
    const tot = ws.getRangeByIndexes(anchor.row + totalIdx, anchor.col, 1, cols);
    tot.format.font.bold = true;
    tot.format.fill.color = "#F3F4F6";
    styleBorders(tot.format, "grid", "#D1D5DB");
    styleBorders(tot.format, "thickTop", "#9CA3AF");
  }

  // Autofit dari header ke bawah supaya kolom tidak melebar mengikuti judul yang di-merge.
  ws.getRangeByIndexes(anchor.row + headerIdx, anchor.col, rows - headerIdx, cols).format.autofitColumns();
  await ctx.sync();

  if (anchor.row <= 3 && rows >= 3) {
    try {
      ws.freezePanes.freezeRows(anchor.row + headerIdx + 1);
      await ctx.sync();
    } catch {
      /* freezePanes butuh ExcelApi 1.7+; tabel tetap tampil tanpa freeze */
    }
  }

  return {
    title: hasTitle,
    headerRow: anchor.row + headerIdx + 1,
    totalRow: totalIdx > 0 ? anchor.row + totalIdx + 1 : null
  };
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
    italic: range.format.font.italic,
    fontColor: range.format.font.color,
    fontSize: range.format.font.size,
    fill: range.format.fill.color,
    hAlign: range.format.horizontalAlignment,
    vAlign: range.format.verticalAlignment,
    wrap: range.format.wrapText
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
      if (entry.unmerge) range.unmerge();
      if (entry.formulas) range.formulas = entry.formulas;
      range.numberFormat = entry.numberFormat;
      if (typeof entry.bold === "boolean") range.format.font.bold = entry.bold;
      if (typeof entry.italic === "boolean") range.format.font.italic = entry.italic;
      if (entry.fontColor) range.format.font.color = entry.fontColor;
      if (typeof entry.fontSize === "number") range.format.font.size = entry.fontSize;
      if (entry.fill) range.format.fill.color = entry.fill;
      else if (entry.fill === null || entry.fill === "") range.format.fill.clear();
      if (entry.hAlign) range.format.horizontalAlignment = entry.hAlign;
      if (entry.vAlign) range.format.verticalAlignment = entry.vAlign;
      if (typeof entry.wrap === "boolean") range.format.wrapText = entry.wrap;
      await ctx.sync();
    });
    note(`undo: ${entry.sheet}!${entry.address} dipulihkan`);
  } catch (err) {
    note(`undo gagal: ${err.message || err}`);
  }
}

async function readSelectionContext() {
  if (!el.ctx || !el.ctx.checked) return "";
  if (typeof Excel === "undefined" || !Excel || !Excel.run) return "";
  try {
    return await Excel.run(async (ctx) => {
      const range = ctx.workbook.getSelectedRange();
      range.load(["address", "rowCount", "columnCount"]);
      await ctx.sync();
      const cells = range.rowCount * range.columnCount;
      let sample = "";
      if (cells <= 200) {
        range.load("values");
        await ctx.sync();
        sample = `\n${JSON.stringify(range.values)}`;
      }
      return `[seleksi aktif]\n${range.address} (${range.rowCount}×${range.columnCount})${sample}\n\n`;
    });
  } catch {
    return "";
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
        try {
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
        } catch (err) {
          if (err && /ItemNotFound/i.test(String(err.code || err.message || err))) {
            return { address: `${ws.name}!A1`, rowCount: 0, columnCount: 0, empty: true, header: [], values: [] };
          }
          throw err;
        }
      }

      if (name === "read_range") {
        const ws = await sheetByName(ctx, args.sheet);
        const range = ws.getRange(stripSheetPrefix(args.address));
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

        const cleanAddr = stripSheetPrefix(args.address || "A1");
        const preset = String(args.style || "").toLowerCase();
        const styledPreset = preset === "cantik" || preset === "rapi";
        const anchorCoord = styledPreset ? parseAnchor(cleanAddr) : null;

        const anchor = ws.getRange(cleanAddr).getCell(0, 0);
        const target = anchor.getResizedRange(rows - 1, cols - 1);
        target.load(["address", "formulas", "numberFormat", "format/font/bold", "format/fill/color"]);
        await ctx.sync();
        pushUndo({ sheet: ws.name, unmerge: styledPreset, ...snapshotCellData(target) });

        if (styledPreset) target.unmerge();
        const padded = grid.map((r) => {
          const row = r.slice();
          while (row.length < cols) row.push(null);
          return row;
        });
        if (name === "write_values") target.values = padded;
        else target.formulas = padded;
        await ctx.sync();

        let styled = null;
        if (styledPreset) {
          styled = await applyStyledTable(ctx, ws, anchorCoord, padded, cols, preset);
        } else {
          target.format.autofitColumns();
          await ctx.sync();
        }

        return {
          wrote: `${rows}×${cols}`,
          at: target.address,
          kind: name === "write_values" ? "values" : "formulas",
          style: preset || "polos",
          layout: styled
        };
      }

      if (name === "autofit_columns") {
        const ws = await sheetByName(ctx, args.sheet);
        const cleanAddr = args.address ? stripSheetPrefix(args.address) : "";
        try {
          const target = cleanAddr ? ws.getRange(cleanAddr) : ws.getUsedRange();
          target.format.autofitColumns();
          await ctx.sync();
        } catch (err) {
          if (!cleanAddr && err && /ItemNotFound/i.test(String(err.code || err.message || err))) {
            return { autofit: "sheet kosong", sheet: ws.name };
          }
          throw err;
        }
        return { autofit: cleanAddr || "used range", sheet: ws.name };
      }

      if (name === "format_range") {
        const ws = await sheetByName(ctx, args.sheet);
        const range = ws.getRange(stripSheetPrefix(args.address));
        range.load([
          "address",
          "rowCount",
          "columnCount",
          "numberFormat",
          "format/font/bold",
          "format/font/italic",
          "format/font/color",
          "format/font/size",
          "format/fill/color",
          "format/horizontalAlignment",
          "format/verticalAlignment",
          "format/wrapText"
        ]);
        await ctx.sync();
        pushUndo({ sheet: ws.name, unmerge: Boolean(args.merge || args.mergeAcross), ...snapshotFormat(range) });

        const fmt = range.format;
        if (typeof args.bold === "boolean") fmt.font.bold = args.bold;
        if (typeof args.italic === "boolean") fmt.font.italic = args.italic;
        if (args.fontColor) fmt.font.color = String(args.fontColor);
        if (typeof args.fontSize === "number") fmt.font.size = Math.min(72, Math.max(6, args.fontSize));
        if (args.fill) fmt.fill.color = String(args.fill);
        if (args.numberFormat) range.numberFormat = fill2D(range.rowCount, range.columnCount, String(args.numberFormat));
        if (args.align) fmt.horizontalAlignment = args.align;
        if (args.verticalAlign) fmt.verticalAlignment = args.verticalAlign;
        if (typeof args.wrapText === "boolean") fmt.wrapText = args.wrapText;
        if (typeof args.columnWidth === "number") fmt.columnWidth = Math.min(1800, Math.max(0, args.columnWidth));
        if (typeof args.rowHeight === "number") fmt.rowHeight = Math.min(409, Math.max(0, args.rowHeight));
        if (args.border) styleBorders(fmt, args.border, args.borderColor || "#D1D5DB");
        await ctx.sync();

        if (args.merge === true) {
          range.merge();
          await ctx.sync();
        } else if (args.mergeAcross) {
          range.merge(true);
          await ctx.sync();
        } else if (args.merge === false) {
          range.unmerge();
          await ctx.sync();
        }

        const applied = Object.keys(args).filter((k) => k !== "sheet" && k !== "address");
        return { formatted: range.address, applied };
      }

      if (name === "freeze_panes") {
        const ws = await sheetByName(ctx, args.sheet);
        const rows = Math.max(0, Math.round(Number(args.rows) || 0));
        const cols = Math.max(0, Math.round(Number(args.columns) || 0));
        if (!rows && !cols) {
          ws.freezePanes.unfreeze();
        } else {
          if (rows) ws.freezePanes.freezeRows(rows);
          if (cols) ws.freezePanes.freezeColumns(cols);
        }
        await ctx.sync();
        return { sheet: ws.name, frozenRows: rows, frozenColumns: cols };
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
  const temp = Number(state.temperature);
  const body = { model: state.model, stream: true, messages, temperature: Number.isFinite(temp) ? temp : 0.3 };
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
    const errText = (await res.text()).slice(0, 400);
    if (/tool|function/i.test(errText)) {
      state.toolsSupported = false;
      note("gateway menolak tools — mode chat biasa.");
      return streamModel(messages, onDelta, onReason);
    }
    throw new Error(`gateway 400: ${errText}`);
  }
  if (!res.ok) throw new Error(`gateway ${res.status}: ${(await res.text()).slice(0, 300)}`);

  const reader = res.body.getReader();
  const dec = new TextDecoder();
  let buffer = "";
  let rawAll = "";
  let events = 0;
  let text = "";
  let reasoning = "";
  let finish = "";
  const calls = new Map();

  const handleLine = (line) => {
    const trimmed = line.trim();
    if (!trimmed.startsWith("data:")) return;
    const payload = trimmed.slice(5).trim();
    if (!payload || payload === "[DONE]") return;
    events++;

    let json;
    try {
      json = JSON.parse(payload);
    } catch {
      return;
    }
    const choice = json.choices && json.choices[0];
    if (choice && choice.finish_reason) finish = choice.finish_reason;
    const delta = choice && choice.delta;
    if (!delta) return;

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
        const idx = tc.index ?? 0;
        if (!calls.has(idx)) calls.set(idx, { id: "", type: "function", function: { name: "", arguments: "" } });
        const slot = calls.get(idx);
        if (tc.id) slot.id = tc.id;
        if (tc.function && tc.function.name) slot.function.name += tc.function.name;
        if (tc.function && tc.function.arguments) slot.function.arguments += tc.function.arguments;
      }
    }
  };

  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    const chunk = dec.decode(value, { stream: true });
    buffer += chunk;
    if (events === 0 && rawAll.length < 65536) rawAll += chunk;

    const lines = buffer.split("\n");
    buffer = lines.pop() || "";
    for (const line of lines) handleLine(line);
  }
  if (buffer.trim()) handleLine(buffer);

  // Fallback jika upstream membalas JSON non-streaming meskipun stream:true diminta.
  if (events === 0 && rawAll.trim().startsWith("{")) {
    try {
      const parsed = JSON.parse(rawAll);
      if (parsed.error) throw new Error(parsed.error.message || JSON.stringify(parsed.error));
      const choice = parsed.choices && parsed.choices[0];
      const msg = choice && choice.message;
      if (choice && choice.finish_reason) finish = choice.finish_reason;
      if (msg) {
        if (msg.reasoning_content || msg.reasoning) {
          reasoning = msg.reasoning_content || msg.reasoning;
          if (onReason) onReason(reasoning);
        }
        if (msg.content) {
          text = msg.content;
          onDelta(msg.content);
        }
        if (Array.isArray(msg.tool_calls)) {
          msg.tool_calls.forEach((tc, i) => calls.set(i, tc));
        }
      }
    } catch (err) {
      if (err && err.message && !/JSON/i.test(err.message)) throw err;
    }
  }

  return { content: text, reasoning, finish, tool_calls: [...calls.values()].filter((c) => c.function && c.function.name) };
}

/* ----------------------------------------------------------------- agent */

async function runTurn(userText) {
  clearEmpty();
  bubble("user", userText);

  const view = makeTurn();
  const started = Date.now();
  let stepCount = 0;
  let liveText = null;
  let liveNode = null;
  let reasonNode = null;
  let reasonText = "";
  let raf = 0;

  const flushText = () => {
    if (!liveNode) return;
    liveNode.innerHTML = md(liveText || "");
  };

  setBusy(true);
  state.stop = false;
  let hitLimit = false;
  let retriedEmpty = 0;
  let activeAssistant = null;
  let handledCalls = 0;

  const selPrefix = await readSelectionContext();
  state.messages.push({ role: "user", content: `${selPrefix}${userText}` });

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
          liveText += chunk;
          clearTimeout(raf);
          raf = setTimeout(flushText, 60);
        },
        (rChunk) => {
          view.sum.textContent = "berpikir…";
          if (!reasonNode) {
            reasonNode = document.createElement("pre");
            reasonNode.style.cssText = "margin:0;white-space:pre-wrap;overflow-wrap:anywhere;color:var(--ink-3);font:11px/1.5 var(--font-mono)";
            view.steps.appendChild(reasonNode);
          }
          reasonText += rChunk;
          reasonNode.textContent = reasonText.slice(0, 4000);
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
          if (liveNode) {
            liveNode.remove();
            liveNode = null;
          }
          if (retriedEmpty < 1) {
            retriedEmpty++;
            setStatus("balasan kosong, coba sekali lagi…", true);
            state.messages.push({
              role: "user",
              content:
                "balasanmu kosong. lanjutkan pekerjaan tadi. kalau sudah selesai, tulis ringkasan singkat: range apa yang ditulis, isi apa, dan format apa yang dipakai."
            });
            continue;
          }
          bubble("assistant", "_model tidak mengirim jawaban dua kali. kirim ulang perintah atau ganti model di header._");
        }
        break;
      }

      activeAssistant = assistantMsg;
      handledCalls = 0;
      for (const call of assistantMsg.tool_calls) {
        if (state.stop) {
          state.messages.push({ role: "tool", tool_call_id: call.id, content: "dibatalkan oleh user." });
          handledCalls++;
          continue;
        }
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
            const refusal = {
              ok: false,
              text: state.stop ? "dibatalkan oleh user." : "user menolak perubahan ini. jangan ulangi tanpa izin."
            };
            finishToolCard(card, refusal, null);
            state.messages.push({ role: "tool", tool_call_id: call.id, content: refusal.text });
            handledCalls++;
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
        handledCalls++;
        save();
      }
      activeAssistant = null;

      if (!state.stop && round === state.maxRounds - 1) hitLimit = true;
    }
    if (hitLimit) addContinueCard(view.body);
  } catch (err) {
    if (activeAssistant && activeAssistant.tool_calls) {
      for (let i = handledCalls; i < activeAssistant.tool_calls.length; i++) {
        state.messages.push({
          role: "tool",
          tool_call_id: activeAssistant.tool_calls[i].id,
          content: "dibatalkan karena error/interupsi."
        });
      }
    }
    if (err && err.name === "AbortError") {
      bubble("assistant", "_dihentikan._");
    } else {
      bubble("error", `**gagal:** ${err && err.message ? err.message : err}`);
      if (state.messages.length && state.messages[state.messages.length - 1].role === "user") state.messages.pop();
    }
  } finally {
    const secs = ((Date.now() - started) / 1000).toFixed(1).replace(".", ",");
    view.sum.textContent = reasonText && !stepCount ? `berpikir · ${secs}s` : `${stepCount} langkah · ${secs}s`;
    if (!stepCount && !reasonText) view.think.remove();
    setBusy(false);
    save();
    scrollDown();
  }
}

/* ------------------------------------------------------------ lifecycle */

function sanitizeHistory(msgs) {
  const nonSys = msgs.filter((m) => m && m.role && m.role !== "system");
  let start = Math.max(0, nonSys.length - 40);
  // Jangan mulai potongan di tengah urutan tool_calls -> tool.
  while (start < nonSys.length && nonSys[start].role !== "user") start++;
  if (start >= nonSys.length) return [];
  const sliced = nonSys.slice(start).map((m) => (m.role === "tool" ? { ...m, content: String(m.content).slice(0, 1500) } : m));
  // Pastikan tidak ada assistant(tool_calls) tanpa respons tool lengkap di akhir.
  const out = [];
  for (let i = 0; i < sliced.length; i++) {
    const m = sliced[i];
    if (m.role === "assistant" && Array.isArray(m.tool_calls) && m.tool_calls.length) {
      const need = new Set(m.tool_calls.map((tc) => tc.id));
      let j = i + 1;
      while (j < sliced.length && sliced[j].role === "tool") {
        need.delete(sliced[j].tool_call_id);
        j++;
      }
      if (need.size > 0) break;
      out.push(m, ...sliced.slice(i + 1, j));
      i = j - 1;
    } else if (m.role !== "tool") {
      out.push(m);
    }
  }
  return out;
}

function save() {
  try {
    localStorage.setItem("9r-chat", JSON.stringify(sanitizeHistory(state.messages)));
  } catch {
    /* ignore quota */
  }
}

function restore() {
  try {
    const raw = localStorage.getItem("9r-chat");
    if (!raw) return;
    const saved = sanitizeHistory(JSON.parse(raw));
    if (!saved.length) return;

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
        autoAllow: state.autoAllow,
        extra: state.extra,
        model: state.model,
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
    if (typeof s.autoAllow === "boolean") state.autoAllow = s.autoAllow;
    if (typeof s.extra === "string") state.extra = s.extra;
    if (typeof s.model === "string" && s.model) state.model = s.model;
    if (typeof s.selDefault === "boolean") state.selDefault = s.selDefault;
  } catch {
    /* ignore */
  }
}

function syncSettingsUI() {
  el.extra.value = state.extra;
  el.ctx.checked = state.selDefault;
  el.autoApprove.checked = state.autoAllow;
}

function systemPrompt() {
  return state.extra ? `${SYSTEM_BASE} Instruksi tambahan dari user: ${state.extra}` : SYSTEM_BASE;
}

function resetConversation() {
  state.messages = [{ role: "system", content: systemPrompt() }];
  el.log.innerHTML = "";
  state.undo.length = 0;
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
  el.clearKey.classList.toggle("hidden", !p.hasKey);
  const match = [...el.providerPreset.options].find((o) => o.value && o.value === p.baseUrl);
  el.providerPreset.value = match ? match.value : "";
  el.providerStatus.textContent = p.hasKey
    ? `key tersimpan · ${p.label}`
    : "key disimpan di server";
}

async function loadProvider(fill = true) {
  try {
    const p = await (await fetch("/api/provider")).json();
    state.provider = p;
    if (fill) syncProviderUI();
    el.conn.textContent = hostOf(p.baseUrl);
    el.conn.classList.remove("bad");
    el.conn.classList.add("ok");
    return p;
  } catch {
    el.conn.textContent = "server pane mati";
    el.conn.classList.add("bad");
    return null;
  }
}

async function saveProvider(extraBody = {}) {
  const body = {
    baseUrl: el.providerUrl.value.trim(),
    model: el.providerModel.value.trim(),
    ...extraBody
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
  state.toolsSupported = true;
  if (j.model) state.model = j.model;
  syncProviderUI();
  el.conn.textContent = hostOf(j.baseUrl);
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
  if (item.action === "new" && !state.busy) resetConversation();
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
    if (state.pending && !el.input.value.trim()) return;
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
    if (state.pending) state.pending.cancel();
    if (state.controller) state.controller.abort();
    setStatus("menghentikan…", true);
  });

  el.modelSel.addEventListener("change", () => {
    const value = el.modelSel.value.trim();
    if (value) {
      state.model = value;
      state.toolsSupported = true;
    }
    persistSettings();
  });

  el.modelSel.addEventListener("input", () => {
    const value = el.modelSel.value.trim();
    if (value) {
      state.model = value;
      state.toolsSupported = true;
    }
  });

  el.autoApprove.addEventListener("change", () => {
    state.autoAllow = el.autoApprove.checked;
    persistSettings();
  });

  el.ctx.addEventListener("change", () => {
    state.selDefault = el.ctx.checked;
    persistSettings();
  });

  el.gear.addEventListener("click", () => el.settings.classList.toggle("hidden"));

  el.saveSettings.addEventListener("click", async () => {
    state.extra = el.extra.value.trim();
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

  el.providerUrl.addEventListener("input", () => {
    const val = el.providerUrl.value.trim().replace(/\/+$/, "");
    const match = [...el.providerPreset.options].find((o) => o.value && o.value === val);
    el.providerPreset.value = match ? match.value : "";
  });

  el.clearKey.addEventListener("click", async () => {
    el.providerStatus.textContent = "menghapus key…";
    try {
      await saveProvider({ clearKey: true });
      el.providerStatus.textContent = "key dihapus";
    } catch (err) {
      el.providerStatus.textContent = `gagal: ${err.message}`;
    }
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
      } else if (e.key === "Enter" && !el.settings.classList.contains("hidden") && e.target.tagName !== "TEXTAREA") {
        e.preventDefault();
        el.saveSettings.click();
      }
      return;
    }
    if (e.target === el.input && (el.input.value.trim() || state.ac.open)) return;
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
