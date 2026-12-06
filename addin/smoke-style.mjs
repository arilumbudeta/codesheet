// Style check: apakah model benar-benar memakai style:'cantik' pada write_values/write_formulas.
// Hasil tool palsu bersifat stateful supaya tidak memicu loop tulis-ulang.
import fs from "node:fs";

process.env.NODE_TLS_REJECT_UNAUTHORIZED = "0";

const src = fs.readFileSync(new URL("./taskpane.js", import.meta.url), "utf8");

function sliceExpr(startMarker, endMarker) {
  const start = src.indexOf(startMarker);
  if (start < 0) throw new Error(`marker tidak ketemu: ${startMarker}`);
  const from = start + startMarker.length;
  const end = src.indexOf(endMarker, from);
  if (end < 0) throw new Error(`penutup tidak ketemu: ${endMarker}`);
  return src.slice(from, end + endMarker.length);
}

const system = new Function(`return ${sliceExpr("const SYSTEM_BASE = ", '].join(" ");')}`)();
const tools = new Function(`return ${sliceExpr("const TOOLS = ", "\n];")}`)();
const names = tools.map((t) => t.function.name);

const base = "https://localhost:3000/api/chat/completions";

async function streamOnce(messages) {
  const res = await fetch(base, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ model: "first", stream: true, messages, tools, tool_choice: "auto" })
  });
  if (!res.ok) return { error: res.status, body: (await res.text()).slice(0, 300), text: "", calls: [] };

  const reader = res.body.getReader();
  const dec = new TextDecoder();
  let buf = "";
  let text = "";
  const calls = new Map();
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    buf += dec.decode(value, { stream: true });
    const lines = buf.split("\n");
    buf = lines.pop() || "";
    for (const line of lines) {
      const t = line.trim();
      if (!t.startsWith("data:")) continue;
      const p = t.slice(5).trim();
      if (!p || p === "[DONE]") continue;
      let j;
      try { j = JSON.parse(p); } catch { continue; }
      const d = j.choices?.[0]?.delta;
      if (!d) continue;
      if (d.content) text += d.content;
      if (d.tool_calls) for (const tc of d.tool_calls) {
        const i = tc.index ?? 0;
        if (!calls.has(i)) calls.set(i, { id: "", type: "function", function: { name: "", arguments: "" } });
        const s = calls.get(i);
        if (tc.id) s.id = tc.id;
        if (tc.function?.name) s.function.name += tc.function.name;
        if (tc.function?.arguments) s.function.arguments += tc.function.arguments;
      }
    }
  }
  return { text, calls: [...calls.values()] };
}

// state palsu: apa pun yang ditulis terakhir akan dibaca balik oleh read_range
const store = { address: null, grid: null };

if (process.argv.includes("--seed")) {
  store.address = "Sheet1!A1:D4";
  store.grid = [
    ["Sales", "Jan", "Feb", "Mar"],
    ["Andi", 1200000, 1500000, 1700000],
    ["Budi", 900000, 1100000, 1300000],
    ["Citra", 2000000, 1800000, 2100000]
  ];
}

function fakeResult(call) {
  const a = call.args || {};
  switch (call.name) {
    case "list_sheets":
      return { sheets: ["Sheet1"] };
    case "used_range": {
      const grid = store.grid || [];
      return {
        address: store.grid ? store.address : "Sheet1!A1",
        rowCount: Math.max(1, grid.length),
        columnCount: Math.max(1, ...grid.map((r) => r.length), 1),
        header: grid.length ? grid[Math.min(2, grid.length - 1)] : [],
        values: grid
      };
    }
    case "read_range": {
      if (!store.grid) return { address: `${a.sheet}!${a.address}`, values: [] };
      return { address: store.address, rowCount: store.grid.length, columnCount: store.grid[0].length, values: store.grid };
    }
    case "current_selection":
      return { address: "Sheet1!A1", values: [[]] };
    case "write_values":
    case "write_formulas": {
      const grid = a.values || a.formulas || [];
      store.grid = grid.map((r) => (Array.isArray(r) ? r.slice() : [r]));
      const cols = Math.max(1, ...store.grid.map((r) => r.length));
      const endCol = String.fromCharCode(64 + Math.min(26, cols));
      store.address = `${a.sheet}!${a.address}:${endCol}${(parseInt(String(a.address).replace(/\D/g, ""), 10) || 1) + store.grid.length - 1}`;
      return {
        wrote: `${store.grid.length}x${cols}`,
        at: store.address,
        kind: call.name === "write_values" ? "values" : "formulas",
        style: a.style || "polos"
      };
    }
    case "format_range":
      return { formatted: `${a.sheet}!${a.address}`, applied: Object.keys(a).filter((k) => !["sheet", "address"].includes(k)) };
    case "autofit_columns":
      return { autofit: a.address || "used range", sheet: a.sheet };
    case "freeze_panes":
      return { sheet: a.sheet, frozenRows: a.rows || 0, frozenColumns: a.columns || 0 };
    case "insert_rows":
      return { inserted: a.count || 1, at: `${a.sheet}!${a.row}` };
    case "delete_rows":
      return { deleted: a.count || 1, at: `${a.sheet}!${a.row}` };
    case "add_sheet":
      return { added: a.name };
    default:
      return { ok: true };
  }
}

const prompt = process.argv[2] || "buat tabel penjualan sales yang cantik di Sheet1";
const messages = [
  { role: "system", content: system },
  { role: "user", content: prompt }
];

const all = [];
let finalText = "";
let error = null;
let rounds = 0;

for (let round = 0; round < 10; round++) {
  const reply = await streamOnce(messages);
  if (reply.error) {
    error = reply.error;
    break;
  }
  rounds++;
  const parsed = reply.calls.map((c) => {
    let args = {};
    try { args = JSON.parse(c.function.arguments || "{}"); } catch {}
    return { name: c.function.name, args, raw: c };
  });
  all.push(...parsed);
  if (!parsed.length) {
    finalText = reply.text;
    break;
  }
  messages.push({ role: "assistant", content: reply.text || null, tool_calls: reply.calls });
  for (const p of parsed) {
    messages.push({ role: "tool", tool_call_id: p.raw.id, content: JSON.stringify(fakeResult(p)) });
  }
}

const writes = all.filter((c) => c.name === "write_values" || c.name === "write_formulas");
const styledWrites = writes.filter((c) => String(c.args.style || "").toLowerCase() === "cantik");
const deco = all.filter((c) => c.name === "format_range");
const valuesShape = styledWrites[0] ? (styledWrites[0].args.values || styledWrites[0].args.formulas || []).length : 0;

console.log(
  JSON.stringify(
    {
      tools: names.length,
      prompt,
      error,
      rounds,
      calls: all.map((c) => c.name),
      writes: writes.length,
      styledWrites: styledWrites.length,
      writeStyleArg: writes.map((c) => c.args.style || "-"),
      manualFormatCalls: deco.length,
      rowsInStyledWrite: valuesShape,
      finalText: finalText.slice(0, 220),
      verdict: styledWrites.length >= 1 ? "pakai style cantik" : "tidak pakai style"
    },
    null,
    2
  )
);
