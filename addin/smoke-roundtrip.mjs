// Round-trip check: streamed tool call -> tool result -> final streamed answer.
process.env.NODE_TLS_REJECT_UNAUTHORIZED = "0";

const base = "https://localhost:3000/api/chat/completions";
const tools = [
  {
    type: "function",
    function: {
      name: "read_range",
      description: "Baca nilai satu range.",
      parameters: { type: "object", properties: { sheet: { type: "string" }, address: { type: "string" } }, required: ["sheet", "address"] }
    }
  }
];

async function streamOnce(messages) {
  const res = await fetch(base, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ model: "first", stream: true, messages, tools, tool_choice: "auto" })
  });
  if (!res.ok) return { error: res.status, body: (await res.text()).slice(0, 200) };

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
        const i = tc.index || 0;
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

const messages = [
  { role: "system", content: "Kamu agent Excel. Pakai tool." },
  { role: "user", content: "Baca Sheet1 A1:B3." }
];

const first = await streamOnce(messages);
messages.push({ role: "assistant", content: null, tool_calls: first.calls });
for (const c of first.calls) {
  messages.push({
    role: "tool",
    tool_call_id: c.id,
    content: JSON.stringify({ address: "Sheet1!A1:B3", values: [["nama", "qty"], ["apel", 4], ["jeruk", 7]] })
  });
}
const second = await streamOnce(messages);

console.log(
  JSON.stringify(
    {
      firstText: first.text.slice(0, 60),
      firstCalls: first.calls.map((c) => ({ name: c.function.name, args: c.function.arguments })),
      secondText: (second.text || second.body || "").slice(0, 200),
      secondCalls: second.calls ? second.calls.length : 0
    },
    null,
    2
  )
);
