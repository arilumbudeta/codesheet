process.env.NODE_TLS_REJECT_UNAUTHORIZED = "0";

const base = "https://localhost:3000";

const models = await (await fetch(`${base}/api-models`)).json();
const html = await (await fetch(`${base}/taskpane.html`)).text();
const css = await (await fetch(`${base}/taskpane.css`)).text();
const js = await (await fetch(`${base}/taskpane.js`)).text();

const out = {
  models: { count: (models.models || []).length, first: (models.models || []).slice(0, 5), fallback: models.fallback },
  pane: { officejs: html.includes("office.js"), fonts: html.includes("Space+Grotesk"), css: css.length, js: js.length }
};

const res = await fetch(`${base}/api/chat/completions`, {
  method: "POST",
  headers: { "Content-Type": "application/json" },
  body: JSON.stringify({
    model: models.models?.[0] || "first",
    stream: true,
    messages: [{ role: "user", content: "Hitung 2+3, jawab satu kata." }]
  })
});

const reader = res.body.getReader();
const dec = new TextDecoder();
let buf = "";
let text = "";
let events = 0;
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
    events++;
    try {
      const j = JSON.parse(p);
      const d = j.choices?.[0]?.delta;
      if (d?.content) text += d.content;
    } catch {
      /* skip */
    }
  }
}
out.stream = { status: res.status, events, text: text.slice(0, 120) };
console.log(JSON.stringify(out, null, 2));
