// 截图：发一条消息 → 打开历史抽屉 → 截屏
const CDP = "http://127.0.0.1:9222";

async function main() {
  const list = await (await fetch(`${CDP}/json/list`)).json();
  const page = list.find((t) => t.type === "page" && t.url.includes("8765"));
  if (!page) throw new Error("找不到页面");
  const ws = new WebSocket(page.webSocketDebuggerUrl);
  let id = 0;
  const pending = new Map();
  const send = (method, params = {}) =>
    new Promise((res) => { const i = ++id; pending.set(i, res); ws.send(JSON.stringify({ id: i, method, params })); });
  await new Promise((r) => (ws.onopen = r));
  ws.onmessage = (ev) => {
    const m = JSON.parse(ev.data);
    if (m.id && pending.has(m.id)) { pending.get(m.id)(m.result ?? m.error); pending.delete(m.id); }
  };

  await send("Page.enable");
  await send("Runtime.enable");
  await send("Page.navigate", { url: "http://127.0.0.1:8765/" });
  await new Promise((r) => setTimeout(r, 2500));

  await send("Runtime.evaluate", { expression: `(() => {
    const i = document.getElementById('input');
    i.value = '用咨询藏蓝风格做一页 KPI，主题是侧边栏升级';
    document.getElementById('send').click();
    return 'sent';
  })()` });
  await new Promise((r) => setTimeout(r, 11000));

  await send("Runtime.evaluate", { expression: "document.getElementById('hist').click()" });
  await new Promise((r) => setTimeout(r, 1200));

  const shot = await send("Page.captureScreenshot", { format: "png" });
  const fs = await import("node:fs");
  fs.writeFileSync("D:/ppt_plugin/tests/ui-history.png", Buffer.from(shot.data, "base64"));
  console.log("saved ui-history.png");
  ws.close();
}

main().catch((e) => { console.error("FAIL", e.message); process.exit(1); });
