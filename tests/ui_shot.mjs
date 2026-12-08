// 用 CDP 驱动 headless Edge：发一条消息，等工具跑完，截图。
const CDP = "http://127.0.0.1:9222";

async function main() {
  const list = await (await fetch(`${CDP}/json/list`)).json();
  const page = list.find((t) => t.type === "page" && t.url.includes("8765"));
  if (!page) throw new Error("找不到页面目标: " + JSON.stringify(list.map((t) => t.url)));

  const ws = new WebSocket(page.webSocketDebuggerUrl);
  let id = 0;
  const pending = new Map();
  const send = (method, params = {}) =>
    new Promise((resolve) => {
      const msgId = ++id;
      pending.set(msgId, resolve);
      ws.send(JSON.stringify({ id: msgId, method, params }));
    });

  await new Promise((r) => (ws.onopen = r));
  ws.onmessage = (ev) => {
    const msg = JSON.parse(ev.data);
    if (msg.id && pending.has(msg.id)) {
      pending.get(msg.id)(msg.result ?? msg.error);
      pending.delete(msg.id);
    }
  };

  await send("Page.enable");
  await send("Runtime.enable");
  await send("Page.navigate", { url: "http://127.0.0.1:8765/" });
  await new Promise((r) => setTimeout(r, 2500));

  const text = "用午夜商务风格做一页封面，主题是端到端验证";
  await send("Runtime.evaluate", {
    expression: `(() => {
      const i = document.getElementById('input');
      i.value = ${JSON.stringify(text)};
      document.getElementById('send').click();
      return 'ok';
    })()`,
  });

  // 等工具链跑完（mock 模式约 2-6 秒）
  await new Promise((r) => setTimeout(r, 12000));

  const shot = await send("Page.captureScreenshot", { format: "png" });
  const fs = await import("node:fs");
  fs.writeFileSync("D:/ppt_plugin/tests/ui-chat.png", Buffer.from(shot.data, "base64"));
  console.log("saved ui-chat.png");
  ws.close();
}

main().catch((e) => {
  console.error("FAIL", e.message);
  process.exit(1);
});
