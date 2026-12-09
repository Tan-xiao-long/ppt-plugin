"""验证断连自愈：健康检查不拉进程，真实调用才重连。"""
import subprocess
import time

import httpx

c = httpx.Client(base_url="http://127.0.0.1:8765", timeout=120)


def ppt_procs() -> int:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE"],
                         capture_output=True, text=True).stdout
    return out.count("POWERPNT")


print("1) 初始:", c.get("/api/health").json(), "| procs:", ppt_procs())

subprocess.run(["taskkill", "/F", "/IM", "POWERPNT.EXE"], capture_output=True)
time.sleep(2)

h = c.get("/api/health").json()
print("2) 杀掉后 health:", h, "| procs:", ppt_procs())
print("   期望：connected=False 且 procs=0（健康检查不该把 PPT 拉起来）")

t0 = time.time()
r = c.get("/api/state").json()
print("3) 真实调用 state:", "ok" if r.get("ok") else r.get("error"),
      "| %.1fs" % (time.time() - t0), "| procs:", ppt_procs())

print("4) 恢复后 health:", c.get("/api/health").json())
