"""把 VS 模板展开成可编译的 VSTO 工程：重排 Properties/、替换占位符。"""
import os
import re
import uuid

ROOT = os.path.dirname(os.path.abspath(__file__))
PROPS = os.path.join(ROOT, "Properties")
os.makedirs(PROPS, exist_ok=True)

moves = [
    ("AssemblyInfo.cs", "Properties/AssemblyInfo.cs"),
    ("Resources.cs", "Properties/Resources.Designer.cs"),
    ("Resources.resx", "Properties/Resources.resx"),
    ("Settings.cs", "Properties/Settings.Designer.cs"),
    ("Settings.settings", "Properties/Settings.settings"),
]
for src, dst in moves:
    s = os.path.join(ROOT, src)
    d = os.path.join(ROOT, dst)
    if os.path.exists(s):
        os.replace(s, d)

guid_asm = str(uuid.uuid4()).upper()
guid_proj = str(uuid.uuid4()).upper()

repl = {
    "$safeprojectname$": "PptAgentVsto",
    "$projectname$": "PPT Agent",
    "$guid1$": guid_asm,
    "$guid2$": guid_proj,
    "v$targetframeworkversion$": "v4.8",
}

exts = (".cs", ".csproj", ".xml", ".settings", ".resx")
count = 0
for dirpath, _, files in os.walk(ROOT):
    for name in files:
        if not name.endswith(exts):
            continue
        path = os.path.join(dirpath, name)
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            text = fh.read()
        original = text
        for k, v in repl.items():
            text = text.replace(k, v)
        if text != original:
            with open(path, "w", encoding="utf-8") as fh:
                fh.write(text)
            count += 1

print("rewritten files:", count)
print("project guid:", guid_proj)
print("assembly guid:", guid_asm)
