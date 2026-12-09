"""展开 VS 模板的 $if$ 指令（PowerShell 引号太难，改用脚本）。"""
import pathlib
import re

IF35 = re.compile(r"\$if\$\s*\(\$targetframeworkversion\$\s*==\s*3\.5\)\[[^\]]*\]\$endif\$")
IF40 = re.compile(r"\$if\$\s*\(\$targetframeworkversion\$\s*==\s*4\.0\)\[([^\]]*)\]\$endif\$")

for path in pathlib.Path(".").rglob("*.cs"):
    text = path.read_text(encoding="utf-8", errors="replace")
    original = text
    text = IF35.sub("", text)
    text = IF40.sub(r"\1", text)
    text = text.replace("$safeprojectname$", "PptAgentVsto").replace("$projectname$", "PPT Agent")
    if text != original:
        path.write_text(text, encoding="utf-8")
        print("fixed:", path)

print("--- remaining '$' lines ---")
for path in pathlib.Path(".").rglob("*.cs"):
    for i, line in enumerate(path.read_text(encoding="utf-8", errors="replace").splitlines(), 1):
        if "$" in line:
            print(f"{path}:{i}: {line.strip()[:100]}")
