@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在启动 PPT Agent 侧边栏 ...
python -m ppt_agent.server
pause
