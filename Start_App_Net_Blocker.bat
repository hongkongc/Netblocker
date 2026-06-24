@echo off
cd /d "%~dp0"
if exist AppNetBlocker_v3_5.exe (
  start "" AppNetBlocker_v3_5.exe
) else if exist AppNetBlocker_v3_4.exe (
  start "" AppNetBlocker_v3_4.exe
) else if exist AppNetBlocker_v3_3.exe (
  start "" AppNetBlocker_v3_3.exe
) else if exist AppNetBlocker_v3_2.exe (
  start "" AppNetBlocker_v3_2.exe
) else if exist AppNetBlocker_v3_1.exe (
  start "" AppNetBlocker_v3_1.exe
) else if exist AppNetBlocker.exe (
  start "" AppNetBlocker.exe
) else (
  python app_net_blocker_v3.py
)
