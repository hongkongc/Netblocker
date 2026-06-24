@echo off
cd /d "%~dp0"
if exist AppNetBlocker_v3_5.exe (
  AppNetBlocker_v3_5.exe --restore-all
) else if exist AppNetBlocker_v3_4.exe (
  AppNetBlocker_v3_4.exe --restore-all
) else if exist AppNetBlocker_v3_3.exe (
  AppNetBlocker_v3_3.exe --restore-all
) else if exist AppNetBlocker_v3_2.exe (
  AppNetBlocker_v3_2.exe --restore-all
) else if exist AppNetBlocker_v3_1.exe (
  AppNetBlocker_v3_1.exe --restore-all
) else if exist AppNetBlocker.exe (
  AppNetBlocker.exe --restore-all
) else (
  python app_net_blocker_v3.py --restore-all
)
pause
