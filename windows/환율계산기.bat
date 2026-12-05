@echo off
title USD/KRW 대시보드
cd /d "%~dp0"
if exist "환율\usdkrw_avg.py" cd /d "%~dp0환율"
if not exist "usdkrw_avg.py" (
  echo usdkrw_avg.py 파일을 찾지 못했습니다. 이 파일과 같은 폴더에 두세요.
  pause
  exit /b
)
where python >nul 2>nul
if %errorlevel%==0 (python usdkrw_avg.py) else (py usdkrw_avg.py)
if errorlevel 1 pause
