@echo off
cd /d "%~dp0"
if not exist "환율계산기.bat" (echo 환율계산기.bat 이 같은 폴더에 있어야 합니다. & pause & exit /b)
if not exist "환율.ico" (echo 환율.ico 가 같은 폴더에 있어야 합니다. & pause & exit /b)
powershell -NoProfile -ExecutionPolicy Bypass -Command "$d=[Environment]::GetFolderPath('Desktop'); $s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d '환율 대시보드.lnk')); $s.TargetPath='%~dp0환율계산기.bat'; $s.WorkingDirectory='%~dp0'; $s.IconLocation='%~dp0환율.ico,0'; $s.WindowStyle=7; $s.Description='USD/KRW 3년 평균 + 미국채 10년물'; $s.Save()"
if errorlevel 1 (echo 바로 가기를 만들지 못했습니다.) else (echo 바탕화면에 '환율 대시보드' 바로 가기를 만들었습니다.)
pause
