@echo off
REM Одно-кнопочный запуск публичной демо-проверки титульного листа.
REM Запускать из корня проекта (где лежат run.py и tools\cloudflared.exe).
REM Поднимает сервер на 127.0.0.1:8080 (если не запущен), затем Cloudflare quick tunnel
REM (бесплатно, без аккаунта; случайный адрес trycloudflare.com при каждом запуске).
REM Работает на ОБЫЧНОМ интернете, пока жив этот терминал и включён ПК.
cd /d "%~dp0"
where python >nul 2>nul || ( echo Python не найден в PATH & pause & exit /b 1 )
tasklist /FI "IMAGENAME eq python.exe" 2>nul | findstr /I "python.exe" >nul 2>nul
if errorlevel 1 ( start "" /b python run.py )
:waitlocal
timeout /t 2 >nul
curl -s -m 3 http://127.0.0.1:8080/api/health >nul 2>&1
if errorlevel 1 goto waitlocal
if not exist tools\cloudflared.exe ( echo Нет tools\cloudflared.exe (скачай с GitHub: releases/latest/download/cloudflared-windows-amd64.exe) & pause & exit /b 1 )
echo Сервер локально: http://127.0.0.1:8080
echo Публичный адрес появится ниже (trycloudflare.com):
tools\cloudflared.exe tunnel --url http://127.0.0.1:8080 --no-autoupdate