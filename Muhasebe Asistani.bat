@echo off
chcp 65001 >nul
title Muhasebe Asistani
cd /d "%~dp0"
set "PY=C:\venvs\muhasebe\Scripts\python.exe"
if not exist "%PY%" (
  echo Uygulama kurulu degil. Once kurulum.bat dosyasini calistirin.
  pause
  exit /b 1
)
echo Muhasebe Asistani aciliyor... Tarayici birkac saniye icinde acilacak.
echo Bu pencere acik kaldigi surece uygulama calisir. Kapatmak icin pencereyi kapatin.
"%PY%" -m streamlit run app.py --server.port 8599 --browser.gatherUsageStats false
pause
