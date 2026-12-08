@echo off
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\install_context_menu.ps1"
echo.
echo Kurulum tamamlandi! Windows 11'de bir .udf veya .docx dosyasina
echo Shift + Sag Tik (veya Sag Tik -^> Diger secenekleri goster) yaparak kullanabilirsiniz.
pause
