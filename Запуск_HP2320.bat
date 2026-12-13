@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [1/2] Создаю окружение и устанавливаю библиотеки...
    python -m venv .venv
    if errorlevel 1 (
        echo ОШИБКА: Python не найден! Установите Python с галочкой "Add python.exe to PATH".
        pause
        exit /b 1
    )
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\python.exe" -m pip install customtkinter pillow pywin32 pymupdf
    if errorlevel 1 (
        echo ОШИБКА установки библиотек. Проверьте интернет-соединение.
        pause
        exit /b 1
    )
)

echo [2/2] Запуск HP DeskJet 2320 — Локальный Центр...
start "" ".venv\Scripts\pythonw.exe" "hp2320_center.py"
