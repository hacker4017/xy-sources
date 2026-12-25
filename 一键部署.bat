@echo off
chcp 936 >nul
cd /d "%~dp0"
where python >nul 2>nul || (echo 没找到 Python。请先到 python.org 下载安装 Python 3.10 以上版本，安装时务必勾选 "Add python.exe to PATH"，装完再双击本文件。 & pause & exit /b 1)
python "%~dp0kb\kb.py" init
pause
