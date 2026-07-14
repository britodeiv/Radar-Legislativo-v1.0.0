@echo off
chcp 65001 > nul
title Gerar EXE - Radar Legislativo
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "Radar Legislativo" ^
  --add-data "assets;assets" ^
  radar_legislativo.py
pause
