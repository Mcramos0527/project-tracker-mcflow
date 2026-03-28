@echo off
echo.
echo  PROJECT TRACKER — Powered by McFlow
echo  =====================================
echo.
echo  Installing dependencies...
pip install pandas openpyxl -q
echo  Done.
echo.
echo  Creating sample data...
python create_sample.py
echo.
echo  Launching app...
python main.py
