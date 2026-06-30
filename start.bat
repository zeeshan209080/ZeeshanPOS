@echo off
start "" "C:\Users\muham\AppData\Local\Python\pythoncore-3.14-64\python.exe" app.py
timeout /t 2
start "" "http://127.0.0.1:5000"