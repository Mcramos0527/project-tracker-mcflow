# PROJECT TRACKER — Powered by McFlow
## Excel Project Tracking Tool with RAG Status

### HOW TO RUN

**Option A — Double click:**
Just run `RUN.bat` — it installs everything and launches the app.

**Option B — Manual:**
```
pip install pandas openpyxl
python create_sample.py   # creates test data
python main.py            # launches the app
```

---

### HOW TO USE

1. Click **LOAD** and select your Excel file
2. Click **PROCESS**
3. The app analyses all projects and assigns RAG status automatically
4. A formatted report is exported to your output folder

---

### YOUR EXCEL FORMAT

The app auto-detects columns. It works with any Excel that has:

| Column | Examples of accepted names |
|--------|---------------------------|
| Project name | Project, Job, Name, Task |
| Budget | Budget, Value, Contract, Price |
| Spent | Spent, Cost, Actual, Used |
| Specialist | Specialist, Assigned, Resource, Person |

---

### RAG LOGIC

| Status | Condition |
|--------|-----------|
| ✓ GREEN | Spent ≤ 85% of budget |
| ⚠ AMBER | Spent between 85% and 100% |
| ✗ RED   | Spent > 100% of budget |

---

### TO BUILD .EXE

```
pip install pyinstaller
pyinstaller --onefile --windowed --name ProjectTracker main.py
```

The .exe will be in the `dist/` folder.

---

Built by Max Ramos — Technical Business Analyst & Automation Engineer
