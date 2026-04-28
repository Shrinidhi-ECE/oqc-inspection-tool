# OQC Inspection Tool
### Developed by: Shrinidhi S — Quality Assurance Executive

---

## FOLDER CONTENTS

```
oqc_tool/
├── oqc_app.py          ← Main application (Python source)
├── oqc_tool.spec       ← PyInstaller build configuration
├── BUILD_EXE.bat       ← One-click EXE builder (Windows)
└── README.txt          ← This file
```

After first run, these are auto-created:
```
├── oqc_data.json       ← All data (projects, operators, logs)
├── OQC_Logs/           ← Excel log files (one per project)
└── checkpoint_images/  ← Copied reference images
```

---

## HOW TO BUILD THE EXE (Windows)

### Prerequisites (one-time setup)
1. Install **Python 3.9 or newer**
   → https://www.python.org/downloads/
   → During install, check ✅ "Add Python to PATH"

2. Open this folder in File Explorer

### Build Steps
1. Double-click **BUILD_EXE.bat**
2. Wait 1–3 minutes
3. Find your EXE at: `dist\OQC_Tool.exe`

### Deploy to Shop Floor PCs
- Copy `dist\OQC_Tool.exe` to any Windows PC
- No Python installation needed on target PCs
- Double-click to run

---

## HOW TO RUN (Without Building EXE)

If Python is installed:
```
pip install openpyxl pillow
python oqc_app.py
```

---

## DEFAULT LOGIN

| Role     | Username      | Password |
|----------|---------------|----------|
| Admin    | (any)         | 990125   |
| Operator | (select name) | (set by admin) |

---

## FEATURES

### Inspection Workflow
1. Login (Admin or Operator)
2. Click to select project
3. Scan / type serial number
4. Checkpoints shown one-by-one with image + description
5. Click ✓ OK or ✕ NOT OK for each
6. Large PASS (green) / FAIL (red) result screen
7. Auto-saved to Excel — no manual save needed

### Barcode Duplicate Detection
- If serial already inspected → popup shows previous result
- Choose: Inspect Again / Skip

### Hourly Production Monitoring (Right Panel)
- Shows 30-minute slot counts from 6:30 AM → next 6:30 AM
- Current slot highlighted
- Auto-updates after every inspection
- Shift total at bottom

### Admin Features
- Add/Edit/Delete Projects with checkpoints
- Add reference images to checkpoints (JPG/PNG)
- Add/Edit/Delete Operators
- Dashboard: today's stats per project
- Full inspection log with CSV export

### Excel Logs (Auto-generated)
- Saved to `OQC_Logs/` folder
- One Excel file per project
- New sheet created when checkpoints change (preserves old data)
- Color-coded: green = PASS, red = FAIL
- Columns: Date, Time, Inspector, Part No, Serial No, CP1…CPn, Result

### Keyboard Shortcuts (During Inspection)
- Press **1** or **O** = OK
- Press **2** or **N** = NOT OK
- Press **Enter** = Next Board (on result screen)

---

## FILE LOCATIONS (after running)

| File | Location |
|------|----------|
| Data file | Same folder as EXE |
| Excel logs | `OQC_Logs\` folder beside EXE |
| Checkpoint images | `checkpoint_images\` folder beside EXE |

**Backup tip:** Copy the entire folder to preserve all data.

---

## SUPPORT / CUSTOMIZATION

To change admin password:
- Login as Admin → (future settings menu)
- Or edit `oqc_data.json` → `"admin_password"` field

---

*OQC Tool — Standardizing quality inspection on the shop floor.*
*Developed by Shrinidhi S, Quality Assurance Executive*
