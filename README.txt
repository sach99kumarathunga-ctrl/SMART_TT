═══════════════════════════════════════════════════════════════
  LYCEUM INTERNATIONAL SCHOOL – TIMETABLE GENERATOR  v2.0
═══════════════════════════════════════════════════════════════

QUICK START (First time only):
──────────────────────────────
1. Make sure Python is installed (python.org)
2. Open Command Prompt / Terminal in this folder
3. Run:   pip install openpyxl
4. Run:   python app.py

DAILY USE:
──────────
1. Double-click  app.py  (or right-click → Open with Python)
2. App opens with all 6 grade groups shown
3. Click "Rebuild Setup Sheets" on first run to create Excel files
4. Open the Excel file for the grade you want to change
5. Edit the Setup sheet (teacher names, periods, rooms)
6. Save the Excel file
7. Click "▶ Generate This" next to that grade  OR
   tick multiple grades and click the big green button
8. Excel file is updated instantly — open it to see results

FILES IN THIS FOLDER:
──────────────────────
app.py                          ← Main application (run this)
data.py                         ← PDF period data for all grades
scheduler.py                    ← Scheduling engine
excel_writer.py                 ← Excel output writer
Personal_TT_template.xlsx       ← Official Lyceum personal TT format
Grade6_AllClasses_Timetable.xlsx
Grade7_AllClasses_Timetable.xlsx
Grade8_AllClasses_Timetable.xlsx
Grade9_AllClasses_Timetable.xlsx
Grade10_AllClasses_Timetable.xlsx
Grade11_12_AllClasses_Timetable.xlsx

IMPORTANT:
──────────
• Only edit the Setup sheet in each Excel file
• Never edit class sheets or teacher sheets manually — they are
  overwritten every time you generate
• Period counts are from the official PDF (2026/2027 allocation table)
• Run on VS Code: open folder → open app.py → press F5

PDF PERIOD VALUES USED:
───────────────────────
  IOL (Edexcel/PED OL):  Math=7, Eng=7, CS/ICT=5, Bio=4, Chem=4,
                          Phy=4, Sinhala=2, PE=2, Eff.Speech=1, Dance=2
  NOL (National OL):     Math=7, Eng=7, Science=5, Sinhala=4, ICT=3,
                          History=2, Commerce=3, Religion=1, PE=2
  IAL (Edexcel/PED AL):  Chem=5, Bio=5, Phy=5, CombMath=7, GenEng=3, PE=2
  NAL (National AL):     same as IAL + Religion=1
═══════════════════════════════════════════════════════════════
