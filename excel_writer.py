"""
excel_writer.py  –  All Excel writing logic
"""
import os
from copy import copy
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
from scheduler import TIME_SLOTS, PERIOD_SNS, SLOT_ROW, DAYS

_HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(_HERE, "Personal_TT_template.xlsx")

thin = Side(style="thin",   color="CCCCCC")
med  = Side(style="medium", color="999999")
STD  = Border(left=thin, right=thin, top=thin, bottom=thin)
MED  = Border(left=med,  right=med,  top=med,  bottom=med)

DAY_COLORS  = ["1F3864","2E75B6","375623","843C0C","4A235A"]
SUBJ_COLORS = {
    "ENG":"E2EFDA","MAT":"BDD7EE","SCI":"C6EFCE","SIN":"FFF2CC",
    "HIS":"FCE4D6","GEO":"F2DCDB","SOC":"DAE3F3","COM":"D5E8D4",
    "ICT":"E1D5E7","ART":"FFE6CC","PE": "C6EFCE","REL":"FFF2CC",
    "BIO":"C6EFCE","CHE":"FFF2CC","PHY":"FCE4D6","CS": "DAE3F3",
    "CBM":"BDD7EE","ACC":"E2EFDA","BST":"F2DCDB","ECO":"D5E8D4",
    "SPE":"E2EFDA","LIB":"E0E0E0","SDR":"F0E0FF","DAN":"FCE4D6",
    "MUS":"FFF2CC","ASM":"E8E8E8","MOT":"DEEAF1",
}
DEFAULT_COLOR = "F0F0F0"

def cs(ws, r, c, val="", bold=False, bg=None, fg="000000", sz=10,
       al="center", va="center", wrap=False, bdr=STD, italic=False):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font      = Font(name="Arial", bold=bold, color=fg, size=sz, italic=italic)
    if bg: cell.fill = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal=al, vertical=va, wrap_text=wrap)
    if bdr: cell.border = bdr
    return cell

def mhdr(ws, r, c1, c2, val, bg="1F3864", fg="FFFFFF", sz=11, h=None):
    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    cs(ws, r, c1, val, bold=True, bg=bg, fg=fg, sz=sz, al="left")
    if h: ws.row_dimensions[r].height = h

# ── Setup sheet ───────────────────────────────────────────────
def write_setup(ws, grp):
    ws.sheet_view.showGridLines = False
    streams = grp["streams"]
    teachers = grp["teachers"]
    subjects = grp["subjects"]

    mhdr(ws,1,1,15,
         f"  {grp['name'].upper()} TIMETABLE  |  Edit here → Save → Click Generate in the App",
         "1F3864", sz=13, h=34)
    mhdr(ws,2,1,15,
         "  ✏  Change teacher names / periods / rooms below. Do NOT change ID codes.",
         "2E75B6", sz=10, h=20)
    mhdr(ws,3,1,15,
         "  ⚠  To remove a subject set Periods/Wk = 0. To add, fill a blank row.",
         "C00000", fg="FFFFFF", sz=9, h=16)
    ws.row_dimensions[4].height = 8

    # Teacher tables
    if len(streams) == 1:
        stream = streams[0]
        mhdr(ws,5,1,6, f"  TEACHERS", grp["stream_colors"][stream], sz=11, h=22)
        hbg = "C6EFCE"
        for ci,h in enumerate(["ID","Teacher Name","Subject","Max/Day","Days"],1):
            cs(ws,6,ci,h,bold=True,bg=hbg,sz=9)
        ws.row_dimensions[6].height=18
        for ri,(tid,tname,tsubj,_) in enumerate([t for t in teachers if t[3]==stream],7):
            bg="FFFFFF" if ri%2 else "F5F5F5"
            for ci,v in enumerate([tid,tname,tsubj,5,"Mon-Fri"],1):
                cs(ws,ri,ci,v,bg=bg,al="left" if ci>1 else "center")
            ws.row_dimensions[ri].height=16
        te = 7+len([t for t in teachers if t[3]==stream])
    else:
        for si,stream in enumerate(streams):
            sc = 1 if stream=="PED" else 8
            label = "EDEXCEL / PED STREAM TEACHERS" if stream=="PED" else "NATIONAL OL STREAM TEACHERS"
            mhdr(ws,5,sc,sc+5, f"  {label}", grp["stream_colors"][stream], sz=11, h=22)
            hbg = "BDD7EE" if stream=="PED" else "C6EFCE"
            for ci,h in enumerate(["ID","Teacher Name","Subject","Max/Day","Days"],sc):
                cs(ws,6,ci,h,bold=True,bg=hbg,sz=9)
            st = [t for t in teachers if t[3]==stream]
            for ri,(tid,tname,tsubj,_) in enumerate(st,7):
                bg="FFFFFF" if ri%2 else "F5F5F5"
                for ci,v in enumerate([tid,tname,tsubj,5,"Mon-Fri"],sc):
                    cs(ws,ri,ci,v,bg=bg,al="left" if ci>sc else "center")
                ws.row_dimensions[ri].height=16
        te = 7+max(len([t for t in teachers if t[3]==s]) for s in streams)

    ws.row_dimensions[te+1].height=8
    ss = te+2

    # Subject tables
    if len(streams)==1:
        stream=streams[0]
        mhdr(ws,ss,1,7, f"  SUBJECTS (periods/week from PDF)", grp["stream_colors"][stream], sz=11, h=22)
        hbg="FCE4D6"
        for ci,h in enumerate(["Code","Subject Name","Teacher ID","Periods/Wk","Room","Notes"],1):
            cs(ws,ss+1,ci,h,bold=True,bg=hbg,sz=9)
        ws.row_dimensions[ss+1].height=18
        for ri,(code,name,tid,pw,room,notes) in enumerate(subjects[stream],ss+2):
            bg="F5F5F5" if ri%2 else "FFFFFF"
            for ci,v in enumerate([code,name,tid,pw,room,notes],1):
                cs(ws,ri,ci,v,bg=bg,al="left" if ci>1 else "center")
            ws.row_dimensions[ri].height=16
        for ri in range(ss+2+len(subjects[stream]), ss+2+len(subjects[stream])+5):
            for ci in range(1,7):
                cs(ws,ri,ci,"",bg="FFFAED")
            cs(ws,ri,4,0,bg="FFFAED")
            ws.row_dimensions[ri].height=15
        subj_end = ss+2+len(subjects[stream])+5
    else:
        for si,stream in enumerate(streams):
            sc = 1 if stream=="PED" else 9
            label="EDEXCEL/PED SUBJECTS" if stream=="PED" else "NATIONAL OL SUBJECTS"
            mhdr(ws,ss,sc,sc+6, f"  {label}", grp["stream_colors"][stream], sz=11, h=22)
            hbg="FCE4D6" if stream=="PED" else "E8D5F0"
            for ci,h in enumerate(["Code","Subject","Teacher ID","Periods/Wk","Room","Notes"],sc):
                cs(ws,ss+1,ci,h,bold=True,bg=hbg,sz=9)
            for ri,(code,name,tid,pw,room,notes) in enumerate(subjects[stream],ss+2):
                bg="F5F5F5" if ri%2 else "FFFFFF"
                for ci,v in enumerate([code,name,tid,pw,room,notes],sc):
                    cs(ws,ri,ci,v,bg=bg,al="left" if ci>sc else "center")
                ws.row_dimensions[ri].height=16
            for ri in range(ss+2+len(subjects[stream]),ss+2+len(subjects[stream])+4):
                for ci in range(sc,sc+6):
                    cs(ws,ri,ci,"",bg="FFFAED")
                cs(ws,ri,sc+3,0,bg="FFFAED")
                ws.row_dimensions[ri].height=15
        subj_end=ss+2+max(len(v) for v in subjects.values())+6

    # Time slots info
    ts=subj_end+2
    mhdr(ws,ts,1,4,"  TIME SLOTS (read-only reference)","C6EFCE",fg="1F3864",sz=10,h=18)
    for ci,h in enumerate(["Slot","Time","Label","Break?"],1):
        cs(ws,ts+1,ci,h,bold=True,bg="C6EFCE",fg="1F3864",sz=9)
    for ri,(sn,tr,lbl,isb) in enumerate(TIME_SLOTS,ts+2):
        bg="FFF2CC" if isb else ("F5F5F5" if ri%2 else "FFFFFF")
        cs(ws,ri,1,sn,bg=bg); cs(ws,ri,2,tr,bg=bg,al="left")
        cs(ws,ri,3,lbl,bg=bg,al="left"); cs(ws,ri,4,"YES" if isb else "",bg=bg)
        ws.row_dimensions[ri].height=16

    # Classes info
    mhdr(ws,ts,6,9,"  CLASSES & STREAMS","1F3864",sz=10,h=18)
    for ci,h in enumerate(["Class","Stream","Room"],6):
        cs(ws,ts+1,ci,h,bold=True,bg="BDD7EE",sz=9)
    for ri,(cname,cstream) in enumerate(grp["classes"].items(),ts+2):
        bg="F5F5F5" if ri%2 else "FFFFFF"
        cs(ws,ri,6,cname,bg=bg,al="left",bold=True)
        cs(ws,ri,7,cstream,bg=bg)
        cs(ws,ri,8,f"CR-{cname[:4].replace(' ','')}",bg=bg)
        ws.row_dimensions[ri].height=16

    # Column widths
    for col,w in zip("ABCDEFGHIJKLMNO",[7,26,18,14,12,14,7,26,18,14,12,14,7,7,7]):
        ws.column_dimensions[col].width=w

# ── Class timetable sheet ─────────────────────────────────────
def write_class_sheet(ws, cls_name, stream, hc, all_slots, all_teachers,
                      class_subjects, class_short, now_str, conflicts):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B5"
    sched = all_slots[cls_name]
    n_conf = sum(1 for (c,_),v in conflicts.items() if c==cls_name and v>0)

    mhdr(ws,1,1,6, f"  {cls_name.upper()}  –  WEEKLY TIMETABLE", hc, sz=13, h=34)
    mhdr(ws,2,1,6, f"  Stream: {stream}  |  Generated: {now_str}  |  Conflicts: {n_conf}",
         "2E75B6", sz=9, h=18)
    mhdr(ws,3,1,6,
         "  ✏  To change: edit Setup sheet → save file → click Generate in the App",
         "595959", fg="FFFFFF", sz=8, h=14)

    ws.row_dimensions[4].height=24
    cs(ws,4,1,"TIME SLOT",bold=True,bg="1F3864",fg="FFFFFF",sz=10)
    for ci,(day,dc) in enumerate(zip(DAYS,DAY_COLORS),2):
        cs(ws,4,ci,day,bold=True,bg=dc,fg="FFFFFF",sz=11)

    for sn,tr,lbl,isb in TIME_SLOTS:
        row=SLOT_ROW[sn]
        if isb:
            ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
            bc=ws.cell(row,1,f"  {tr}  –  {lbl}")
            bc.font=Font(name="Arial",bold=True,color="FFFFFF",size=9,italic=True)
            bc.fill=PatternFill("solid",start_color="595959")
            bc.alignment=Alignment(horizontal="center",vertical="center")
            bc.border=STD
            ws.row_dimensions[row].height=13
        else:
            cs(ws,row,1,f"{tr}  |  {lbl}",bold=True,bg="1F3864",fg="FFFFFF",al="left",sz=9)
            for di,d in enumerate(range(1,6),2):
                e=sched[d][sn]; cell=ws.cell(row,di)
                if e:
                    code,name,tid,rm=e
                    tname=all_teachers.get(tid,("?","",""))[0]
                    cell.value=f"{name}\n{tname}\n[{rm}]"
                    cell.fill=PatternFill("solid",start_color=SUBJ_COLORS.get(code,DEFAULT_COLOR))
                    cell.font=Font(name="Arial",size=8,color="1F3864")
                    cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
                else:
                    cell.value="FREE"
                    cell.fill=PatternFill("solid",start_color="F8F8F8")
                    cell.font=Font(name="Arial",size=9,color="CCCCCC",italic=True)
                    cell.alignment=Alignment(horizontal="center",vertical="center")
                cell.border=STD
            ws.row_dimensions[row].height=48

    # Legend
    leg=max(SLOT_ROW.values())+2
    mhdr(ws,leg,1,6,"  SUBJECT LEGEND",hc,sz=10,h=20)
    leg+=1
    subjs=class_subjects.get(cls_name,[])
    for li,(code,name,tid,pw,room,*_) in enumerate(subjs):
        ci=1+(li%3)*2; ri=leg+li//3
        ws.merge_cells(start_row=ri,start_column=ci,end_row=ri,end_column=ci+1)
        lc=ws.cell(ri,ci,f"  {name}  ({pw}×/wk)")
        lc.fill=PatternFill("solid",start_color=SUBJ_COLORS.get(code,DEFAULT_COLOR))
        lc.font=Font(name="Arial",size=9,color="1F3864")
        lc.alignment=Alignment(horizontal="left",vertical="center")
        lc.border=STD
        ws.row_dimensions[ri].height=16

    ws.column_dimensions["A"].width=26
    for col in ["B","C","D","E","F"]:
        ws.column_dimensions[col].width=22

# ── Personal teacher TT (Lyceum template format) ──────────────
TEACHING_ROWS={11:0,13:1,14:2,15:3,18:4,19:5,20:6,21:7}
PERIOD_TO_ROW={v:k for k,v in TEACHING_ROWS.items()}
DAY_COLS=[3,4,5,6,7]

def _copy_template(tmpl_ws,tgt_ws):
    for col,dim in tmpl_ws.column_dimensions.items():
        tgt_ws.column_dimensions[col].width=dim.width
    for row,dim in tmpl_ws.row_dimensions.items():
        tgt_ws.row_dimensions[row].height=dim.height
    for m in tmpl_ws.merged_cells.ranges:
        if m.min_row<=24:
            try: tgt_ws.merge_cells(str(m))
            except: pass
    for row in tmpl_ws.iter_rows(min_row=1,max_row=24):
        for src in row:
            if isinstance(src,MergedCell): continue
            dst=tgt_ws.cell(src.row,src.column)
            dst.value=src.value
            if src.has_style:
                dst.font=copy(src.font); dst.fill=copy(src.fill)
                dst.border=copy(src.border); dst.alignment=copy(src.alignment)

def write_teacher_sheet(ws, tid, tname, tsubj, stream, section_label,
                        teacher_schedule, class_short, now_str, hc):
    """
    Write personal timetable by copying exact Lyceum Personal_TT_template.xlsx layout,
    then filling in teacher data and schedule cells.
    """
    import os
    from copy import copy as _copy
    from openpyxl.cell.cell import MergedCell
    from openpyxl.utils import get_column_letter

    _HERE = os.path.dirname(os.path.abspath(__file__))
    TMPL  = os.path.join(_HERE, "Personal_TT_template.xlsx")

    ws.sheet_view.showGridLines = False

    # ── Teaching period rows in the template (row → period index 0-7) ──
    TEACHING_ROWS = {11: 0, 13: 1, 14: 2, 15: 3, 18: 4, 19: 5, 20: 6, 21: 7}
    PERIOD_TO_ROW = {v: k for k, v in TEACHING_ROWS.items()}
    DAY_COLS      = [3, 4, 5, 6, 7]   # C=Mon, D=Tue, E=Wed, F=Thu, G=Fri

    thin = Side(style="thin", color="AAAAAA")
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)

    if os.path.exists(TMPL):
        # ── Copy full template layout ─────────────────────────────────
        tmpl_wb = load_workbook(TMPL)
        tmpl_ws = tmpl_wb.active

        # Column widths
        for col, dim in tmpl_ws.column_dimensions.items():
            ws.column_dimensions[col].width = dim.width

        # Row heights
        for r, dim in tmpl_ws.row_dimensions.items():
            ws.row_dimensions[r].height = dim.height

        # Merged cells (rows 1-24)
        for m in tmpl_ws.merged_cells.ranges:
            if m.min_row <= 24:
                try:
                    ws.merge_cells(str(m))
                except Exception:
                    pass

        # Copy all cell values and styles
        for row in tmpl_ws.iter_rows(min_row=1, max_row=24):
            for src in row:
                if isinstance(src, MergedCell):
                    continue
                dst = ws.cell(src.row, src.column)
                dst.value = src.value
                if src.has_style:
                    dst.font      = _copy(src.font)
                    dst.fill      = _copy(src.fill)
                    dst.border    = _copy(src.border)
                    dst.alignment = _copy(src.alignment)

        # ── Fill in teacher info ──────────────────────────────────────
        # C4 = Teacher Name value cell
        ws.cell(4, 3).value = tname
        # E4 = Employee Number value
        ws.cell(4, 5).value = "—"
        # C5 = Subjects Taught
        ws.cell(5, 3).value = tsubj
        # C6 = Section
        ws.cell(6, 3).value = section_label
        # C7 = Supervising Head
        ws.cell(7, 3).value = "—"
        # E7 = Employee Number
        ws.cell(7, 5).value = "—"

        # ── Clear teaching period cells then fill schedule ────────────
        for tr in TEACHING_ROWS:
            for dc in DAY_COLS:
                cell = ws.cell(tr, dc)
                cell.value     = ""
                cell.fill      = PatternFill(fill_type=None)
                cell.font      = Font(name="Calibri", size=11, color="000000")
                cell.alignment = Alignment(horizontal="center", vertical="center",
                                           wrap_text=True)

        for (day_idx, period_idx), cls_name in teacher_schedule.items():
            if period_idx not in PERIOD_TO_ROW:
                continue
            tr    = PERIOD_TO_ROW[period_idx]
            dc    = DAY_COLS[day_idx]
            short = class_short.get(cls_name, cls_name)
            cell  = ws.cell(tr, dc)
            cell.value     = short
            cell.fill      = PatternFill("solid", fgColor=hc)
            cell.font      = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)

    else:
        # ── Fallback: build from scratch if template missing ──────────
        ws.row_dimensions[1].height  = 56
        ws.row_dimensions[2].height  = 56
        ws.row_dimensions[3].height  = 20
        ws.row_dimensions[4].height  = 30
        ws.row_dimensions[5].height  = 27
        ws.row_dimensions[6].height  = 57
        ws.row_dimensions[7].height  = 20
        ws.row_dimensions[10].height = 20
        for r in range(11, 22):
            ws.row_dimensions[r].height = 20 if r in (12, 16, 17) else 20

        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 39
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["D"].width = 28
        ws.column_dimensions["E"].width = 31
        ws.column_dimensions["F"].width = 28
        ws.column_dimensions["G"].width = 27
        ws.column_dimensions["H"].width = 8

        # Row 1 — dark blue title (theme 4 tint -0.5 ≈ #17375E)
        ws.merge_cells("A1:G1")
        c1 = ws.cell(1, 1)
        c1.value     = ("SAMPLE SUBJECT TEACHER TIMETABLE TEMPLATE\n"
                        "(Please prepare a separate sheet for each Subject Teacher "
                        "as per the given template)")
        c1.font      = Font(name="Calibri", size=12, color="FFFFFF")
        c1.fill      = PatternFill("solid", fgColor="17375E")
        c1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        # Row 2 — school name (bold, centered)
        ws.merge_cells("B2:E2")
        c2 = ws.cell(2, 2)
        c2.value     = "LYCEUM INTERNATIONAL SCHOOL - Kurunegala"
        c2.font      = Font(name="Calibri", bold=True, size=13.5)
        c2.alignment = Alignment(horizontal="center", vertical="center")

        # Info label background (theme 8 tint 0.8 ≈ light blue #D9E2F3)
        INFO_BG   = "D9E2F3"
        INFO_BG2  = "B4C7E7"  # slightly darker for Employee Number cols
        INFO_FONT = Font(name="Calibri", bold=True, size=12)
        VAL_FONT  = Font(name="Calibri", size=12)
        thin_bdr  = Border(left=Side(style="thin"), right=Side(style="thin"),
                           top=Side(style="thin"), bottom=Side(style="thin"))

        def _info_row(row, label, value, label2=None, value2=None):
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=2)
            lc = ws.cell(row, 2, label)
            lc.font = INFO_FONT; lc.fill = PatternFill("solid", fgColor=INFO_BG)
            lc.border = thin_bdr
            lc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=3)
            vc = ws.cell(row, 3, value)
            vc.font = VAL_FONT; vc.border = thin_bdr
            vc.alignment = Alignment(horizontal="left", vertical="center")

            if label2:
                ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=4)
                l2c = ws.cell(row, 4, label2)
                l2c.font = INFO_FONT; l2c.fill = PatternFill("solid", fgColor=INFO_BG2)
                l2c.border = thin_bdr
                l2c.alignment = Alignment(horizontal="center", vertical="center")
                ws.merge_cells(start_row=row, start_column=5, end_row=row, end_column=7)
                v2c = ws.cell(row, 5, value2)
                v2c.font = VAL_FONT; v2c.border = thin_bdr
                v2c.alignment = Alignment(horizontal="left", vertical="center")

        _info_row(4, "Teacher's Name",             tname,          "Employee Number", "—")
        _info_row(5, "Subjects Taught",             tsubj)
        _info_row(6, "Section to which the Teacher Belong to:\n[Primary/Middle School/Lower Secondary/Upper Secondary]",
                     section_label)
        _info_row(7, "Supervising Sectional Head's Name", "—",     "Employee Number", "—")

        # Row 10 — day headers (no special background in template — just thick bottom border)
        HDR_FONT = Font(name="Calibri", bold=True, size=16)
        HDR_BDR  = Border(bottom=Side(style="thin"))
        for ci, h in enumerate(["TIME","MONDAY","TUESDAY","WEDNESDAY","THURSDAY","FRIDAY"], 2):
            c10 = ws.cell(10, ci, h)
            c10.font = HDR_FONT; c10.border = HDR_BDR
            c10.alignment = Alignment(horizontal="center", vertical="center")

        # Rows 11-21 — time slots
        GREY_BG  = "D9D9D9"   # indexed 22 ≈ light grey for fixed slots
        TIME_ROWS = [
            (11, "7.40 a.m. - 8.15 a.m.",   False, None),
            (12, "8.15 a.m. - 8.30 a.m.",   True,  "Register Marking"),
            (13, "8.30 a.m. - 9.10 a.m.",   False, None),
            (14, "9.10 a.m. - 9.50 a.m.",   False, None),
            (15, "9.50 a.m. - 10.25 a.m.",  False, None),
            (16, "10.25 a.m. - 10.50 a.m.", True,  "Interval"),
            (17, "10.50 a.m. - 10.55 a.m.", True,  "Seiri Time"),
            (18, "10.55 a.m. - 11.35 a.m.", False, None),
            (19, "11.35 a.m. - 12.15 p.m.", False, None),
            (20, "12.15 p.m. - 1.00 p.m.",  False, None),
            (21, "1.00 p.m. - 1.45 p.m.",   False, None),
        ]
        for tr, time_str, is_fixed, fixed_label in TIME_ROWS:
            tc = ws.cell(tr, 2, time_str)
            tc.font = Font(name="Calibri", size=12); tc.border = thin_bdr
            if is_fixed:
                ws.merge_cells(start_row=tr, start_column=3, end_row=tr, end_column=7)
                fc = ws.cell(tr, 3, fixed_label)
                fc.font      = Font(name="Calibri", bold=True, size=12)
                fc.fill      = PatternFill("solid", fgColor=GREY_BG)
                fc.border    = thin_bdr
                fc.alignment = Alignment(horizontal="center", vertical="center")
            else:
                pi = TEACHING_ROWS.get(tr)
                for di in range(5):
                    cls     = teacher_schedule.get((di, pi), "")
                    short   = class_short.get(cls, cls) if cls else ""
                    cell    = ws.cell(tr, 3 + di)
                    cell.value     = short
                    cell.fill      = PatternFill("solid", fgColor=hc) if short else PatternFill(fill_type=None)
                    cell.font      = Font(name="Calibri", size=11,
                                         bold=bool(short), color="FFFFFF" if short else "000000")
                    cell.border    = thin_bdr
                    cell.alignment = Alignment(horizontal="center", vertical="center")

    # ── Weekly summary ────────────────────────────────────────────────
    _write_tt_summary(ws, teacher_schedule, class_short, hc)


def _write_tt_summary(ws, teacher_schedule, class_short, hc):
    """Write weekly class summary below the timetable."""
    thin = Side(style="thin", color="AAAAAA")
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    DAYS = ["Mon","Tue","Wed","Thu","Fri"]

    sr = 23  # Start below template (row 22-24 are empty spacer rows)
    ws.merge_cells(f"B{sr}:H{sr}")
    hcell = ws.cell(sr, 2, "  WEEKLY CLASS SUMMARY")
    hcell.font      = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    hcell.fill      = PatternFill("solid", fgColor=hc)
    hcell.alignment = Alignment(horizontal="left", vertical="center")
    hcell.border    = bdr
    ws.row_dimensions[sr].height = 20
    sr += 1

    for ci, h in enumerate(["Class","Mon","Tue","Wed","Thu","Fri","Total"], 2):
        c = ws.cell(sr, ci, h)
        c.font      = Font(name="Arial", bold=True, size=9, color="1F3864")
        c.fill      = PatternFill("solid", fgColor="BDD7EE")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = bdr
    ws.row_dimensions[sr].height = 16
    sr += 1

    class_day = {}
    for (di, pi), cls in teacher_schedule.items():
        short = class_short.get(cls, cls)
        if short not in class_day:
            class_day[short] = [0] * 5
        class_day[short][di] += 1

    for short, counts in sorted(class_day.items()):
        ws.cell(sr, 2).value     = short
        ws.cell(sr, 2).font      = Font(name="Arial", bold=True, size=9)
        ws.cell(sr, 2).fill      = PatternFill("solid", fgColor="DEEAF1")
        ws.cell(sr, 2).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(sr, 2).border    = bdr
        for di, cnt in enumerate(counts):
            c = ws.cell(sr, 3 + di)
            c.value     = cnt if cnt else "—"
            c.font      = Font(name="Arial", size=9,
                               color="000000" if cnt else "AAAAAA")
            c.fill      = PatternFill("solid", fgColor="F0F8FF")
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border    = bdr
        tc = ws.cell(sr, 8, sum(counts))
        tc.font      = Font(name="Arial", bold=True, size=9, color="375623")
        tc.fill      = PatternFill("solid", fgColor="E2EFDA")
        tc.alignment = Alignment(horizontal="center", vertical="center")
        tc.border    = bdr
        ws.row_dimensions[sr].height = 15
        sr += 1


# ── Teacher Overview ──────────────────────────────────────────
def write_teacher_overview(ws, grp, all_slots, all_teachers, stream_teachers, classes):
    ws.sheet_view.showGridLines=False
    mhdr(ws,1,1,8,"  TEACHER WEEKLY LOAD OVERVIEW","1F3864",sz=13,h=28)
    mhdr(ws,2,1,8,f"  Total periods per day  |  Generated: {datetime.now().strftime('%d %b %Y %H:%M')}",
         "2E75B6",sz=9,h=16)
    row=4
    for stream in grp["streams"]:
        label="EDEXCEL/PED TEACHERS" if stream=="PED" else "NATIONAL OL TEACHERS"
        sc=grp["stream_colors"].get(stream,"1F4E79")
        mhdr(ws,row,1,8,f"  {label}",sc,sz=11,h=22); row+=1
        hbg="BDD7EE" if stream=="PED" else "C6EFCE"
        for ci,h in enumerate(["Teacher","Subject","Mon","Tue","Wed","Thu","Fri","Total"],1):
            cs(ws,row,ci,h,bold=True,bg=hbg,sz=10,al="left" if ci<=2 else "center")
        ws.row_dimensions[row].height=18; row+=1
        my_classes=[c for c,s in classes.items() if s==stream]
        for ri,(tid,tname,tsubj,_) in enumerate(stream_teachers[stream],row):
            bg="F5F5F5" if ri%2==0 else "FFFFFF"
            cs(ws,ri,1,tname,bold=True,bg=bg,al="left")
            cs(ws,ri,2,tsubj,bg=bg,al="left",sz=9)
            day_counts=[
                sum(1 for cls in my_classes
                    for p in PERIOD_SNS
                    if all_slots[cls][d][p] and all_slots[cls][d][p][2]==tid)
                for d in range(1,6)
            ]
            for ci,cnt in enumerate(day_counts,3):
                cs(ws,ri,ci,cnt if cnt else "—",bg=bg,fg="000000" if cnt else "AAAAAA")
            cs(ws,ri,8,sum(day_counts),bold=True,bg=bg,fg=sc)
            ws.row_dimensions[ri].height=16
        row+=len(stream_teachers[stream])+1
    ws.column_dimensions["A"].width=28; ws.column_dimensions["B"].width=20
    for c in "CDEFGH": ws.column_dimensions[c].width=12

# ── Conflict Log ──────────────────────────────────────────────
def write_conflict_log(ws, conflicts, double_booked, now_str):
    ws.sheet_view.showGridLines=False
    mhdr(ws,1,1,6,"  CONFLICT LOG  –  Review and fix in Setup sheet","C00000",sz=12,h=28)
    if not conflicts and not double_booked:
        ws.merge_cells("A2:F2")
        c=ws.cell(2,1,f"  ✅  No conflicts detected  |  Generated: {now_str}")
        c.font=Font(name="Arial",bold=True,color="375623"); c.fill=PatternFill("solid",fgColor="C6EFCE")
        c.alignment=Alignment(horizontal="left",vertical="center"); ws.row_dimensions[2].height=22
        return
    for ci,h in enumerate(["Date","Class","Subject/Issue","Periods Unplaced","Reason","Fix"],1):
        cs(ws,2,ci,h,bold=True,bg="FCE4D6",sz=10)
    ws.row_dimensions[2].height=18; row=3
    for (cls,code),rem in sorted(conflicts.items()):
        for ci,v in enumerate([now_str,cls,code,rem,"Too many periods for slots","Reduce Periods/Wk in Setup"],1):
            c=ws.cell(row,ci,v); c.fill=PatternFill("solid",fgColor="FFD7D7")
            c.font=Font(name="Arial",size=9); c.alignment=Alignment(horizontal="left",vertical="center")
        ws.row_dimensions[row].height=15; row+=1
    for (tid,d,p),cnt in sorted(double_booked.items()):
        for ci,v in enumerate([now_str,f"Teacher:{tid}",f"Day{d} P{p}",cnt,"Teacher double-booked","Reassign in Setup"],1):
            c=ws.cell(row,ci,v); c.fill=PatternFill("solid",fgColor="FFB3B3")
            c.font=Font(name="Arial",size=9,bold=True); c.alignment=Alignment(horizontal="left",vertical="center")
        ws.row_dimensions[row].height=15; row+=1
    for c,w in zip("ABCDEF",[18,20,20,14,35,30]): ws.column_dimensions[c].width=w

# ── Main generate function ────────────────────────────────────

def _read_teachers_from_setup(ws, streams):
    """Read teacher name updates from Setup sheet. Returns {tid: name}"""
    result = {}
    for r in range(5, 60):
        tid   = str(ws.cell(r, 1).value or '').strip()
        tname = str(ws.cell(r, 2).value or '').strip()
        # Also check col 8 for second stream (NAT)
        tid2   = str(ws.cell(r, 8).value or '').strip()
        tname2 = str(ws.cell(r, 9).value or '').strip()
        if tid and (tid.startswith('ET') or tid.startswith('NT') or tid.startswith('T')):
            if tname:
                result[tid] = tname
        if tid2 and (tid2.startswith('ET') or tid2.startswith('NT') or tid2.startswith('T')):
            if tname2:
                result[tid2] = tname2
    return result

def generate_workbook(grp, excel_path, log_callback=None):
    """
    Generate the full timetable workbook for one grade group.
    log_callback(msg): called with progress messages
    Returns: (conflicts_count, double_booked_count)
    """
    def log(msg):
        if log_callback: log_callback(msg)

    log(f"Reading Setup from {os.path.basename(excel_path)} …")
    wb = load_workbook(excel_path)
    now_str = datetime.now().strftime("%d %b %Y  %H:%M")
    streams = grp["streams"]
    teachers = grp["teachers"]

    # ── Read Setup ──
    ws_setup = wb["Setup"]
    CLASSES = grp["classes"]

    # Read teacher names from Setup sheet (user may have edited them)
    setup_teachers = _read_teachers_from_setup(ws_setup, streams)

    # Build teacher lookup: tid -> (name, subj, stream)
    ALL_TEACHERS = {}
    STREAM_TEACHERS = {s: [] for s in streams}
    for tid,tname,tsubj,tstream in teachers:
        # Use name from Setup if user edited it, otherwise use data.py name
        updated_name = setup_teachers.get(tid, tname)
        ALL_TEACHERS[tid] = (updated_name,tsubj,tstream)
        STREAM_TEACHERS[tstream].append((tid,updated_name,tsubj,tstream))

    # Read subjects from Setup (user may have edited periods/rooms/names)
    CLASS_SUBJECTS = _read_subjects_from_setup(ws_setup, grp)

    # Class short names
    CLASS_SHORT = {}
    for cls in CLASSES:
        parts=cls.split()
        CLASS_SHORT[cls]=" ".join(parts[2:]) if len(parts)>=3 else (parts[-1] if parts else cls)

    # Validate total periods
    warnings = []
    MAX_SLOTS = len(PERIOD_SNS)*5
    for cls,subjs in CLASS_SUBJECTS.items():
        total=sum(s[3] for s in subjs)
        if total>MAX_SLOTS:
            warnings.append(f"⚠ {cls}: {total} periods needed but only {MAX_SLOTS} slots available")
    for w in warnings: log(w)

    # ── Schedule ──
    log("Running constraint-based scheduler …")
    from scheduler import schedule_all
    all_slots, conflicts, double_booked = schedule_all(CLASS_SUBJECTS)

    for cls in CLASSES:
        placed=sum(1 for d in range(1,6) for p in PERIOD_SNS if all_slots[cls][d][p])
        expected=sum(s[3] for s in CLASS_SUBJECTS.get(cls,[]))
        conf=sum(1 for (c,_),v in conflicts.items() if c==cls and v>0)
        dist=[sum(1 for p in PERIOD_SNS if all_slots[cls][d][p]) for d in range(1,6)]
        status="✅ No conflicts" if conf==0 else f"⚠ {conf} conflict(s)"
        log(f"  {cls:<22} {status}  dist={dist}")

    if double_booked:
        log(f"⚠ {len(double_booked)} teacher double-booking(s) detected!")
    else:
        log("✅ Zero teacher double-bookings")

    # ── Write class sheets ──
    log("Writing class timetable sheets …")
    palette=["2E75B6","375623","843C0C","4A235A","1F6B75","7B3F00","2D6B55","5C4033"]
    CLASS_COLORS={cls:palette[i%len(palette)] for i,cls in enumerate(CLASSES)}

    for cls_name,stream in CLASSES.items():
        if cls_name not in wb.sheetnames: wb.create_sheet(cls_name)
        ws2=wb[cls_name]
        ws2.delete_rows(1, ws2.max_row + 1)  # clear all rows safely
        write_class_sheet(ws2,cls_name,stream,CLASS_COLORS.get(cls_name,"1F3864"),
                          all_slots,ALL_TEACHERS,CLASS_SUBJECTS,CLASS_SHORT,now_str,conflicts)
        log(f"  Written: {cls_name}")

    # ── Teacher Overview ──
    if "Teacher Overview" not in wb.sheetnames: wb.create_sheet("Teacher Overview")
    ws_ov=wb["Teacher Overview"]
    ws_ov.delete_rows(1,200)
    write_teacher_overview(ws_ov,grp,all_slots,ALL_TEACHERS,STREAM_TEACHERS,CLASSES)

    # ── Conflict Log ──
    if "Conflict Log" not in wb.sheetnames: wb.create_sheet("Conflict Log")
    ws_log=wb["Conflict Log"]
    ws_log.delete_rows(1,200)
    write_conflict_log(ws_log,conflicts,double_booked,now_str)

    # ── Teacher personal TT sheets ──
    log("Writing teacher personal timetables …")
    import re as _re
    CORE_SHEETS={"Setup","Conflict Log","Teacher Overview"}|set(CLASSES.keys())
    # Remove any sheets matching OLD teacher names (from data.py) that may have been renamed
    original_names = {tn[:31] for _,tn,_,_ in grp["teachers"]}
    current_names  = {ALL_TEACHERS[tid][0][:31] for tid in ALL_TEACHERS}
    stale_names    = original_names - current_names - CORE_SHEETS
    for sn in list(wb.sheetnames):
        if sn in stale_names:
            del wb[sn]
    # Collect both old and new teacher names for sheet management
    old_names = {tn[:31] for _,tn,_,_ in teachers}
    new_names = {ALL_TEACHERS[tid][0][:31] for tid in ALL_TEACHERS}
    valid_names = old_names | new_names
    for sn in list(wb.sheetnames):
        if sn not in CORE_SHEETS and sn not in valid_names:
            del wb[sn]

    for stream in streams:
        hc=grp["stream_colors"].get(stream,"1F4E79")
        my_classes=[c for c,s in CLASSES.items() if s==stream]
        grades=set()
        for cls in my_classes:
            m=_re.search(r'\b(\d{1,2})\b',cls)
            if m: grades.add(int(m.group(1)))
        mg=min(grades) if grades else 0
        if mg<=5: sl="Primary"
        elif mg<=8: sl="Lower Secondary"
        elif mg<=11: sl="Upper Secondary"
        else: sl="Advanced Level"

        for tid,tname,tsubj,_ in STREAM_TEACHERS[stream]:
            # Use updated name from ALL_TEACHERS (user may have renamed in Setup)
            updated_name = ALL_TEACHERS.get(tid,(tname,tsubj,''))[0]
            sn = updated_name[:31]
            # Remove old sheet with previous name if renamed
            if tname[:31] in wb.sheetnames and tname[:31] != sn:
                del wb[tname[:31]]
            if sn in wb.sheetnames: del wb[sn]
            ws_t=wb.create_sheet(sn)
            t_sched={}
            for cls in my_classes:
                for d in range(1,6):
                    for sn_idx,sn_p in enumerate(PERIOD_SNS):
                        e=all_slots[cls][d][sn_p]
                        if e and e[2]==tid:
                            t_sched[(d-1,sn_idx)]=cls
            total=len(t_sched)
            write_teacher_sheet(ws_t,tid,tname,tsubj,stream,sl,
                                t_sched,CLASS_SHORT,now_str,hc)
            log(f"  {tname:<30} ({total} periods/wk)")

    wb.save(excel_path)
    log(f"✅ Saved: {os.path.basename(excel_path)}")
    return len(conflicts), len(double_booked)


def _read_subjects_from_setup(ws, grp):
    """Read subjects from Setup sheet; user may have edited periods/rooms."""
    streams=grp["streams"]
    CLASSES=grp["classes"]
    subjects_out={}

    def find_code_header(ws, col, start=10, end=80):
        for r in range(start,end):
            v=str(ws.cell(r,col).value or "").strip()
            if v=="Code": return r+1
        return None

    def read_subj_rows(ws,code_col,name_col,tid_col,pw_col,room_col,note_col,r0):
        result=[]
        if r0 is None: return result
        for r in range(r0,r0+40):
            code=str(ws.cell(r,code_col).value or "").strip()
            name=str(ws.cell(r,name_col).value or "").strip()
            if not code or not name: continue
            if code.startswith("X") and len(code)<=4: continue
            tid =str(ws.cell(r,tid_col).value or "").strip()
            try: pw=int(ws.cell(r,pw_col).value or 0)
            except: pw=0
            room=str(ws.cell(r,room_col).value or "R??").strip()
            note=str(ws.cell(r,note_col).value or "").strip()
            result.append((code,name,tid,pw,room,note))
        return result

    if len(streams)==1:
        r0=find_code_header(ws,1)
        raw=read_subj_rows(ws,1,2,3,4,5,6,r0)
        raw=[s for s in raw if s[3]>0]
        for cls in CLASSES: subjects_out[cls]=raw
    else:
        r0_ped=find_code_header(ws,1)
        r0_nat=find_code_header(ws,9)
        ped_raw=[s for s in read_subj_rows(ws,1,2,3,4,5,6,r0_ped) if s[3]>0]
        nat_raw=[s for s in read_subj_rows(ws,9,10,11,12,13,14,r0_nat) if s[3]>0]
        for cls,stream in CLASSES.items():
            if stream=="PED":
                # Filter: skip subjects that are restricted to other class types
                cls_lower=cls.lower()
                is_sci="sci" in cls_lower or "science" in cls_lower
                is_com="com" in cls_lower or "commerce" in cls_lower
                filtered=[]
                for s in ped_raw:
                    notes=s[5].lower() if len(s)>5 else ""
                    if is_com and ("sci a&b" in notes or "sci only" in notes):
                        continue  # skip Sci-only subjects for Commerce
                    if is_sci and ("commerce only" in notes or "com only" in notes):
                        continue  # skip Commerce-only subjects for Sci
                    filtered.append(s)
                subjects_out[cls]=filtered
            else:
                subjects_out[cls]=nat_raw

    return subjects_out