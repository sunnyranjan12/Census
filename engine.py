# -*- coding: utf-8 -*-
"""Census Report 2027 - report engine (no Android/Kivy dependencies)."""
import io, re
from datetime import datetime, date
from datetime import datetime
from pathlib import Path


from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.units import mm

APP_TITLE = "Census Report 2027"
CHARGES = [
    ("Jakhania", "Rural", "001"), ("Sadat NP", "ST", "7744"), ("Saidpur", "Rural", "002"),
    ("Saidpur NP", "ST", "7745"), ("Ghazipur", "Rural", "003"), ("Jangipur NP", "ST", "7746"),
    ("Ghazipur NPP", "ST", "7747"), ("Kasimabad", "Rural", "004"), ("Bahadurganj NP", "ST", "7748"),
    ("Mohammadabad", "Rural", "005"), ("Mohammadabad NPP", "ST", "7749"), ("Zamania", "Rural", "006"),
    ("Zamania NPP", "ST", "7750"), ("Sewarai", "Rural", "007"), ("Dildarnagar Fatehpur Bazar NP", "ST", "7751")
]
COLUMNS = [
    "S.No", "Charge Name", "Charge Type", "Total Enumerators (Actual)", "Total HH",
    "Total EBs", "EBs Not Started", "EBs Not Started %", "EBs In Progress", "EBs Completed",
    "Total HH Covered Till Now", "Total SE ID Generated", "Total SE ID Used", "EBs Started %"
]
SOURCE_FIELDS = {
    "Total EBs": "Total EBs", "EBs Not Started": "Yet to start",
    "EBs In Progress": "In progress", "EBs Completed": "Completed",
    "Total HH Covered Till Now": "Total number of Households",
    "Total SE ID Generated": "Total SE ID Generated", "Total SE ID Used": "Total SE ID Used",
}
TOTAL_HH = {
    "Jakhania":104132, "Sadat NP":2318, "Saidpur":114538, "Saidpur NP":4597,
    "Ghazipur":112580, "Jangipur NP":2412, "Ghazipur NPP":24045, "Kasimabad":91455,
    "Bahadurganj NP":3540, "Mohammadabad":99762, "Mohammadabad NPP":6872,
    "Zamania":64749, "Zamania NPP":6111, "Sewarai":58524,
    "Dildarnagar Fatehpur Bazar NP":2262,
}
ENUMERATORS = {
    "Jakhania":990, "Sadat NP":21, "Saidpur":1045, "Saidpur NP":40, "Ghazipur":1072,
    "Jangipur NP":21, "Ghazipur NPP":184, "Kasimabad":815, "Bahadurganj NP":32,
    "Mohammadabad":979, "Mohammadabad NPP":62, "Zamania":600, "Zamania NPP":57,
    "Sewarai":551, "Dildarnagar Fatehpur Bazar NP":24,
}

def num(v):
    if v is None or v == "": return 0
    try: return int(float(str(v).replace(",", "").strip()))
    except Exception: return 0

def build_report_from_bytes(data):
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    header_row, headers = None, []
    for ridx, row in enumerate(ws.iter_rows(values_only=True), 1):
        vals = [str(x).strip() if x is not None else "" for x in row]
        if "Sub-District" in vals:
            header_row, headers = ridx, vals
            break
    if not header_row:
        raise ValueError("Could not find the 'Sub-District' header in the first worksheet.")
    required = ["Sub-District", "Refreshed Date"] + list(SOURCE_FIELDS.values())
    missing_cols = [x for x in required if x not in headers]
    if missing_cols:
        raise ValueError("Missing required Excel column(s): " + ", ".join(missing_cols))
    idx = {name: headers.index(name) for name in required}
    by_code, sync_dates = {}, []
    for row in ws.iter_rows(min_row=header_row+1, values_only=True):
        if not row: continue
        raw = row[idx["Sub-District"]]
        if raw is None: continue
        text = str(raw).strip()
        m = re.match(r"^\s*(\d+)", text) or re.search(r"(?<!\d)(\d{3,4})(?!\d)", text)
        if m: by_code[m.group(1).zfill(3)] = row
        d = row[idx["Refreshed Date"]]
        if d is not None and str(d).strip(): sync_dates.append(d)
    out, missing = [], []
    for name, ctype, code in CHARGES:
        row = by_code.get(code)
        if row is None:
            missing.append(name); continue
        vals = {field: num(row[idx[src]]) for field, src in SOURCE_FIELDS.items()}
        vals["Total HH"] = TOTAL_HH[name]
        yts_pct = vals["EBs Not Started"] / vals["Total EBs"] * 100 if vals["Total EBs"] else 0
        started_pct = (vals["EBs In Progress"] + vals["EBs Completed"]) / vals["Total EBs"] * 100 if vals["Total EBs"] else 0
        out.append({"Charge Name":name, "Charge Type":ctype, "Total Enumerators (Actual)":ENUMERATORS[name],
                    **vals, "EBs Not Started %":yts_pct, "EBs Started %":started_pct})
    if not out:
        raise ValueError("No matching charge rows found. Please check the selected Census Excel workbook.")
    out.sort(key=lambda x:x["EBs Started %"], reverse=True)
    for i,r in enumerate(out,1): r["S.No"] = i
    total = {"S.No":"", "Charge Name":"Total", "Charge Type":""}
    sum_fields = ["Total Enumerators (Actual)", "Total HH", "Total EBs", "EBs Not Started",
                  "EBs In Progress", "EBs Completed", "Total HH Covered Till Now",
                  "Total SE ID Generated", "Total SE ID Used"]
    for f in sum_fields: total[f] = sum(r[f] for r in out)
    total["EBs Not Started %"] = total["EBs Not Started"] / total["Total EBs"] * 100 if total["Total EBs"] else 0
    total["EBs Started %"] = (total["EBs In Progress"] + total["EBs Completed"]) / total["Total EBs"] * 100 if total["Total EBs"] else 0
    out.append(total)
    return out, fmt_sync(sync_dates), missing

def fmt_sync(dates):
    """Latest Refreshed Date as dd-mm-yyyy[, hh:mm AM/PM]; falls back to raw text."""
    best = [d for d in dates if isinstance(d, (datetime, date))]
    if best:
        d = max(best)
        if isinstance(d, datetime) and (d.hour or d.minute):
            return d.strftime("%d-%m-%Y, %I:%M %p")
        return d.strftime("%d-%m-%Y")
    return str(dates[-1]).strip() if dates else "Not available"

def color_for_pct(p):
    green=(112,173,71); yellow=(255,217,102); red=(230,80,70)
    t=max(0,min(1,float(p or 0)/100))
    if t<=.5: a,b,f=green,yellow,t/.5
    else: a,b,f=yellow,red,(t-.5)/.5
    rgb=tuple(round(a[i]+(b[i]-a[i])*f) for i in range(3))
    return "#%02X%02X%02X"%rgb

def make_xlsx(rows, path, report_dt, sync_date, missing=()):
    wb=Workbook(); ws=wb.active; ws.title="Daily Census Report"; n=len(COLUMNS)
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=n)
    c=ws.cell(1,1,"Census-2027 | EB Progress Report for Ghazipur")
    c.font=Font(name="Aptos Display",size=16,bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="17365D")
    c.alignment=Alignment(horizontal="center"); ws.row_dimensions[1].height=30
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=n)
    c=ws.cell(2,1,f"Report Date & Time: {report_dt.strftime('%d-%m-%Y, %I:%M %p')} | Data Sync Date: {sync_date}")
    c.font=Font(size=10,italic=True); c.alignment=Alignment(horizontal="center")
    for j,h in enumerate(COLUMNS,1):
        c=ws.cell(4,j,h); c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="1F4E78")
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    ws.row_dimensions[4].height=48
    for i,r in enumerate(rows,5):
        for j,k in enumerate(COLUMNS,1):
            c=ws.cell(i,j,r.get(k,"")); c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
            c.font=Font(bold=(r["Charge Name"]=="Total"))
            if r["Charge Name"]=="Total": c.fill=PatternFill("solid",fgColor="D9EAF7")
            elif i%2: c.fill=PatternFill("solid",fgColor="F2F6FA")
            if k=="EBs Not Started" and r["Charge Name"]!="Total":
                c.fill=PatternFill("solid",fgColor=color_for_pct(r["EBs Not Started %"]).lstrip("#"))
            if k in ("EBs Not Started %","EBs Started %"): c.number_format='0.0"%"'
            elif k not in ("S.No","Charge Name","Charge Type"): c.number_format="#,##0"
        ws.row_dimensions[i].height=25
    widths=[7,27,10,17,12,11,13,12,14,13,18,18,14,14]
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes="A5"; ws.auto_filter.ref=f"A4:N{4+len(rows)}"; ws.sheet_view.showGridLines=False
    ws.page_setup.orientation="landscape"; ws.page_setup.paperSize=ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1; ws.sheet_properties.pageSetUpPr.fitToPage=True
    if missing:
        r0=5+len(rows)+1
        ws.merge_cells(start_row=r0,start_column=1,end_row=r0,end_column=n)
        c=ws.cell(r0,1,"WARNING - no source data found for: "+", ".join(missing)+". Totals exclude these charges.")
        c.font=Font(bold=True,color="C00000")
    wb.save(path)

def make_pdf(rows, path, report_dt, sync_date, missing=()):
    page=landscape(A3); styles=getSampleStyleSheet()
    title=ParagraphStyle("title",parent=styles["Title"],fontName="Times-Bold",fontSize=22,leading=24,alignment=TA_CENTER,textColor=colors.HexColor("#17365D"))
    sub=ParagraphStyle("sub",parent=styles["Normal"],fontName="Times-Bold",fontSize=17,leading=19,alignment=TA_CENTER,textColor=colors.HexColor("#17365D"))
    meta=ParagraphStyle("meta",parent=styles["Normal"],fontName="Times-Bold",fontSize=15,leading=18,alignment=TA_CENTER)
    story=[Paragraph("Census-2027",title),Paragraph("EB Progress Report for Ghazipur",sub),
           Paragraph(f"Report Date & Time: {report_dt.strftime('%d-%m-%Y, %I:%M %p')} &nbsp;&nbsp; | &nbsp;&nbsp; Data Sync Date: {sync_date}",meta),Spacer(1,5)]
    hs=ParagraphStyle("hdr",parent=styles["Normal"],fontName="Times-Bold",fontSize=12.5,leading=14.5,alignment=TA_CENTER,textColor=colors.white)
    header=[Paragraph(h.replace("(Actual)","<br/>(Actual)").replace("Covered Till Now","Covered<br/>Till Now"),hs) for h in COLUMNS]
    data=[header]
    for r in rows:
        line=[]
        for k in COLUMNS:
            v=r.get(k,"")
            if k in ("EBs Not Started %","EBs Started %"): v=f"{float(v or 0):.1f}%"
            elif isinstance(v,(int,float)): v=f"{v:,.0f}"
            line.append(str(v))
        data.append(line)
    widths=[36,162,50,62,50,42,48,50,48,50,58,54,48,50]
    scale=(page[0]-14*mm)/sum(widths); widths=[w*scale for w in widths]
    t=Table(data,colWidths=widths,repeatRows=1)
    cmds=[("BACKGROUND",(0,0),(-1,0),colors.HexColor("#1F4E78")),("TEXTCOLOR",(0,0),(-1,0),colors.white),
          ("FONTNAME",(0,0),(-1,-1),"Times-Bold"),("FONTSIZE",(0,0),(-1,0),12.5),("FONTSIZE",(0,1),(-1,-1),13.5),
          ("ALIGN",(0,0),(-1,-1),"CENTER"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),
          ("GRID",(0,0),(-1,-1),.4,colors.HexColor("#7F8C8D")),("TOPPADDING",(0,0),(-1,-1),13),
          ("BOTTOMPADDING",(0,0),(-1,-1),13),("BACKGROUND",(0,-1),(-1,-1),colors.HexColor("#D9EAF7"))]
    for idx,r in enumerate(rows,1):
        if r["Charge Name"]!="Total":
            cmds.append(("BACKGROUND",(6,idx),(6,idx),colors.HexColor(color_for_pct(r["EBs Not Started %"]))))
    t.setStyle(TableStyle(cmds)); story.append(t)
    if missing:
        warn=ParagraphStyle("warn",parent=meta,textColor=colors.HexColor("#C00000"))
        story.append(Spacer(1,6)); story.append(Paragraph("WARNING - no source data found for: "+", ".join(missing)+". Totals exclude these charges.",warn))
    SimpleDocTemplate(str(path),pagesize=page,rightMargin=7*mm,leftMargin=7*mm,topMargin=7*mm,bottomMargin=7*mm).build(story)
