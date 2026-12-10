import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule, DataBarRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment

import os
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Template_To_Do_List_Improvement.xlsx")
N = 100  # jumlah baris item

F = "Arial"
NAVY = "1F3864"; HEAD = "D9E1F2"; INPUT = "FFF9DB"; CALC = "F2F2F2"; WHITE = "FFFFFF"
thin = Side(style="thin", color="7F7F7F")
B = Border(left=thin, right=thin, top=thin, bottom=thin)
CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
def fill(c): return PatternFill("solid", start_color=c, end_color=c)
def font(**k):
    k.setdefault("name", F); k.setdefault("size", 10); return Font(**k)

def hdr(ws, row, col, text, width=None, color=HEAD, fc="000000"):
    c = ws.cell(row=row, column=col, value=text)
    c.font = font(bold=True, color=fc, size=10); c.fill = fill(color)
    c.alignment = CEN; c.border = B
    return c

wb = Workbook()

# ======================= SETTING =======================
st = wb.active; st.title = "Setting"
st.sheet_view.showGridLines = False
for col, w in zip("ABCDEFGH", [3, 30, 3, 26, 3, 26, 3, 60]):
    st.column_dimensions[col].width = w
st["B1"] = "SETTING & MASTER DATA"; st["B1"].font = font(bold=True, size=16, color=NAVY)
st["B2"] = "Ubah sheet ini setiap memulai topik / project baru. Semua sheet lain otomatis mengikuti."
st["B2"].font = font(italic=True, color="595959")

labels = [("Topik / Judul To Do List", "GENBA CHECK YP9 DR DOOR & SUB DOOR"),
          ("Area / Departemen", "IPD - Production"),
          ("Periode", "November 2026"),
          ("Tahun Laporan (untuk tren bulanan)", 2026),
          ("Dibuat oleh", "PE Section")]
for i, (k, v) in enumerate(labels):
    r = 4 + i
    a = st.cell(row=r, column=2, value=k); a.font = font(bold=True); a.border = B; a.fill = fill(HEAD); a.alignment = LEFT
    b = st.cell(row=r, column=4, value=v); b.font = font(color="0000FF"); b.fill = fill(INPUT); b.border = B; b.alignment = LEFT
    st.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
    for cc in (5, 6): st.cell(row=r, column=cc).border = B; st.cell(row=r, column=cc).fill = fill(INPUT)
st["D7"].number_format = "0"

# master lists
ML_ROW = 11; ML_N = 15
hdr(st, ML_ROW - 1, 2, "Daftar Nama Line / Area", color=NAVY, fc=WHITE)
hdr(st, ML_ROW - 1, 4, "Daftar PIC Section", color=NAVY, fc=WHITE)
hdr(st, ML_ROW - 1, 6, "Daftar Kategori", color=NAVY, fc=WHITE)
lines = ["YP9 DR DOOR", "YP9 SUB DOOR"]
pics = ["PE", "QA", "Production", "Maintenance", "PPIC"]
cats = ["Quality", "Safety", "Productivity", "Cost", "5S", "Delivery"]
for i in range(ML_N):
    r = ML_ROW + i
    for col, lst in ((2, lines), (4, pics), (6, cats)):
        c = st.cell(row=r, column=col, value=lst[i] if i < len(lst) else None)
        c.font = font(color="0000FF"); c.fill = fill(INPUT); c.border = B; c.alignment = LEFT

# status list (fixed)
SROW = ML_ROW + ML_N + 2
hdr(st, SROW - 1, 2, "Daftar Status (tetap)", color=NAVY, fc=WHITE)
statuses = ["Open", "On Progress", "Complete", "Cancel"]
for i, s in enumerate(statuses):
    c = st.cell(row=SROW + i, column=2, value=s); c.font = font(); c.border = B; c.fill = fill(CALC)

# guide
guide = [
    ("PETUNJUK PEMAKAIAN", True),
    ("1. Setting: isi topik, area, periode, tahun, dan daftar Line / PIC / Kategori (sel kuning).", False),
    ("2. Input: ketik 1 masalah per baris mulai baris 5. Kolom No, Bulan, dan Ketepatan terisi otomatis (abu-abu).", False),
    ("    Nama Line, Kategori, PIC, dan Status dipilih dari dropdown.", False),
    ("3. To Do List: tampil otomatis dengan format laporan genba.", False),
    ("    Tempel foto di kolom 'Picture Before' & 'Picture After' pada baris yang sama.", False),
    ("    Excel 365: Insert > Pictures > Place in Cell (foto ikut sel saat difilter).", False),
    ("    Excel lama: tempel foto, klik kanan > Size and Properties > 'Move and size with cells'.", False),
    ("4. Summary: KPI, rekap per Line / PIC / Kategori, tren bulanan, dan grafik update otomatis.", False),
    ("", False),
    ("PAKAI ULANG UNTUK TOPIK BARU", True),
    ("a. File > Save As dengan nama baru.", False),
    ("b. Hapus isi sel kuning di sheet Input (Input!B5:L104) dan hapus foto di To Do List.", False),
    ("c. Ubah sheet Setting sesuai topik baru. Selesai.", False),
    ("", False),
    ("CATATAN", True),
    ("- Jangan sort / hapus baris di sheet Input setelah foto ditempel (urutan foto mengikuti nomor baris).", False),
    ("  Untuk membatalkan item, ubah Status menjadi 'Cancel'.", False),
    ("- Kapasitas: 100 item per file. Baris contoh (No 1-3) boleh ditimpa.", False),
    ("- Warna sel: kuning = isi manual, abu-abu = rumus (jangan diketik).", False),
]
for i, (t, bold) in enumerate(guide):
    c = st.cell(row=4 + i, column=8, value=t)
    c.font = font(bold=bold, color=NAVY if bold else "000000", size=10)
    c.alignment = Alignment(vertical="center")

def dyn(name, col):
    ref = f"OFFSET(Setting!${col}${ML_ROW},0,0,MAX(1,COUNTA(Setting!${col}${ML_ROW}:${col}${ML_ROW+ML_N-1})),1)"
    wb.defined_names[name] = DefinedName(name, attr_text=ref)
dyn("List_Line", "B"); dyn("List_PIC", "D"); dyn("List_Kategori", "F")
wb.defined_names["List_Status"] = DefinedName("List_Status", attr_text=f"Setting!$B${SROW}:$B${SROW+3}")
wb.defined_names["Topik"] = DefinedName("Topik", attr_text="Setting!$D$4")

# ======================= INPUT =======================
ip = wb.create_sheet("Input")
ip.sheet_view.showGridLines = False
cols = [("No", 6, "calc"), ("Tanggal Temuan", 13, "date"), ("Nama Line", 18, "in"), ("Kategori", 13, "in"),
        ("Deskripsi Problem", 42, "in"), ("Item Improve / Countermeasure", 42, "in"), ("PIC Section", 14, "in"),
        ("Due Date", 12, "date"), ("Tanggal Selesai", 13, "date"), ("Status", 13, "in"),
        ("Remark / Keterangan", 26, "in"), ("Bulan Temuan", 11, "calc"), ("Ketepatan", 13, "calc"),
        ("Aging (hari)", 10, "calc")]
# A..N
ip["A1"] = '="INPUT DATA - TO DO LIST "&Topik'
ip["A1"].font = font(bold=True, size=14, color=NAVY)
ip["A2"] = '="Area: "&Setting!$D$5&"   |   Periode: "&Setting!$D$6'
ip["A2"].font = font(italic=True, color="595959")
ip["F2"] = "Kuning = isi manual   |   Abu-abu = otomatis (rumus)"
ip["F2"].font = font(size=9, italic=True, color="595959")
HR = 4
for j, (h, w, kind) in enumerate(cols, start=1):
    hdr(ip, HR, j, h, color=NAVY if kind != "calc" else "595959", fc=WHITE)
    ip.column_dimensions[ip.cell(row=HR, column=j).column_letter].width = w
ip.row_dimensions[HR].height = 30
ip.freeze_panes = "C5"
FIRST, LAST = HR + 1, HR + N
for r in range(FIRST, LAST + 1):
    ip.row_dimensions[r].height = 30
    for j, (h, w, kind) in enumerate(cols, start=1):
        c = ip.cell(row=r, column=j)
        c.border = B
        c.font = font(color="000000")
        c.fill = fill(CALC if kind == "calc" else INPUT)
        c.alignment = LEFT if j in (5, 6, 11) else CEN
        if kind == "date": c.number_format = "d-mmm-yy"
    ip.cell(row=r, column=1, value=f'=IF(E{r}="","",COUNTA($E${FIRST}:E{r}))')
    ip.cell(row=r, column=12, value=f'=IF(OR(E{r}="",B{r}=""),"",DATE(YEAR(B{r}),MONTH(B{r}),1))').number_format = "mmm-yy"
    ip.cell(row=r, column=13, value=(
        f'=IF(E{r}="","",IF(J{r}="Cancel","Cancel",IF(J{r}="Complete",'
        f'IF(OR(H{r}="",I{r}=""),"Complete",IF(I{r}<=H{r},"On Time","Late")),'
        f'IF(AND(H{r}<>"",H{r}<TODAY()),"Overdue","On Track"))))'))
    ip.cell(row=r, column=14, value=(
        f'=IF(OR(E{r}="",B{r}=""),"",IF(I{r}<>"",I{r},TODAY())-B{r})')).number_format = "0"

examples = [
    (dt.date(2026, 11, 9), "YP9 DR DOOR", "Quality",
     "The jig can cause dimensional defects if it is not standing upright.",
     "Change the KA jig with a Stand jig.", "PE", dt.date(2026, 11, 12), dt.date(2026, 11, 12), "Complete", ""),
    (dt.date(2026, 11, 9), "YP9 DR DOOR", "Quality",
     "Jig I possibility cause taping defects.", "Change Jig I with Jig L.", "PE",
     dt.date(2026, 11, 12), dt.date(2026, 11, 12), "Complete", ""),
    (dt.date(2026, 11, 16), "YP9 DR DOOR", "Quality",
     "Jig U is too large and may cause the branch to be positioned or oriented incorrectly.",
     "Change Jig U:\nBefore: U15\nAfter: U12", "PE", dt.date(2026, 11, 19), None, "On Progress",
     "Contoh baris - boleh ditimpa"),
]
for i, ex in enumerate(examples):
    r = FIRST + i
    for j, v in zip([2, 3, 4, 5, 6, 7, 8, 9, 10, 11], ex):
        if v is not None and v != "":
            ip.cell(row=r, column=j, value=v)
ip.row_dimensions[FIRST + 2].height = 45

def dv(formula, rng, title):
    d = DataValidation(type="list", formula1=formula, allow_blank=True, showErrorMessage=True,
                       errorTitle="Pilihan tidak valid", error=f"Pilih {title} dari daftar. Tambah daftar di sheet Setting.")
    d.add(rng); ip.add_data_validation(d)
dv("=List_Line", f"C{FIRST}:C{LAST}", "Nama Line")
dv("=List_Kategori", f"D{FIRST}:D{LAST}", "Kategori")
dv("=List_PIC", f"G{FIRST}:G{LAST}", "PIC Section")
dv("=List_Status", f"J{FIRST}:J{LAST}", "Status")
dd = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True,
                    showErrorMessage=True, error="Isi tanggal yang valid (contoh 9-Nov-26).")
dd.add(f"B{FIRST}:B{LAST}"); dd.add(f"H{FIRST}:I{LAST}"); ip.add_data_validation(dd)

stat_colors = {"Complete": ("C6EFCE", "006100"), "On Progress": ("FFEB9C", "9C5700"),
               "Open": ("DDEBF7", "1F4E78"), "Cancel": ("E7E6E6", "595959"),
               "Overdue": ("FFC7CE", "9C0006"), "Late": ("FCE4D6", "C65911"),
               "On Time": ("C6EFCE", "006100"), "On Track": ("DDEBF7", "1F4E78")}
def cf_text(ws, rng, first_cell, word):
    bg, fg = stat_colors[word]
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f'ISNUMBER(SEARCH("{word}",{first_cell}))'], fill=fill(bg), font=Font(name=F, bold=True, color=fg)))
for w in ["Complete", "On Progress", "Open", "Cancel"]:
    cf_text(ip, f"J{FIRST}:J{LAST}", f"J{FIRST}", w)
for w in ["Overdue", "Late", "On Time", "On Track"]:
    cf_text(ip, f"M{FIRST}:M{LAST}", f"M{FIRST}", w)
ip.auto_filter.ref = f"A{HR}:N{LAST}"

# ======================= TO DO LIST =======================
td = wb.create_sheet("To Do List")
td.sheet_view.showGridLines = False
tcols = [("No", 6), ("Time", 12), ("Nama Line", 16), ("Description Problem", 32), ("Item Improve", 32),
         ("Picture Before Countermeasure", 48), ("Picture After Countermeasure", 48),
         ("PIC Section", 12), ("Due Date", 12), ("Remark", 16)]
for j, (h, w) in enumerate(tcols, start=1):
    td.column_dimensions[td.cell(row=1, column=j).column_letter].width = w
td["A1"] = '="TO DO LIST "&UPPER(Topik)'
td["A1"].font = Font(name="Times New Roman", bold=True, size=20)
td["A1"].alignment = Alignment(horizontal="left", vertical="center")
td.merge_cells("A1:J1"); td.row_dimensions[1].height = 40
for j in range(1, 11):
    td.cell(row=1, column=j).fill = fill(HEAD); td.cell(row=1, column=j).border = B
td["A2"] = '="Area: "&Setting!$D$5&"     Periode: "&Setting!$D$6&"     Dibuat oleh: "&Setting!$D$8'
td["A2"].font = font(italic=True, size=10, color="404040"); td.merge_cells("A2:J2")
TH = 3
for j, (h, w) in enumerate(tcols, start=1):
    hdr(td, TH, j, h)
    td.cell(row=TH, column=j).font = font(bold=True, size=11)
td.row_dimensions[TH].height = 32
td.freeze_panes = "A4"
src = {1: "A", 2: "B", 3: "C", 4: "E", 5: "F", 8: "G", 9: "H"}
for i in range(N):
    r = TH + 1 + i; s = FIRST + i
    td.row_dimensions[r].height = 165
    for j in range(1, 11):
        c = td.cell(row=r, column=j); c.border = B; c.font = font(size=11)
        c.alignment = Alignment(horizontal="left" if j in (4, 5) else "center", vertical="center", wrap_text=True)
        if j in src:
            col = src[j]
            c.value = f'=IF(Input!${col}{s}="","",Input!${col}{s})'
        if j in (2, 9): c.number_format = "d-mmm-yy"
    td.cell(row=r, column=10, value=(
        f'=IF(Input!$E{s}="","",LOWER(Input!$J{s})&IF(Input!$M{s}="Overdue",CHAR(10)&"(overdue)","")'
        f'&IF(Input!$K{s}<>"",CHAR(10)&Input!$K{s},""))'))
for w in ["Complete", "On Progress", "Open", "Cancel"]:
    bg, fg = stat_colors[w]
    td.conditional_formatting.add(f"J{TH+1}:J{TH+N}", FormulaRule(
        formula=[f'Input!$J{FIRST}="{w}"'], font=Font(name=F, bold=True, color=fg)))
td.conditional_formatting.add(f"J{TH+1}:J{TH+N}", FormulaRule(
    formula=[f'Input!$M{FIRST}="Overdue"'], fill=fill("FFC7CE"), font=Font(name=F, bold=True, color="9C0006")))
td.print_title_rows = "3:3"
td.print_area = f"A1:J{TH+N}"
td.page_setup.orientation = "landscape"; td.page_setup.paperSize = td.PAPERSIZE_A3
td.page_setup.fitToWidth = 1; td.page_setup.fitToHeight = 0
td.sheet_properties.pageSetUpPr.fitToPage = True
td["F3"].comment = Comment("Tempel foto kondisi sebelum perbaikan di sel baris item ini.\nExcel 365: Insert > Pictures > Place in Cell.", "Template")
td["G3"].comment = Comment("Tempel foto kondisi setelah perbaikan di sel baris item ini.", "Template")

# ======================= SUMMARY =======================
sm = wb.create_sheet("Summary")
sm.sheet_view.showGridLines = False
for col, w in zip("ABCDEFGHIJKLMNOP", [2, 22, 11, 11, 11, 11, 11, 11, 2, 22, 11, 11, 11, 11, 11, 11]):
    sm.column_dimensions[col].width = w
sm["B1"] = '="SUMMARY - TO DO LIST "&UPPER(Topik)'
sm["B1"].font = font(bold=True, size=18, color=NAVY)
sm["B2"] = '="Area: "&Setting!$D$5&"   |   Periode: "&Setting!$D$6&"   |   Update: "&TEXT(TODAY(),"dd-mmm-yyyy")'
sm["B2"].font = font(italic=True, color="595959")

R = f"Input!$E${FIRST}:$E${LAST}"
STS = f"Input!$J${FIRST}:$J${LAST}"
KET = f"Input!$M${FIRST}:$M${LAST}"
kpis = [("TOTAL ITEM", f'=COUNTA({R})', "0", NAVY),
        ("OPEN", f'=COUNTIFS({STS},"Open")', "0", "2E75B6"),
        ("ON PROGRESS", f'=COUNTIFS({STS},"On Progress")', "0", "BF8F00"),
        ("COMPLETE", f'=COUNTIFS({STS},"Complete")', "0", "548235"),
        ("OVERDUE", f'=COUNTIFS({KET},"Overdue")', "0", "C00000"),
        ("% COMPLETE", f'=IFERROR(COUNTIFS({STS},"Complete")/(COUNTA({R})-COUNTIFS({STS},"Cancel")),0)', "0%", "375623"),
        ("ON-TIME RATE", f'=IFERROR(COUNTIFS({KET},"On Time")/(COUNTIFS({KET},"On Time")+COUNTIFS({KET},"Late")),0)', "0%", "7030A0")]
kcols = ["B", "C", "E", "G", "J", "L", "N"]
spans = {"B": "B", "C": "D", "E": "F", "G": "H", "J": "K", "L": "M", "N": "O"}
for (lab, f_, nf, colr), col in zip(kpis, kcols):
    end = spans[col]
    sm[f"{col}4"] = lab; sm.merge_cells(f"{col}4:{end}4")
    sm[f"{col}5"] = f_; sm.merge_cells(f"{col}5:{end}5")
    sm[f"{col}4"].font = font(bold=True, size=9, color=WHITE); sm[f"{col}4"].alignment = CEN
    sm[f"{col}5"].font = font(bold=True, size=24, color=colr); sm[f"{col}5"].alignment = CEN
    sm[f"{col}5"].number_format = nf
    from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
    for cc in range(ci(col), ci(end) + 1):
        sm.cell(row=4, column=cc).fill = fill(colr)
        sm.cell(row=5, column=cc).fill = fill("F7F9FC")
        for rr in (4, 5): sm.cell(row=rr, column=cc).border = B
sm.row_dimensions[4].height = 22; sm.row_dimensions[5].height = 46

def group_table(top, leftcol, title, keycol_input, setting_col):
    from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl
    c0 = ci(leftcol)
    t = sm.cell(row=top, column=c0, value=title); t.font = font(bold=True, size=12, color=NAVY)
    heads = ["Item", "Total", "Open", "On Progress", "Complete", "Overdue", "% Complete"]
    for k, h in enumerate(heads):
        hdr(sm, top + 1, c0 + k, h, color=NAVY, fc=WHITE)
    K = f"Input!${keycol_input}${FIRST}:${keycol_input}${LAST}"
    for i in range(ML_N):
        r = top + 2 + i
        L = gl(c0); cells = [gl(c0 + k) for k in range(7)]
        sm[f"{L}{r}"] = f'=IF(Setting!${setting_col}${ML_ROW+i}="","",Setting!${setting_col}${ML_ROW+i})'
        key = f"{L}{r}"
        sm[f"{cells[1]}{r}"] = f'=IF({key}="","",COUNTIFS({K},{key},{R},"<>"))'
        sm[f"{cells[2]}{r}"] = f'=IF({key}="","",COUNTIFS({K},{key},{STS},"Open"))'
        sm[f"{cells[3]}{r}"] = f'=IF({key}="","",COUNTIFS({K},{key},{STS},"On Progress"))'
        sm[f"{cells[4]}{r}"] = f'=IF({key}="","",COUNTIFS({K},{key},{STS},"Complete"))'
        sm[f"{cells[5]}{r}"] = f'=IF({key}="","",COUNTIFS({K},{key},{KET},"Overdue"))'
        sm[f"{cells[6]}{r}"] = (f'=IF({key}="","",IFERROR({cells[4]}{r}/({cells[1]}{r}'
                                f'-COUNTIFS({K},{key},{STS},"Cancel")),0))')
        for k in range(7):
            c = sm.cell(row=r, column=c0 + k); c.border = B; c.font = font()
            c.alignment = LEFT if k == 0 else CEN
            c.fill = fill(WHITE if i % 2 == 0 else "F7F9FC")
        sm[f"{cells[6]}{r}"].number_format = "0%"
    # total row
    r = top + 2 + ML_N
    cells = [gl(c0 + k) for k in range(7)]
    sm[f"{cells[0]}{r}"] = "TOTAL"
    for k in range(1, 6):
        sm[f"{cells[k]}{r}"] = f"=SUM({cells[k]}{top+2}:{cells[k]}{r-1})"
    sm[f"{cells[6]}{r}"] = (f'=IFERROR({cells[4]}{r}/({cells[1]}{r}'
                            f'-SUMPRODUCT(COUNTIFS({K},{cells[0]}{top+2}:{cells[0]}{r-1},{STS},"Cancel"))),0)')
    sm[f"{cells[6]}{r}"].number_format = "0%"
    for k in range(7):
        c = sm.cell(row=r, column=c0 + k); c.border = B; c.font = font(bold=True); c.fill = fill(HEAD)
        c.alignment = LEFT if k == 0 else CEN
    sm.conditional_formatting.add(f"{cells[6]}{top+2}:{cells[6]}{r-1}",
        DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="70AD47"))
    sm.conditional_formatting.add(f"{cells[5]}{top+2}:{cells[5]}{r-1}",
        CellIsRule(operator="greaterThan", formula=["0"], fill=fill("FFC7CE"), font=Font(name=F, bold=True, color="9C0006")))
    return top + 1, r  # header row, total row

T1 = 7
h1, t1 = group_table(T1, "B", "REKAP PER NAMA LINE / AREA", "C", "B")
h2, t2 = group_table(T1, "J", "REKAP PER PIC SECTION", "G", "D")
T2 = t1 + 3
h3, t3 = group_table(T2, "B", "REKAP PER KATEGORI", "D", "F")

# monthly trend
from openpyxl.utils import get_column_letter as gl
sm.cell(row=T2, column=10, value='="TREN BULANAN "&Setting!$D$7').font = font(bold=True, size=12, color=NAVY)
mh = ["Bulan", "Temuan", "Selesai", "Kumulatif Temuan", "Kumulatif Selesai", "Sisa Open"]
for k, h in enumerate(mh):
    hdr(sm, T2 + 1, 10 + k, h, color=NAVY, fc=WHITE)
BD = f"Input!$B${FIRST}:$B${LAST}"; ID = f"Input!$I${FIRST}:$I${LAST}"
for m in range(12):
    r = T2 + 2 + m
    sm.cell(row=r, column=10, value=f"=DATE(Setting!$D$7,{m+1},1)").number_format = "mmm-yy"
    sm.cell(row=r, column=11, value=f'=COUNTIFS({BD},">="&J{r},{BD},"<"&EDATE(J{r},1),{R},"<>")')
    sm.cell(row=r, column=12, value=f'=COUNTIFS({ID},">="&J{r},{ID},"<"&EDATE(J{r},1),{STS},"Complete")')
    sm.cell(row=r, column=13, value=f"=SUM($K${T2+2}:K{r})")
    sm.cell(row=r, column=14, value=f"=SUM($L${T2+2}:L{r})")
    sm.cell(row=r, column=15, value=f"=M{r}-N{r}")
    for k in range(6):
        c = sm.cell(row=r, column=10 + k); c.border = B; c.font = font(); c.alignment = CEN
        c.fill = fill(WHITE if m % 2 == 0 else "F7F9FC")
r = T2 + 14
sm.cell(row=r, column=10, value="TOTAL")
sm.cell(row=r, column=11, value=f"=SUM(K{T2+2}:K{r-1})"); sm.cell(row=r, column=12, value=f"=SUM(L{T2+2}:L{r-1})")
for k in range(6):
    c = sm.cell(row=r, column=10 + k); c.border = B; c.font = font(bold=True); c.fill = fill(HEAD); c.alignment = CEN

# status distribution (helper for doughnut)
SD = T2 + 17
sm.cell(row=SD, column=10, value="DISTRIBUSI STATUS").font = font(bold=True, size=12, color=NAVY)
hdr(sm, SD + 1, 10, "Status", color=NAVY, fc=WHITE); hdr(sm, SD + 1, 11, "Jumlah", color=NAVY, fc=WHITE)
hdr(sm, SD + 1, 12, "%", color=NAVY, fc=WHITE)
for i, s in enumerate(statuses):
    rr = SD + 2 + i
    sm.cell(row=rr, column=10, value=f"=Setting!$B${SROW+i}")
    sm.cell(row=rr, column=11, value=f'=COUNTIFS({STS},J{rr})')
    sm.cell(row=rr, column=12, value=f'=IFERROR(K{rr}/SUM($K${SD+2}:$K${SD+5}),0)').number_format = "0%"
    for k in range(3):
        c = sm.cell(row=rr, column=10 + k); c.border = B; c.font = font(); c.alignment = CEN

# ---- charts ----
CH = SD + 8
sm.cell(row=CH, column=2, value="GRAFIK").font = font(bold=True, size=14, color=NAVY)
def style_bar(ch, title):
    ch.title = title; ch.roundedCorners = False
    ch.legend.position = "b"; ch.legend.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.y_axis.majorGridlines = None
    ch.height = 8.5; ch.width = 17
c1 = BarChart(); c1.type = "col"; c1.grouping = "stacked"; c1.overlap = 100
data = Reference(sm, min_col=4, max_col=6, min_row=h1, max_row=h1 + ML_N)
cats_ = Reference(sm, min_col=2, min_row=h1 + 1, max_row=h1 + ML_N)
c1.add_data(data, titles_from_data=True); c1.set_categories(cats_)
style_bar(c1, "Status per Nama Line")
for s, colr in zip(c1.series, ["5B9BD5", "FFC000", "70AD47"]):
    s.graphicalProperties.solidFill = colr; s.graphicalProperties.line.noFill = True
c1.gapWidth = 60
sm.add_chart(c1, f"B{CH+1}")

c2 = BarChart(); c2.type = "col"
data = Reference(sm, min_col=11, max_col=12, min_row=T2 + 1, max_row=T2 + 13)
cats_ = Reference(sm, min_col=10, min_row=T2 + 2, max_row=T2 + 13)
c2.add_data(data, titles_from_data=True); c2.set_categories(cats_)
style_bar(c2, "Temuan vs Selesai per Bulan")
for s, colr in zip(c2.series, ["1F3864", "70AD47"]):
    s.graphicalProperties.solidFill = colr; s.graphicalProperties.line.noFill = True
c2.x_axis.number_format = "mmm"; c2.gapWidth = 80
sm.add_chart(c2, f"J{CH+1}")

c3 = DoughnutChart(); c3.roundedCorners = False
data = Reference(sm, min_col=11, min_row=SD + 1, max_row=SD + 5)
cats_ = Reference(sm, min_col=10, min_row=SD + 2, max_row=SD + 5)
c3.add_data(data, titles_from_data=True); c3.set_categories(cats_)
c3.title = "Distribusi Status"; c3.legend.position = "r"; c3.legend.overlay = False
c3.holeSize = 55; c3.height = 8.5; c3.width = 17
from openpyxl.chart.series import DataPoint
for idx, colr in enumerate(["5B9BD5", "FFC000", "70AD47", "A5A5A5"]):
    pt = DataPoint(idx=idx); pt.graphicalProperties.solidFill = colr; pt.graphicalProperties.line.solidFill = "FFFFFF"
    c3.series[0].dPt.append(pt)
c3.dataLabels = DataLabelList(); c3.dataLabels.showPercent = True
c3.dataLabels.showVal = False; c3.dataLabels.showCatName = False; c3.dataLabels.showSerName = False
c3.dataLabels.showLeaderLines = False
sm.add_chart(c3, f"B{CH+19}")

c4 = BarChart(); c4.type = "bar"; c4.grouping = "stacked"; c4.overlap = 100
data = Reference(sm, min_col=12, max_col=14, min_row=h2, max_row=h2 + ML_N)
cats_ = Reference(sm, min_col=10, min_row=h2 + 1, max_row=h2 + ML_N)
c4.add_data(data, titles_from_data=True); c4.set_categories(cats_)
style_bar(c4, "Status per PIC Section")
for s, colr in zip(c4.series, ["5B9BD5", "FFC000", "70AD47"]):
    s.graphicalProperties.solidFill = colr; s.graphicalProperties.line.noFill = True
c4.x_axis.scaling.orientation = "maxMin"; c4.gapWidth = 50
sm.add_chart(c4, f"J{CH+19}")

sm.page_setup.orientation = "landscape"; sm.page_setup.paperSize = sm.PAPERSIZE_A4
sm.page_setup.fitToWidth = 1; sm.page_setup.fitToHeight = 0
sm.sheet_properties.pageSetUpPr.fitToPage = True

# tab colors and order
st.sheet_properties.tabColor = "7F7F7F"; ip.sheet_properties.tabColor = "FFC000"
td.sheet_properties.tabColor = "C00000"; sm.sheet_properties.tabColor = "1F3864"
wb.move_sheet("Summary", offset=-3)  # Summary, Setting, Input, To Do List
wb._sheets = [wb["Setting"], wb["Input"], wb["To Do List"], wb["Summary"]]
wb.active = 1
import os; os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print("saved")
