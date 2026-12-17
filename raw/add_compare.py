# Post-process v2: link column in sheet 3, new sheet "1b. Perbandingan Metrik" (brand vs No Code)
import os, re, datetime, statistics, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

BASE = r"C:\Users\Arif Raharjo\Documents\MAGANG\12 Desember"
SRC = os.path.join(BASE, "Top Video Kalodata - Kompetitor vs No Code (12 Des 2026) v2 (analisis video).xlsx")
OUT = os.path.join(BASE, "Top Video Kalodata - Kompetitor vs No Code (12 Des 2026) v3.xlsx")
wb = openpyxl.load_workbook(SRC)
HFILL = PatternFill("solid", fgColor="1F3864"); HFONT = Font(bold=True, color="FFFFFF"); NCFILL = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF"); BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

ws2 = wb["2. Top 10 Video per Brand"]; last = ws2.max_row
while ws2.cell(row=last, column=1).value is None: last -= 1

# ---- 1) link video in sheet 3 (match rows by order; same order as sheet 2) ----
ws3 = wb["3. Analisis Kenapa Trend"]
for col, title, src_col in ((15, "Link video TikTok", 29), (16, "Link Kalodata", 30)):
    h = ws3.cell(row=1, column=col, value=title); h.fill = HFILL; h.font = HFONT; h.border = BORDER; h.alignment = Alignment(wrap_text=True, vertical="center")
    ws3.column_dimensions[get_column_letter(col)].width = 30
    for r in range(2, ws3.max_row + 1):
        if ws3.cell(row=r, column=1).value is None: continue
        url = ws2.cell(row=r, column=src_col).value
        c = ws3.cell(row=r, column=col, value=url); c.hyperlink = url; c.style = "Hyperlink"; c.border = BORDER; c.alignment = WRAP
ws3.auto_filter.ref = f"A1:P{ws3.max_row}"
# hyperlinks in sheet 2 & 5 too
for r in range(2, last + 1):
    for col in (29, 30):
        c = ws2.cell(row=r, column=col)
        if c.value: c.hyperlink = c.value; c.style = "Hyperlink"
ws5 = wb["5. Analisis Hook & Visual"]
for r in range(3, ws5.max_row + 1):
    c = ws5.cell(row=r, column=24)
    if c.value: c.hyperlink = c.value; c.style = "Hyperlink"

# ---- publish date stats (python; dates in sheet 2 are text) ----
REF = datetime.date(2026, 12, 11)
def pdate(s):
    s = str(s or "").strip()
    for f in ("%b %d, %Y", "%m/%d/%Y"):
        try: return datetime.datetime.strptime(s, f).date()
        except: pass
    return None
pub = {}
for r in range(2, last + 1):
    b = ws2.cell(row=r, column=1).value; d = pdate(ws2.cell(row=r, column=10).value)
    if d:
        ws2.cell(row=r, column=10, value=d).number_format = "dd mmm yyyy"   # store as real date
        pub.setdefault(b, []).append(d)

# ---- 2) comparison sheet ----
ws = wb.create_sheet("1b. Perbandingan Metrik", 2)
ws.append(["Perbandingan metrik top video: kompetitor vs No Code (Kalodata, 12 Nov - 11 Des 2026)"]); ws["A1"].font = Font(bold=True, size=14)
ws.append(["Semua angka dihitung dengan rumus dari sheet '2. Top 10 Video per Brand' (kecuali publish date). Rata-rata = rata-rata per video. Kolom H = rata-rata 3 brand besar (NVM, Joybasic, MyBasic); kolom I = No Code dibanding kolom H."])
ws.append([])
brands = ["No Void Minds", "Joybasic", "MyBasic", "Cottonink", "Erigo", "No Code"]
hdr = ["Metrik"] + brands + ["Rata-rata 3 brand besar", "No Code vs 3 brand besar", "Cara baca"]
for j, c in enumerate(hdr, 1):
    x = ws.cell(row=4, column=j, value=c); x.fill = HFILL; x.font = HFONT; x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BORDER
for j, w in enumerate([34, 14, 14, 14, 13, 12, 13, 15, 16, 60], 1): ws.column_dimensions[get_column_letter(j)].width = w
ws.freeze_panes = "B5"
S = "'2. Top 10 Video per Brand'!"
R = lambda c: f"{S}${c}$2:${c}${last}"
A = R("A")
metrics = [
 # name, formula template (use {b}), fmt, compare mode ('ratio' or 'diff'), note
 ("Jumlah video dicatat", f'=COUNTIF({A},"{{b}}")', "0", None, "Top video per brand (Erigo & No Code hanya video yang menghasilkan omzet)."),
 ("Revenue 30h - total top video (Rp)", f'=SUMIF({A},"{{b}}",{R("M")})', "#,##0", "ratio", "Total omzet dari video-video teratas."),
 ("Revenue 30h - rata-rata per video (Rp)", f'=AVERAGEIF({A},"{{b}}",{R("M")})', "#,##0", "ratio", "Omzet rata-rata 1 video teratas."),
 ("Revenue Growth Rate - median", f'=IFERROR(MEDIAN(IF(({A}="{{b}}")*ISNUMBER({R("O")}),{R("O")})),"-")', "0%", "diff", "Omzet/hari 7 hari terakhir vs 23 hari sebelumnya. Negatif = video melambat; positif = sedang naik."),
 ("Revenue Growth Rate - video yang naik (>0)", f'=COUNTIFS({A},"{{b}}",{R("O")},">0")', "0", None, "Jumlah video yang omzetnya sedang naik."),
 ("Market Share - total top video", f'=SUMIF({A},"{{b}}",{R("M")})/INDEX({R("P")},MATCH("{{b}}",{A},0))', "0.0%", "diff", "Porsi omzet toko yang disumbang top video."),
 ("Market Share - video terbesar", f'=MAXIFS({R("Q")},{A},"{{b}}")', "0.0%", "diff", "Porsi omzet toko dari 1 video terlaris."),
 ("Item Sold - total top video", f'=SUMIF({A},"{{b}}",{R("L")})', "#,##0", "ratio", ""),
 ("Item Sold - rata-rata per video", f'=AVERAGEIF({A},"{{b}}",{R("L")})', "#,##0", "ratio", ""),
 ("Avg Unit Price - rata-rata (Rp)", f'=SUMIF({A},"{{b}}",{R("M")})/SUMIF({A},"{{b}}",{R("L")})', "#,##0", "ratio", "Omzet / item terjual di top video."),
 ("Views 30h - median per video", f'=MEDIAN(IF({A}="{{b}}",{R("K")}))', "#,##0", "ratio", "Jangkauan video."),
 ("Item / 1rb views (konversi)", f'=SUMIF({A},"{{b}}",{R("L")})/SUMIF({A},"{{b}}",{R("K")})*1000', "0.00", "ratio", "Berapa item terjual per 1.000 views."),
 ("Ad Revenue Ratio - rata-rata", f'=AVERAGEIF({A},"{{b}}",{R("S")})', "0%", "diff", "Porsi omzet dari iklan."),
 ("Ad View Ratio - rata-rata", f'=AVERAGEIF({A},"{{b}}",{R("T")})', "0%", "diff", "Porsi views dari iklan ('>90%' dihitung 90%)."),
 ("Ad Spend 30h - total (Rp)", f'=SUMIF({A},"{{b}}",{R("U")})', "#,##0", "ratio", "Total biaya iklan top video."),
 ("Ad Spend 30h - rata-rata per video diiklankan (Rp)", f'=IFERROR(AVERAGEIFS({R("U")},{A},"{{b}}",{R("V")},">0"),0)', "#,##0", "ratio", ""),
 ("Ad ROAS - rata-rata (video diiklankan)", f'=IFERROR(AVERAGEIFS({R("V")},{A},"{{b}}",{R("V")},">0"),"-")', "0.00", "diff", "Omzet iklan / biaya iklan. No Code tinggi tapi dari iklan Rp4-57rb (sampel kecil)."),
 ("Video diiklankan (ROAS>0)", f'=COUNTIFS({A},"{{b}}",{R("V")},">0")/COUNTIF({A},"{{b}}")', "0%", "diff", ""),
]
# python-computed values for median/max metrics
vals_py = {}
for rr in range(2, last + 1):
    b = ws2.cell(row=rr, column=1).value; M = ws2.cell(row=rr, column=13).value; N = ws2.cell(row=rr, column=14).value
    P = ws2.cell(row=rr, column=16).value; K = ws2.cell(row=rr, column=11).value
    g = (N/7)/((M-N)/23)-1 if (M is not None and N is not None and M-N > 0) else None
    d = vals_py.setdefault(b, {"g": [], "v": [], "q": []})
    if g is not None: d["g"].append(g)
    if K: d["v"].append(K)
    if M and P: d["q"].append(M/P)
PY = {"Revenue Growth Rate - median": lambda b: statistics.median(vals_py[b]["g"]) if vals_py[b]["g"] else "-",
      "Market Share - video terbesar": lambda b: max(vals_py[b]["q"]),
      "Views 30h - median per video": lambda b: statistics.median(vals_py[b]["v"])}
r = 5
for name, tpl, fmt, mode, note in metrics:
    ws.cell(row=r, column=1, value=name).border = BORDER
    for j, b in enumerate(brands, 2):
        c = ws.cell(row=r, column=j, value=PY[name](b) if name in PY else tpl.replace("{b}", b)); c.number_format = fmt; c.border = BORDER
    c = ws.cell(row=r, column=8, value=f'=IFERROR(AVERAGE(B{r}:D{r}),"-")'); c.number_format = fmt; c.border = BORDER
    if mode == "ratio":
        c = ws.cell(row=r, column=9, value=f'=IFERROR(G{r}/H{r},"-")'); c.number_format = '0.00%" dari kompetitor"' if False else "0.000%"
    elif mode == "diff":
        c = ws.cell(row=r, column=9, value=f'=IFERROR(G{r}-H{r},"-")'); c.number_format = "+0.00;-0.00" if fmt == "0.00" else "+0%;-0%;0%"
    else:
        c = ws.cell(row=r, column=9, value="")
    c.border = BORDER
    ws.cell(row=r, column=10, value=note).alignment = WRAP
    for j in range(1, 11): ws.cell(row=r, column=7 if False else 7).fill = NCFILL
    r += 1
# publish date rows (python)
def stat(b, fn):
    d = pub.get(b, []); return fn(d) if d else None
pubrows = [
 ("Publish Date - video terlama", lambda d: min(d), "dd mmm yyyy"),
 ("Publish Date - video terbaru", lambda d: max(d), "dd mmm yyyy"),
 ("Umur video median (hari, per 11 Des)", lambda d: statistics.median([(REF - x).days for x in d]), "0"),
 ("Video diposting dalam 30 hari terakhir", lambda d: sum(1 for x in d if (REF - x).days <= 30) / len(d), "0%"),
]
for name, fn, fmt in pubrows:
    ws.cell(row=r, column=1, value=name).border = BORDER
    vals = []
    for j, b in enumerate(brands, 2):
        v = stat(b, fn); vals.append(v)
        c = ws.cell(row=r, column=j, value=v); c.number_format = fmt; c.border = BORDER
    if fmt in ("0", "0%"):
        c = ws.cell(row=r, column=8, value=f"=AVERAGE(B{r}:D{r})"); c.number_format = fmt; c.border = BORDER
    ws.cell(row=r, column=10, value="Video kompetitor yang laku banyak yang sudah berumur berbulan-bulan (evergreen + terus diiklankan); semua video No Code baru." if "median" in name else "").alignment = WRAP
    r += 1
for rr in range(5, r): ws.cell(row=rr, column=7).fill = NCFILL
ws.cell(row=4, column=7).fill = PatternFill("solid", fgColor="BF8F00")
ws.cell(row=r + 1, column=1, value="Catatan: kolom I untuk metrik nominal = No Code sebagai persentase dari rata-rata 3 brand besar (mis. 0,1% artinya 1/1000); untuk metrik rasio = selisih poin.").alignment = WRAP
ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=10)

order = ["0. Periode & Metode", "1. Ringkasan per Brand", "1b. Perbandingan Metrik", "2. Top 10 Video per Brand", "3. Analisis Kenapa Trend",
         "4. No Code vs Kompetitor", "5. Analisis Hook & Visual", "6. Checklist Pemicu Beli", "7. Kenapa No Code Sepi"]
wb._sheets = [wb[n] for n in order]
wb.save(OUT); print("saved", OUT, last)
