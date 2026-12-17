# Build "Top Video Kalodata - Kompetitor vs No Code (12 Des 2026).xlsx"
import json, re, statistics, os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = r"C:\Users\Arif Raharjo\Documents\MAGANG"
RAW = os.path.join(BASE, "12 Desember", "raw")
OUT = os.environ.get("OUT_XLSX", os.path.join(BASE, "12 Desember", "Top Video Kalodata - Kompetitor vs No Code (12 Des 2026).xlsx"))
SHOPLIST = os.environ.get("SHOPLIST", "shop_lists.txt")
KAOS = SHOPLIST != "shop_lists.txt"

def num(s):
    if s is None: return None
    s = str(s).strip().replace("Rp", "").replace(",", "")
    if s in ("", "-", "Loading..."): return None
    if s.startswith(">"): s = s[1:]
    pct = s.endswith("%")
    if pct: return float(s[:-1]) / 100
    mult = 1
    if s[-1:] in "kmb":
        mult = {"k": 1e3, "m": 1e6, "b": 1e9}[s[-1]]; s = s[:-1]
    try: return float(s) * mult
    except: return None

# ---------- shop lists ----------
lists, shop_core, cur = {}, {}, None
for line in open(os.path.join(RAW, SHOPLIST), encoding="utf-8"):
    line = line.rstrip("\n")
    if line.startswith("## "):
        cur = line[3:].split(" (")[0].strip(); continue
    if not line or line.startswith("#"): continue
    if cur == "SHOP CORE":
        p = line.split("|"); shop_core[p[0]] = [num(x) for x in p[1:]]; continue
    p = line.split("\t")
    lists.setdefault(cur, []).append({"id": p[0], "rev": num(p[1]), "views": num(p[2]), "item": num(p[3]), "pub": p[4] if len(p) > 4 else ""})
# brand key mapping
brand_of = {}
for b, rows in lists.items():
    bn = "Joybasic" if b.startswith("Joybasic") else b
    for i, r in enumerate(rows, 1): brand_of[r["id"]] = (bn, i, r)
brand_rev = {
    "No Void Minds": shop_core["No Void Minds"][0],
    "Joybasic": shop_core["Joybasic joybasic.id"][0] + shop_core["Joybasic Official"][0],
    "MyBasic": shop_core["MyBasic"][0], "No Code": shop_core["No Code"][0],
}
if not KAOS: brand_rev.update({"Cottonink": shop_core["Cottonink"][0], "Erigo": shop_core["Erigo"][0]})

det = {r["id"]: r for r in json.load(open(os.path.join(RAW, "kalodata_video_detail.json"), encoding="utf-8"))}

# ---------- yesterday's TikTok engagement + content format ----------
wb0 = openpyxl.load_workbook(os.path.join(BASE, "11 Desember", "Analisis nocode vs kompetitor detail fixed.xlsx"), data_only=True)
eng = {}
for r in wb0["14. Video Laris Semua Brand"].iter_rows(min_row=2, values_only=True):
    if r[0] and r[-1]:
        m = re.search(r"(\d{19})", str(r[-1]))
        if m: eng[m.group(1)] = {"creator": r[1], "tipe": r[2], "fmt": r[7], "like": r[11], "share": r[12], "save": r[13]}

seller_accounts = {"novoidminds", "joybasic.id", "joybasic.premium", "joybasic.shop", "joybasic.korset", "cottoninkstore", "erigo.store", "nocodeofficial"}
seller_operated = {"jhataroo"}  # Kalodata: Seller operated

# ---------- analysis per video (manual, from caption/format/metrics) ----------
NOTE = {
"7714924304000879890": ("Lisensi karakter (Marvel: Doctor Doom) + momen film", "Hook cerita karakter Doctor Doom (rasa penasaran), drop koleksi baru eksklusif LIVE, diposting saat Payday/12.12. Akun brand 416rb followers + iklan besar (Rp120 jt, ROAS 3,6). Omzet 7 hari = 73% dari 30 hari: video ini sedang naik tajam."),
"7703434651481672968": ("Problem-solving bentuk badan (perut)", "Hook langsung ke masalah ('concern soal area perut?') + solusi potongan Formlock. Hampir semua views dari iklan (>90%), ROAS 2,6. Pesan jelas dan relevan untuk banyak orang, jadi bisa di-scale pakai iklan."),
"7689890556427685140": ("Lisensi karakter (Spider-Man) - akun seller operated", "Caption pendek 'Lisensi Resmi Spiderman', 17 detik. Views terbesar (3,49 jt), tetapi 62% organik: karakter populer bikin orang berhenti scroll. Akun kecil (1,8rb followers) yang dikelola seller, jadi brand bisa punya banyak akun jualan."),
"7652675032820337927": ("Lisensi karakter (Disney Cars) + nostalgia", "Hook 'Ka-chow!' (nostalgia film Cars). Video dari Juni masih laku di Desember karena terus diiklankan (ROAS 2,8). Konten evergreen yang terus diberi iklan."),
"7703259641634917652": ("Iklan affiliate tanpa caption (visual produk)", "Affiliate kecil (1,7rb followers) dengan visual produk + iklan (Spark Ads). 7 hari terakhir tanpa iklan dan omzet turun. Bukti followers kreator tidak penting kalau videonya diiklankan."),
"7636289359280426261": ("Problem-solving / percaya diri (potongan pas)", "Akun brand, 100% organik (tanpa iklan) di periode ini, tetapi masih laku 1,29rb item. Video lama (Mei) yang terus muncul di FYP/pencarian karena pesan 'percaya diri dengan kaos yang pas'."),
"7686808250074844436": ("Lisensi karakter (Marvel Spider)", "Koleksi Marvel + ajakan memadukan dengan outfit harian. 82% views dari iklan, ROAS 2,3."),
"7689803929772756231": ("Try-on / OOTD affiliate", "Affiliate 4,5rb followers, caption hanya hashtag. Kekuatannya di visual try-on. 7 hari terakhir hampir tanpa iklan, jadi omzet turun drastis."),
"7671758861178588432": ("Try-on / review affiliate", "Affiliate @deviannn_ (27rb followers; juga top creator MyBasic). Satu kreator mempromosikan beberapa brand kaos sekaligus."),
"7516392862494510392": ("Value / harga terjangkau - kreator besar", "Kreator 1,9 jt followers + hook 'Banyak yang cari kaos ini? ... gamau nguras kantong'. Video tahun 2025 yang masih diiklankan (>90% views iklan)."),
"7702619803848051988": ("Try-on / OOTD (sweater boatneck)", "Affiliate 18rb followers, durasi pendek 15 detik. Engagement tinggi (24,9rb like, 11rb save): penonton menyimpan untuk inspirasi outfit. Lalu di-scale pakai iklan (ROAS 2,7)."),
"7708786878035545352": ("Promo & harga (event sale)", "Affiliate yang juga top creator MyBasic. Hook promo Gajian/Payday. Didorong iklan 74% views."),
"7700288692644056327": ("Review / demo produk (video sudah tidak tersedia)", "Video sudah dihapus/privat, tetapi di 30 hari masih tercatat Rp203 jt dengan 89% views dari iklan. Kemungkinan materi iklan yang sudah dipakai habis."),
"7610437191591791892": ("Produk baru / koleksi (cardigan)", "Akun brand 586rb followers, 14 detik, lagu trending. 67% views organik (3,08 jt). Engagement tinggi (59,5rb like) karena produk visualnya menarik."),
"7712277647182679314": ("Promo & harga (Payday Sale)", "Akun kedua brand (joybasic.premium). Hook 'PAYDAY SALE ALERT!'. Views relatif kecil (467rb) tetapi konversi tinggi (1,2rb item) karena urgensi promo + iklan >90%."),
"7713468420263644434": ("Promo & harga ('2 days before gajian sale')", "Urgensi waktu ('almost over'). 59% omzet 30 hari terjadi di 7 hari terakhir: video promo cepat panas di sekitar tanggal gajian."),
"7618070663466667271": ("Problem-solving bentuk badan (korset)", "Hook 'Perut gemot bukan halangan'. Produk solusi (korset), bukan kaos. Akun brand khusus (joybasic.shop)."),
"7704987264367037697": ("Hiburan / relatable (pasangan, mention teman)", "Pasangan muda memakai kaos putih fitted yang sama, bercanda di depan kamera (15 detik). Produk tidak dijelaskan, tetapi terlihat dipakai sepanjang video. Mudah di-tag ke teman/pasangan (10rb share), lalu diiklankan."),
"7705078823133531444": ("Review / demo produk (unboxing 2-pack)", "@orsonajaa membuka kemasan 2-pack, membentangkan kaos putih & pink ke kamera, menunjukkan tag dan bentuk fitted sambil bicara antusias (46 detik). Hook promo gajian di caption. Hampir organik (iklan Rp3,5 jt)."),
"7707318642974969106": ("Promo & harga (2-pack 'udah dapet 2')", "@orsonajaa lagi dengan hook 'udah dapet 2' (value bundle) + event gajian. Didorong iklan (88% views, ROAS 2,2)."),
"7683199009510411528": ("Promo & harga (bundling beli 2 lebih hemat)", "Kreator 75rb followers; caption 'kaos premium membentuk mengikuti body, beli 2 lebih hemat'. >90% views dari iklan (Rp24 jt, ROAS 2,1)."),
"7682273368736877842": ("Promo & harga (flatlay bundling 3 warna)", "Flatlay tangan menata 3 kaos (merah, putih, coklat) dengan tag di atas kasur; caption 'bundling beli 2 lebih hemat'. Tanpa wajah, tetapi pilihan warna & harga bundle jelas. >90% views dari iklan."),
"7707104422861622548": ("Hiburan / relatable (9 detik)", "Video lucu 9 detik ('temenan se enak ini dibuat pusing'). Views 1,14 jt, 78% organik: hiburan pendek menyebar, produk ikut terlihat."),
"7693148563211078932": ("Try-on / OOTD (fit check cewek)", "Pembuka kaos di hanger + close-up tag Joybasic & stretch kain, lalu try-on full body dengan celana putih, pose 'wiggle'. Konversi tinggi (516 item dari 332rb views)."),
"7706562460949449992": ("Review / demo produk (2-pack)", "@orsonajaa video ketiga untuk produk yang sama: satu kreator diberi 1 produk lalu membuat beberapa video."),
"7671109911132294421": ("Iklan affiliate (caption 'AD')", "Akun Joybasic Official. Kreator 23rb followers, materi khusus iklan; ROAS 1,9."),
"7704160556902567220": ("Promo LIVE (diskon 30% di LIVE)", "Video yang mengarahkan penonton ke LIVE dengan diskon 30%. Video + LIVE saling mendorong."),
"7569237006715325714": ("Problem-solving (korset) - organik", "Akun brand khusus korset, 100% organik. Masih laku setahun setelah posting. Hashtag #bestseller #viral."),
"7657580080796830994": ("Try-on / OOTD cowok - organik", "Kreator kecil (10rb followers) tetapi engagement sangat tinggi (207rb like, 124rb save). 100% organik dan masih laku sejak Juli. Gaya 'outfit cowok' disimpan sebagai referensi."),
"7696367064344218887": ("Review / demo produk (fitted tee piped)", "Kreator 24rb followers mendemokan produk baru; 65% views dari iklan. Hashtag event (#wibgajian)."),
"7707658276699131144": ("Promo & harga (polo heavyweight)", "Kreator yang sama (@anak_kasep1). Satu kreator diberi beberapa produk, semuanya laku."),
"7686500730248711445": ("Promo & harga ('Mending co skrg')", "Sangat pendek (10 detik), hook FOMO 'mending checkout sekarang' + event gajian. Views 1,17 jt, >90% dari iklan."),
"7706942256682405128": ("Hiburan / relatable ('aura cowo greenflag')", "Kreator @orsonajaa (juga top creator Joybasic). Narasi gaya hidup/relatable, durasi 38 detik."),
"7651149455919566088": ("Try-on / OOTD (oversized 200gsm)", "Kreator 32rb followers, menonjolkan kualitas bahan 200gsm. Konversi tinggi (1,55rb item dari 771rb views)."),
"7677632118666677511": ("Try-on / OOTD cowok - organik", "Kreator yang sama dengan video #1 MyBasic (@_vinaaaaaaaaaaaa). Formula sama diulang dan tetap laku tanpa iklan."),
"7670474776418290965": ("Review / demo ('boxynya anti alay') - organik", "Bahasa santai/gaul, 100% organik, engagement tinggi (72,9rb like, 49rb save)."),
"7687472756723551506": ("Try-on / OOTD (long sleeve)", "Kreator @_vinaaaaaaaaaaaa lagi: 3 video di top 10 MyBasic. Brand menemukan 1 kreator yang cocok lalu terus diberi produk."),
"7693468266135801108": ("Review warna produk - organik", "Kreator @deviannn_. Menampilkan pilihan warna, 100% organik."),
"7713239867806747911": ("Produk baru / koleksi CNY (akun brand)", "Akun brand Cottonink, tema Imlek. Views kecil (25,7rb) dan hanya 3 item: harga tinggi (~Rp400rb+) membuat konversi rendah."),
"7705034882459766022": ("Try-on / OOTD holiday", "Affiliate 50rb followers, hanya 3,8rb views, diiklankan kecil (Rp252rb, ROAS 3,3)."),
"7692511554029358337": ("Try-on OOTD kantor", "Affiliate 55rb followers, outfit kantor. Omzet kecil."),
"7708965814510128402": ("Review koleksi Archipelago", "Review panjang (51 detik), organik. Omzet ~Rp1 jt."),
"7707641982264364309": ("Try-on (info BB/TB)", "Caption hanya 'Bb/tb 75/157': membantu penonton memilih ukuran. Views 29rb, 4 item."),
"7707077710916357394": ("Hiburan (lyrics) - views tinggi, jualan rendah", "219rb views tetapi hanya 3 item: konten tidak fokus ke produk (#lyrics). Contoh views banyak yang tidak jadi penjualan."),
"7710235313221750036": ("Review set satin", "Omzet kecil, organik."),
"7707516412130282760": ("Try-on (video sudah tidak tersedia)", "Video sudah dihapus. 1 item terjual."),
"7694906887027952914": ("Hiburan / estetik", "569 views, 1 item."),
"7717121190241832210": ("Persiapan outfit CNY", "511 views, 1 item."),
"7626730305734429973": ("Lifestyle (bundle skincare, bukan pakaian)", "Satu-satunya video Erigo yang menghasilkan omzet, dan produknya bundle KAHF (bukan kaos). Erigo praktis tidak berjualan kaos via video di TikTok Shop."),
"7715593612393712916": ("Review / rekomendasi ('wajib stock')", "Affiliate @kanzoutfit (10,7rb followers). Kalimat rekomendasi personal 'wajib stock'. Hanya 97 views, iklan Rp3,8rb: masih tahap uji coba."),
"7715745669943741716": ("Try-on (oversized steel blue)", "Affiliate kecil (2,5rb followers), organik, 85 views, 1 item."),
"7717559250108697862": ("Review basic putih ('minimal punya 1')", "@kanzoutfit lagi. Iklan sangat kecil (Rp7,7rb) tetapi ROAS 12,5: materi ini layak di-scale."),
"7711378230539734292": ("Iklan tanpa caption (video sudah tidak tersedia)", "35 views, 1 item dari iklan Rp4rb (ROAS 20)."),
"7714926114270874901": ("Value / harga ('100 ribuan tapi keliatan mahal')", "Kreator 30rb followers dengan hook harga yang kuat, tetapi tanpa iklan dan hanya 336 views."),
"7716753289051753746": ("Try-on singkat tanpa caption", "65 views, 1 item."),
"7714916822612593938": ("Review fitur ('anti kusut, nyaman')", "Views terbanyak No Code (2,55rb) karena diiklankan (80% views iklan), tetapi baru 1 item; ROAS 1,3."),
}

# ---------- styles ----------
HFILL = PatternFill("solid", fgColor="1F3864"); HFONT = Font(bold=True, color="FFFFFF")
NCFILL = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF"); BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

def header(ws, row, cols, widths=None):
    for j, c in enumerate(cols, 1):
        x = ws.cell(row=row, column=j, value=c); x.fill = HFILL; x.font = HFONT; x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BORDER
    if widths:
        for j, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1)

wb = openpyxl.Workbook()

# ===== Sheet 0: Periode & Metode =====
ws = wb.active; ws.title = "0. Periode & Metode"
rows = [
 ["Top Video & Affiliate per Brand - Data Kalodata"],
 ["Diambil 12 Des 2026 dari website Kalodata (login akun user, dibuka langsung di Chrome laptop user; tanpa API Kalodata). Angka Kalodata = estimasi pihak ketiga."],
 [],
 ["Item", "Keterangan"],
 ["Periode utama", "Last 30 Days = 12 Nov - 11 Des 2026 (sesuai pilihan tanggal di Kalodata)"],
 ["Periode pembanding", "Last 7 Days = 5 - 11 Des 2026 (dipakai untuk menghitung growth)"],
 ["Pemilihan top 10", "Halaman toko > tab Video & Ad > urut omzet tertinggi, Last 30 Days. Mencakup video akun brand sendiri + affiliate (kolom 'Tipe akun')."],
 ["Joybasic", "Punya 2 toko (joybasic.id + Joybasic Official). Top 10 gabungan kedua toko; omzet toko = gabungan keduanya."],
 ["FILTER KAOS", "Hanya video yang produknya kaos (kategori Kalodata Women's T-shirts + Men's T-shirts), supaya setara dengan produk No Code. Omzet toko & market share juga dihitung dari omzet kategori kaos saja. Sweater, cardigan, korset, celana, blouse dll tidak dipakai."] if KAOS else ["",""],
 ["Cottonink & Erigo", "Tidak dimasukkan: dalam 30 hari tidak ada video kaos yang menghasilkan omzet (Cottonink Rp0 penjualan kaos; Erigo Rp4,8 jt kaos tetapi bukan dari video)."] if KAOS else ["",""],
 ["Erigo", "Hanya 1 video yang menghasilkan omzet dalam 30 hari (9 lainnya Rp0), jadi hanya 1 yang dicatat."] if not KAOS else ["",""],
 ["No Code", "17 video tercatat; hanya 7 yang menghasilkan omzet, jadi 7 itu yang dicatat."],
 [],
 ["DEFINISI KOLOM", ""],
 ["Revenue / Omzet 30 hari", "Langsung dari Kalodata (halaman detail video, Last 30 Days)."],
 ["Revenue Growth Rate", "DIHITUNG (Kalodata tidak menyediakan growth per video). = (omzet per hari 7 hari terakhir) / (omzet per hari 23 hari sebelumnya) - 1. Positif = video sedang naik; -100% = tidak ada penjualan 7 hari terakhir. Kosong = tidak ada penjualan di 23 hari sebelumnya (video baru), jadi growth tidak bisa dihitung."],
 ["Market Share", "DIHITUNG. = omzet video 30 hari / omzet toko (brand) 30 hari di TikTok Shop. Artinya: berapa persen omzet brand disumbang video ini."],
 ["Item Sold", "Langsung dari Kalodata."],
 ["Avg Unit Price", "DIHITUNG = omzet / item terjual."],
 ["Ad Revenue Ratio", "Kalodata: porsi omzet video yang datang dari views berbayar (iklan)."],
 ["Ad View Ratio", "Kalodata: porsi views yang datang dari iklan. Kalodata menulis '>90%' (dicatat 90%)."],
 ["Ad Spend", "Kalodata: estimasi biaya iklan video selama periode."],
 ["Ad ROAS", "Kalodata: omzet dari iklan / ad spend. 0 = tidak diiklankan di periode itu."],
 ["Publish Date", "Tanggal posting video (Kalodata)."],
 ["Like / Share / Save", "Dari halaman TikTok publik (diambil 11 Des 2026, sheet 14 file 11 Desember). Kosong = video tidak terbaca/sudah dihapus."],
 [],
 ["FILE PENDUKUNG", "raw/shop_lists.txt (daftar top 10 per toko), raw/kalodata_video_detail.json (data mentah per video), raw/build_excel.py (skrip penyusun Excel)."],
]
for r in rows: ws.append(r)
ws["A1"].font = Font(bold=True, size=14)
for c in ("A4", "B4", "A12"): ws[c].font = Font(bold=True)
ws.column_dimensions["A"].width = 26; ws.column_dimensions["B"].width = 120
for row in ws.iter_rows(min_row=4):
    for c in row: c.alignment = WRAP

# ===== Sheet 2: Top 10 video =====
ws2 = wb.create_sheet("2. Top 10 Video per Brand")
cols = ["Brand", "Rank", "Kreator", "Tipe akun", "Followers kreator", "Format konten / angle", "Caption (dipotong)", "Produk", "Durasi (dtk)", "Publish Date",
        "Views 30h", "Item Sold 30h", "Revenue 30h (Rp)", "Revenue 7h (Rp)", "Revenue Growth Rate", "Omzet toko 30h (Rp)", "Market Share", "Avg Unit Price (Rp)",
        "Ad Revenue Ratio", "Ad View Ratio", "Ad Spend 30h (Rp)", "Ad ROAS 30h", "Masa iklan (hari)", "Like (TikTok)", "Share (TikTok)", "Save (TikTok)",
        "Item / 1rb views", "Musik", "Link video TikTok", "Link Kalodata"]
header(ws2, 1, cols, [13, 6, 20, 15, 11, 30, 45, 35, 8, 12, 11, 9, 14, 13, 11, 15, 10, 12, 10, 10, 13, 8, 9, 10, 10, 10, 9, 22, 22, 22])
order = ["No Void Minds", "Joybasic", "MyBasic", "No Code"] if KAOS else ["No Void Minds", "Joybasic", "MyBasic", "Cottonink", "Erigo", "No Code"]
recs = []
for bn in order:
    for key, rows_ in lists.items():
        kb = "Joybasic" if key.startswith("Joybasic") else key
        if kb != bn: continue
        for i, li in enumerate(rows_, 1):
            d = det.get(li["id"], {}); m = d.get("m", {}); a = d.get("d7", {}); b = d.get("d30", {})
            e = eng.get(li["id"], {})
            creator = m.get("creator") or (str(e.get("creator") or "").lstrip("@") or None)
            if creator and "tidak terbaca" in creator: creator = None
            if creator in seller_accounts: tipe = "Akun brand (Seller)"
            elif creator in seller_operated: tipe = "Seller operated"
            elif creator: tipe = "Affiliate"
            else: tipe = "Affiliate*" if li["id"] in ("7711378230539734292",) else "Tidak terbaca"
            dur = num((m.get("dur") or "").replace("s", "")) if m.get("dur") and "m" not in m.get("dur") else None
            pubv = m.get("pub") or li["pub"]
            rev30 = num(b.get("rev")); rev7 = num(a.get("rev")) if a.get("roas") != "Loading..." else None
            recs.append(dict(brand=bn, rank=i, creator=("@" + creator) if creator else "(video sudah tidak tersedia)", tipe=tipe, fol=num(m.get("fol")),
                fmt=NOTE.get(li["id"], ("", ""))[0], cap=m.get("cap") or "", prod=m.get("prod") or "", dur=dur, pub=pubv,
                views=num(b.get("views")), item=num(b.get("item")), rev30=rev30, rev7=rev7, shoprev=brand_rev[bn],
                arr=num(b.get("arr")), avr=num(b.get("avr")), spend=num(b.get("spend")), roas=num(b.get("roas")), adp=num((m.get("adp") or "").replace(" Days", "")),
                like=e.get("like"), share=e.get("share"), save=e.get("save"), music=m.get("music") or "",
                link=f"https://www.tiktok.com/@{creator or 'i'}/video/{li['id']}" if creator else f"https://www.tiktok.com/video/{li['id']}",
                kal=f"https://www.kalodata.com/video/detail?id={li['id']}", id=li["id"], why=NOTE.get(li["id"], ("", ""))[1]))
r0 = 2
for k, rc in enumerate(recs):
    r = r0 + k
    vals = [rc["brand"], rc["rank"], rc["creator"], rc["tipe"], rc["fol"], rc["fmt"], rc["cap"], rc["prod"], rc["dur"], rc["pub"],
            rc["views"], rc["item"], rc["rev30"], rc["rev7"], None, rc["shoprev"], None, None, rc["arr"], rc["avr"], rc["spend"], rc["roas"], rc["adp"],
            rc["like"], rc["share"], rc["save"], None, rc["music"], rc["link"], rc["kal"]]
    for j, v in enumerate(vals, 1):
        c = ws2.cell(row=r, column=j, value=v); c.border = BORDER
        if j in (6, 7, 8): c.alignment = WRAP
    # formulas
    ws2.cell(row=r, column=15, value=f'=IF(OR(N{r}="",M{r}=""),"",IF(M{r}-N{r}<=0,"",(N{r}/7)/((M{r}-N{r})/23)-1))')
    ws2.cell(row=r, column=17, value=f'=IFERROR(M{r}/P{r},"")')
    ws2.cell(row=r, column=18, value=f'=IFERROR(M{r}/L{r},"")')
    ws2.cell(row=r, column=27, value=f'=IFERROR(L{r}/K{r}*1000,"")')
    for j, f in ((5, "#,##0"), (11, "#,##0"), (12, "#,##0"), (13, "#,##0"), (14, "#,##0"), (15, "0.0%"), (16, "#,##0"), (17, "0.00%"), (18, "#,##0"),
                 (19, "0.0%"), (20, "0.0%"), (21, "#,##0"), (22, "0.00"), (24, "#,##0"), (25, "#,##0"), (26, "#,##0"), (27, "0.00")):
        ws2.cell(row=r, column=j).number_format = f
    if rc["brand"] == "No Code":
        for j in range(1, len(cols) + 1): ws2.cell(row=r, column=j).fill = NCFILL
    ws2.row_dimensions[r].height = 45
last = r0 + len(recs) - 1
ws2.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last}"

# ===== Sheet 3: Analisis per video =====
ws3 = wb.create_sheet("3. Analisis Kenapa Trend")
cols3 = ["Brand", "Rank", "Kreator", "Tipe akun", "Format / angle", "Revenue 30h (Rp)", "Views 30h", "Item Sold", "Ad Revenue Ratio", "Ad ROAS", "Durasi (dtk)", "Publish Date", "Kenapa video ini laku / trend", "Pelajaran untuk No Code"]
header(ws3, 1, cols3, [13, 6, 20, 16, 32, 14, 11, 9, 10, 8, 8, 12, 80, 50])
LESSON = {
 "Lisensi karakter": "Belum bisa ditiru langsung (butuh lisensi). Yang bisa ditiru: tema/momen yang sedang ramai sebagai hook.",
 "Problem-solving": "Buat hook masalah badan/fit (perut, bahu lebar, badan kurus) lalu tunjukkan potongan kaos No Code.",
 "Try-on": "Kirim sampel ke kreator outfit cowok/cewek 10-30rb followers; format try-on 10-20 detik.",
 "Promo": "Buat konten promo saat tanggal gajian/event (25-5, 12.12) dengan kalimat urgensi.",
 "Review": "Minta kreator menyebut 1-2 fitur jelas (100% cotton, anti kusut, adem) + kalimat rekomendasi personal.",
 "Value": "Pakai hook harga ('100 ribuan tapi keliatan mahal'), lalu diiklankan.",
 "Hiburan": "Konten relatable boleh, tetapi produk harus terlihat jelas (bandingkan Cottonink #lyrics: 219rb views, 3 item).",
 "Produk baru": "Setiap rilis warna/seri baru dibuat video peluncuran pendek di akun brand.",
 "Iklan": "Video affiliate yang sudah terbukti laku dijadikan iklan (Spark Ads).",
 "Lifestyle": "Bukan pembanding yang relevan.",
}
def lesson(fmt):
    for k, v in LESSON.items():
        if k.lower() in fmt.lower(): return v
    return ""
for k, rc in enumerate(recs):
    r = 2 + k
    vals = [rc["brand"], rc["rank"], rc["creator"], rc["tipe"], rc["fmt"], rc["rev30"], rc["views"], rc["item"], rc["arr"], rc["roas"], rc["dur"], rc["pub"], rc["why"], lesson(rc["fmt"])]
    for j, v in enumerate(vals, 1):
        c = ws3.cell(row=r, column=j, value=v); c.border = BORDER; c.alignment = WRAP
    for j, f in ((6, "#,##0"), (7, "#,##0"), (8, "#,##0"), (9, "0.0%"), (10, "0.00")): ws3.cell(row=r, column=j).number_format = f
    if rc["brand"] == "No Code":
        for j in range(1, len(cols3) + 1): ws3.cell(row=r, column=j).fill = NCFILL
ws3.auto_filter.ref = f"A1:N{1 + len(recs)}"

# ===== Sheet 1: Ringkasan per brand (formulas over sheet 2) =====
ws1 = wb.create_sheet("1. Ringkasan per Brand", 1)
ws1.append(["Ringkasan top video per brand (Kalodata, 12 Nov - 11 Des 2026)"]); ws1["A1"].font = Font(bold=True, size=14)
ws1.append(["Angka per brand dihitung dari sheet '2. Top 10 Video per Brand' (rumus Excel). Omzet toko dari Kalodata halaman toko."])
ws1.append([])
cols1 = ["Brand", "Jumlah video dicatat", "Omzet toko 30h (Rp)", "Item terjual toko", "Avg unit price toko (Rp)", "Porsi affiliate di omzet toko",
         "Omzet top video (Rp)", "Market share top video", "Video dari affiliate", "Video diiklankan (ROAS>0)", "Rata-rata Ad Revenue Ratio", "Rata-rata ROAS (yang diiklankan)",
         "Total Ad Spend (Rp)", "Median durasi (dtk)", "Median views", "Rata-rata item / 1rb views"]
header(ws1, 4, cols1, [14, 10, 16, 12, 13, 12, 16, 12, 10, 12, 12, 12, 15, 10, 12, 12])
ws1.freeze_panes = "B5"
core_map = {"No Void Minds": ["No Void Minds"], "Joybasic": ["Joybasic joybasic.id", "Joybasic Official"], "MyBasic": ["MyBasic"], "Cottonink": ["Cottonink"], "Erigo": ["Erigo"], "No Code": ["No Code"]}
S = "'2. Top 10 Video per Brand'!"
rng = lambda col: f"{S}${col}$2:${col}${last}"
for i, bn in enumerate(order):
    r = 5 + i
    rev = sum(shop_core[x][0] for x in core_map[bn]); aff = sum(shop_core[x][2] for x in core_map[bn]); items = sum(shop_core[x][3] for x in core_map[bn])
    B = f'{rng("A")},"{bn}"'
    vals = [bn, f"=COUNTIF({rng('A')},\"{bn}\")", rev, items, f"=C{r}/D{r}", f"={aff}/C{r}",
            f"=SUMIF({B},{rng('M')})", f"=G{r}/C{r}",
            f'=COUNTIFS({B},{rng("D")},"Affiliate*")', f'=COUNTIFS({B},{rng("V")},">0")',
            f'=IFERROR(AVERAGEIF({rng("A")},"{bn}",{rng("S")}),"")', f'=IFERROR(AVERAGEIFS({rng("V")},{B},{rng("V")},">0"),"-")',
            f"=SUMIF({B},{rng('U')})",
            statistics.median([x["dur"] for x in recs if x["brand"] == bn and x["dur"]]) if any(x["dur"] for x in recs if x["brand"] == bn) else None,
            statistics.median([x["views"] for x in recs if x["brand"] == bn and x["views"]]),
            f'=IFERROR(AVERAGEIF({rng("A")},"{bn}",{S}$AA$2:$AA${last}),"")']
    for j, v in enumerate(vals, 1):
        c = ws1.cell(row=r, column=j, value=v); c.border = BORDER
    for j, f in ((3, "#,##0"), (4, "#,##0"), (5, "#,##0"), (6, "0.0%"), (7, "#,##0"), (8, "0.0%"), (11, "0.0%"), (12, "0.00"), (13, "#,##0"), (15, "#,##0"), (16, "0.00")):
        ws1.cell(row=r, column=j).number_format = f
    if bn == "No Code":
        for j in range(1, len(cols1) + 1): ws1.cell(row=r, column=j).fill = NCFILL
r = 12
temuan = [
 "TEMUAN UTAMA",
 "1. Brand besar (NVM, Joybasic, MyBasic) mendapat Rp74 jt - Rp772 jt per video dalam 30 hari. Video No Code tertinggi baru Rp192 rb. Selisihnya ada di skala distribusi (views jutaan), bukan di harga: harga rata-rata No Code (~Rp105rb) mirip NVM/Joybasic (~Rp122rb) dan di atas MyBasic (~Rp76rb).",
 "2. Hampir semua top video kompetitor DIIKLANKAN: 9 dari 10 top video NVM & Joybasic dan 6/10 MyBasic diiklankan; rata-rata Ad Revenue Ratio 48-65%, ROAS 2,2-3,6. Pola yang terlihat: video yang terbukti laku (biasanya dari affiliate) dijadikan iklan (Spark Ads) lalu di-scale. Rata-rata ROAS ketiga brand ~2,7, jadi tiap Rp1 iklan menghasilkan ~Rp2,6 omzet.",
 "3. Affiliate mendominasi top video MyBasic (10/10). NVM (4/10 affiliate) dan Joybasic (3/10 affiliate) lebih banyak memakai akun brand sendiri, bahkan beberapa akun (Joybasic punya joybasic.id, .premium, .shop, .korset). Kreator yang laku bukan selebgram besar: banyak yang hanya 1rb-30rb followers (@_vinaaaaaaaaaaaa 10rb, @cici.outfitt 6,8rb, @affiliatebyfredy 1,7rb).",
 "4. Kreator yang sama dipakai berulang dan lintas brand: @_vinaaaaaaaaaaaa 3 video di top 10 MyBasic; @orsonajaa & @deviannn_ masuk top Joybasic/MyBasic/NVM. Mereka bisa didekati No Code karena sudah terbiasa menjual kaos basic.",
 "5. Format yang paling sering muncul: (a) try-on/OOTD 10-20 detik, (b) hook masalah badan (perut/korset), (c) promo urgensi saat gajian/Payday/12.12, (d) lisensi karakter (khusus NVM). Durasi median 15-32 detik.",
 "6. Video lama tetap menghasilkan omzet: banyak top video diposting 3-12 bulan lalu (NVM Juni 2025, MyBasic Juli 2026) dan masih laku karena terus diiklankan atau evergreen di pencarian.",
 "7. Views banyak tidak menjamin laku: Cottonink #lyrics 219rb views hanya 3 item; NVM Spider-Man 3,49 jt views tetapi konversinya lebih rendah dari video problem-solving. Konversi tertinggi datang dari video promo + try-on yang menunjukkan produk dengan jelas.",
 "8. No Code: 7 video menghasilkan omzet; 3 di antaranya dari 1 kreator (@kanzoutfit). Video dengan iklan kecil (Rp4-8rb) menunjukkan ROAS 12-20, tetapi views baru puluhan sampai ribuan. Ini sinyal awal yang layak diuji dengan budget lebih besar; sampelnya masih terlalu kecil untuk disimpulkan.",
]
if KAOS:
    temuan = [
 "TEMUAN UTAMA (khusus video produk KAOS)",
 "1. Top video kaos kompetitor menghasilkan Rp41 jt - Rp772 jt per video dalam 30 hari (NVM Rp74-772 jt, Joybasic Rp41-240 jt, MyBasic Rp91-165 jt). Video kaos No Code tertinggi Rp192 rb. Harga rata-rata No Code (~Rp105rb per item) berada di antara MyBasic (~Rp81rb) dan NVM (~Rp143rb); Joybasic ~Rp175rb karena produk 2-pack. Jadi selisihnya ada di distribusi, bukan harga.",
 "2. Hampir semua top video kaos DIIKLANKAN: Joybasic 10/10, NVM 9/10, MyBasic 6/10. Rata-rata Ad Revenue Ratio 48-65%, rata-rata ROAS 2,3-2,7. Total ad spend top 10 per brand Rp236-367 jt sebulan; No Code total Rp73 rb.",
 "3. Affiliate mendominasi: Joybasic 10/10 dan MyBasic 10/10 top video kaos dari affiliate; NVM 4/10 (sisanya akun brand). Kreator yang laku berukuran 12rb-75rb followers, bukan selebgram besar.",
 "4. Kreator yang sama dipakai berulang: @orsonajaa 4 video di top 10 kaos Joybasic + 1 di MyBasic; @giginareginaaaa 2 video Joybasic; @_vinaaaaaaaaaaaa & @anak_kasep1 berulang di MyBasic. Satu produk diberikan ke 1 kreator lalu dibuat beberapa video.",
 "5. Format kaos yang paling laku: (a) unboxing/review sambil memegang kaos ke kamera, (b) try-on/fit check, (c) bundle 'beli 2 lebih hemat' / 2-pack, (d) hiburan pendek yang memperlihatkan kaos dipakai, (e) problem-solving perut (NVM Formlock), (f) lisensi karakter (NVM). Durasi median 22-32 detik.",
 "6. Video lama tetap menghasilkan omzet: top video kaos diposting 1-18 bulan lalu (NVM Juni 2025, Joybasic Agustus-September 2026) dan masih laku karena terus diiklankan.",
 "7. Views banyak tidak selalu paling laku: NVM Spider-Man 3,49 jt views (1.307 item) vs Joybasic fit check @voilaviolen 332rb views (516 item). Video yang menunjukkan kaos dipakai + detail + harga/bundle konversinya lebih tinggi.",
 "8. No Code: 7 video kaos menghasilkan omzet; 3 dari @kanzoutfit. Iklan kecil (Rp4-57rb) memberi ROAS 1,3-20, tetapi views baru puluhan sampai ribuan. Sampel masih terlalu kecil; perlu diuji dengan budget lebih besar.",
    ]
for t in temuan:
    ws1.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True, vertical="top")
    ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=16)
    ws1.row_dimensions[r].height = 15 if t == "TEMUAN UTAMA" else 45
    r += 1
ws1.row_dimensions[12].height = 15
ws1.cell(row=12, column=1).font = Font(bold=True)

# ===== Sheet 4: No Code vs kompetitor =====
ws4 = wb.create_sheet("4. No Code vs Kompetitor")
ws4.append(["Perbandingan pola top video kompetitor vs No Code & rekomendasi"]); ws4["A1"].font = Font(bold=True, size=14)
ws4.append([])
header(ws4, 3, ["Aspek", "Pola kompetitor (top video)", "No Code sekarang", "Gap", "Rekomendasi aksi", "Prioritas"], [24, 55, 45, 30, 60, 10])
ws4.freeze_panes = "A4"
cmp_rows = [
 ["Distribusi / views", "Views per top video 430rb - 3,5 jt (median per brand 1,4-1,9 jt).", "Views per video 35 - 2.550.", "Ratusan sampai ribuan kali lebih kecil", "Fokus menaikkan views dulu: iklan + lebih banyak affiliate. Konversi belum bisa dinilai dengan views sekecil ini.", "Tinggi"],
 ["Iklan (Ad Revenue Ratio, ROAS)", "Rata-rata 48-65% omzet top video dari iklan; ROAS 2,2-3,6; ad spend Rp12-120 jt per video per bulan.", "Iklan Rp4rb - Rp57rb per video; ROAS 1,3-20 (sampel sangat kecil).", "Budget iklan hampir nol", "Pilih 2-3 video affiliate terbaik (mis. @kanzoutfit 'basic putih' ROAS 12,5) lalu jadikan Spark Ads dengan budget uji Rp50-100rb/hari selama 5-7 hari. Target ROAS >= 2,5 (patokan kompetitor).", "Tinggi"],
 ["Jumlah & tipe kreator", "Ratusan sampai ribuan affiliate aktif; top video banyak dari kreator 5rb-30rb followers.", "Video berjualan dari ~6 kreator; 3 dari 7 video dari @kanzoutfit.", "Kurang kreator", "Kirim sampel ke 20-30 kreator outfit kecil/menengah (5rb-30rb followers). Prioritaskan kreator yang sudah menjual kaos basic (@deviannn_, @orsonajaa, @anak_kasep1, @_vinaaaaaaaaaaaa).", "Tinggi"],
 ["Format konten", "Try-on/OOTD 10-20 detik; hook masalah badan; promo urgensi gajian; review fitur bahan.", "Review/rekomendasi & try-on sudah ada (format benar), hook harga ada ('100 ribuan tapi keliatan mahal').", "Format sudah benar, volumenya yang kurang", "Buat brief kreator dengan 3 hook: (1) 'kaos 100 ribuan tapi keliatan mahal', (2) masalah fit (gombrong/ketat/bahu), (3) 'wajib stock basic hitam-putih'. Durasi 10-20 detik.", "Sedang"],
 ["Momen promo", "Video promo dibuat menjelang tanggal gajian/Payday/12.12; omzet 7 hari bisa 50-70% dari 30 hari.", "Belum ada konten khusus event.", "Belum memanfaatkan event", "Jadwalkan konten + voucher di 25 Des - 5 Jan (gajian) dan event TikTok Shop berikutnya.", "Sedang"],
 ["Video evergreen", "Top video lama (3-12 bulan) masih menghasilkan omzet karena terus diiklankan.", "Semua video baru (Nov-Des).", "-", "Simpan video yang laku sebagai materi iklan jangka panjang; jangan hanya mengejar video baru.", "Sedang"],
 ["Harga", "Avg unit price NVM ~Rp122rb, Joybasic ~Rp124rb, MyBasic ~Rp76rb.", "Avg unit price ~Rp105rb.", "Kompetitif", "Harga bukan masalah utama. Pertahankan, tonjolkan value (100% cotton).", "Rendah"],
 ["Lisensi karakter (NVM)", "4 dari 10 top video NVM adalah koleksi Marvel/Disney.", "Tidak ada.", "Butuh lisensi", "Belum relevan sekarang; alternatifnya memakai momen/tren yang sedang ramai sebagai hook konten.", "Rendah"],
]
if KAOS:
    cmp_rows = [
     ["Distribusi / views", "Views per top video kaos 186rb - 3,5 jt (median NVM 1,37 jt, Joybasic 534rb, MyBasic 1,48 jt).", "Views per video 35 - 2.550 (median 97).", "Ribuan kali lebih kecil", "Fokus menaikkan views dulu: iklan + lebih banyak affiliate.", "Tinggi"],
     ["Iklan (Ad Revenue Ratio, ROAS)", "Rata-rata 48-65% omzet top video kaos dari iklan; ROAS rata-rata 2,3-2,7; ad spend top 10 Rp236-367 jt per brand per bulan.", "Total iklan Rp73rb untuk 7 video; ROAS 1,3-20 (sampel sangat kecil).", "Budget iklan hampir nol", "Jadikan 2-3 video affiliate terbaik Spark Ads, budget uji Rp50-100rb/hari selama 5-7 hari. Target ROAS >= 2,3 (patokan kompetitor kaos).", "Tinggi"],
     ["Jumlah & tipe kreator", "Joybasic & MyBasic 10/10 top video kaos dari affiliate (12rb-75rb followers); kreator dipakai berulang.", "~6 kreator; 3 dari 7 video dari @kanzoutfit.", "Kurang kreator", "Rekrut 20-30 kreator kaos 10rb-75rb followers; kreator yang laku diberi produk lagi untuk beberapa video (pola @orsonajaa).", "Tinggi"],
     ["Format konten", "Unboxing/review dipegang ke kamera, try-on/fit check, bundle 2-pack, hiburan pendek, problem-solving perut.", "Try-on & review sudah ada, tetapi faceless dan hook hanya nama produk.", "Hook & wajah kreator", "Brief: wajah tampil + bicara, hook harga/bundle/masalah fit di 3 detik pertama, 15-30 detik.", "Tinggi"],
     ["Bundle & promo", "Joybasic menjual 2-pack ('beli 2 lebih hemat'); MyBasic 'beli 3 boxy'; promo gajian di caption.", "Belum ada bundle/promo.", "Tidak ada alasan beli sekarang", "Buat paket 2/3 kaos lebih hemat + voucher saat gajian (25 Des - 5 Jan).", "Sedang"],
     ["Video evergreen", "Top video kaos lama (1-18 bulan) masih laku karena terus diiklankan.", "Semua video baru (Nov-Des).", "-", "Simpan video yang laku sebagai materi iklan jangka panjang.", "Sedang"],
     ["Harga", "Avg unit price top video: NVM ~Rp143rb, Joybasic ~Rp175rb (2-pack), MyBasic ~Rp81rb.", "~Rp105rb.", "Kompetitif", "Harga bukan masalah utama; tonjolkan value (100% cotton).", "Rendah"],
     ["Lisensi karakter (NVM)", "Sebagian top video kaos NVM adalah koleksi Marvel/Disney.", "Tidak ada.", "Butuh lisensi", "Pakai momen/tren yang sedang ramai sebagai hook.", "Rendah"],
    ]
for i, rr in enumerate(cmp_rows):
    for j, v in enumerate(rr, 1):
        c = ws4.cell(row=4 + i, column=j, value=v); c.alignment = WRAP; c.border = BORDER
    ws4.row_dimensions[4 + i].height = 75

wb.move_sheet("1. Ringkasan per Brand", offset=0)
wb._sheets = [wb["0. Periode & Metode"], wb["1. Ringkasan per Brand"], wb["2. Top 10 Video per Brand"], wb["3. Analisis Kenapa Trend"], wb["4. No Code vs Kompetitor"]]
wb.save(OUT)
print("saved", OUT, len(recs))
