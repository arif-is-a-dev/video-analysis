# Adds deep video analysis sheets (visual observation of frames via Kalodata player) to the workbook.
import os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

OUT = r"C:\Users\Arif Raharjo\Documents\MAGANG\12 Desember\Top Video Kalodata - Kompetitor vs No Code (12 Des 2026).xlsx"
wb = openpyxl.load_workbook(OUT)
for n in ["5. Analisis Hook & Visual", "6. Checklist Pemicu Beli", "7. Kenapa No Code Sepi"]:
    if n in wb.sheetnames: del wb[n]

HFILL = PatternFill("solid", fgColor="1F3864"); HFONT = Font(bold=True, color="FFFFFF")
NCFILL = PatternFill("solid", fgColor="FFF2CC"); GOOD = PatternFill("solid", fgColor="C6EFCE"); BAD = PatternFill("solid", fgColor="F8CBAD")
thin = Side(style="thin", color="BFBFBF"); BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top"); CENTER = Alignment(horizontal="center", vertical="top")

def header(ws, row, cols, widths):
    for j, c in enumerate(cols, 1):
        x = ws.cell(row=row, column=j, value=c); x.fill = HFILL; x.font = HFONT; x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BORDER
    for j, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=3)

# Checklist keys (1 = terlihat di video)
CK = ["Hook kuat <=3 dtk (masalah/emosi/penasaran/harga)", "Wajah talent tampil & bicara/ekspresif", "Dipakai di badan (try-on)", "Close-up bahan/detail/tag",
      "Teks/subtitle di layar", "Harga/promo/bundle/urgensi", "Perbandingan (before-after/warna/variasi)", "CTA jelas (cek keranjang/join LIVE)", "Produksi rapi/premium", "Diiklankan (ROAS>0, 30h)"]

# brand, kreator, id, revenue 30h, views 30h, item, hook (3 detik pertama), talent, setting & produksi, bukti/demo, pemicu beli, kenapa meyakinkan, checklist(10)
V = [
("No Void Minds","@novoidminds","7714924304000879890",771.96e6,1.8e6,2593,
 "Frame 1 langsung logo AVENGERS: DOOMSDAY + tulisan DOOM besar (rasa penasaran & hype film).",
 "Model cowok macho berkalung, tidak bicara; tampil seperti poster film.",
 "Sinematik: set hijau berasap, efek petir, badge MARVEL & SUPER BRAND DAY, end card logo.",
 "Close-up print besar di punggung, label resmi Marvel.",
 "Lisensi resmi (collectible), eksklusif LIVE, momen Super Brand Day.",
 "Penonton membeli 'barang koleksi Marvel', bukan sekadar kaos. Produksi mahal = kesan brand premium & resmi.",
 [1,0,1,1,1,1,0,0,1,1]),
("No Void Minds","@novoidminds","7703434651481672968",196.86e6,1.24e6,1950,
 "Frame 1 model menarik kaos putih ketat sampai perut buncit kelihatan + teks 'MAKIN KELIHATAN'.",
 "Model cowok berambut gondrong bicara langsung ke kamera (talking head), ekspresif.",
 "Studio gelap, lighting rapi, subtitle di setiap frame.",
 "Before (kaos biasa memperlihatkan perut) vs after (Formlock hitam) di badan yang sama; nama teknologi 'Contour Conditioning'.",
 "Masalah insecure yang dialami banyak cowok (perut), solusi instan, klaim teknologi.",
 "Penonton melihat dirinya di masalah itu, lalu melihat bukti visual perubahan di badan yang sama. Struktur: masalah > agitasi > solusi > 'GAK ADA LAGI'.",
 [1,1,1,0,1,0,1,0,1,1]),
("No Void Minds","@jhataroo (seller operated)","7689890556427685140",145.07e6,3.49e6,1307,
 "Kaos putih di hanger, logo laba-laba langsung MENYALA (reflektif kena flash) di detik pertama.",
 "Tanpa wajah; hanya tangan memegang hanger.",
 "Low budget di toko/ruangan, kamera HP.",
 "Demo fitur unik: logo reflektif menyala; close-up tag MARVEL.",
 "Visual 'wow' yang tidak dimiliki kaos lain + lisensi Spider-Man.",
 "Satu fitur yang bisa dilihat langsung (glow) cukup membuat orang berhenti scroll; 3,49 jt views dengan produksi murah.",
 [1,0,0,1,0,0,0,0,0,1]),
("No Void Minds","@novoidminds","7652675032820337927",140.93e6,2.88e6,1024,
 "Kotak hitam premium dibuka (unboxing) dengan kaos print Cars 'DINOCO'.",
 "Tanpa wajah; tangan bersarung tangan hitam (kesan eksklusif).",
 "Estetik gelap, rapi, teks 'ANTI BUNCIT' + 'FORMLOCK'.",
 "Detail print, kerah, label; klaim 'Contour Conditioning Technology'.",
 "Nostalgia Cars (Disney Pixar) + klaim anti buncit.",
 "Unboxing premium membuat harga ~Rp138rb terasa murah; penggabungan nostalgia + manfaat fungsional.",
 [1,0,0,1,1,0,0,0,1,1]),
("No Void Minds","@affiliatebyfredy","7703259641634917652",120.02e6,1.54e6,1414,
 "Cowok biasa langsung memegang kaos hitam dengan hang tag ke kamera.",
 "Kreator kecil (1,7rb followers), wajah tampil, bicara santai seperti teman.",
 "Kamar biasa, tanpa edit.",
 "Close-up kerah, tag, ketebalan bahan; dicoba di badan.",
 "Review jujur ala teman + iklan (Spark Ads).",
 "Kesan 'orang biasa yang benar-benar beli' lebih dipercaya dari model; iklan yang membuat video kecil ini ditonton 1,5 jt kali.",
 [0,1,1,1,0,0,0,0,0,1]),
("No Void Minds","@novoidminds","7636289359280426261",115.05e6,433.96e3,1291,
 "Teks 'Gue emang GANTENG' dengan model bertelanjang dada bertato (pattern interrupt/kontroversial).",
 "Model gondrong bicara ke kamera, percaya diri.",
 "Studio gelap, subtitle penuh, ikon keranjang.",
 "Side-by-side kaos biasa vs Formlock; teks 'MINIMALISIR TAMPILAN BUNCIT'.",
 "Rasa percaya diri + solusi buncit; CTA 'CEK KERANJANG'.",
 "Hook yang 'nyeleneh' membuat orang menonton sampai akhir; bukti perbandingan + CTA eksplisit. Laku 1,29rb item tanpa iklan.",
 [1,1,1,0,1,0,1,1,1,0]),
("No Void Minds","@rickyharunofficial","7516392862494510392",74.39e6,442.5e3,808,
 "Kreator memegang 2 kaos (hitam & abu) dengan subtitle kuning 'buat...'.",
 "Kreator besar (1,9 jt followers), ganteng, bicara ke kamera.",
 "Rumah terang, natural; subtitle kata kunci kuning.",
 "Close-up label & bahan, dicoba 2 warna, gestur menunjuk produk.",
 "Hook 'banyak yang cari kaos ini' (social proof) + 'gamau nguras kantong' (harga).",
 "Gabungan social proof + harga terjangkau + kreator yang dipercaya + bukti dipakai.",
 [1,1,1,1,1,1,1,0,0,1]),
("Joybasic","@gurlsfriend","7702619803848051988",261.02e6,2.54e6,1624,
 "Cewek cantik dengan sweater merah off-shoulder langsung pose di depan lemari.",
 "Kreator 18rb followers, ekspresif, bergaya natural.",
 "Kamar/apartemen, satu take, 15 detik.",
 "Outfit lengkap (sweater + celana kulot + tas) dari atas sampai bawah.",
 "Inspirasi OOTD; penonton membayangkan dirinya memakai outfit itu (11rb save).",
 "Bukan menjual kaos, tetapi menjual 'tampilan'. Video pendek mudah ditonton ulang, lalu di-scale dengan iklan (ROAS 2,7).",
 [1,1,1,0,0,0,0,0,0,1]),
("Joybasic","@orsonajaa","7708786878035545352",240.03e6,2.02e6,1219,
 "Cowok dengan ekspresi heboh langsung menyodorkan kaos putih & pink ke kamera.",
 "Kreator 25,7rb followers, energik, bicara cepat (gaya 'racun').",
 "Kamar, tanpa edit berat.",
 "Tag, kerah, dicoba di badan, 2 warna.",
 "Energi & antusiasme kreator + promo gajian.",
 "Antusiasme menular: penonton ikut penasaran. Membandingkan warna membantu memilih.",
 [1,1,1,1,0,1,1,0,0,1]),
("Joybasic","@joybasic.id","7610437191591791892",195.90e6,3.08e6,1220,
 "Cardigan terlipat rapi dengan teks besar 'Navy' (warna baru).",
 "Tanpa wajah; tangan menunjukkan detail.",
 "Flatlay estetik latar putih, teks rapi.",
 "Close-up rajutan, kancing, label; teks 'Premium Knit Fabric', 'Suitable for tropical weather & comfy for AC room'.",
 "Kualitas bahan + kecocokan dengan iklim tropis; CTA 'Join live & get yours now'.",
 "Menjawab keberatan pembeli (panas? bahan tipis?) lewat teks; mengarahkan ke LIVE untuk diskon.",
 [1,0,0,1,1,0,0,1,1,1]),
("Joybasic","@joybasic.premium","7712277647182679314",190.41e6,467.5e3,1207,
 "Teks 'POV: you just stop scrolling this Boatneck Knit Sweater' di atas outfit flatlay.",
 "Tanpa wajah.",
 "Flatlay estetik, 13 detik.",
 "Demo stretch (ditarik) dan tekstur; padu padan dengan celana.",
 "Payday Sale + bukti bahan elastis; CTA 'Join our live'.",
 "Hook POV memanggil penonton langsung; demo stretch = bukti kualitas. Views kecil tetapi konversi tinggi karena momen promo.",
 [1,0,0,1,1,1,0,1,1,1]),
("Joybasic","@joybasic.shop","7618070663466667271",162.90e6,2.05e6,1925,
 "Cewek berbadan berisi menunjukkan perut sebelum memakai korset.",
 "Talent dengan bentuk badan yang sama dengan target pembeli.",
 "Kamar, natural.",
 "Before-after di badan yang sama, gerakan memutar badan.",
 "Masalah badan (perut gemoy) > solusi instan.",
 "Talent yang mirip pembeli = 'kalau dia bisa, saya juga'. Bukti visual langsung.",
 [1,1,1,0,0,0,1,0,0,1]),
("MyBasic","@_vinaaaaaaaaaaaa","7657580080796830994",164.69e6,1.59e6,1823,
 "Versi TikTok: meme anime 'TEMEN GW DI MATA IBU GW / AYAH GW' (hiburan). Versi iklan: kaos dibentangkan + teks 'T-shirt ganteng'.",
 "Tanpa wajah (hanya tangan).",
 "Latar kayu, kamera HP, 15-21 detik.",
 "Kemasan, bentangan kaos depan-belakang, detail piping.",
 "Hiburan/meme yang relatable lalu masuk ke produk.",
 "Meme membuat orang menonton & menyimpan (124rb save, 207rb like); produknya ditampilkan jelas. 100% organik.",
 [1,0,0,1,1,0,0,0,0,0]),
("MyBasic","@anak_kasep1","7696367064344218887",157.12e6,2.53e6,2227,
 "Cowok menyodorkan kaos navy berpiping ke kamera sambil bicara.",
 "Kreator 23,8rb followers, bicara seperti teman.",
 "Rumah, kamera HP.",
 "Dipakai (hitam) + dibandingkan (navy), close-up kerah & piping.",
 "Review jujur + varian warna.",
 "Kombinasi lihat-pegang-pakai membuat penonton yakin dengan potongan & bahan.",
 [1,1,1,1,0,0,1,0,0,1]),
("MyBasic","@anak_kasep1","7707658276699131144",146.35e6,2.27e6,1822,
 "Polo hitam langsung dibentangkan ke kamera.",
 "Kreator yang sama; wajah & suara.",
 "Kamar, kamera HP.",
 "Bandingkan hitam vs putih, detail kerah & label.",
 "Promo gajian (#gajiansale).",
 "Kreator yang sama diberi produk baru dan tetap laku: penonton sudah percaya dengan selera kreator.",
 [1,1,0,1,0,1,1,0,0,1]),
("MyBasic","@cici.outfitt","7686500730248711445",145.58e6,1.17e6,1830,
 "Teks 'Beli 3 boxy, masa jadi dimurahin gini' di atas tumpukan 3 kaos.",
 "Tanpa wajah (tangan saja).",
 "Sofa kulit gelap, 10 detik.",
 "3 warna kaos dibuka satu per satu.",
 "Harga bundle (beli 3 lebih murah) + FOMO 'mending checkout sekarang'.",
 "Hook harga yang langsung terasa untung; durasi 10 detik membuat ditonton sampai habis.",
 [1,0,0,1,1,1,1,0,0,1]),
("MyBasic","@orsonajaa","7706942256682405128",138.77e6,2.53e6,2016,
 "Cowok menyodorkan ringer tee putih-maroon sambil mengangkat tangan (ekspresif).",
 "Kreator 25,7rb followers, energik.",
 "Kamar, kamera HP.",
 "Detail ringer, dicoba di badan.",
 "Narasi gaya 'aura cowok greenflag' (identitas).",
 "Menjual identitas/kesan diri, bukan spesifikasi kaos.",
 [1,1,1,1,0,1,0,0,0,1]),
("MyBasic","@deviannn_","7670474776418290965",110.41e6,1.07e6,1222,
 "Kaos coklat berpiping dibentangkan + subtitle kata per kata.",
 "Kreator 27,5rb followers, berkacamata, bicara ke kamera.",
 "Kamar, subtitle putih per kata.",
 "Detail piping, dicoba di badan.",
 "Bahasa gaul ('boxynya anti alay').",
 "Bahasa sehari-hari yang terasa tulus + subtitle membuat bisa ditonton tanpa suara. 100% organik.",
 [1,1,1,1,1,1,0,0,0,0]),
("Cottonink","@cottoninkstore","7713239867806747911",1.29e6,25.74e3,3,
 "Teks 'jangan pakai...' dengan model berbaju merah (tema Imlek).",
 "Model cewek, tidak bicara.",
 "Studio dekor Imlek, rapi.",
 "Ganti 6-7 outfit.",
 "Inspirasi outfit Imlek.",
 "Rapi, tetapi harga ~Rp430rb & 36 detik terlalu panjang; tanpa iklan sehingga jangkauan kecil.",
 [1,1,1,0,1,0,1,0,1,0]),
("Cottonink","@marcelllhere","7707077710916357394",888.6e3,219.27e3,3,
 "Cewek cantik memainkan rambut (lip-sync lagu #lyrics).",
 "Kreator 66rb followers, ekspresif.",
 "Kamar, 15 detik.",
 "Tidak ada; produk (celana pendek) tidak difokuskan.",
 "Hanya wajah/hiburan.",
 "CONTOH GAGAL: 219rb views tetapi hanya 3 item karena tidak ada alasan membeli produknya.",
 [1,1,1,0,0,0,0,0,0,1]),
("Cottonink","@fideliadndr","7705034882459766022",1.05e6,3.83e3,3,
 "Close-up blouse dengan kancing merah.",
 "Model cewek, wajah tampil.",
 "Kamar pas/kaca, rapi.",
 "Detail kancing & potongan peplum, full body.",
 "Estetik holiday.",
 "Visual bagus tetapi views kecil (3,8rb) karena iklan hanya Rp252rb.",
 [0,1,1,1,0,0,0,0,1,1]),
("No Code","@kanzoutfit","7715593612393712916",191.71e3,97,2,
 "Kaos di hanger + teks 'basic t-shirt regular fit' (nama produk, bukan alasan menonton).",
 "Wajah TIDAK tampil (dipotong di leher), tidak bicara.",
 "Kamar rapi bergaya (rak sepatu, Tom Ford), estetik.",
 "Close-up label & bahan, dipakai dengan celana abu.",
 "CTA 'cek keranjang bawah'.",
 "Rapi, tetapi 3 detik pertama tidak memberi alasan untuk berhenti scroll. Faceless = kurang personal. Iklan Rp3,8rb = hampir tidak didistribusikan (97 views).",
 [0,0,1,1,1,0,0,1,1,1]),
("No Code","@agus.evietaa","7715745669943741716",121.87e3,85,1,
 "Teks 'Kaos Oversize No Code' di atas badan (nama brand yang belum dikenal).",
 "Wajah terpotong, tidak bicara.",
 "Latar kayu, 12 detik.",
 "Depan & belakang dipakai.",
 "Tidak ada.",
 "Nama brand belum dikenal sehingga bukan hook; tidak ada masalah/harga/emosi.",
 [0,0,1,0,1,0,0,0,0,0]),
("No Code","@kanzoutfit","7717559250108697862",119.83e3,354,1,
 "Kaos putih di hanger + teks 't-shirt'.",
 "Wajah tidak tampil.",
 "Kamar rapi estetik.",
 "Dipakai, gestur menyentuh bahan.",
 "CTA 'cek keranjang bawah'.",
 "Format sama dengan video kanzoutfit lain; ROAS 12,5 dari iklan Rp7,7rb menunjukkan materinya bisa jual jika didistribusikan.",
 [0,0,1,0,1,0,0,1,1,1]),
("No Code","@iam.arzam","7714926114270874901",103.88e3,336,1,
 "Cowok berkacamata langsung bicara ke kamera (caption: 'Pov: kaos oversized 100 ribuan tapi keliatan mahal').",
 "Kreator 30,5rb followers, ekspresif, banyak gestur tangan.",
 "Outdoor, kamera depan HP.",
 "Kaos hanya dipakai, tidak ada close-up.",
 "Hook harga (100 ribuan tapi keliatan mahal).",
 "Hook paling kuat di No Code, tetapi tanpa teks di layar, tanpa close-up bahan, dan tanpa iklan sehingga hanya 336 views.",
 [1,1,1,0,0,1,0,0,0,0]),
("No Code","@dudinimann","7716753289051753746",103.88e3,65,1,
 "Cowok berdiri di ruang tunggu bandara memakai kaos hitam.",
 "Wajah tampil, tidak jelas bicara.",
 "Lokasi umum, 21 detik, tanpa caption.",
 "Berputar depan-belakang.",
 "Tidak ada.",
 "Tidak ada alasan menonton atau membeli; tanpa teks dan caption.",
 [0,1,1,0,0,0,0,0,0,0]),
("No Code","@kanzoutfit","7714916822612593938",95.89e3,2550,1,
 "Kaos hitam di hanger + teks 'tshirt basic for daily'.",
 "Wajah tidak tampil.",
 "Kamar rapi estetik.",
 "Close-up bahan & jahitan, dipakai.",
 "CTA keranjang.",
 "Views terbanyak No Code (2,55rb) karena diiklankan Rp57rb, tetapi hook deskriptif sehingga ROAS hanya 1,3.",
 [0,0,1,1,1,0,0,1,1,1]),
]

# ===== Sheet 5 =====
ws = wb.create_sheet("5. Analisis Hook & Visual")
ws.append(["Analisis hook & visual per video (27 video ditonton lewat pemutar Kalodata, 9 frame per video; audio tidak bisa didengar, jadi isi ucapan disimpulkan dari subtitle, caption & gestur)"])
ws["A1"].font = Font(bold=True, size=12)
cols = ["Brand", "Kreator", "Revenue 30h (Rp)", "Views 30h", "Item terjual", "Item / 1rb views", "Hook (3 detik pertama)", "Talent / model", "Setting & produksi",
        "Bukti / demo produk", "Pemicu beli", "Kenapa meyakinkan / tidak"] + CK + ["Skor (0-10)", "Link Kalodata"]
header(ws, 2, cols, [13, 20, 14, 11, 9, 9, 42, 30, 30, 34, 32, 50] + [9] * 10 + [8, 20])
for i, v in enumerate(V):
    r = 3 + i
    vals = [v[0], v[1], v[3], v[4], v[5], None, v[6], v[7], v[8], v[9], v[10], v[11]] + v[12] + [None, f"https://www.kalodata.com/video/detail?id={v[2]}"]
    for j, x in enumerate(vals, 1):
        c = ws.cell(row=r, column=j, value=x); c.border = BORDER
        c.alignment = CENTER if 13 <= j <= 23 else WRAP
    ws.cell(row=r, column=6, value=f"=IFERROR(E{r}/D{r}*1000,\"\")")
    ws.cell(row=r, column=23, value=f"=SUM(M{r}:V{r})")
    for j, f in ((3, "#,##0"), (4, "#,##0"), (5, "#,##0"), (6, "0.00")): ws.cell(row=r, column=j).number_format = f
    if v[0] == "No Code":
        for j in (1, 2, 7, 8, 9, 10, 11, 12): ws.cell(row=r, column=j).fill = NCFILL
    ws.row_dimensions[r].height = 105
lastV = 2 + len(V)
ws.conditional_formatting.add(f"M3:V{lastV}", CellIsRule(operator="equal", formula=["1"], fill=GOOD))
ws.conditional_formatting.add(f"M3:V{lastV}", CellIsRule(operator="equal", formula=["0"], fill=BAD))
ws.auto_filter.ref = f"A2:X{lastV}"

# ===== Sheet 6: checklist per brand (formulas) =====
ws6 = wb.create_sheet("6. Checklist Pemicu Beli")
ws6.append(["Persentase video yang memakai tiap pemicu beli, per brand (dihitung dari sheet 5)"]); ws6["A1"].font = Font(bold=True, size=12)
ws6.append(["Hijau = dipakai mayoritas video. Baris 'Semua kompetitor' = gabungan NVM, Joybasic, MyBasic, Cottonink."])
header(ws6, 3, ["Pemicu beli"] + ["No Void Minds", "Joybasic", "MyBasic", "Cottonink", "Semua kompetitor", "No Code", "Selisih (kompetitor - No Code)"], [44, 13, 11, 11, 11, 15, 11, 18])
ws6.freeze_panes = "B4"
S = "'5. Analisis Hook & Visual'!"
brands = ["No Void Minds", "Joybasic", "MyBasic", "Cottonink"]
rows6 = CK + ["Skor rata-rata (0-10)", "Jumlah video diamati"]
for i, name in enumerate(rows6):
    r = 4 + i; ws6.cell(row=r, column=1, value=name).border = BORDER
    col = get_column_letter(13 + i) if i < 10 else "W"
    for j, b in enumerate(brands + ["__ALL__", "No Code"], 2):
        if name == "Jumlah video diamati":
            f = f'=COUNTIF({S}$A$3:$A${lastV},"{b}")' if b != "__ALL__" else f'=COUNTA({S}$A$3:$A${lastV})-COUNTIF({S}$A$3:$A${lastV},"No Code")'
        elif b == "__ALL__":
            f = f'=(SUM({S}${col}$3:${col}${lastV})-SUMIF({S}$A$3:$A${lastV},"No Code",{S}${col}$3:${col}${lastV}))/(COUNTA({S}$A$3:$A${lastV})-COUNTIF({S}$A$3:$A${lastV},"No Code"))'
        else:
            f = f'=AVERAGEIF({S}$A$3:$A${lastV},"{b}",{S}${col}$3:${col}${lastV})'
        c = ws6.cell(row=r, column=j, value=f); c.border = BORDER
        c.number_format = "0" if name == "Jumlah video diamati" else ("0.0" if i == 10 else "0%")
    if i < 11:
        c = ws6.cell(row=r, column=8, value=f"=F{r}-G{r}"); c.border = BORDER; c.number_format = "0.0" if i == 10 else "+0%;-0%;0%"
ws6.conditional_formatting.add("B4:G13", CellIsRule(operator="greaterThanOrEqual", formula=["0.5"], fill=GOOD))
ws6.conditional_formatting.add("H4:H13", CellIsRule(operator="greaterThanOrEqual", formula=["0.3"], fill=BAD))
r = 18
notes6 = [
 "CARA BACA",
 "- Kolom 'Selisih' merah = pemicu yang paling sering dipakai kompetitor tetapi jarang dipakai No Code. Itu yang perlu diperbaiki dulu.",
 "- Checklist diisi dari pengamatan frame video (bukan dari angka Kalodata), kecuali 'Diiklankan' yang diambil dari ROAS Kalodata.",
 "- Sampel: 5-7 video teratas per brand kompetitor (omzet tertinggi) + semua video No Code yang menghasilkan omzet dan masih bisa diputar (6 video).",
]
for t in notes6:
    ws6.cell(row=r, column=1, value=t).alignment = Alignment(wrap_text=True); ws6.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8); r += 1
ws6.cell(row=18, column=1).font = Font(bold=True)

# ===== Sheet 7: diagnosis =====
ws7 = wb.create_sheet("7. Kenapa No Code Sepi")
ws7.append(["Kenapa video kompetitor ramai, sedangkan video No Code sepi"]); ws7["A1"].font = Font(bold=True, size=14)
ws7.append(["Berdasarkan 27 video yang ditonton (frame) + cover 18 video terbaru akun @nocodeofficial + data Kalodata 12 Nov - 11 Des 2026."])
header(ws7, 4, ["#", "Faktor", "Yang dilakukan kompetitor (contoh nyata)", "Yang terjadi di video No Code", "Dampak", "Yang harus dilakukan No Code"], [4, 22, 60, 55, 30, 60])
ws7.freeze_panes = "C5"
D = [
 ("Distribusi (penyebab terbesar)",
  "Top video ditonton 430rb - 3,5 jt kali. 9/10 top video NVM & Joybasic diiklankan dengan ad spend Rp12-120 jt per video per bulan (ROAS 2,2-3,6). Video affiliate kecil (@affiliatebyfredy 1,7rb followers) bisa 1,5 jt views karena diiklankan.",
  "Video affiliate No Code hanya 65 - 2.550 views. Iklan Rp3,8rb - Rp57rb per video. Akun @nocodeofficial 33 followers, views 7 - 369 per video, tanpa iklan.",
  "Video bagus pun tidak ditonton. Ini alasan utama video 'sepi'.",
  "Wajib ada budget iklan (Spark Ads dari video affiliate). Uji Rp50-100rb/hari per video selama 5-7 hari, lalu naikkan budget untuk yang ROAS >= 2,5."),
 ("Hook 3 detik pertama",
  "Hook selalu memberi ALASAN berhenti scroll: masalah ('perut makin kelihatan'), kontroversi ('Gue emang GANTENG'), visual wow (logo menyala), harga ('Beli 3 boxy masa jadi dimurahin gini'), meme relatable ('Temen gw di mata ibu gw'), POV ('you just stop scrolling').",
  "Hook video affiliate No Code hanya NAMA PRODUK: 'basic t-shirt regular fit', 't-shirt', 'Kaos Oversize No Code', 'tshirt basic for daily'. Nama brand belum dikenal sehingga tidak memancing rasa penasaran. Pengecualian: @iam.arzam ('100 ribuan tapi keliatan mahal').",
  "Penonton langsung scroll sehingga algoritma tidak mendorong video.",
  "Ganti teks pembuka dengan masalah/emosi/harga. Contoh: 'Kaos 100 ribuan tapi orang kira harga 300rb', 'Cowok badan kurus jangan pakai kaos ini... kecuali yang ini', 'Kaos oversized yang gak bikin kelihatan pendek'."),
 ("Wajah & cara bicara talent",
  "Mayoritas video laku menampilkan wajah kreator yang bicara langsung seperti teman (@anak_kasep1, @orsonajaa, @deviannn_, @affiliatebyfredy, model NVM). Ekspresif, antusias, bahasa gaul ('boxynya anti alay', 'aura cowo greenflag').",
  "4 dari 6 video No Code tidak menampilkan wajah (dipotong di leher) dan tidak bicara. Hanya @iam.arzam yang bicara ke kamera.",
  "Tanpa wajah & suara, penonton tidak punya alasan untuk percaya (tidak ada orang yang 'merekomendasikan').",
  "Brief kreator: wajib tampil wajah + bicara 1-2 kalimat rekomendasi personal ('gue udah cuci 10x masih gak melar'). Pilih kreator yang terbiasa talking head."),
 ("Bukti kualitas (demo)",
  "Kompetitor MENUNJUKKAN bukti: before-after perut di badan yang sama (NVM, korset Joybasic), demo stretch (Joybasic), logo reflektif menyala (NVM), close-up kerah/piping/tag, teks 'Premium Knit Fabric', 'Contour Conditioning Technology', '200 GSM'.",
  "No Code sudah ada close-up bahan & label (@kanzoutfit), tetapi tidak ada demo yang membuktikan klaim (100% cotton, adem, tidak melar, tidak transparan).",
  "Klaim kualitas tidak terasa nyata.",
  "Tambahkan 1 demo per video: tarik kerah lalu lepas (tidak melar), sinar di belakang kain (tidak tembus), perbandingan dengan kaos biasa, label 100% cotton di-zoom."),
 ("Harga, promo & urgensi",
  "Hook harga & bundle (MyBasic 'beli 3'), promo Payday/Gajian/12.12 di caption & teks (Joybasic, MyBasic), ajakan join LIVE untuk diskon 30% (Joybasic).",
  "Hanya 1 video No Code menyebut harga. Tidak ada promo/bundle/event.",
  "Tidak ada dorongan membeli SEKARANG.",
  "Buat bundle (beli 2 / beli 3 lebih hemat) & voucher saat tanggal gajian (25 - 5). Minta kreator menyebutnya di 3 detik pertama."),
 ("Perbandingan & pilihan",
  "Membandingkan 2-3 warna atau before-after (rickyharun, anak_kasep1, cici.outfitt, orsonajaa). Membantu penonton memutuskan pilihan.",
  "Tiap video No Code hanya 1 warna, 1 tampilan.",
  "Penonton tidak terbantu memilih.",
  "Tampilkan 2-3 warna (hitam, putih, steel blue) atau 2 cara styling dalam 1 video."),
 ("Talent sesuai target pembeli",
  "NVM memakai model cowok dengan masalah perut untuk produk 'anti buncit'; Joybasic korset memakai talent berbadan berisi. Penonton merasa 'itu gue'.",
  "Akun @nocodeofficial banyak memakai model cewek dengan kaos di hanger, padahal pembeli kaos basic/oversized banyak cowok; video affiliate faceless.",
  "Penonton sulit membayangkan dirinya memakai produk.",
  "Pakai talent sesuai target (cowok 18-28 berbagai bentuk badan) + sebut tinggi/berat badan & ukuran yang dipakai."),
 ("Volume & pengulangan kreator",
  "MyBasic memakai @_vinaaaaaaaaaaaa 3x di top 10; @anak_kasep1 2x; @orsonajaa & @deviannn_ mempromosikan beberapa brand. Ribuan affiliate aktif.",
  "~6 kreator berjualan; 3 video dari @kanzoutfit.",
  "Peluang menemukan video viral sangat kecil.",
  "Rekrut 20-30 kreator kaos/outfit cowok 5rb-30rb followers. Kreator yang menghasilkan penjualan diberi produk/komisi lagi (seperti MyBasic)."),
 ("Akun brand sendiri",
  "Akun brand kompetitor sudah besar (NVM 416rb, Joybasic 586rb followers) dan rutin LIVE; video brand diiklankan.",
  "Hook di cover akun No Code sebenarnya sudah cukup bagus ('JANGAN SCROLL SEBELUM PILIH', 'OVERSIZED bukan sekedar beli kaos dua size lebih besar', 'ANTI KAOS OVERSIZED CHECK THIS OUT', 'Brand Lokal rasa brand MALL'), tetapi views hanya 7 - 369.",
  "Masalah akun sendiri = distribusi & kepercayaan (followers sedikit), bukan semata-mata ide konten.",
  "Pilih 2-3 video akun sendiri dengan hook terbaik (mis. 'Brand Lokal rasa brand MALL', 'ANTI KAOS OVERSIZED') untuk di-boost/iklan kecil; tambahkan wajah yang bicara & bukti produk."),
]
for i, d in enumerate(D, 1):
    r = 4 + i
    for j, x in enumerate((i,) + d, 1):
        c = ws7.cell(row=r, column=j, value=x); c.alignment = WRAP; c.border = BORDER
    ws7.row_dimensions[r].height = 120
r = 4 + len(D) + 2
ws7.cell(row=r, column=2, value="TEMPLATE SCRIPT VIDEO (15-20 detik) BERDASARKAN POLA VIDEO YANG LAKU").font = Font(bold=True); r += 1
script = [
 ("0-3 dtk  HOOK", "Wajah kreator + teks besar berisi masalah/harga. Contoh: 'Kaos 100 ribuan tapi dikira 300 ribu?' / 'Cowok kurus, stop pakai kaos gombrong yang salah ukuran'."),
 ("3-8 dtk  BUKTI", "Close-up bahan (label 100% cotton), tarik kerah lalu lepas, kain diterawang ke cahaya."),
 ("8-14 dtk  PAKAI", "Try-on 2 warna, sebut TB/BB & ukuran ('gue 170/60 pakai L'), putar badan depan-belakang."),
 ("14-18 dtk  ALASAN BELI", "Rekomendasi personal + harga/promo: 'beli 2 lebih hemat, lagi ada voucher gajian'."),
 ("18-20 dtk  CTA", "'Cek keranjang kuning di bawah' (teks + gestur menunjuk)."),
]
for a, b in script:
    ws7.cell(row=r, column=2, value=a).font = Font(bold=True)
    c = ws7.cell(row=r, column=3, value=b); c.alignment = WRAP; ws7.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    ws7.row_dimensions[r].height = 30; r += 1
r += 1
ws7.cell(row=r, column=2, value="KESIMPULAN").font = Font(bold=True); r += 1
for t in [
 "1. Video No Code sepi terutama karena TIDAK DIDISTRIBUSIKAN (iklan hampir nol, kreator sedikit, akun kecil). Video kompetitor yang laku hampir semuanya didorong iklan.",
 "2. Dari sisi konten, celah terbesar No Code: (a) hook hanya nama produk, (b) wajah kreator tidak tampil & tidak bicara, (c) tidak ada harga/promo/urgensi, (d) tidak ada perbandingan/demo bukti.",
 "3. Yang sudah benar di No Code: produk ditampilkan rapi, close-up bahan, dipakai di badan, CTA keranjang (@kanzoutfit). Jadi perbaikannya bukan membuat ulang dari nol, tetapi menambah hook + wajah + promo, lalu memberi iklan.",
 "4. Catatan: audio tidak bisa didengar saat analisis; kesimpulan tentang ucapan kreator berdasarkan subtitle, caption, dan gestur.",
]:
    c = ws7.cell(row=r, column=2, value=t); c.alignment = WRAP; ws7.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6); ws7.row_dimensions[r].height = 32; r += 1

OUT2 = OUT.replace(".xlsx", " v2 (analisis video).xlsx")
wb.save(OUT2)
print("ok", len(V), wb.sheetnames)
