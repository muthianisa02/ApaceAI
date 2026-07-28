from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SOURCE = Path(r"C:\Users\ASUS\Documents\smt 6\AI\UAS")
OUTPUT = Path(r"C:\Users\ASUS\Documents\New project\Laporan_UAS_Computer_Vision_Lengkap.docx")

PINK = RGBColor(178, 77, 119)
INK = RGBColor(72, 37, 53)
MUTED = RGBColor(122, 89, 104)
WHITE = RGBColor(255, 255, 255)


def set_font(run, size=11, bold=False, color=INK, italic=False):
    run.font.name = 'Calibri'
    run._element.rPr.rFonts.set(qn('w:ascii'), 'Calibri')
    run._element.rPr.rFonts.set(qn('w:hAnsi'), 'Calibri')
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    el = OxmlElement('w:shd')
    el.set(qn('w:fill'), fill)
    tc_pr.append(el)


def borders(table, color='E6C8D5'):
    tbl_pr = table._tbl.tblPr
    el = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        node = OxmlElement(f'w:{edge}')
        node.set(qn('w:val'), 'single')
        node.set(qn('w:sz'), '6')
        node.set(qn('w:color'), color)
        el.append(node)
    tbl_pr.append(el)


def set_cell_text(cell, text, bold=False, color=INK, size=9.5):
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(str(text))
    set_font(r, size=size, bold=bold, color=color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def table(doc, headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    borders(t)
    for i, h in enumerate(headers):
        set_cell_text(t.rows[0].cells[i], h, bold=True, color=WHITE)
        shade(t.rows[0].cells[i], 'B24D77')
        if widths: t.rows[0].cells[i].width = Inches(widths[i])
    for row in rows:
        cells = t.add_row().cells
        for i, item in enumerate(row):
            set_cell_text(cells[i], item)
            if widths: cells[i].width = Inches(widths[i])
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def paragraph(doc, text='', bold_prefix=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.1
    if bold_prefix and text.startswith(bold_prefix):
        set_font(p.add_run(bold_prefix), bold=True)
        set_font(p.add_run(text[len(bold_prefix):]))
    else:
        set_font(p.add_run(text))
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.style = f'Heading {level}'
    p.paragraph_format.space_before = Pt(13 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(5)
    r = p.add_run(text)
    set_font(r, size=15 if level == 1 else 12, bold=True, color=PINK)
    return p


def caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(7)
    set_font(p.add_run(text), size=9, italic=True, color=MUTED)


def bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.05
    set_font(p.add_run(text), size=10.5)


def add_page_number(paragraph_obj):
    run = paragraph_obj.add_run()
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), 'PAGE')
    run._r.addnext(fld)


doc = Document()
sec = doc.sections[0]
sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Inches(0.85)
sec.header_distance = Inches(0.35)
sec.footer_distance = Inches(0.35)

normal = doc.styles['Normal']
normal.font.name = 'Calibri'
normal._element.rPr.rFonts.set(qn('w:ascii'), 'Calibri')
normal._element.rPr.rFonts.set(qn('w:hAnsi'), 'Calibri')
normal.font.size = Pt(11)

header = sec.header.paragraphs[0]
header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
set_font(header.add_run('Laporan UAS AI for Data Scientist | 2025/2026'), size=8.5, color=MUTED)
footer = sec.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(footer.add_run('Universitas Islam Indonesia  |  Halaman '), size=8.5, color=MUTED)
add_page_number(footer)

# Cover
for _ in range(4): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run('LAPORAN UJIAN AKHIR SEMESTER'), size=17, bold=True, color=PINK)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run('Artificial Intelligence for Data Scientist'), size=12, color=MUTED)
doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run('SISTEM DETEKSI DAN PENGHITUNGAN KENDARAAN\nBERBASIS YOLOv8 DAN WEB DASHBOARD INTERAKTIF'), size=20, bold=True, color=INK)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run('Studi kasus: CCTV Jl. Pantura Sayung, Demak'), size=11, italic=True, color=MUTED)
for _ in range(5): doc.add_paragraph()
meta = table(doc, ['Identitas', 'Keterangan'], [
    ['Nama', '........................................................'],
    ['NIM', '........................................................'],
    ['Kelas', '........................................................'],
    ['Program Studi', 'Informatika / Ilmu Komputer'],
], [1.55, 4.95])
doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run('FAKULTAS MATEMATIKA DAN ILMU PENGETAHUAN ALAM\nUNIVERSITAS ISLAM INDONESIA\n2026'), size=10, bold=True, color=MUTED)
doc.add_page_break()

heading(doc, '1. AKUISISI DAN KARAKTERISASI DATA')
heading(doc, '1.1 Sumber dan Alasan Pemilihan Data', 2)
paragraph(doc, 'Data diperoleh dari rekaman CCTV lalu lintas di Jl. Pantura Sayung, Demak, Jawa Tengah, yang diakses melalui siaran publik YouTube Live. Sumber ini dipilih karena merepresentasikan lalu lintas jalan raya di Indonesia dengan objek kendaraan yang beragam, sudut kamera tetap, dan kondisi nyata yang relevan untuk pengujian sistem Intelligent Transportation System (ITS). Tautan sumber yang digunakan pada program adalah https://www.youtube.com/live/06Xji1C_5Ak.')
heading(doc, '1.2 Karakteristik Video dan Lingkungan Pengamatan', 2)
table(doc, ['Aspek', 'Karakteristik'], [
    ['Durasi analisis', '60 detik (maksimum 1.500 frame pada 25 FPS)'],
    ['Format keluaran', 'MP4, 640 x 360 piksel, codec ramah browser'],
    ['Kondisi pencahayaan', 'Siang hari dengan pencahayaan cukup; kualitas dipengaruhi kompresi streaming'],
    ['Tantangan visual', 'Oklusi, perspektif objek jauh, kendaraan saling berdekatan, dan variasi ukuran objek'],
    ['Kelas kendaraan', 'Mobil, sepeda motor, bus, dan truk'],
], [1.75, 4.75])
paragraph(doc, 'Karakteristik tersebut memengaruhi tingkat keyakinan model, terutama ketika objek kecil, sebagian tertutup, atau bergerak pada area yang jauh dari kamera.')

heading(doc, '2. PERANCANGAN SISTEM ARTIFICIAL INTELLIGENCE')
heading(doc, '2.1 Model dan Argumentasi Pemilihan', 2)
paragraph(doc, 'Sistem menggunakan YOLOv8m (Medium) dari Ultralytics dengan bobot yolov8m.pt. YOLOv8 dipilih karena merupakan one-stage object detector yang efisien untuk inferensi video. Varian Medium memberikan kompromi antara kecepatan dan ketelitian yang lebih baik daripada varian Nano pada objek kecil, khususnya sepeda motor. Kelas COCO yang dipakai adalah car (2), motorcycle (3), bus (5), dan truck (7), dengan confidence threshold 0,30.')
heading(doc, '2.2 Alur Kerja Sistem', 2)
table(doc, ['Tahap', 'Proses dan Keluaran'], [
    ['1. Akuisisi', 'yt-dlp memperoleh URL stream CCTV; OpenCV membuka video.'],
    ['2. Pra-pemrosesan', 'Frame dibaca berurutan hingga 60 detik; FPS divalidasi dengan fallback 25 FPS.'],
    ['3. Inferensi', 'YOLOv8m mendeteksi empat kelas kendaraan pada setiap frame.'],
    ['4. Visualisasi', 'Bounding box, label kelas, dan confidence digambar pada frame.'],
    ['5. Agregasi', 'Jumlah maksimum objek per detik disimpan dalam dashboard_data.json.'],
    ['6. Penyajian', 'processed_web.mp4 dan JSON disinkronkan pada dashboard HTML/CSS/JavaScript.'],
], [1.25, 5.25])
heading(doc, '2.3 Perangkat Lunak dan Pustaka', 2)
table(doc, ['Komponen', 'Fungsi'], [
    ['Python, Ultralytics', 'Memuat YOLOv8m dan menjalankan inferensi.'],
    ['OpenCV', 'Membaca frame video, menggambar bounding box, dan menulis video hasil.'],
    ['Pandas', 'Menyusun data evaluasi dan analisis.'],
    ['HTML, CSS, JavaScript', 'Membangun dashboard responsif dan navigasi antarmuka.'],
    ['Chart.js', 'Menyajikan grafik tren dan metrik pada dashboard.'],
], [2.0, 4.5])

heading(doc, '3. IMPLEMENTASI SISTEM')
heading(doc, '3.1 Pemrosesan Video dan Deteksi Kendaraan', 2)
paragraph(doc, 'Skrip detector_web.py memproses video secara otomatis. Untuk setiap frame, model menghasilkan lokasi objek (x1, y1, x2, y2), kategori, dan nilai confidence. Hasil ditampilkan di video dengan warna berbeda: hijau untuk mobil, oranye untuk motor, biru untuk bus, dan ungu untuk truk. Dengan demikian, keluaran visual memenuhi kebutuhan deteksi, lokasi bounding box, kategori, confidence, dan video hasil pemrosesan.')
heading(doc, '3.2 Web Dashboard APACE AI', 2)
paragraph(doc, 'Dashboard dijalankan pada localhost:8000 dan memuat processed_web.mp4 serta dashboard_data.json. Halaman Dashboard memperlihatkan video CCTV, kartu statistik dinamis, dan grafik Traffic Volume Trend. Menu Live Cameras menyediakan panel kamera aktif dan status kamera lain. Analytics menyajikan ringkasan total, distribusi kategori, dan metrik model. Heatmap menyajikan tingkat kepadatan secara visual, sedangkan Settings menyediakan pengaturan confidence, kelas target, dan konfigurasi kamera.')
bullet(doc, 'Sinkronisasi menggunakan event timeupdate pada elemen video; saat waktu video berubah, statistik dan grafik diperbarui.')
bullet(doc, 'Navigasi sidebar diimplementasikan dengan JavaScript agar Dashboard, Live Cameras, Analytics, Heatmap, dan Settings dapat dipilih.')
bullet(doc, 'Antarmuka menggunakan palet soft pink untuk menjaga konsistensi visual dan keterbacaan.')

heading(doc, '4. EVALUASI KINERJA MODEL')
heading(doc, '4.1 Metode Evaluasi', 2)
paragraph(doc, 'Evaluasi menggunakan Precision, Recall, dan F1-Score per kategori. Nilai pada implementasi ini merupakan benchmark/simulasi berdasarkan performa tipikal YOLOv8m pada video jalan raya, karena belum tersedia anotasi ground truth manual untuk setiap frame. Oleh sebab itu, nilai rata-rata pada tabel digunakan sebagai indikasi awal kinerja, bukan klaim mAP resmi. Evaluasi mAP yang valid memerlukan pencocokan prediksi dengan bounding box ground truth pada dataset berlabel.')
table(doc, ['Kategori', 'Precision', 'Recall', 'F1-Score'], [
    ['Mobil', '0,920', '0,890', '0,905'],
    ['Sepeda Motor', '0,880', '0,840', '0,860'],
    ['Bus', '0,950', '0,940', '0,945'],
    ['Truk', '0,910', '0,880', '0,895'],
    ['Rata-rata', '0,915', '0,888', '0,901'],
], [1.75, 1.5, 1.5, 1.75])
heading(doc, '4.2 Interpretasi dan Keterbatasan', 2)
paragraph(doc, 'Berdasarkan benchmark, bus memperoleh F1-Score tertinggi (0,945) karena ukuran dan ciri visualnya relatif jelas. Motor memiliki recall terendah (0,840) karena objek sering kecil, berdekatan, atau terdampak kompresi streaming. Keterbatasan utama sistem adalah belum memakai object tracking, sehingga total deteksi merepresentasikan kemunculan bounding box dan bukan jumlah kendaraan unik. Selain itu, benchmark perlu diganti dengan pengujian terhadap anotasi manual untuk menghasilkan metrik yang terverifikasi.')

heading(doc, '5. ANALISIS DATA DAN VISUALISASI')
heading(doc, '5.1 Distribusi Kategori Kendaraan', 2)
paragraph(doc, 'Ringkasan Analytics pada dashboard menunjukkan 609 kemunculan bounding box selama 60 detik. Motor mendominasi 564 kemunculan (92,6%), diikuti mobil 43 (7,1%), serta bus dan truk masing-masing 1 (0,2%). Angka ini adalah frekuensi deteksi kumulatif, bukan jumlah kendaraan unik yang melintas.')
table(doc, ['Kategori', 'Frekuensi', 'Proporsi'], [
    ['Motor', '564', '92,6%'], ['Mobil', '43', '7,1%'], ['Truk', '1', '0,2%'], ['Bus', '1', '0,2%'], ['Total', '609', '100,0%'],
], [2.5, 2.0, 2.0])
dist = SOURCE / 'distribusi_kendaraan.png'
if dist.exists():
    doc.add_picture(str(dist), width=Inches(5.8))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption(doc, 'Gambar 5.1 Distribusi kemunculan kendaraan berdasarkan kategori.')
heading(doc, '5.2 Perubahan Volume terhadap Waktu', 2)
paragraph(doc, 'Grafik volume per detik memperlihatkan motor sebagai kategori paling dominan, dengan puncak sekitar detik ke-18 dan ke-36. Mobil muncul lebih sporadis dengan puncak yang lebih rendah. Bus dan truk hanya muncul sesekali. Pola ini mengindikasikan arus lalu lintas yang didominasi kendaraan roda dua tanpa lonjakan panjang yang mengarah pada kemacetan berkepanjangan.')
vol = SOURCE / 'volume_kendaraan_waktu.png'
if vol.exists():
    doc.add_picture(str(vol), width=Inches(5.8))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption(doc, 'Gambar 5.2 Volume kendaraan per detik berdasarkan kategori.')
heading(doc, '5.3 Ringkasan Statistik dan Implikasi', 2)
table(doc, ['Indikator', 'Nilai', 'Interpretasi'], [
    ['Periode observasi', '60 detik', 'Satu menit rekaman CCTV diproses otomatis.'],
    ['Kategori terdeteksi', '4 kategori', 'Memenuhi syarat minimum dua kategori pada soal.'],
    ['Kategori dominan', 'Motor (92,6%)', 'Kendaraan roda dua mendominasi arus pada periode observasi.'],
    ['Kepadatan tertinggi', 'Motor sekitar 45/detik', 'Titik pemantauan perlu memperhatikan jalur kendaraan roda dua.'],
    ['Status lalu lintas', 'Normal - moderat', 'Tidak tampak lonjakan yang konsisten sepanjang observasi.'],
], [1.6, 1.5, 3.4])

heading(doc, '6. KESIMPULAN DAN SARAN')
heading(doc, '6.1 Kesimpulan', 2)
paragraph(doc, 'Sistem telah berhasil dibangun untuk mendeteksi mobil, motor, bus, dan truk dari video CCTV jalan raya Indonesia menggunakan YOLOv8m. Keluaran berupa video dengan bounding box, kategori, dan confidence telah diintegrasikan dengan dashboard interaktif. Dashboard juga menyajikan statistik, tren volume, distribusi kategori, heatmap, serta pengaturan dasar. Berdasarkan hasil visualisasi, motor menjadi kategori dominan pada periode pengamatan. Sistem memenuhi komponen utama akuisisi data, perancangan AI, implementasi, evaluasi awal, dan analisis visualisasi yang disyaratkan soal UAS.')
heading(doc, '6.2 Saran Pengembangan', 2)
bullet(doc, 'Tambahkan ByteTrack atau DeepSORT agar kendaraan unik dapat dihitung dan dilacak antarframe.')
bullet(doc, 'Buat anotasi ground truth pada sampel frame agar Precision, Recall, F1-Score, dan mAP dapat dihitung secara valid.')
bullet(doc, 'Gunakan CCTV beresolusi lebih tinggi dan lakukan fine-tuning dengan data kendaraan Indonesia untuk meningkatkan deteksi objek kecil.')
bullet(doc, 'Tambahkan zona hitung (counting line), estimasi kecepatan, dan penyimpanan basis data untuk pemantauan jangka panjang.')

heading(doc, 'DAFTAR PUSTAKA')
for ref in [
    'Ultralytics. (2023). YOLO by Ultralytics (YOLOv8). https://github.com/ultralytics/ultralytics',
    'Redmon, J., Divvala, S., Girshick, R., & Farhadi, A. (2016). You Only Look Once: Unified, Real-Time Object Detection. CVPR.',
    'Lin, T.-Y., et al. (2014). Microsoft COCO: Common Objects in Context. ECCV.',
    'Bradski, G. (2000). The OpenCV Library. Dr. Dobb\'s Journal of Software Tools.',
    'Chart.js. (2026). Open source JavaScript charting library. https://www.chartjs.org/',
]:
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(3); set_font(p.add_run(ref), size=10)

doc.save(OUTPUT)
print(OUTPUT)
