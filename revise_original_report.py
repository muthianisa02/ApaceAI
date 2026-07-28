from pathlib import Path
from shutil import copy2
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

SOURCE = Path(r"C:\Users\ASUS\Documents\smt 6\AI\UAS\Laporan_UAS_Computer_Vision.docx")
WORKDIR = Path(r"C:\Users\ASUS\Documents\New project\report_revisi")
OUTPUT = Path(r"C:\Users\ASUS\Documents\New project\Laporan_UAS_Computer_Vision_Revisi.docx")
FLOWCHART = WORKDIR / "flowchart_alur_kerja_sistem.png"
WORKDIR.mkdir(exist_ok=True)


def font(size, bold=False):
    name = 'C:/Windows/Fonts/arialbd.ttf' if bold else 'C:/Windows/Fonts/arial.ttf'
    return ImageFont.truetype(name, size)


def centered(draw, box, text, fnt, color):
    left, top, right, bottom = box
    lines = text.split('\n')
    heights = [draw.textbbox((0, 0), line, font=fnt)[3] for line in lines]
    y = (top + bottom - sum(heights) - 8 * (len(lines) - 1)) / 2
    for line, h in zip(lines, heights):
        width = draw.textbbox((0, 0), line, font=fnt)[2]
        draw.text(((left + right - width) / 2, y), line, font=fnt, fill=color)
        y += h + 8


def arrow(draw, a, b):
    draw.line([a, b], fill='#4F6B86', width=5)
    x, y = b
    if abs(b[0] - a[0]) >= abs(b[1] - a[1]):
        points = [(x, y), (x - 15, y - 9), (x - 15, y + 9)] if x > a[0] else [(x, y), (x + 15, y - 9), (x + 15, y + 9)]
    else:
        points = [(x, y), (x - 9, y - 15), (x + 9, y - 15)] if y > a[1] else [(x, y), (x - 9, y + 15), (x + 9, y + 15)]
    draw.polygon(points, fill='#4F6B86')


def create_flowchart():
    image = Image.new('RGB', (1600, 850), 'white')
    draw = ImageDraw.Draw(image)
    title_font, box_font = font(34, True), font(25, True)
    title = 'ALUR KERJA SISTEM DETEKSI KENDARAAN'
    title_width = draw.textbbox((0, 0), title, font=title_font)[2]
    draw.text(((1600 - title_width) / 2, 32), title, font=title_font, fill='#284B63')
    boxes = [
        (80, 150, 510, 310, 'Akuisisi Video CCTV\n(YouTube Live)'),
        (585, 150, 1015, 310, 'Ekstraksi & Pembacaan\nFrame dengan OpenCV'),
        (1090, 150, 1520, 310, 'Inferensi YOLOv8m\n(confidence >= 0,30)'),
        (1090, 515, 1520, 675, 'Dashboard Interaktif\nHTML, CSS, JavaScript'),
        (585, 515, 1015, 675, 'Agregasi per Detik\ndashboard_data.json'),
        (80, 515, 510, 675, 'Video Hasil Deteksi\nbounding box + label + confidence'),
    ]
    for box in boxes:
        draw.rounded_rectangle(box[:4], radius=22, fill='#E9F0F5', outline='#4F6B86', width=4)
        centered(draw, box[:4], box[4], box_font, '#203040')
    arrow(draw, (510, 230), (585, 230))
    arrow(draw, (1015, 230), (1090, 230))
    arrow(draw, (1305, 310), (1305, 515))
    arrow(draw, (1090, 595), (1015, 595))
    arrow(draw, (585, 595), (510, 595))
    image.save(FLOWCHART)


def insert_after(paragraph, new_paragraph):
    paragraph._p.addnext(new_paragraph._p)


create_flowchart()
copy2(SOURCE, OUTPUT)
doc = Document(OUTPUT)

workflow = next(p for p in doc.paragraphs if p.text.startswith('Sistem dirancang dengan arsitektur dua lapis:'))
note = doc.add_paragraph()
note.paragraph_format.space_before = Pt(5)
note.paragraph_format.space_after = Pt(4)
note.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = note.add_run('Flowchart berikut merangkum alur pemrosesan dari video CCTV hingga dashboard.')
r.italic = True
insert_after(workflow, note)

pic = doc.add_paragraph()
pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
pic_run = pic.add_run()
pic_run.add_picture(str(FLOWCHART), width=Inches(6.05))
insert_after(note, pic)

cap = doc.add_paragraph()
cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
cap.paragraph_format.space_before = Pt(3)
cap.paragraph_format.space_after = Pt(8)
cap.add_run('Gambar 2.1  Flowchart Alur Kerja Sistem Deteksi Kendaraan').italic = True
insert_after(pic, cap)

# Keep the original report, but complete the required descriptive-statistics interpretation.
volume = next(p for p in doc.paragraphs if p.text.startswith('Line chart menunjukkan tren volume kendaraan per detik'))
stats = doc.add_paragraph()
stats.paragraph_format.space_before = Pt(4)
stats.paragraph_format.space_after = Pt(6)
stats.add_run('Ringkasan statistik. ').bold = True
stats.add_run('Total 609 kemunculan bounding box pada periode 60 detik setara dengan rata-rata 10,15 deteksi per detik. Nilai ini menggambarkan frekuensi kemunculan hasil deteksi, bukan jumlah kendaraan unik, karena sistem belum menggunakan object tracking.')
insert_after(volume, stats)

doc.save(OUTPUT)
print(OUTPUT)
