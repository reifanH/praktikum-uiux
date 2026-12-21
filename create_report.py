from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent
LOGO = ROOT / "logo.png"
SHOTS = ROOT / "screenshots"
REPO = "https://github.com/reifanH/praktikum-uiux.git"

doc = Document()
section = doc.sections[0]
section.top_margin = Inches(0.65)
section.bottom_margin = Inches(0.65)
section.left_margin = Inches(0.75)
section.right_margin = Inches(0.75)

styles = doc.styles
styles["Normal"].font.name = "Arial"
styles["Normal"].font.size = Pt(11)
styles["Normal"].paragraph_format.line_spacing = 1.08

title_style = styles.add_style("ReportTitle", WD_STYLE_TYPE.PARAGRAPH)
title_style.font.name = "Arial"
title_style.font.size = Pt(18)
title_style.font.bold = True

def heading(text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(14)
    r.font.color.rgb = RGBColor(23, 40, 63)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(5)
    return p

def subheading(text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12)
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(3)
    return p

def add_text(text, bold_prefix=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(5)
    if bold_prefix and text.startswith(bold_prefix):
        r = p.add_run(bold_prefix)
        r.bold = True
        p.add_run(text[len(bold_prefix):])
    else:
        p.add_run(text)
    return p

def add_bullets(items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.add_run(item)

def add_numbered(items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.paragraph_format.space_after = Pt(2)
        p.add_run(item)

def add_screenshot(filename, caption, width=6.4):
    path = ROOT / filename
    if not path.exists():
        path = SHOTS / filename
    if path.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(path), width=Inches(width))
    p = doc.add_paragraph(caption)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].italic = True
    p.runs[0].font.size = Pt(9)

def keep_table_rows(table):
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cantSplit = OxmlElement("w:cantSplit")
        trPr.append(cantSplit)

# Cover
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('LAPORAN PRAKTIKUM MODUL 7\n')
r.bold = True
r.font.size = Pt(18)
r = p.add_run('"JavaScript Function, DOM, dan Event"')
r.bold = True
r.font.size = Pt(16)

if LOGO.exists():
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(6)
    p.add_run().add_picture(str(LOGO), width=Inches(2.55))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(14)
p.add_run("Disusun Oleh:\n").bold = True
p.add_run("MUHAMMAD REIFAN HARDIANSYAH - 0110226165\n").bold = True
p.add_run("Jadwal Kamis, 13.00 - 15.30\n")
p.paragraph_format.space_before = Pt(12)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(24)
p.add_run("PROGRAM STUDI TEKNIK INFORMATIKA\n").bold = True
p.add_run("SEKOLAH TINGGI TEKNOLOGI TERPADU NURUL FIKRI\n")
p.add_run("2026")

doc.add_page_break()

# A
heading("A. Tujuan")
add_numbered([
    "Mahasiswa dapat membuat function tanpa parameter dan dengan parameter serta return.",
    "Mahasiswa dapat mengakses dan memperbarui elemen HTML menggunakan DOM.",
    "Mahasiswa dapat menangani event pengguna dengan addEventListener().",
    "Mahasiswa dapat menggabungkan function, DOM, dan event dalam aplikasi web sederhana.",
])

heading("B. Alat")
add_numbered([
    "Laptop atau komputer",
    "Visual Studio Code",
    "Git dan GitHub",
    "Browser Google Chrome atau Microsoft Edge",
])

heading("C. Teori")
add_text("JavaScript merupakan bahasa pemrograman yang digunakan untuk membuat halaman web menjadi lebih interaktif dan dinamis. JavaScript dapat mengatur berbagai tindakan pada halaman web, seperti menampilkan pesan, mengubah teks, mengatur warna, membaca input pengguna, dan menjalankan perintah ketika tombol diklik.")
add_text("Function adalah sekumpulan perintah untuk menjalankan tugas tertentu agar kode lebih terstruktur dan dapat digunakan kembali. Function dapat dibuat tanpa parameter maupun menggunakan parameter. Parameter menerima data saat fungsi dipanggil, sedangkan argumen adalah nilai yang diberikan. Perintah return mengembalikan hasil agar dapat diproses pada bagian berikutnya.")
add_text("Document Object Model (DOM) merupakan representasi struktur dokumen HTML yang memungkinkan JavaScript mengakses dan memanipulasi elemen. Metode yang digunakan meliputi getElementById(), querySelector(), textContent, createElement(), appendChild(), dan remove().")
add_text("Event adalah tindakan pengguna pada halaman web, misalnya mengklik tombol atau mengetik pada input. addEventListener() digunakan untuk menjalankan function sebagai respons atas event tertentu.")
add_text("Pada aplikasi penilaian mahasiswa, data dibaca melalui properti value, divalidasi, diproses menggunakan function, lalu ditampilkan ke elemen HTML dan tabel secara dinamis.")

doc.add_page_break()

# D
heading("D. Laporan Praktikum")
subheading("1. Tangkap Layar Skrip")
script_shots = [
    ("Screenshot 2026-12-22 000047.png", "Gambar 1. Skrip Percobaan 1 - Function"),
    ("Screenshot 2026-12-22 000107.png", "Gambar 2. Skrip Percobaan 2 - Parameter dan Return"),
    ("Screenshot 2026-12-22 000123.png", "Gambar 3. Skrip Percobaan 3 - Manipulasi DOM"),
    ("Screenshot 2026-12-22 000140.png", "Gambar 4. Skrip Percobaan 4 - Event Input"),
    ("Screenshot 2026-12-22 000205.png", "Gambar 5. Skrip Percobaan 5 - Tambah dan Hapus Elemen"),
]
for filename, caption in script_shots:
    add_screenshot(filename, caption, width=6.4)

subheading("2. Tangkap Layar Hasil Tampilan Web")
result_shots = [
    ("index.png", "Gambar 6. Halaman utama navigasi praktikum"),
    ("percobaan1.png", "Gambar 7. Hasil Percobaan 1 - Function"),
    ("percobaan2.png", "Gambar 8. Hasil Percobaan 2 - Perhitungan Luas"),
    ("percobaan3.png", "Gambar 9. Hasil Percobaan 3 - Manipulasi DOM"),
    ("percobaan4.png", "Gambar 10. Hasil Percobaan 4 - Event Input"),
    ("percobaan5.png", "Gambar 11. Hasil Percobaan 5 - Tambah dan Hapus Elemen"),
]
for filename, caption in result_shots:
    add_screenshot(filename, caption, width=6.4)

subheading("3. Analisa")
subheading("Analisa Skrip")
add_text("Percobaan pertama menggunakan function salam() untuk menampilkan pesan melalui kotak dialog ketika tombol diklik. Fungsi dipanggil melalui addEventListener() sehingga pemanggilan function dipisahkan dari struktur HTML.")
add_text("Percobaan kedua menggunakan function hitungLuas(panjang, lebar) yang menerima dua parameter dan mengembalikan hasil perkalian melalui return. Nilai dimasukkan pengguna, dikonversi dengan Number(), lalu hasilnya ditampilkan pada halaman menggunakan textContent.")
add_text("Percobaan ketiga menggunakan getElementById() untuk mengambil elemen judul dan deskripsi. Isi teks serta warna judul diperbarui setelah tombol diklik. Perubahan tersebut dilakukan melalui manipulasi DOM.")
add_text("Percobaan keempat menggunakan querySelector() untuk membaca input nama dan elemen pesan. Event input membuat pesan sapaan diperbarui langsung saat pengguna mengetik. Data dikosongkan dari spasi berlebih menggunakan trim().")
add_text("Percobaan kelima menggunakan createElement(), appendChild(), dan remove(). Setiap nama dibuat sebagai elemen li baru dan dilengkapi tombol Hapus. Tombol Hapus memiliki event listener yang menghapus elemen induknya.")

subheading("Analisa Tampilan Web")
add_text("Hasil percobaan menunjukkan lima fitur interaktif telah berjalan. Pada percobaan pertama tombol menampilkan pesan. Percobaan kedua menghitung luas berdasarkan panjang dan lebar. Percobaan ketiga mengubah teks dan warna judul.")
add_text("Pada percobaan keempat pesan berubah otomatis sesuai nama yang diketik. Pada percobaan kelima pengguna dapat menambah beberapa nama dan menghapus nama tertentu tanpa memuat ulang halaman.")

heading("E. Praktikum Mandiri")
subheading("1. Tangkap Layar Skrip")
add_screenshot("mandiri.png", "Gambar 7. Program Penilaian Mahasiswa")

subheading("2. Tangkap Layar Hasil Tampilan Web")
add_screenshot("mandiri.png", "Gambar 8. Hasil input Andi, Anton, dan Budi")

subheading("3. Analisa")
subheading("Analisa Skrip")
add_text("Program Penilaian Mahasiswa menggabungkan function, DOM, event, dan percabangan. Function cekKelulusan(nilai) menerima nilai, mengembalikan Lulus jika nilai >= 60, dan Tidak Lulus jika nilai kurang dari 60.")
add_text("Tombol Proses Nilai menggunakan addEventListener(\"click\", function()). Program membaca nama dan nilai dengan value, melakukan trim() pada nama, serta memvalidasi nilai agar tidak kosong dan berada pada rentang 0 sampai 100.")
add_text("Setelah data valid, nilai dikonversi menjadi angka menggunakan Number(). Status kelulusan ditentukan melalui function. Baris tabel baru dibuat menggunakan createElement(\"tr\") lalu ditambahkan dengan appendChild().")

subheading("Analisa Tampilan Web")
add_text("Program berhasil menerima nama dan nilai mahasiswa. Jika nama kosong atau nilai berada di luar rentang 0–100, aplikasi menampilkan pesan kesalahan dan tidak menambah data ke tabel.")
add_text("Contoh hasil: Andi bernilai 90 berstatus Lulus, Anton bernilai 50 berstatus Tidak Lulus, dan Budi bernilai 80 berstatus Lulus. Tombol Reset menghapus seluruh isi tabel dan mengembalikan formulir ke kondisi awal.")

heading("F. Kesimpulan")
add_text("Praktikum ini memberikan pemahaman tentang function, parameter dan return, manipulasi DOM, serta event listener pada JavaScript. Kelima percobaan menunjukkan bagaimana JavaScript membuat halaman web menjadi interaktif.")
add_text("Pada Praktikum Mandiri, function digunakan untuk menentukan kelulusan, DOM digunakan untuk membaca dan memperbarui elemen HTML, dan event listener digunakan untuk menjalankan proses saat tombol diklik. Validasi input juga memastikan data yang diproses valid.")

heading("G. Link Repository")
p = doc.add_paragraph()
p.add_run("Link Repository : ").bold = True
r = p.add_run(REPO)
r.font.color.rgb = RGBColor(49, 89, 166)

# H
heading("H. Hasil Pekerjaan")
add_text("Source code telah disusun dalam folder app dan dapat dijalankan melalui browser. Laporan ini disusun berdasarkan hasil implementasi dan tangkapan layar yang diambil dari tampilan aplikasi.")

docx_path = ROOT / "LAPORAN PRAKTIKUM 07 - MUHAMMAD REIFAN HARDIANSYAH - 0110226165.docx"
doc.save(docx_path)

# PDF via reportlab for a portable file
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image, PageBreak, KeepTogether

pdf_path = ROOT / "LAPORAN PRAKTIKUM 07 - MUHAMMAD REIFAN HARDIANSYAH - 0110226165.pdf"
pdf = SimpleDocTemplate(str(pdf_path), pagesize=A4, rightMargin=54, leftMargin=54, topMargin=42, bottomMargin=42)
styles = getSampleStyleSheet()
styles.add(ParagraphStyle(name="CenterTitle", parent=styles["Title"], alignment=TA_CENTER, fontName="Helvetica-Bold", fontSize=16, leading=20))
styles.add(ParagraphStyle(name="Cover", parent=styles["Normal"], alignment=TA_CENTER, fontSize=11, leading=16))
styles.add(ParagraphStyle(name="Section", parent=styles["Heading1"], fontName="Helvetica-Bold", fontSize=13, textColor=colors.HexColor("#17283f"), leading=16, spaceBefore=8, spaceAfter=5))
styles.add(ParagraphStyle(name="Sub", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=11, leading=14, spaceBefore=6, spaceAfter=4))
body = ParagraphStyle(name="Body", parent=styles["BodyText"], fontName="Helvetica", fontSize=9.5, leading=13, spaceAfter=5)

story = []
story.append(Paragraph("LAPORAN PRAKTIKUM MODUL 7", styles["CenterTitle"]))
story.append(Paragraph('"JavaScript Function, DOM, dan Event"', styles["CenterTitle"]))
story.append(Spacer(1, 24))
if LOGO.exists():
    logo = Image(str(LOGO), width=168, height=168)
    logo.hAlign = "CENTER"
    story.append(logo)
story.append(Spacer(1, 18))
story.append(Paragraph("Disusun Oleh:", styles["Cover"]))
story.append(Paragraph("MUHAMMAD REIFAN HARDIANSYAH - 0110226165", styles["Cover"]))
story.append(Paragraph("Jadwal Kamis, 13.00 - 15.30", styles["Cover"]))
story.append(Spacer(1, 26))
story.append(Paragraph("PROGRAM STUDI TEKNIK INFORMATIKA", styles["Cover"]))
story.append(Paragraph("SEKOLAH TINGGI TEKNOLOGI TERPADU NURUL FIKRI", styles["Cover"]))
story.append(Paragraph("2026", styles["Cover"]))
story.append(PageBreak())

story.append(Paragraph("A. Tujuan", styles["Section"]))
for i, text in enumerate([
    "Mahasiswa dapat membuat function tanpa parameter dan dengan parameter serta return.",
    "Mahasiswa dapat mengakses dan memperbarui elemen HTML menggunakan DOM.",
    "Mahasiswa dapat menangani event pengguna dengan addEventListener().",
    "Mahasiswa dapat menggabungkan function, DOM, dan event dalam aplikasi web sederhana.",
], 1): story.append(Paragraph(f"{i}. {text}", body))

story.append(Paragraph("B. Alat", styles["Section"]))
for i, text in enumerate(["Laptop atau komputer", "Visual Studio Code", "Git dan GitHub", "Browser Google Chrome atau Microsoft Edge"], 1):
    story.append(Paragraph(f"{i}. {text}", body))

story.append(Paragraph("C. Teori", styles["Section"]))
for text in [
    "JavaScript merupakan bahasa pemrograman yang digunakan untuk membuat halaman web menjadi lebih interaktif dan dinamis.",
    "Function adalah sekumpulan perintah untuk menjalankan tugas tertentu. Function dapat dibuat tanpa parameter maupun menggunakan parameter dan dapat mengembalikan nilai dengan return.",
    "Document Object Model (DOM) memungkinkan JavaScript mengakses dan memanipulasi elemen HTML melalui getElementById(), querySelector(), textContent, createElement(), appendChild(), dan remove().",
    "Event merupakan tindakan pengguna pada halaman web. addEventListener() digunakan untuk menjalankan function sebagai respons terhadap event.",
]:
    story.append(Paragraph(text, body))
story.append(PageBreak())

story.append(Paragraph("D. Laporan Praktikum", styles["Section"]))
story.append(Paragraph("1. Tangkap Layar Skrip", styles["Sub"]))
for file, caption in [
    ("Screenshot 2026-12-22 000047.png", "Gambar 1. Skrip Percobaan 1 - Function"),
    ("Screenshot 2026-12-22 000107.png", "Gambar 2. Skrip Percobaan 2 - Parameter dan Return"),
    ("Screenshot 2026-12-22 000123.png", "Gambar 3. Skrip Percobaan 3 - Manipulasi DOM"),
    ("Screenshot 2026-12-22 000140.png", "Gambar 4. Skrip Percobaan 4 - Event Input"),
    ("Screenshot 2026-12-22 000205.png", "Gambar 5. Skrip Percobaan 5 - Tambah dan Hapus Elemen"),
]:
    path = ROOT / file
    if path.exists():
        story.append(Image(str(path), width=470, height=265))
        story.append(Paragraph(caption, ParagraphStyle(name="Cap", parent=body, alignment=TA_CENTER, fontSize=8)))

story.append(Paragraph("2. Tangkap Layar Hasil Tampilan Web", styles["Sub"]))
for file, caption in [
    ("index.png", "Gambar 6. Halaman Utama Navigasi Praktikum"),
    ("percobaan1.png", "Gambar 7. Hasil Percobaan 1 - Function"),
    ("percobaan2.png", "Gambar 8. Hasil Percobaan 2 - Perhitungan Luas"),
    ("percobaan3.png", "Gambar 9. Hasil Percobaan 3 - Manipulasi DOM"),
    ("percobaan4.png", "Gambar 10. Hasil Percobaan 4 - Event Input"),
    ("percobaan5.png", "Gambar 11. Hasil Percobaan 5 - Tambah dan Hapus Elemen"),
]:
    path = SHOTS / file
    if path.exists():
        story.append(Image(str(path), width=470, height=265))
        story.append(Paragraph(caption, ParagraphStyle(name="Cap2", parent=body, alignment=TA_CENTER, fontSize=8)))

story.append(Paragraph("3. Analisa", styles["Sub"]))
story.append(Paragraph("Analisa Skrip", styles["Sub"]))
for text in [
    "Percobaan pertama menggunakan function salam() dan addEventListener() untuk menampilkan pesan.",
    "Percobaan kedua menggunakan function hitungLuas(panjang, lebar) dengan parameter dan return.",
    "Percobaan ketiga menggunakan getElementById(), textContent, dan style.color untuk memanipulasi DOM.",
    "Percobaan keempat menggunakan querySelector() dan event input untuk membaca nilai yang diketik pengguna.",
    "Percobaan kelima menggunakan createElement(), appendChild(), dan remove() untuk mengelola elemen daftar.",
]:
    story.append(Paragraph(text, body))
story.append(Paragraph("Analisa Tampilan Web", styles["Sub"]))
for text in [
    "Kelima percobaan berhasil menampilkan fitur interaktif mulai dari pesan, perhitungan, perubahan tampilan, pembacaan input, hingga penambahan dan penghapusan data.",
]:
    story.append(Paragraph(text, body))

story.append(Paragraph("E. Praktikum Mandiri", styles["Section"]))
story.append(Paragraph("1. Tangkap Layar Skrip", styles["Sub"]))
story.append(Paragraph("2. Tangkap Layar Hasil Tampilan Web", styles["Sub"]))
if (SHOTS / "mandiri.png").exists():
    story.append(Image(str(SHOTS / "mandiri.png"), width=470, height=265))
    story.append(Paragraph("Gambar 7. Hasil Aplikasi Penilaian Mahasiswa", ParagraphStyle(name="Cap3", parent=body, alignment=TA_CENTER, fontSize=8)))
story.append(Paragraph("3. Analisa", styles["Sub"]))
story.append(Paragraph("Analisa Skrip", styles["Sub"]))
for text in [
    "Function cekKelulusan(nilai) menentukan status Lulus untuk nilai minimal 60 dan Tidak Lulus untuk nilai di bawah 60.",
    "Program membaca input menggunakan value, memvalidasi nama dan rentang nilai 0–100, lalu memanggil function untuk menentukan status.",
    "Element baris tabel ditambahkan secara dinamis menggunakan createElement() dan appendChild().",
]:
    story.append(Paragraph(text, body))
story.append(Paragraph("Analisa Tampilan Web", styles["Sub"]))
story.append(Paragraph("Andi dengan nilai 90 berstatus Lulus, Anton dengan nilai 50 berstatus Tidak Lulus, dan Budi dengan nilai 80 berstatus Lulus.", body))

story.append(Paragraph("F. Kesimpulan", styles["Section"]))
story.append(Paragraph("JavaScript dapat menggabungkan function, DOM, dan event untuk membangun aplikasi web sederhana yang interaktif. Praktikum Mandiri berhasil menerima input, memvalidasi data, menentukan kelulusan, serta menampilkan hasil secara dinamis.", body))

story.append(Paragraph("G. Link Repository", styles["Section"]))
story.append(Paragraph(f'<link href="{REPO}" color="#3159a6">{REPO}</link>', body))

story.append(Paragraph("H. Hasil Pekerjaan", styles["Section"]))
story.append(Paragraph("Source code dan laporan telah disimpan dalam satu repository project Modul Praktikum 7.", body))

pdf.build(story)
print(docx_path)
print(pdf_path)
