import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def create_report():
    doc = docx.Document()

    # Set page margins (Normal: 1 inch / 2.54 cm all around)
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    # Set default style to Times New Roman 12
    normal_style = doc.styles['Normal']
    normal_font = normal_style.font
    normal_font.name = 'Times New Roman'
    normal_font.size = Pt(12)
    normal_font.color.rgb = RGBColor(0, 0, 0)
    normal_style.paragraph_format.line_spacing = 1.15
    normal_style.paragraph_format.space_after = Pt(6)

    # -------------------------------------------------------------
    # HALAMAN SAMPUL (COVER)
    # -------------------------------------------------------------
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(20)
    p_title.paragraph_format.space_after = Pt(4)
    run = p_title.add_run("LAPORAN PRAKTIKUM REKAYASA API\n")
    run.bold = True
    run.font.size = Pt(16)
    
    run_sub = p_title.add_run("PRAKTIKUM 5: KEAMANAN API\n(Autentikasi API Key, JSON Web Token, dan Otorisasi Role)")
    run_sub.bold = True
    run_sub.font.size = Pt(14)

    # Logo
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(30)
    p_logo.paragraph_format.space_after = Pt(30)
    logo_path = r"C:\Users\ACER ASPIRE V5\logo_untad_laporan.png"
    if not os.path.exists(logo_path):
        logo_path = r"C:\Users\ACER ASPIRE V5\logo_untad.png"
    if os.path.exists(logo_path):
        p_logo.add_run().add_picture(logo_path, width=Inches(2.2))

    # Identitas Penyusun
    p_author = doc.add_paragraph()
    p_author.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_author.paragraph_format.space_before = Pt(20)
    p_author.paragraph_format.space_after = Pt(40)
    run_disusun = p_author.add_run("Kelompok 1\n\n")
    run_disusun.bold = True
    run_disusun.font.size = Pt(12)
    anggota = [
        ("Nur'aini Asmaningrum", "F5512520081"),
        ("Muh. Zarhan Ali",      "F5512520087"),
        ("Dimas Maulana Yusuf",  "F5512520085"),
        ("Sean Christian Korompu", "F5512520095"),
    ]
    for i, (nama, stb) in enumerate(anggota, 1):
        baris = p_author.add_run(f"{i}. {nama}  ({stb})")
        baris.font.size = Pt(12)
        baris.bold = True
        if i < len(anggota):
            p_author.add_run("\n")

    # Instansi
    p_inst = doc.add_paragraph()
    p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inst.paragraph_format.space_before = Pt(40)
    p_inst.paragraph_format.space_after = Pt(0)
    run_inst = p_inst.add_run(
        "PROGRAM STUDI S1 TEKNIK INFORMATIKA\n"
        "JURUSAN TEKNOLOGI INFORMASI\n"
        "FAKULTAS TEKNIK\n"
        "UNIVERSITAS TADULAKO\n"
        "2026"
    )
    run_inst.bold = True
    run_inst.font.size = Pt(12)

    doc.add_page_break()

    # -------------------------------------------------------------
    # HELPER FORMATTING
    # -------------------------------------------------------------
    def add_h1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(13)
        return p

    def add_h2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(12)
        return p

    def add_code_block(code_text):
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.cell(0, 0)
        cell.width = Inches(6.5)
        set_cell_background(cell, "F4F5F7")
        set_cell_margins(cell, top=100, bottom=100, left=150, right=150)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.05
        r = p.add_run(code_text)
        r.font.name = 'Consolas'
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(30, 30, 30)
        doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # -------------------------------------------------------------
    # A. HASIL PRAKTIKUM (TABEL 5.3)
    # -------------------------------------------------------------
    add_h1("A. Hasil Praktikum (Skenario Pengujian Tabel 5.3)")
    
    p_desc1 = doc.add_paragraph(
        "Pada praktikum ini, dibangun sistem keamanan berlapis untuk API destinasi wisata Sulawesi Tengah. "
        "Server dijalankan melalui Node.js dengan perintah node server.js. Setiap kali server aktif, baris paling atas mencetak identitas kelompok "
        "(Kelompok 1: Nur'aini Asmaningrum, Muh. Zarhan Ali, Dimas Maulana Yusuf, Sean Christian Korompu) dan mencatat nama aplikasi pemanggil berdasarkan API key. "
        "Kelima belas skenario pengujian pada Tabel 5.3 telah diuji secara menyeluruh menggunakan Bruno API Client. "
        "Tabel 1 merangkum parameter request serta perbandingan antara hasil yang diharapkan dengan hasil aktual yang diperoleh pada pengujian."
    )
    p_desc1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Catatan Terminal Server
    p_term_note = doc.add_paragraph()
    r_tn = p_term_note.add_run("Bukti Output Terminal Server saat Inisialisasi dan Request:\n")
    r_tn.bold = True
    add_code_block(
        "Kelompok 1\n"
        "1. Nur'aini Asmaningrum (F5512520081)\n"
        "2. Muh. Zarhan Ali (F5512520087)\n"
        "3. Dimas Maulana Yusuf (F5512520085)\n"
        "4. Sean Christian Korompu (F5512520095)\n"
        "Server berjalan di http://localhost:3000\n"
        "2026-11-01T11:54:02.798Z GET /destinations\n"
        "2026-11-01T11:54:11.910Z GET /destinations\n"
        "2026-11-01T11:55:08.935Z GET /destinations\n"
        "  aplikasi: Aplikasi Wisata Sulteng (Android)\n"
        "2026-11-01T12:45:01.863Z POST /login\n"
        "  aplikasi: Aplikasi Wisata Sulteng (Android)"
    )

    p_tbl_lbl = doc.add_paragraph()
    r_tl = p_tbl_lbl.add_run("Tabel 1. Hasil Pengujian Kelima Belas Skenario Keamanan API (Tabel 5.3)")
    r_tl.bold = True
    p_tbl_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Buat tabel hasil pengujian
    tabel_data = [
        ("No", "Request", "API Key", "Token", "Body / Query", "Hasil Diharapkan", "Hasil Diperoleh", "Status"),
        ("1", "GET /destinations", "tidak ada", "—", "—", "401 Unauthorized", "401 Unauthorized", "Sesuai"),
        ("2", "GET /destinations", "abc (salah)", "—", "—", "401 Unauthorized", "401 Unauthorized", "Sesuai"),
        ("3", "GET /destinations", "benar", "—", "—", "200 OK", "200 OK", "Sesuai"),
        ("4", "POST /login", "benar", "—", "Body A (palu2026)", "401 Unauthorized", "401 Unauthorized", "Sesuai"),
        ("5", "POST /login", "benar", "—", "Body B (kaledo2026)", "200, token editor", "200 OK (Token diterima)", "Sesuai"),
        ("6", "POST /login", "benar", "—", "Body C (tadulako2026)", "200, token admin", "200 OK (Token diterima)", "Sesuai"),
        ("7", "POST /destinations", "benar", "—", "Body D (Air Terjun Wera)", "401 Unauthorized", "401 Unauthorized", "Sesuai"),
        ("8", "POST /destinations", "benar", "editor", "Body D (Air Terjun Wera)", "201 Created, id 6", "201 Created (id: 6)", "Sesuai"),
        ("9", "DELETE /destinations/6", "benar", "editor", "—", "403 Forbidden", "403 Forbidden", "Sesuai"),
        ("10", "DELETE /destinations/6", "benar", "palsu", "—", "401 Unauthorized", "401 Unauthorized", "Sesuai"),
        ("11", "DELETE /destinations/6", "benar", "admin", "—", "204 No Content", "204 No Content", "Sesuai"),
        ("12", "POST /graphql", "benar", "—", "Query A (destinations)", "200, ada data", "200 OK (data JSON)", "Sesuai"),
        ("13", "POST /graphql", "benar", "—", "Query B (mutation create)", "200, ada errors", "200 OK (errors: Belum login)", "Sesuai"),
        ("14", "POST /graphql", "benar", "editor", "Query B (mutation create)", "200, id \"6\"", "200 OK (data.createDestination)", "Sesuai"),
        ("15", "DELETE /destinations/6", "benar", "admin", "—", "204 No Content", "204 No Content", "Sesuai")
    ]

    t1 = doc.add_table(rows=len(tabel_data), cols=8)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_widths = [Inches(0.4), Inches(1.3), Inches(0.8), Inches(0.7), Inches(1.3), Inches(1.1), Inches(1.1), Inches(0.6)]

    for row_idx, row in enumerate(tabel_data):
        for col_idx, text in enumerate(row):
            cell = t1.cell(row_idx, col_idx)
            cell.width = col_widths[col_idx]
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.05
            set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
            if row_idx == 0:
                set_cell_background(cell, "2C3E50")
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(text)
                r.bold = True
                r.font.size = Pt(9)
                r.font.color.rgb = RGBColor(255, 255, 255)
            else:
                if row_idx % 2 == 1:
                    set_cell_background(cell, "F8F9F9")
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if col_idx in [0, 2, 3, 7] else WD_ALIGN_PARAGRAPH.LEFT
                r = p.add_run(text)
                r.font.size = Pt(8.5)
                if col_idx == 7:
                    r.bold = True
                    r.font.color.rgb = RGBColor(39, 174, 96)

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # -------------------------------------------------------------
    # B. ALUR LOGIN BERBASIS TOKEN & DIAGRAM REQUEST DELETE (5c)
    # -------------------------------------------------------------
    add_h1("B. Alur Login Berbasis Token dan Perjalanan Request DELETE")
    
    p_desc2 = doc.add_paragraph(
        "Mekanisme pengamanan API dalam praktikum ini menerapkan autentikasi berbasis token JWT (JSON Web Token) yang ditandatangani secara kriptografis "
        "dengan algoritma HMAC-SHA256. Setiap siklus interaksi antara klien dan server melalui tahapan autentikasi dan otorisasi yang ketat. "
        "Berikut disajikan diagram alur perjalanan request, mulai dari proses login hingga eksekusi request penghapusan data DELETE /destinations/:id."
    )
    p_desc2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Teks Diagram Alur Terstruktur
    add_code_block(
        "+--------------------------------------------------------------------------------------------------+\n"
        "|                 DIAGRAM ALUR: DARI LOGIN HINGGA EKSEKUSI REQUEST DELETE                          |\n"
        "+--------------------------------------------------------------------------------------------------+\n"
        "KLIEN (Bruno/App)                                          SERVER API (server.js)\n"
        "      |                                                              |\n"
        "      | === [FASE 1: LOGIN (POST /login)] ========================== |\n"
        "      | --- (1) POST /login (Header: x-api-key, Body: user & pwd) -> | (Titik 1: Periksa x-api-key)\n"
        "      |                                                              | (Titik 2: Cocokkan hash password)\n"
        "      |                                                              |  scryptSync(pwd, salt) == hash?\n"
        "      | <- (2) Response 200 OK { token: Header.Payload.Signature } - |  Buat token JWT (HS256)\n"
        "      |                                                              |\n"
        "      | === [FASE 2: REQUEST DELETE /destinations/:id] ============= |\n"
        "      | --- (3) DELETE /destinations/6 ----------------------------> | (Titik 1: Validasi API Key)\n"
        "      |         Header: x-api-key                                    |  Apakah terdaftar di api-keys.json?\n"
        "      |         Header: Authorization: Bearer <token>                |    -> Tidak: 401 Unauthorized\n"
        "      |                                                              |\n"
        "      |                                                              | (Titik 2: Validasi Token & TTD)\n"
        "      |                                                              |  Pecah token (H.P.S)\n"
        "      |                                                              |  HMAC-SHA256(H.P, secret) == S?\n"
        "      |                                                              |    -> Tidak cocok: 401 Unauthorized\n"
        "      |                                                              |\n"
        "      |                                                              | (Titik 3: Validasi Masa Berlaku)\n"
        "      |                                                              |  Waktu sekarang > exp?\n"
        "      |                                                              |    -> Kedaluwarsa: 401 Unauthorized\n"
        "      |                                                              |\n"
        "      |                                                              | (Titik 4: Validasi Otorisasi Role)\n"
        "      |                                                              |  Apakah payload.role == 'admin'?\n"
        "      |                                                              |    -> Bukan admin: 403 Forbidden\n"
        "      |                                                              |\n"
        "      |                                                              | (Titik 5: Eksekusi Penghapusan)\n"
        "      |                                                              |  Hapus item dari destinations.json\n"
        "      | <- (4) Response 204 No Content ----------------------------- |  Simpan perubahan data\n"
        "+--------------------------------------------------------------------------------------------------+"
    )

    add_h2("Penjelasan Titik-Titik Pemeriksaan Keamanan:")
    
    p_pt1 = doc.add_paragraph()
    r = p_pt1.add_run("1. Titik 1: Pemeriksaan API Key (Fungsi periksaApiKey)\n")
    r.bold = True
    p_pt1.add_run(
        "Setiap request yang masuk (baik login, query, maupun mutasi data) wajib menyertakan header x-api-key. "
        "Server memeriksa apakah header tersebut ada dan apakah kuncinya tercatat dalam data/api-keys.json. "
        "Jika header tidak disertakan atau kuncinya tidak dikenal, server langsung menghentikan proses dengan melempar error 401 Unauthorized. "
        "Fase ini bertujuan memastikan bahwa hanya aplikasi klien resmi (terdaftar) yang dapat berkomunikasi dengan API."
    )
    p_pt1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    p_pt2 = doc.add_paragraph()
    r = p_pt2.add_run("2. Titik 2: Pemeriksaan Integritas & Tanda Tangan Token (Fungsi bacaToken)\n")
    r.bold = True
    p_pt2.add_run(
        "Ketika klien mengirimkan request yang memerlukan hak akses pengguna, token diambil dari header Authorization: Bearer <token>. "
        "Server memecah token menjadi 3 komponen: Header, Payload, dan Signature. Server menghitung ulang nilai HMAC-SHA256 dari teks (Header.Payload) "
        "menggunakan TOKEN_SECRET rahasia yang tersimpan di server, lalu membandingkannya dengan Signature kiriman klien menggunakan crypto.timingSafeEqual(). "
        "Jika ada karakter payload yang dimanipulasi (seperti pada skenario No 10 di mana role editor diubah menjadi admin secara sepihak), "
        "tanda tangan tidak akan cocok dan request ditolak dengan 401 Unauthorized (Tanda tangan token tidak cocok)."
    )
    p_pt2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    p_pt3 = doc.add_paragraph()
    r = p_pt3.add_run("3. Titik 3: Pemeriksaan Masa Berlaku Token (Expiration Check)\n")
    r.bold = True
    p_pt3.add_run(
        "Setelah tanda tangan terbukti sah, server mendecode payload JSON dan membaca field exp (expiration timestamp). "
        "Server membandingkan nilai exp dengan waktu Unix sistem saat ini (Date.now() / 1000). Jika waktu sekarang telah melewati exp, "
        "token dinyatakan kedaluwarsa dan server menolak request dengan status 401 Unauthorized (Token sudah kedaluwarsa, silakan login kembali)."
    )
    p_pt3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    p_pt4 = doc.add_paragraph()
    r = p_pt4.add_run("4. Titik 4: Pemeriksaan Hak Akses / Otorisasi Role (Fungsi wajibRole)\n")
    r.bold = True
    p_pt4.add_run(
        "Meskipun token sah dan belum kedaluwarsa, tidak semua pengguna diizinkan melakukan operasi berbahaya seperti penghapusan. "
        "Fungsi wajibRole(pengguna, ['admin']) membaca field role pada payload token. Untuk endpoint DELETE /destinations/:id, "
        "hanya role admin yang diperbolehkan. Jika pengguna memiliki role editor (seperti pada skenario No 9) atau viewer, "
        "server menolak request dengan status 403 Forbidden disertai pesan error informatif yang menyebutkan role pengguna saat ini."
    )
    p_pt4.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # -------------------------------------------------------------
    # C. HASIL EKSPERIMEN PENGEMBANGAN (BUTIR 3)
    # -------------------------------------------------------------
    add_h1("C. Hasil Empat Eksperimen Pengembangan")

    # Eksperimen 1
    add_h2("1. Eksperimen 1: Role Baru 'viewer'")
    p_e1_txt = doc.add_paragraph(
        "Pada eksperimen ini, ditambahkan role baru viewer yang diizinkan melakukan login dan membaca data (GET), "
        "tetapi dilarang keras menambah data (POST), mengubah data (PUT), maupun menjalankan GraphQL mutation createDestination. "
        "Server dimodifikasi agar penolakan secara eksplisit mencantumkan nama role viewer."
    )
    p_e1_txt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc.add_paragraph().add_run("Kode yang ditambahkan/diubah pada buat-user.js:").bold = True
    add_code_block(
        "// Menambahkan 'viewer' ke dalam daftar ROLE_SAH\n"
        "const ROLE_SAH = [\"admin\", \"editor\", \"viewer\"];\n"
        "if (!username || !password || !ROLE_SAH.includes(role)) {\n"
        "  console.log(\"Cara pakai: node buat-user.js <username> <password> <admin|editor|viewer>\");\n"
        "  process.exit(1);\n"
        "}"
    )

    doc.add_paragraph().add_run("Kode fungsi wajibRole pada server.js yang menyebutkan role penolak:").bold = True
    add_code_block(
        "function wajibRole(pengguna, roleYangBoleh) {\n"
        "  wajibLogin(pengguna);\n"
        "  if (!roleYangBoleh.includes(pengguna.role)) {\n"
        "    throw buatError(\n"
        "      403,\n"
        "      `Akses ditolak. Role ${pengguna.role} tidak diperbolehkan melakukan operasi ini. Hanya role ${roleYangBoleh.join(\" atau \")} yang diizinkan`\n"
        "    );\n"
        "  }\n"
        "  return pengguna;\n"
        "}"
    )

    doc.add_paragraph().add_run("Hasil Pengujian Eksperimen 1:").bold = True
    p_e1_res = doc.add_paragraph(
        "• Skenario Diterima (Login Viewer): POST /login dengan username 'viewer' dan password 'viewer2026' menghasilkan HTTP 200 OK dengan token JWT berkode role 'viewer'.\n"
        "• Skenario Ditolak (POST /destinations oleh Viewer): Klien mengirimkan request penambahan destinasi dengan header token viewer. Server merespon HTTP 403 Forbidden dengan body:\n"
        "  {\"error\": \"Akses ditolak. Role viewer tidak diperbolehkan melakukan operasi ini. Hanya role admin atau editor yang diizinkan\"}.\n"
        "• Skenario Ditolak (GraphQL Mutation): Klien mengeksekusi mutation createDestination menggunakan token viewer. Server mengembalikan HTTP 200 OK dengan pesan kesalahan di dalam array 'errors'."
    )
    p_e1_res.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Eksperimen 2
    add_h2("2. Eksperimen 2: Endpoint Profil GET /me")
    p_e2_txt = doc.add_paragraph(
        "Ditambahkan endpoint profil GET /me yang mewajibkan pengguna untuk login terlebih dahulu. Endpoint ini membaca informasi pengguna "
        "langsung dari payload token JWT dan menghitung sisa masa berlaku token dalam satuan detik (exp - waktu_sekarang). "
        "Endpoint ini secara ketat menjamin keamanan karena tidak pernah mengakses atau mengekspos field rahasia seperti salt atau passwordHash."
    )
    p_e2_txt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc.add_paragraph().add_run("Kode handler tanganiProfil dan Router pada server.js:").bold = True
    add_code_block(
        "function tanganiProfil(req, res) {\n"
        "  if (req.method !== \"GET\") {\n"
        "    res.setHeader(\"Allow\", \"GET\");\n"
        "    return kirimError(res, 405, `Method ${req.method} tidak didukung`);\n"
        "  }\n"
        "  const pengguna = wajibLogin(bacaPengguna(req));\n"
        "  const sekarang = Math.floor(Date.now() / 1000);\n"
        "  const sisaMasaBerlaku = Math.max(0, pengguna.exp - sekarang);\n"
        "\n"
        "  kirimJSON(res, 200, {\n"
        "    id: pengguna.sub,\n"
        "    username: pengguna.username,\n"
        "    role: pengguna.role,\n"
        "    sisaMasaBerlaku: sisaMasaBerlaku\n"
        "  });\n"
        "}\n\n"
        "// Pendaftaran pada router:\n"
        "if (segmen[0] === \"me\" && segmen.length === 1) {\n"
        "  return tanganiProfil(req, res);\n"
        "}"
    )

    doc.add_paragraph().add_run("Hasil Pengujian Eksperimen 2:").bold = True
    p_e2_res = doc.add_paragraph(
        "• Skenario Ditolak (Tanpa Token): Mengakses GET /me tanpa header Authorization menghasilkan HTTP 401 Unauthorized dengan pesan: "
        "\"Anda belum login. Kirim token melalui header Authorization\".\n"
        "• Skenario Diterima (Dengan Token Stambuk F5512520081): Mengakses GET /me menyertakan Bearer token pengguna stambuk menghasilkan HTTP 200 OK dengan payload:\n"
        "  {\n"
        "    \"id\": \"3\",\n"
        "    \"username\": \"F5512520081\",\n"
        "    \"role\": \"editor\",\n"
        "    \"sisaMasaBerlaku\": 3582\n"
        "  }"
    )
    p_e2_res.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Eksperimen 3
    add_h2("3. Eksperimen 3: Pembatasan Percobaan Login (Rate Limiting 3x Gagal)")
    p_e3_txt = doc.add_paragraph(
        "Untuk mencegah serangan Brute Force dan Password Guessing, dibangun mekanisme pembatasan login berbasis in-memory Map. "
        "Jika sebuah username mengalami kegagalan login sebanyak 3 kali berturut-turut, server akan mengunci akun tersebut selama 60 detik "
        "dan merespon dengan status HTTP 429 Too Many Requests. Pengguna lain yang tidak mengalami kegagalan tetap dapat melakukan login secara normal."
    )
    p_e3_txt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc.add_paragraph().add_run("Kode Rate Limiting pada fungsi tanganiLogin di server.js:").bold = True
    add_code_block(
        "const riwayatLoginGagal = new Map(); // username => { count, lockedUntil }\n\n"
        "// Di dalam fungsi tanganiLogin(req, res):\n"
        "const sekarang = Date.now();\n"
        "const info = riwayatLoginGagal.get(input.username) || { count: 0, lockedUntil: 0 };\n\n"
        "if (info.lockedUntil > sekarang) {\n"
        "  const sisaDetik = Math.ceil((info.lockedUntil - sekarang) / 1000);\n"
        "  return kirimJSON(res, 429, {\n"
        "    error: `Terlalu banyak percobaan login gagal untuk username '${input.username}'. Silakan coba lagi dalam ${sisaDetik} detik.`\n"
        "  });\n"
        "}\n\n"
        "if (!user || !passwordCocok(input.password, user)) {\n"
        "  info.count += 1;\n"
        "  if (info.count >= 3) {\n"
        "    info.lockedUntil = sekarang + 60 * 1000; // Kunci 60 detik\n"
        "    riwayatLoginGagal.set(input.username, info);\n"
        "    return kirimJSON(res, 429, {\n"
        "      error: `Login gagal 3 kali berturut-turut. Username '${input.username}' dikunci selama 60 detik.`\n"
        "    });\n"
        "  }\n"
        "  riwayatLoginGagal.set(input.username, info);\n"
        "  return kirimError(res, 401, \"Username atau password salah\");\n"
        "}\n\n"
        "// Jika login berhasil, hapus counter kegagalan:\n"
        "riwayatLoginGagal.delete(input.username);"
    )

    doc.add_paragraph().add_run("Hasil Pengujian Eksperimen 3:").bold = True
    p_e3_res = doc.add_paragraph(
        "• Percobaan 1 (Password Salah): HTTP 401 Unauthorized (\"Username atau password salah\").\n"
        "• Percobaan 2 (Password Salah): HTTP 401 Unauthorized (\"Username atau password salah\").\n"
        "• Percobaan 3 (Password Salah): HTTP 429 Too Many Requests (\"Login gagal 3 kali berturut-turut. Username 'F5512520081' dikunci selama 60 detik.\").\n"
        "• Percobaan 4 (Meskipun password benar sebelum 60 detik): HTTP 429 Too Many Requests (\"Terlalu banyak percobaan login... Silakan coba lagi dalam 54 detik.\").\n"
        "• Pengguna Lain (admin): Tetap dapat melakukan login dengan sukses (HTTP 200 OK) tanpa terpengaruh penguncian akun stambuk."
    )
    p_e3_res.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Eksperimen 4
    add_h2("4. Eksperimen 4: Perlindungan Mutasi GraphQL updateDestination & deleteDestination")
    p_e4_txt = doc.add_paragraph(
        "Pada eksperimen ini, schema dan resolver GraphQL diperluas untuk mencakup mutasi pengubahan data (updateDestination) dan penghapusan data (deleteDestination). "
        "Aturan keamanan diselaraskan dengan arsitektur REST: updateDestination menuntut login dan diizinkan bagi role admin dan editor, "
        "sedangkan deleteDestination dikunci secara ketat dan hanya boleh dieksekusi oleh role admin."
    )
    p_e4_txt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc.add_paragraph().add_run("Kode Schema dan Resolver pada server.js:").bold = True
    add_code_block(
        "type Mutation {\n"
        "  createDestination(name: String!, category: String, regionId: Int!): Destination\n"
        "  updateDestination(id: ID!, name: String, category: String, regionId: Int): Destination\n"
        "  deleteDestination(id: ID!): Boolean\n"
        "}\n\n"
        "// Resolver updateDestination (Admin & Editor):\n"
        "resolver.updateDestination = async (args, context) => {\n"
        "  wajibRole(context.pengguna, [\"admin\", \"editor\"]);\n"
        "  const data = await bacaData();\n"
        "  const id = Number(args.id);\n"
        "  const index = data.findIndex((d) => d.id === id);\n"
        "  if (index === -1) throw new Error(`Destinasi id ${id} tidak ditemukan`);\n"
        "  const updateData = {\n"
        "    name: args.name !== undefined ? args.name : data[index].name,\n"
        "    category: args.category !== undefined ? args.category : data[index].category,\n"
        "    regionId: args.regionId !== undefined ? args.regionId : data[index].regionId\n"
        "  };\n"
        "  const bersih = await periksaDestinasi(updateData);\n"
        "  data[index] = { id: id, ...bersih };\n"
        "  await simpanData(data);\n"
        "  return data[index];\n"
        "};\n\n"
        "// Resolver deleteDestination (Hanya Admin):\n"
        "resolver.deleteDestination = async (args, context) => {\n"
        "  wajibRole(context.pengguna, [\"admin\"]);\n"
        "  const data = await bacaData();\n"
        "  const id = Number(args.id);\n"
        "  const index = data.findIndex((d) => d.id === id);\n"
        "  if (index === -1) throw new Error(`Destinasi id ${id} tidak ditemukan`);\n"
        "  data.splice(index, 1);\n"
        "  await simpanData(data);\n"
        "  return true;\n"
        "};"
    )

    doc.add_paragraph().add_run("Hasil Pengujian Eksperimen 4:").bold = True
    p_e4_res = doc.add_paragraph(
        "• updateDestination oleh Editor: Berhasil dieksekusi dengan HTTP 200 OK dan mengembalikan objek destinasi yang telah diperbarui.\n"
        "• deleteDestination oleh Editor: Ditolak dengan HTTP 200 OK tetapi menghasilkan error pada field 'errors': "
        "\"Akses ditolak. Role editor tidak diperbolehkan melakukan operasi ini. Hanya role admin yang diizinkan\".\n"
        "• deleteDestination oleh Admin: Berhasil dieksekusi dengan HTTP 200 OK dan response data: { \"deleteDestination\": true }."
    )
    p_e4_res.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # -------------------------------------------------------------
    # D. ANALISIS MEKANISME KEAMANAN API (BUTIR 5e)
    # -------------------------------------------------------------
    add_h1("D. Analisis Mekanisme Keamanan API")

    p_a1 = doc.add_paragraph()
    r_a1 = p_a1.add_run("1. Perbedaan Autentikasi dan Otorisasi (Beserta Analisis Kode Status 401 dan 403)\n")
    r_a1.bold = True
    p_a1.add_run(
        "Autentikasi (Authentication) adalah proses pembuktian identitas entitas yang menghubungi server—menjawab pertanyaan 'Siapakah Anda?'. "
        "Jika kredensial tidak valid, tidak disertakan, atau tanda tangan token salah, server merespon dengan HTTP 401 Unauthorized. "
        "Contoh konkret pada pengujian praktikum ini:\n"
        "• Skenario No 1 (tanpa API key) dan No 2 (API key salah): Menghasilkan status 401 karena identitas aplikasi pemanggil tidak dapat diverifikasi.\n"
        "• Skenario No 4 (password salah) dan No 7 (tanpa token login): Menghasilkan status 401 karena klien belum membuktikan identitas pengguna yang sah.\n"
        "• Skenario No 10 (token palsu): Menghasilkan status 401 karena tanda tangan digital HMAC-SHA256 tidak cocok dengan isi payload yang dimodifikasi.\n\n"
        "Sebaliknya, Otorisasi (Authorization) adalah proses penentuan hak akses dari entitas yang telah terotentikasi sah—menjawab pertanyaan 'Apakah Anda berhak melakukan aksi ini?'. "
        "Jika identitas telah terbukti sah namun peran (role) yang diemban tidak memiliki izin pada endpoint tersebut, server mengembalikan status HTTP 403 Forbidden. "
        "Contoh konkret pada pengujian:\n"
        "• Skenario No 9: Pengguna dengan role 'editor' mengirimkan token yang sepenuhnya valid dan sah, namun ketika mencoba melakukan DELETE /destinations/6, "
        "server menolak dengan status 403 Forbidden karena hak menghapus hanya dimiliki oleh role 'admin'.\n"
        "• Eksperimen 1: Pengguna dengan role 'viewer' berhasil login secara sah, namun ketika mencoba POST atau PUT ke destinasi, server menolak dengan status 403 Forbidden."
    )
    p_a1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    p_a2 = doc.add_paragraph()
    r_a2 = p_a2.add_run("2. Perbedaan API Key, Token (JWT), dan OAuth\n")
    r_a2.bold = True
    p_a2.add_run(
        "Ketiga instrumen keamanan ini berada pada tingkatan dan tujuan penggunaan yang berbeda:\n"
        "• API Key: Berfungsi mengenali 'Aplikasi Klien' (Software / Project) pemanggil, bukan individu pengguna. "
        "API Key digunakan sejak request pertama untuk mengidentifikasi project terdaftar, menerapkan batasan kuota (rate limiting) per aplikasi, "
        "dan mencatat analitik pemakaian. Contoh: Aplikasi Wisata Sulteng (Android) diidentifikasi melalui key 'sulteng-mobile-7f3a9c21'.\n"
        "• Token (JWT): Berfungsi mengenali 'Pengguna Akhir' (End User) yang sedang login pada aplikasi tersebut. "
        "Token bersifat stateless—membawa klaim identitas (id pengguna, username, role) dan masa kedaluwarsa yang ditandatangani secara kriptografis. "
        "Dipakai pada setiap transaksi interaktif yang memerlukan autentikasi sesi tanpa perlu membebani basis data untuk lookup sesi.\n"
        "• OAuth (Open Authorization): Merupakan protokol otorisasi terdelegasi (Delegated Authorization) yang melibatkan pihak ketiga. "
        "OAuth digunakan saat pengguna ingin memberikan izin kepada suatu aplikasi untuk mengakses sumber daya miliknya di penyedia lain "
        "(misalnya login menggunakan Google, GitHub, atau akses Google Drive) tanpa pernah memberikan password akunnya kepada aplikasi tersebut."
    )
    p_a2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    p_a3 = doc.add_paragraph()
    r_a3 = p_a3.add_run("3. Kelemahan Keamanan yang Masih Tersisa pada Server Hasil Praktikum\n")
    r_a3.bold = True
    p_a3.add_run(
        "Meskipun telah dilengkapi API Key, Password Hashing berbasis scrypt, dan JWT HMAC-SHA256, server ini masih memiliki kelemahan kritis:\n"
        "• Pengiriman Teks Terbuka Tanpa Enkripsi (Ketiadaan HTTPS): Server berjalan pada protokol HTTP biasa (http://localhost:3000). "
        "Seluruh lalu lintas data dikirim dalam bentuk plaintext tanpa enkripsi TLS/SSL. Akibatnya, siapapun yang berada dalam jaringan yang sama "
        "(misal Wi-Fi publik) dapat melakukan penyadapan paket (Packet Sniffing / Man-In-The-Middle Attack) untuk mencuri API Key, username, password, dan token JWT secara langsung.\n"
        "• Penyimpanan Kunci Rahasia di dalam Kode (Hardcoded TOKEN_SECRET): Konstanta rahasia pembuatan token ditulis langsung di dalam file server.js: "
        "const TOKEN_SECRET = 'rahasia-praktikum-rekayasa-api-untad-2026-aman';. Jika kode sumber dibagikan ke repositori publik (seperti GitHub) "
        "atau bocor, pihak penyerang dapat membuat dan menandatangani token palsu dengan role admin yang sah secara permanen. "
        "Solusi standar industri adalah memindahkan secret ke Environment Variable sistem (process.env.TOKEN_SECRET).\n"
        "• Ketiadaan Mekanisme Token Revocation (Blacklist): Karena verifikasi JWT bersifat stateless, apabila sebuah token berhasil dicuri oleh pihak tak bertanggung jawab, "
        "token tersebut tetap dapat digunakan hingga masa berlakunya habis (3600 detik). Server tidak memiliki mekanisme blacklist token yang dapat membatalkan token secara instan saat pengguna logout."
    )
    p_a3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # -------------------------------------------------------------
    # E. KESIMPULAN
    # -------------------------------------------------------------
    add_h1("E. Kesimpulan")
    p_kesimpulan = doc.add_paragraph(
        "Berdasarkan pelaksanaan praktikum Modul 5 dan serangkaian eksperimen pengembangan yang telah dilakukan, dapat ditarik beberapa kesimpulan penting:\n"
        "1. Keamanan API modern membutuhkan arsitektur pertahanan berlapis (Defense-in-Depth). API Key melindungi gerbang terluar untuk mengidentifikasi aplikasi sah, "
        "hashing scrypt mengamankan kredensial pengguna, dan JSON Web Token (JWT) menyediakan mekanisme pertukaran identitas yang stateless, efisien, dan aman.\n"
        "2. Pemisahan yang tegas antara Autentikasi (pembuktian identitas / 401 Unauthorized) dan Otorisasi (pembuktian wewenang / 403 Forbidden) "
        "sangat penting untuk membangun sistem kontrol akses berbasis peran (Role-Based Access Control / RBAC) yang tangguh.\n"
        "3. Tanda tangan digital HMAC-SHA256 pada token JWT secara efektif mencegah pemalsuan hak akses (privilege escalation), terbukti dari penolakan server "
        "terhadap token yang payload role-nya dimanipulasi tanpa kunci rahasia.\n"
        "4. Keamanan GraphQL memiliki paradigma penanganan error yang unik di mana status HTTP tetap 200 OK namun rincian penolakan akses disajikan pada field 'errors', "
        "sehingga contextValue diperlukan untuk menjembatani token request ke resolver mutasi.\n"
        "5. Pengembangan fitur rate limiting (pembatasan login gagal 3x dengan HTTP 429) serta endpoint profil GET /me membuktikan bahwa API dapat dirancang "
        "tahan terhadap serangan brute force sekaligus ramah privasi tanpa membocorkan data sensitif pengguna."
    )
    p_kesimpulan.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # -------------------------------------------------------------
    # F. LAMPIRAN KODE LENGKAP
    # -------------------------------------------------------------
    add_h1("F. Lampiran Kode Program Lengkap")

    doc.add_paragraph().add_run("1. Kode Lengkap server.js:").bold = True
    server_js_path = r"C:\Users\ACER ASPIRE V5\Documents\SEMESTER 3\API\praktikum-5\server.js"
    with open(server_js_path, "r", encoding="utf-8") as f:
        server_code = f.read()
    add_code_block(server_code)

    doc.add_paragraph().add_run("2. Kode Lengkap buat-user.js:").bold = True
    buat_user_path = r"C:\Users\ACER ASPIRE V5\Documents\SEMESTER 3\API\praktikum-5\buat-user.js"
    with open(buat_user_path, "r", encoding="utf-8") as f:
        user_code = f.read()
    add_code_block(user_code)

    # Simpan dokumen
    output_docx = r"C:\Users\ACER ASPIRE V5\Documents\SEMESTER 3\API\praktikum-5\LAPORAN PRAKTIKUM -5 KEAMANAN API.docx"
    doc.save(output_docx)
    print(f"Laporan berhasil dibuat dan disimpan di: {output_docx}")

if __name__ == "__main__":
    create_report()
