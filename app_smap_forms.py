import json
import base64
import sqlite3
from io import BytesIO
from datetime import datetime
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from smap_pdf_exact import build_sop_personil_pdf, build_rekan_bisnis_pdf

DB_PATH = "smap_companies.db"


# ==============================================================================
# 1. FUNGSI DATABASE (Membaca & Menyimpan ke smap_companies.db)
# ==============================================================================
def get_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS companies (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nama_perusahaan TEXT NOT NULL,
            inisial TEXT NOT NULL,
            data_json TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
    """)
    conn.commit()
    conn.close()


def fetch_all_companies():
    init_db()
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT id, nama_perusahaan, inisial, data_json, updated_at FROM companies ORDER BY id DESC")
    rows = cur.fetchall()
    conn.close()
    result = []
    for r in rows:
        try:
            parsed = json.loads(r["data_json"])
        except Exception:
            parsed = {}
        result.append({
            "id": r["id"],
            "nama_perusahaan": r["nama_perusahaan"],
            "inisial": r["inisial"],
            "data": parsed,
            "updated_at": r["updated_at"]
        })
    return result


def save_company_to_db(data_dict, company_id=None):
    init_db()
    conn = get_connection()
    cur = conn.cursor()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    nama = data_dict.get("nama_perusahaan", "").strip()
    inisial = data_dict.get("inisial", "").strip()
    json_str = json.dumps(data_dict, ensure_ascii=False)

    if company_id:
        cur.execute("""
            UPDATE companies
            SET nama_perusahaan = ?, inisial = ?, data_json = ?, updated_at = ?
            WHERE id = ?
        """, (nama, inisial, json_str, now_str, company_id))
    else:
        cur.execute("""
            INSERT INTO companies (nama_perusahaan, inisial, data_json, updated_at)
            VALUES (?, ?, ?, ?)
        """, (nama, inisial, json_str, now_str))
        company_id = cur.lastrowid

    conn.commit()
    conn.close()
    return company_id


def delete_company_from_db(company_id):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("DELETE FROM companies WHERE id = ?", (company_id,))
    conn.commit()
    conn.close()


# ==============================================================================
# 2. SANITASI TEKS & HELPER HEADER DOCX
# ==============================================================================
def sanitize_text(text, cfg):
    if not text:
        return ""
    nama_pt = cfg.get("nama_perusahaan", "").strip()
    inisial = cfg.get("inisial", "").strip()
    kota = cfg.get("kota", "").strip()
    tgl_sah = cfg.get("tanggal_sah", "").strip()

    replacements = {
        "[Nama Perusahaan Anda]": nama_pt,
        "[LOGO & NAMA PERUSAHAAN]": nama_pt,
        "[Kota]": kota,
        "[Tanggal / Bulan / Tahun]": tgl_sah,
        "[DD/MM/YYYY]": tgl_sah,
        "PT DWI SURA PRIMA": nama_pt,
        "PT. DWI SURA PRIMA": nama_pt,
        "DWI SURA PRIMA": nama_pt,
        "DSP": inisial,
    }
    res = str(text)
    for old, new in replacements.items():
        res = res.replace(old, new)
    return res


def _add_doc_header(doc, cfg, doc_title_lines, doc_no, rev_no, tgl_label, tgl_val):
    nama_pt = cfg.get("nama_perusahaan", "")
    inisial = cfg.get("inisial", "")

    tbl = doc.add_table(rows=4, cols=3)
    tbl.style = "Table Grid"
    tbl.autofit = False

    # Kolom Kiri: Logo + Nama Perusahaan
    c_logo = tbl.cell(0, 0).merge(tbl.cell(3, 0))
    c_logo.width = Inches(1.6)
    p_logo = c_logo.paragraphs[0]
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    logo_b64 = cfg.get("logo_base64", "")
    if logo_b64:
        try:
            p_logo.add_run().add_picture(BytesIO(base64.b64decode(logo_b64)), width=Inches(0.9))
            p_logo.add_run("\n")
        except Exception:
            pass
    p_logo.add_run(nama_pt).bold = True

    # Kolom Tengah: Judul Dokumen
    c_mid = tbl.cell(0, 1).merge(tbl.cell(3, 1))
    c_mid.width = Inches(3.2)
    p_mid = c_mid.paragraphs[0]
    p_mid.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for idx, line in enumerate(doc_title_lines):
        run = p_mid.add_run(line + ("\n" if idx < len(doc_title_lines) - 1 else ""))
        run.bold = True
        run.font.size = Pt(11 if idx == 0 else 9)

    # Kolom Kanan: Metadata Dokumen
    meta = [
        f"No. Dok: {doc_no}",
        f"Revisi: {rev_no}",
        f"{tgl_label}: {tgl_val}",
        f"Unit: {inisial}"
    ]
    for i, m_txt in enumerate(meta):
        c_r = tbl.cell(i, 2)
        c_r.width = Inches(1.9)
        p_r = c_r.paragraphs[0]
        p_r.paragraph_format.space_before = Pt(1)
        p_r.paragraph_format.space_after = Pt(1)
        p_r.add_run(m_txt).font.size = Pt(8.5)

    doc.add_paragraph()


# ==============================================================================
# 3A. GENERATOR DOKUMEN 1: SOP & PEDOMAN PENGENDALIAN PERSONIL
# ==============================================================================
def build_sop_personil_docx(cfg):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10)

    nama_pt = cfg.get("nama_perusahaan", "")
    inisial = cfg.get("inisial", "")
    kota = cfg.get("kota", "")
    tgl_sah = cfg.get("tanggal_sah", "")
    direktur = cfg.get("direktur", "")
    dewan_pengawas = cfg.get("dewan_pengawas", "")
    ketua_fkap = cfg.get("ketua_fkap", "")

    doc_no = f"SOP-{inisial}-07.2-01" if inisial else "SOP-SMAP-07.2-01"
    rev_no = cfg.get("revisi", "00")

    _add_doc_header(
        doc=doc,
        cfg=cfg,
        doc_title_lines=[
            "SOP & PEDOMAN PENGENDALIAN PERSONIL",
            "Sistem Manajemen Anti Penyuapan (SNI ISO 37001:2016)"
        ],
        doc_no=doc_no,
        rev_no=rev_no,
        tgl_label="Tgl. Efektif",
        tgl_val=tgl_sah
    )

    # Blok Persetujuan Awal
    tbl_app = doc.add_table(rows=4, cols=3)
    tbl_app.style = "Table Grid"
    approvers = [
        ("Disusun oleh\n(Fungsi SDM / HRD)", ketua_fkap, "Koordinator SDM & FKAP"),
        ("Direviu oleh\n(Fungsi Kepatuhan Anti Penyuapan)", ketua_fkap, "Ketua FKAP"),
        ("Disetujui oleh\n(Manajemen Puncak)", direktur, "Direktur")
    ]
    for col_i, (role_lbl, nama_pjb, jab_pjb) in enumerate(approvers):
        tbl_app.cell(0, col_i).paragraphs[0].add_run(role_lbl).bold = True
        tbl_app.cell(1, col_i).paragraphs[0].add_run("\n\n[Tanda Tangan & Tanggal]")
        tbl_app.cell(2, col_i).paragraphs[0].add_run(f"Nama: {nama_pjb}")
        tbl_app.cell(3, col_i).paragraphs[0].add_run(f"Jabatan: {jab_pjb}")

    doc.add_paragraph()

    # 1. Tujuan dan Ruang Lingkup
    doc.add_heading("1. TUJUAN DAN RUANG LINGKUP", level=2)
    p_11 = doc.add_paragraph()
    p_11.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_11.add_run("1.1 Tujuan: ").bold = True
    p_11.add_run(sanitize_text(
        "Prosedur dan pedoman ini menetapkan mekanisme pengendalian sumber daya manusia dalam penerapan "
        "Sistem Manajemen Anti Penyuapan (SMAP) guna memastikan seluruh personil memiliki kompetensi, "
        "integritas, serta mematuhi kebijakan anti penyuapan sesuai persyaratan SNI ISO 37001:2016 Klausul 7.2.2 dan 7.3.",
        cfg
    ))

    p_12 = doc.add_paragraph()
    p_12.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_12.add_run("1.2 Ruang Lingkup: ").bold = True
    p_12.add_run(sanitize_text(
        f"Dokumen ini berlaku bagi seluruh calon karyawan, karyawan tetap, karyawan kontrak (PKWT), tenaga alih daya "
        f"(outsourcing), peserta magang, serta jajaran manajemen di seluruh unit kerja {nama_pt}.",
        cfg
    ))

    # 2. Definisi dan Istilah
    doc.add_heading("2. DEFINISI DAN ISTILAH", level=2)
    definisi = [
        ("Personil: ", "Seluruh individu yang bekerja untuk atau atas nama organisasi, baik berstatus pegawai tetap, tidak tetap, maupun pejabat struktural."),
        ("Posisi Berisiko Penyuapan di Atas Batas Rendah: ", "Jabatan atau fungsi yang memiliki kewenangan pengadaan, keuangan/pembayaran, perizinan/hubungan pemerintah, penjualan/pemasaran, hukum, audit, serta Fungsi Kepatuhan Anti Penyuapan (FKAP)."),
        ("Uji Kelayakan Personil (Personnel Due Diligence): ", "Proses verifikasi latar belakang, rekam jejak integritas, kualifikasi, serta potensi benturan kepentingan terhadap calon personil atau personil yang akan dipromosikan/dirotasi."),
        ("Benturan Kepentingan (Conflict of Interest): ", "Situasi di mana kepentingan pribadi, keluarga, atau afiliasi keuangan seorang personil dapat memengaruhi objektivitas dan independensi dalam menjalankan tugas jabatannya.")
    ]
    for lbl, desc in definisi:
        p = doc.add_paragraph(style="List Bullet")
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(lbl).bold = True
        p.add_run(sanitize_text(desc, cfg))

    # 3. Pedoman Umum Pengendalian Personil
    doc.add_heading("3. PEDOMAN UMUM PENGENDALIAN PERSONIL", level=2)
    pedoman = [
        ("3.1 Komitmen Kepatuhan dan Pakta Integritas: ",
         "Seluruh personil wajib mematuhi Kebijakan Anti Penyuapan, Kode Etik, dan prosedur SMAP yang berlaku. "
         "Setiap personil baru wajib menandatangani Pakta Integritas Anti Penyuapan Personil (Lampiran 2) pada hari pertama kerja. "
         "Personil lama wajib menandatangani pembaruan Pakta Integritas dan Formulir Deklarasi Benturan Kepentingan (Lampiran 3) sekurang-kurangnya 1 (satu) kali setiap tahun atau saat terjadi perubahan status/jabatan."),
        ("3.2 Penataan Remunerasi, Bonus, dan Target Kinerja: ",
         "Fungsi SDM bersama FKAP wajib meninjau struktur kompensasi, bonus, insentif, dan target kinerja (KPI) secara berkala, khususnya pada fungsi penjualan, pengadaan, dan perizinan. "
         "Sistem pemberian insentif dilarang dirancang sedemikian rupa sehingga mendorong atau memberi tekanan kepada personil untuk melakukan praktik suap."),
        ("3.3 Pelatihan dan Peningkatan Kesadaran (Klausul 7.3): ",
         "Seluruh personil baru wajib mengikuti program induksi SMAP maksimal 30 (tiga puluh) hari sejak tanggal bergabung. "
         "Personil pada posisi berisiko penyuapan di atas batas rendah wajib mengikuti pelatihan pendalaman anti penyuapan minimal 1 (satu) kali dalam setahun."),
        ("3.4 Penegakan Disiplin dan Perlindungan Pelapor: ",
         "Setiap pelanggaran terhadap kebijakan anti penyuapan dikenai sanksi disiplin tegas mulai dari Surat Peringatan (SP I-III), penurunan jabatan, pemutusan hubungan kerja (PHK), hingga pelaporan kepada aparat penegak hukum. "
         "Perusahaan menjamin perlindungan penuh dari tindakan pembalasan (retaliation), intimidasi, atau diskriminasi bagi pelapor dengan iktikad baik.")
    ]
    for lbl, desc in pedoman:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(lbl).bold = True
        p.add_run(sanitize_text(desc, cfg))

    # 4. Alur Prosedur Pengendalian Personil
    doc.add_heading("4. ALUR PROSEDUR PENGENDALIAN PERSONIL (SOP)", level=2)
    steps = [
        ("1", "Identifikasi Risiko Jabatan", "Menetapkan klasifikasi tingkat risiko penyuapan (Rendah, Sedang, Tinggi) untuk setiap posisi yang dibuka atau diisi melalui mutasi/promosi.", "SDM & FKAP", "Matriks Risiko Jabatan"),
        ("2", "Seleksi & Uji Kelayakan Personil", "Verifikasi identitas, keaslian ijazah, referensi kerja 2 tempat terakhir, penelusuran rekam jejak hukum/media, serta wawancara integritas.", "Fungsi SDM", "Lampiran 1 (FM-07.2-01)"),
        ("3", "Reviu Kelayakan Integritas", "Mengevaluasi hasil uji kelayakan; jika ada potensi benturan kepentingan atau catatan integritas, FKAP memberikan rekomendasi mitigasi atau penolakan.", "FKAP", "Lampiran 1 Bagian III"),
        ("4", "Penandatanganan Komitmen", "Kandidat terpilih menandatangani klausul anti penyuapan, Pakta Integritas Personil, dan Deklarasi Benturan Kepentingan.", "SDM & Personil", "Lampiran 2 & Lampiran 3"),
        ("5", "Induksi & Pelatihan SMAP", "Pembekalan kebijakan SMAP, kode etik, larangan gratifikasi, dan mekanisme saluran pengaduan (whistleblowing).", "SDM & FKAP", "Daftar Hadir & Sertifikat"),
        ("6", "Pemantauan & Evaluasi Berkala", "Pembaruan deklarasi benturan kepentingan tahunan, evaluasi skema bonus/KPI, dan uji kelayakan ulang sebelum promosi/rotasi.", "SDM, Atasan, & FKAP", "Arsip Evaluasi Tahunan")
    ]
    tbl_sop = doc.add_table(rows=len(steps) + 1, cols=5)
    tbl_sop.style = "Table Grid"
    for c_idx, h in enumerate(["No", "Tahapan Proses", "Uraian Aktivitas Pengendalian", "Pelaksana", "Rekaman"]):
        tbl_sop.cell(0, c_idx).paragraphs[0].add_run(h).bold = True
    for r_idx, row_vals in enumerate(steps, start=1):
        for c_idx, val in enumerate(row_vals):
            tbl_sop.cell(r_idx, c_idx).text = val

    doc.add_paragraph()

    # Lampiran 1, 2, 3 Ringkas Terisi Identitas Perusahaan
    doc.add_heading("LAMPIRAN 1 - FORMULIR UJI KELAYAKAN PERSONIL (FM-SMAP-07.2-01)", level=2)
    p_l1 = doc.add_paragraph(sanitize_text(
        f"Formulir Verifikasi Latar Belakang & Integritas Calon Karyawan / Promosi / Mutasi di {nama_pt} ({inisial}). "
        f"Diperiksa oleh Fungsi SDM & Direviu oleh FKAP ({ketua_fkap}).",
        cfg
    ))
    p_l1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc.add_heading("LAMPIRAN 2 - PAKTA INTEGRITAS ANTI PENYUAPAN PERSONIL (FM-SMAP-07.2-02)", level=2)
    p_l2 = doc.add_paragraph(sanitize_text(
        f"Saya berkomitmen mematuhi Kebijakan Anti Penyuapan, Kode Etik, dan prosedur SMAP SNI ISO 37001:2016 "
        f"yang ditetapkan oleh {nama_pt}, menolak segala bentuk penyuapan/gratifikasi, melaporkan pelanggaran melalui WBS/FKAP, "
        f"dan menerima sanksi sesuai ketentuan yang berlaku.",
        cfg
    ))
    p_l2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    doc.add_paragraph(f"{kota}, {tgl_sah}\nDisetujui oleh: {direktur} (Direktur) | Dewan Pengawas: {dewan_pengawas}")

    doc.add_heading("LAMPIRAN 3 - FORMULIR DEKLARASI BENTURAN KEPENTINGAN (FM-SMAP-07.2-03)", level=2)
    p_l3 = doc.add_paragraph(sanitize_text(
        f"Formulir pengungkapan hubungan afiliasi atau potensi benturan kepentingan personil terhadap "
        f"rekan bisnis, kompetitor, maupun pejabat publik dalam pelaksanaan tugas di {nama_pt}.",
        cfg
    ))
    p_l3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ==============================================================================
# 3B. GENERATOR DOKUMEN 2: FORMULIR UJI KELAYAKAN REKAN BISNIS & PAKTA INTEGRITAS
# ==============================================================================
def build_rekan_bisnis_docx(cfg):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10)

    nama_pt = cfg.get("nama_perusahaan", "")
    inisial = cfg.get("inisial", "")
    kota = cfg.get("kota", "")
    tgl_sah = cfg.get("tanggal_sah", "")
    direktur = cfg.get("direktur", "")
    dewan_pengawas = cfg.get("dewan_pengawas", "")
    ketua_fkap = cfg.get("ketua_fkap", "")

    doc_no = f"FM-{inisial}-08.2-01" if inisial else "FM-SMAP-08.2-01"
    rev_no = cfg.get("revisi", "00")

    _add_doc_header(
        doc=doc,
        cfg=cfg,
        doc_title_lines=[
            "FORMULIR UJI KELAYAKAN REKAN BISNIS",
            "Sistem Manajemen Anti Penyuapan (SNI ISO 37001:2016)"
        ],
        doc_no=doc_no,
        rev_no=rev_no,
        tgl_label="Tgl. Terbit",
        tgl_val=tgl_sah
    )

    # Informasi Pengisian
    tbl_meta = doc.add_table(rows=3, cols=2)
    tbl_meta.style = "Table Grid"
    tbl_meta.cell(0, 0).text = f"Tanggal Pengisian: {tgl_sah}"
    tbl_meta.cell(0, 1).text = f"Entitas Pengadaan: {nama_pt} ({inisial})"
    tbl_meta.cell(1, 0).text = "Kategori Rekan Bisnis: [ ] Vendor/Pemasok  [ ] Kontraktor/Subkontraktor  [ ] Konsultan/Agen  [ ] Mitra/JV"
    tbl_meta.cell(1, 1).text = "Tujuan Uji Kelayakan: [ ] Registrasi Baru  [ ] Evaluasi Berkala  [ ] Perpanjangan Kontrak"
    tbl_meta.cell(2, 0).text = "Nomor Registrasi / Proyek: "
    tbl_meta.cell(2, 1).text = f"Kota / Lokasi: {kota}"

    doc.add_paragraph()

    # Bagian I: Identitas & Legalitas Rekan Bisnis
    doc.add_heading("BAGIAN I: IDENTITAS & LEGALITAS REKAN BISNIS (Diisi oleh Calon Rekan Bisnis)", level=2)
    bag1_rows = [
        ("1", "Nama Resmi Perusahaan / Badan Usaha", ""),
        ("2", "Bentuk Badan Usaha", "[ ] Perorangan  [ ] PT  [ ] CV  [ ] Firma  [ ] Koperasi  [ ] Lainnya"),
        ("3", "Alamat Kantor Pusat & Operasional", ""),
        ("4", "Nomor Telepon & Email Resmi", "Telp:                     Email:"),
        ("5", "Nomor Induk Berusaha (NIB) & KBLI", "NIB:                      KBLI:"),
        ("6", "Nomor Pokok Wajib Pajak (NPWP)", ""),
        ("7", "Akta Pendirian & Perubahan Terakhir", "No:                       Tgl:                      Notaris:"),
        ("8", "Pengesahan Kemenkumham", "No. SK:                   Tgl:"),
        ("9", "Rekening Bank Resmi Perusahaan", "Bank:                     No. Rek:                  A/N:")
    ]
    tbl_b1 = doc.add_table(rows=len(bag1_rows) + 1, cols=3)
    tbl_b1.style = "Table Grid"
    for c_i, h in enumerate(["No", "Data Perusahaan", "Keterangan / Isian"]):
        tbl_b1.cell(0, c_i).paragraphs[0].add_run(h).bold = True
    for r_i, vals in enumerate(bag1_rows, start=1):
        for c_i, v in enumerate(vals):
            tbl_b1.cell(r_i, c_i).text = v

    doc.add_paragraph()

    # Bagian II: Struktur Kepengurusan & Pemilik Manfaat
    doc.add_heading("BAGIAN II: STRUKTUR KEPENGURUSAN & PEMILIK MANFAAT", level=2)
    doc.add_paragraph("A. Susunan Direksi dan Dewan Komisaris / Pengurus").bold = True
    tbl_2a = doc.add_table(rows=4, cols=5)
    tbl_2a.style = "Table Grid"
    for c_i, h in enumerate(["No", "Nama Lengkap", "Jabatan", "Nomor KTP / Paspor", "Kewarganegaraan"]):
        tbl_2a.cell(0, c_i).paragraphs[0].add_run(h).bold = True
    for r_i in range(1, 4):
        tbl_2a.cell(r_i, 0).text = str(r_i)

    doc.add_paragraph()
    doc.add_paragraph("B. Pemilik Manfaat Akhir (Beneficial Owner) - Kepemilikan >= 25% atau Kendali Efektif").bold = True
    tbl_2b = doc.add_table(rows=3, cols=5)
    tbl_2b.style = "Table Grid"
    for c_i, h in enumerate(["No", "Nama Lengkap", "Saham (%)", "Nomor KTP / Paspor", "Terkait Pejabat Negara / PEP"]):
        tbl_2b.cell(0, c_i).paragraphs[0].add_run(h).bold = True
    for r_i in range(1, 3):
        tbl_2b.cell(r_i, 0).text = str(r_i)
        tbl_2b.cell(r_i, 4).text = "[ ] Ya    [ ] Tidak"

    doc.add_paragraph()

    # Bagian III: Kuesioner Integritas
    doc.add_heading("BAGIAN III: KUESIONER INTEGRITAS, KEPATUHAN & BENTURAN KEPENTINGAN", level=2)
    questions = [
        ("1", "Apakah perusahaan, pengurus, atau pemilik manfaat dalam 5 (lima) tahun terakhir pernah diselidiki, didakwa, atau dihukum atas kasus penyuapan, korupsi, gratifikasi ilegal, pencucian uang, atau kecurangan (fraud)?"),
        ("2", "Apakah perusahaan pernah masuk dalam Daftar Hitam (Blacklist) pengadaan barang/jasa pemerintah maupun swasta dalam 5 (lima) tahun terakhir?"),
        ("3", "Apakah ada direksi, komisaris, pemilik manfaat, atau personil kunci yang merupakan Pejabat Publik / Penyelenggara Negara (PEP) atau memiliki hubungan keluarga dekat dengan pejabat berwenang atas proyek terkait?"),
        ("4", f"Apakah ada pengurus, pemegang saham, atau karyawan perusahaan yang memiliki hubungan keluarga atau afiliasi keuangan dengan karyawan/manajemen {nama_pt}?"),
        ("5", "Apakah dalam pelaksanaan pekerjaan nantinya perusahaan akan menggunakan subkontraktor, agen, atau perantara pihak ketiga untuk berinteraksi dengan instansi pemerintah atau pihak eksternal?"),
        ("6", "Apakah perusahaan pernah dikenai sanksi pembekuan atau pencabutan izin usaha oleh otoritas berwenang terkait pelanggaran hukum/kepatuhan?"),
        ("7", "Apakah perusahaan telah memiliki Kebijakan Anti Penyuapan / Kode Etik internal dan mensosialisasikannya kepada seluruh personil?"),
        ("8", f"Apakah perusahaan bersedia menandatangani Pakta Integritas Anti Penyuapan (Lampiran 1), mematuhi klausul anti-penyuapan dalam kontrak, serta memberikan hak audit kepada {nama_pt} jika ditemukan indikasi pelanggaran?")
    ]
    tbl_b3 = doc.add_table(rows=len(questions) + 1, cols=5)
    tbl_b3.style = "Table Grid"
    for c_i, h in enumerate(["No", "Pertanyaan Verifikasi", "Ya", "Tidak", "Keterangan / Penjelasan"]):
        tbl_b3.cell(0, c_i).paragraphs[0].add_run(h).bold = True
    for r_i, (q_no, q_txt) in enumerate(questions, start=1):
        tbl_b3.cell(r_i, 0).text = q_no
        tbl_b3.cell(r_i, 1).text = sanitize_text(q_txt, cfg)
        tbl_b3.cell(r_i, 2).text = "[ ]"
        tbl_b3.cell(r_i, 3).text = "[ ]"

    doc.add_paragraph()

    # Bagian IV & V
    doc.add_heading("BAGIAN IV: DAFTAR KELENGKAPAN DOKUMEN PENDUKUNG", level=2)
    kelengkapan = [
        "[ ] Salinan Akta Pendirian & Akta Perubahan Terakhir beserta SK Pengesahan Kemenkumham",
        "[ ] Salinan Nomor Induk Berusaha (NIB) dan Izin Usaha terkait (OSS)",
        "[ ] Salinan NPWP Perusahaan & Bukti Lapor SPT Tahunan terakhir",
        "[ ] Salinan KTP / Paspor Direksi dan Pemilik Manfaat (Beneficial Owner)",
        "[ ] Company Profile dan Daftar Pengalaman Kerja (Track Record) 3 tahun terakhir",
        "[ ] Pakta Integritas Anti Penyuapan (Lampiran 1) yang telah ditandatangani di atas meterai Rp10.000",
        "[ ] Dokumen Kebijakan Anti Penyuapan / Kode Etik Perusahaan (jika ada)"
    ]
    for item in kelengkapan:
        doc.add_paragraph(item)

    doc.add_heading("BAGIAN V: PERNYATAAN & PENGESAHAN CALON REKAN BISNIS", level=2)
    p_b5 = doc.add_paragraph(sanitize_text(
        "Dengan menandatangani formulir ini, perwakilan sah calon rekan bisnis menyatakan bahwa seluruh informasi dan "
        "dokumen yang disampaikan adalah benar, akurat, lengkap, dan terkini. Apabila di kemudian hari ditemukan "
        "ketidaksesuaian, pemalsuan data, atau pelanggaran komitmen anti penyuapan, bersedia menerima sanksi pembatalan "
        "proses pengadaan, pemutusan kontrak secara sepihak tanpa ganti rugi, dan/atau proses hukum yang berlaku.",
        cfg
    ))
    p_b5.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    doc.add_paragraph(f"Dibuat oleh (Direktur Utama / Pimpinan Berwenang)\n[Tanda Tangan, Stempel Perusahaan, & Meterai Rp10.000]\nNama Lengkap: ____________  Jabatan: ____________  Tanggal: {tgl_sah}")

    # Bagian VI: Verifikasi & Pengesahan Internal
    doc.add_heading("BAGIAN VI: LEMBAR VERIFIKASI & PENILAIAN RISIKO INTERNAL", level=2)
    verif_rows = [
        ("1", "Keabsahan legalitas & kesesuaian KBLI", "[ ] Sesuai  [ ] Tidak Sesuai", "AHU Online / OSS"),
        ("2", "Penelusuran media & rekam jejak hukum", "[ ] Bersih  [ ] Ada Temuan", "Media / Direktori Putusan MA"),
        ("3", "Pengecekan Daftar Hitam (Blacklist)", "[ ] Tidak Terdaftar  [ ] Terdaftar", "Portal INAPROC / LKPP"),
        ("4", "Kewajaran harga & kapasitas teknis", "[ ] Wajar  [ ] Tidak Wajar", "HPS / Evaluasi Teknis"),
        ("5", "Potensi Benturan Kepentingan (COI)", "[ ] Tidak Ada  [ ] Ada", "Database Karyawan / Deklarasi")
    ]
    tbl_b6 = doc.add_table(rows=len(verif_rows) + 1, cols=4)
    tbl_b6.style = "Table Grid"
    for c_i, h in enumerate(["No", "Aspek Pemeriksaan", "Hasil Verifikasi", "Sumber / Bukti Pengecekan"]):
        tbl_b6.cell(0, c_i).paragraphs[0].add_run(h).bold = True
    for r_i, vals in enumerate(verif_rows, start=1):
        for c_i, v in enumerate(vals):
            tbl_b6.cell(r_i, c_i).text = v

    doc.add_paragraph()
    tbl_ttd = doc.add_table(rows=3, cols=3)
    tbl_ttd.style = "Table Grid"
    ttd_cols = [
        ("Diperiksa oleh\n(Fungsi Pengadaan / User)", ketua_fkap),
        ("Direviu oleh\n(Fungsi Kepatuhan Anti Penyuapan)", ketua_fkap),
        ("Disetujui oleh\n(Manajemen Puncak)", direktur)
    ]
    for c_i, (lbl_top, pjb_nama) in enumerate(ttd_cols):
        tbl_ttd.cell(0, c_i).paragraphs[0].add_run(lbl_top).bold = True
        tbl_ttd.cell(1, c_i).paragraphs[0].add_run("\n\n[Tanda Tangan & Tanggal]")
        tbl_ttd.cell(2, c_i).paragraphs[0].add_run(f"Nama: {pjb_nama}\nPengawas: {dewan_pengawas}")

    # Lampiran 1: Pakta Integritas Rekan Bisnis
    doc.add_heading("LAMPIRAN 1 - PAKTA INTEGRITAS ANTI PENYUAPAN REKAN BISNIS", level=2)
    p_lamp1 = doc.add_paragraph(sanitize_text(
        f"Dalam rangka mengikuti proses seleksi/pengadaan serta melaksanakan hubungan kerja sama bisnis dengan "
        f"{nama_pt} ({inisial}), rekan bisnis menyatakan komitmen menolak penyuapan/gratifikasi/kickback, mematuhi "
        f"peraturan anti korupsi dan Kebijakan SMAP SNI ISO 37001:2016 {nama_pt}, mengungkapkan potensi benturan "
        f"kepentingan, mengendalikan subkontraktor/agen, melaporkan pelanggaran melalui WBS/FKAP, memberikan hak "
        f"audit kepada {nama_pt}, serta menerima sanksi sesuai ketentuan yang berlaku.",
        cfg
    ))
    p_lamp1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    doc.add_paragraph(f"{kota}, {tgl_sah}\nYang Membuat Pernyataan: Rekan Bisnis untuk {nama_pt}")

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ==============================================================================
# 4. ANTARMUKA STREAMLIT + 2 TOMBOL REGENERATE
# ==============================================================================
st.set_page_config(page_title="SMAP Forms Generator", layout="wide")
st.title("Generator Dokumen & Formulir SMAP ISO 37001:2016")

companies = fetch_all_companies()

if "selected_company_id" not in st.session_state:
    st.session_state.selected_company_id = companies[0]["id"] if companies else None

with st.sidebar:
    st.subheader("Database Perusahaan")
    st.caption(f"Sumber: `{DB_PATH}` ({len(companies)} data)")

    if st.button("Tambah Perusahaan Baru", use_container_width=True):
        st.session_state.selected_company_id = None
        st.rerun()

    st.divider()
    for comp in companies:
        col_btn, col_del = st.columns([4, 1])
        is_active = (comp["id"] == st.session_state.selected_company_id)
        label_btn = f"[Aktif] {comp['nama_perusahaan']} ({comp['inisial']})" if is_active else f"{comp['nama_perusahaan']} ({comp['inisial']})"
        if col_btn.button(label_btn, key=f"sel_{comp['id']}", use_container_width=True):
            st.session_state.selected_company_id = comp["id"]
            st.rerun()
        if col_del.button("Hapus", key=f"del_{comp['id']}"):
            delete_company_from_db(comp["id"])
            if st.session_state.selected_company_id == comp["id"]:
                st.session_state.selected_company_id = None
            st.rerun()

active_record = next((c for c in companies if c["id"] == st.session_state.selected_company_id), None)
default_cfg = active_record["data"] if active_record else {
    "nama_perusahaan": "",
    "inisial": "",
    "kode_smap": "SMAP",
    "no_edisi": "00",
    "revisi": "00",
    "tanggal_sah": "2 November 2026",
    "kota": "Kab. Lebak",
    "tahun_program": "2026",
    "tanggal_jadwal_audit": "07 November 2026",
    "tanggal_pelaksanaan_audit": "19 November 2026",
    "alamat": "",
    "direktur": "",
    "dewan_pengawas": "",
    "ketua_fkap": "",
    "logo_base64": ""
}

st.subheader("Input / Edit Identitas Perusahaan")
with st.form("form_identitas_smap"):
    c1, c2, c3 = st.columns(3)
    nama_perusahaan = c1.text_input("Nama Perusahaan", value=default_cfg.get("nama_perusahaan", ""))
    inisial = c2.text_input("Inisial Perusahaan", value=default_cfg.get("inisial", ""))
    kode_smap = c3.text_input("Kode SMAP", value=default_cfg.get("kode_smap", "SMAP"))

    c4, c5, c6, c7 = st.columns(4)
    no_edisi = c4.text_input("No. Edisi", value=default_cfg.get("no_edisi", "00"))
    revisi = c5.text_input("Revisi", value=default_cfg.get("revisi", "00"))
    tanggal_sah = c6.text_input("Tanggal Sah", value=default_cfg.get("tanggal_sah", ""))
    tahun_program = c7.text_input("Tahun Program", value=default_cfg.get("tahun_program", "2026"))

    c8, c9, c10 = st.columns(3)
    kota = c8.text_input("Kota / Kabupaten", value=default_cfg.get("kota", ""))
    tanggal_jadwal_audit = c9.text_input("Tanggal Jadwal Audit", value=default_cfg.get("tanggal_jadwal_audit", ""))
    tanggal_pelaksanaan_audit = c10.text_input("Tanggal Pelaksanaan Audit", value=default_cfg.get("tanggal_pelaksanaan_audit", ""))

    alamat = st.text_area("Alamat Lengkap", value=default_cfg.get("alamat", ""), height=70)

    p1, p2, p3 = st.columns(3)
    direktur = p1.text_input("Direktur (Manajemen Puncak)", value=default_cfg.get("direktur", ""))
    dewan_pengawas = p2.text_input("Dewan Pengawas (Komisaris)", value=default_cfg.get("dewan_pengawas", ""))
    ketua_fkap = p3.text_input("Ketua FKAP", value=default_cfg.get("ketua_fkap", ""))

    uploaded_logo = st.file_uploader("Upload Logo Baru (Opsional, PNG/JPG)", type=["png", "jpg", "jpeg"])

    current_logo_b64 = default_cfg.get("logo_base64", "")
    if current_logo_b64:
        try:
            st.image(base64.b64decode(current_logo_b64), width=110, caption="Logo Tersimpan di Database")
        except Exception:
            pass

    submitted = st.form_submit_button("Simpan Perubahan ke Database", use_container_width=True)
    if submitted:
        if uploaded_logo is not None:
            current_logo_b64 = base64.b64encode(uploaded_logo.read()).decode("utf-8")

        updated_cfg = dict(default_cfg)
        updated_cfg.update({
            "nama_perusahaan": nama_perusahaan,
            "inisial": inisial,
            "kode_smap": kode_smap,
            "no_edisi": no_edisi,
            "revisi": revisi,
            "tanggal_sah": tanggal_sah,
            "kota": kota,
            "tahun_program": tahun_program,
            "tanggal_jadwal_audit": tanggal_jadwal_audit,
            "tanggal_pelaksanaan_audit": tanggal_pelaksanaan_audit,
            "alamat": alamat,
            "direktur": direktur,
            "dewan_pengawas": dewan_pengawas,
            "ketua_fkap": ketua_fkap,
            "logo_base64": current_logo_b64
        })
        new_id = save_company_to_db(updated_cfg, company_id=st.session_state.selected_company_id)
        st.session_state.selected_company_id = new_id
        st.success(f"Data {nama_perusahaan} berhasil disimpan ke {DB_PATH}.")
        st.rerun()

# ==============================================================================
# 2 TOMBOL REGENERATE DOKUMEN SESUAI INPUTAN / DATABASE
# ==============================================================================
st.divider()
st.subheader("Regenerate Dokumen SMAP dari Database")

cfg_aktif = active_record["data"] if active_record else default_cfg
inisial_aktif = cfg_aktif.get("inisial", "SMAP") or "SMAP"

if "regen_sop_personil_bytes" not in st.session_state:
    st.session_state.regen_sop_personil_bytes = None
if "regen_rekan_bisnis_bytes" not in st.session_state:
    st.session_state.regen_rekan_bisnis_bytes = None

col_btn1, col_btn2 = st.columns(2)

with col_btn1:
    if st.button("Regenerate: SOP & Pedoman Pengendalian Personil", use_container_width=True):
        st.session_state.regen_sop_personil_bytes = build_sop_personil_docx(cfg_aktif).getvalue()
        st.success("SOP & Pedoman Pengendalian Personil berhasil di-regenerate sesuai data database.")

    if st.session_state.regen_sop_personil_bytes:
        st.download_button(
            label="Unduh SOP & Pedoman Pengendalian Personil (.docx)",
            data=st.session_state.regen_sop_personil_bytes,
            file_name=f"SOP_Pedoman_Pengendalian_Personil_{inisial_aktif}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )

with col_btn2:
    if st.button("Regenerate: Formulir Uji Kelayakan Rekan Bisnis & Pakta Integritas", use_container_width=True):
        st.session_state.regen_rekan_bisnis_bytes = build_rekan_bisnis_docx(cfg_aktif).getvalue()
        st.success("Formulir Uji Kelayakan Rekan Bisnis & Pakta Integritas berhasil di-regenerate sesuai data database.")

    if st.session_state.regen_rekan_bisnis_bytes:
        st.download_button(
            label="Unduh Formulir Uji Kelayakan Rekan Bisnis (.docx)",
            data=st.session_state.regen_rekan_bisnis_bytes,
            file_name=f"Formulir_Uji_Kelayakan_Rekan_Bisnis_{inisial_aktif}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )

        if "regen_sop_personil_pdf" not in st.session_state:
        st.session_state.regen_sop_personil_pdf = None
if "regen_rekan_bisnis_pdf" not in st.session_state:
    st.session_state.regen_rekan_bisnis_pdf = None

col_btn1, col_btn2 = st.columns(2)

with col_btn1:
    if st.button("Regenerate PDF: SOP & Pedoman Pengendalian Personil", type="primary", use_container_width=True):
        st.session_state.regen_sop_personil_pdf = build_sop_personil_pdf(cfg_aktif)
        st.success("PDF SOP & Pedoman Pengendalian Personil berhasil di-regenerate (Lampiran 1, 2, 3 masing-masing 1 halaman).")

    if st.session_state.regen_sop_personil_pdf:
        st.download_button(
            label="Unduh SOP & Pedoman Pengendalian Personil (.pdf)",
            data=st.session_state.regen_sop_personil_pdf,
            file_name=f"SOP_Pedoman_Pengendalian_Personil_{inisial_aktif}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

with col_btn2:
    if st.button("Regenerate PDF: Formulir Uji Kelayakan Rekan Bisnis & Pakta Integritas", type="primary", use_container_width=True):
        st.session_state.regen_rekan_bisnis_pdf = build_rekan_bisnis_pdf(cfg_aktif)
        st.success("PDF Formulir Uji Kelayakan Rekan Bisnis & Pakta Integritas berhasil di-regenerate (Lampiran 1 pas 1 halaman).")

    if st.session_state.regen_rekan_bisnis_pdf:
        st.download_button(
            label="Unduh Formulir Uji Kelayakan Rekan Bisnis (.pdf)",
            data=st.session_state.regen_rekan_bisnis_pdf,
            file_name=f"Formulir_Uji_Kelayakan_Rekan_Bisnis_{inisial_aktif}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )