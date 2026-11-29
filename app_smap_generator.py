import os
import re
import json
import base64
import sqlite3
from datetime import datetime
from io import BytesIO

import streamlit as st
from PIL import Image as PILImage, ImageDraw, ImageFont
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape, portrait
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY
from reportlab.platypus import (
    BaseDocTemplate, PageTemplate, Frame, NextPageTemplate,
    Paragraph, Spacer, Table, TableStyle, PageBreak, Image as RLImage
)
import docx
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

# ==============================================================================
# 1. DATABASE LOKAL (SQLITE) & HELPER ANTI-NONETYPE
# ==============================================================================
DB_FILE = "smap_companies.db"

def safe_str(val, default: str = "-") -> str:
    if val is None:
        return default
    s = str(val).strip()
    return s if s else default

def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("""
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

def save_company_to_db(data: dict, record_id: int = None):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    json_str = json.dumps(data, ensure_ascii=False)
    if record_id:
        c.execute(
            "UPDATE companies SET nama_perusahaan=?, inisial=?, data_json=?, updated_at=? WHERE id=?",
            (data["nama_perusahaan"], data["inisial"], json_str, now_str, record_id)
        )
    else:
        c.execute(
            "INSERT INTO companies (nama_perusahaan, inisial, data_json, updated_at) VALUES (?, ?, ?, ?)",
            (data["nama_perusahaan"], data["inisial"], json_str, now_str)
        )
        record_id = c.lastrowid
    conn.commit()
    conn.close()
    return record_id

def get_all_companies():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT id, nama_perusahaan, inisial, data_json, updated_at FROM companies ORDER BY id DESC")
    rows = c.fetchall()
    conn.close()
    return rows

def delete_company_from_db(record_id: int):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("DELETE FROM companies WHERE id=?", (record_id,))
    conn.commit()
    conn.close()


# ==============================================================================
# 2. SANITIZER & VALIDATOR
# ==============================================================================
FORBIDDEN_PATTERNS = [
    r"PT\.?\s*Dwi\s*Sura\s*Prima",
    r"Dwi\s*Sura\s*Prima",
    r"\bDSP\b",
    r"Shanti\s*Poedjiastuti",
    r"Quiddo\s*Jozal",
    r"Agus\s*Susanto",
    r"Hatta\s*Mushadiq",
    r"EQUITY\s*TOWER",
    r"SCBD\s*LOT\.?\s*9"
]

def sanitize_text(text: str, cfg: dict) -> str:
    if text is None:
        return ""
    if not isinstance(text, str):
        return str(text)
    text = re.sub(r"PT\.?\s*Dwi\s*Sura\s*Prima", cfg["nama_perusahaan"], text, flags=re.IGNORECASE)
    text = re.sub(r"Dwi\s*Sura\s*Prima", cfg["nama_perusahaan"], text, flags=re.IGNORECASE)
    text = re.sub(r"\bDSP\b", cfg["inisial"], text)
    for pat in FORBIDDEN_PATTERNS:
        if re.search(pat, text, flags=re.IGNORECASE):
            text = re.sub(pat, cfg["inisial"], text, flags=re.IGNORECASE)
    return text

def validate_clean_document(all_texts: list) -> list:
    issues = []
    for idx, t in enumerate(all_texts):
        for pat in FORBIDDEN_PATTERNS:
            if re.search(pat, str(t), flags=re.IGNORECASE):
                issues.append(f"Item {idx}: ditemukan teks lama '{pat}'")
    return issues


# ==============================================================================
# 3. KONFIGURASI DEFAULT & NORMALISASI DATA
# ==============================================================================
def get_default_config():
    return {
        "nama_perusahaan": "PT ROYAL SAKTI MANDIRI",
        "inisial": "RSM",
        "kode_smap": "SMAP",
        "no_edisi": "00",
        "revisi": "00",
        "tanggal_sah": "20 Mei 2026",
        "kota": "Rangkasbitung",
        "tahun_program": "2026",
        "tanggal_jadwal_audit": "04 Juli 2026",
        "tanggal_pelaksanaan_audit": "19 Agustus 2026",
        "alamat": "Jl. Raya Rangkasbitung - Pandeglang Km. 4, Kec. Rangkasbitung, Kab. Lebak, Provinsi Banten",
        "direktur": "Reza Rahmatullah",
        "dewan_pengawas": "Dewan Pengawas (Komisaris)",
        "ketua_fkap": "Ketua Tim FKAP",
        "logo_base64": "",
        "ruang_lingkup": "Jasa Pelaksanaan Konstruksi Jalan, Bangunan Gedung, Rekayasa Teknik (Engineering), Pengadaan (Procurement), dan Konsultansi Manajemen Proyek.",
        "pendahuluan": (
            "{NAMA} ({INISIAL}) adalah perusahaan konstruksi dan rekayasa teknik nasional yang berkomitmen "
            "untuk menciptakan nilai tambah bagi para klien melalui pelaksanaan proyek infrastruktur dan gedung "
            "yang modern, transparan, dan berstandar mutu tinggi.\n"
            "{INISIAL} menjalankan kegiatan usaha yang mencakup rekayasa teknik (engineering), pengadaan "
            "(procurement), konstruksi (construction), konsultansi manajemen proyek, serta operasi dan "
            "pemeliharaan (operation & maintenance).\n"
            "Dengan pengalaman di berbagai proyek konstruksi pemerintah maupun swasta, {INISIAL} terus memperkuat "
            "reputasinya sebagai mitra strategis yang menjunjung tinggi profesionalisme, keselamatan kerja, dan integritas."
        ),
        "visi": "Menjadi perusahaan rekayasa, pengadaan, dan konstruksi (EPC) yang diakui secara nasional, berdaya saing tinggi, dan berintegritas.",
        "misi": [
            "Menyediakan layanan rekayasa, pengadaan, dan konstruksi yang berkualitas tinggi di sektor jalan, bangunan gedung, dan infrastruktur lainnya.",
            "Menciptakan nilai tambah dan kepuasan berkelanjutan bagi seluruh pemangku kepentingan (stakeholders).",
            "Mengembangkan sistem operasi yang aman, efisien, dan berintegritas sesuai prinsip tata kelola perusahaan yang baik serta bebas dari penyuapan.",
            "Melaksanakan proyek dengan mengutamakan mutu, keselamatan dan kesehatan kerja (K3), serta tanggung jawab sosial.",
            "Mendorong penerapan teknologi manajemen konstruksi modern untuk meningkatkan keandalan dan produktivitas hasil pekerjaan."
        ],
        "divisi_jabatan": [
            {
                "kode": "DIR",
                "jabatan": "Direktur (Manajemen Puncak)",
                "parent": "-",
                "pic": "Reza Rahmatullah",
                "fungsi": "Pemimpin tertinggi operasional dan penanggung jawab utama tata kelola serta komitmen anti-penyuapan perusahaan.",
                "uraian_tugas": "Menetapkan dan mengesahkan kebijakan dan sasaran SMAP; memastikan integrasi persyaratan ISO 37001 ke seluruh proses bisnis; menyetujui alokasi sumber daya dan anggaran SMAP; menindaklanjuti laporan pelanggaran dari FKAP; serta meninjau efektivitas SMAP secara berkala.",
                "wewenang": "Mengesahkan kebijakan, anggaran, struktur organisasi, keputusan kontrak strategis, serta menjatuhkan sanksi tegas atas pelanggaran SMAP."
            },
            {
                "kode": "DKM",
                "jabatan": "Dewan Pengawas (Komisaris)",
                "parent": "DIR",
                "pic": "Komisaris Utama",
                "fungsi": "Badan pengarah (Governing Body) yang melakukan pengawasan independen terhadap kebijakan dan efektivitas SMAP.",
                "uraian_tugas": "Mengawasi keselarasan strategi dan kebijakan anti-penyuapan; meninjau laporan kinerja SMAP dari Direktur dan FKAP pada waktu yang direncanakan; serta mengevaluasi kepatuhan tata kelola puncak.",
                "wewenang": "Meminta penjelasan langsung dari Manajemen Puncak dan FKAP serta memberikan rekomendasi strategis atau tindakan korektif tingkat korporasi."
            },
            {
                "kode": "FKAP",
                "jabatan": "Fungsi Kepatuhan Anti Penyuapan (FKAP)",
                "parent": "DIR",
                "pic": "Ketua Tim FKAP",
                "fungsi": "Unit independen perancang, pengawas, dan pengendali implementasi Sistem Manajemen Anti Penyuapan (ISO 37001:2016).",
                "uraian_tugas": "Mengawasi rancangan dan penerapan SMAP; memberikan petunjuk dan panduan anti-penyuapan kepada personel dan mitra; mengelola saluran whistleblowing dan uji kelayakan (due diligence); melakukan investigasi dugaan penyuapan; serta melaporkan kinerja SMAP ke Direktur dan Dewan Pengawas.",
                "wewenang": "Memiliki akses langsung tanpa hambatan kepada Direktur dan Dewan Pengawas, melakukan investigasi dugaan penyuapan, serta menghentikan proses berisiko tinggi."
            },
            {
                "kode": "PM",
                "jabatan": "Project Manager",
                "parent": "DKM",
                "pic": "Manajer Proyek",
                "fungsi": "Pengendali utama pelaksanaan teknis, mutu, biaya, waktu, dan kepatuhan integritas di seluruh proyek konstruksi.",
                "uraian_tugas": "Mengawasi pelaksanaan proyek agar sesuai kebijakan anti-penyuapan; menolak dan melaporkan praktik gratifikasi di tender dan lapangan; mengendalikan biaya, waktu, dan dokumentasi proyek secara akurat.",
                "wewenang": "Mengatur penugasan tim lapangan, menyetujui progres teknis harian, dan menolak instruksi di luar kontrak yang berpotensi melanggar SMAP."
            },
            {
                "kode": "QHSE",
                "jabatan": "HSSE & Quality Support",
                "parent": "DKM",
                "pic": "Koordinator QHSE",
                "fungsi": "Penjamin mutu pekerjaan (QA/QC), keselamatan dan kesehatan kerja (K3), serta kepatuhan etika inspeksi lapangan.",
                "uraian_tugas": "Melaksanakan inspeksi mutu dan K3 secara objektif; melakukan pelatihan integritas dan K3 di lapangan; mendampingi serah terima material/pekerjaan; serta berkoordinasi dengan FKAP mencegah penyuapan di area proyek.",
                "wewenang": "Menahan persetujuan inspeksi kualitas apabila material atau hasil pekerjaan tidak sesuai spesifikasi teknis kontrak."
            },
            {
                "kode": "FIN",
                "jabatan": "Business, Finance & HR Support",
                "parent": "DKM",
                "pic": "Kepala Keuangan & SDM",
                "fungsi": "Pengelola administrasi keuangan, perpajakan, komersial, serta pembinaan dan uji kelayakan sumber daya manusia.",
                "uraian_tugas": "Menyusun laporan keuangan, payroll, dan pajak secara transparan; memverifikasi pembayaran vendor berdasarkan verifikasi pengadaan; melaksanakan due diligence rekrutmen/promosi personel; serta menyelenggarakan pelatihan integritas.",
                "wewenang": "Menolak pencairan dana, komisi, atau pembayaran invoice yang tidak dilengkapi bukti transaksi sah dan verifikasi berlapis."
            },
            {
                "kode": "SCM",
                "jabatan": "Supply Chain & Procurement (SCM)",
                "parent": "DKM",
                "pic": "Kepala Pengadaan",
                "fungsi": "Pengelola proses seleksi vendor, pengadaan barang/jasa, logistik proyek, dan pengendalian rantai pasok perusahaan.",
                "uraian_tugas": "Melakukan identifikasi, due diligence, dan evaluasi kinerja rekan bisnis secara objektif; memastikan penandatanganan Komitmen Anti Penyuapan oleh seluruh vendor; serta melaporkan vendor yang menawarkan suap atau hadiah.",
                "wewenang": "Menggugurkan calon vendor/subkontraktor yang menolak menandatangani Komitmen Anti Penyuapan atau terindikasi melakukan suap."
            },
            {
                "kode": "OPS",
                "jabatan": "Operation & Site Support",
                "parent": "PM",
                "pic": "Koordinator Lapangan",
                "fungsi": "Pelaksana operasional harian dan pengawas teknis langsung di lokasi proyek (site).",
                "uraian_tugas": "Mengkoordinasikan tenaga kerja, peralatan, dan material harian di lapangan sesuai standar teknis; mencatat laporan harian proyek secara jujur; serta melaporkan potensi pungli atau gratifikasi lapangan.",
                "wewenang": "Menghentikan aktivitas lapangan yang tidak aman atau menyimpang dari gambar kerja dan melaporkan langsung ke Project Manager/FKAP."
            },
            {
                "kode": "AUD",
                "jabatan": "Auditor Internal",
                "parent": "FKAP",
                "pic": "Tim Auditor Internal",
                "fungsi": "Tim pemeriksa independen untuk mengevaluasi kesesuaian dan keefektifan penerapan SMAP di seluruh divisi.",
                "uraian_tugas": "Menyusun jadwal dan daftar periksa audit internal; melaksanakan audit secara objektif; menganalisis temuan ketidaksesuaian; serta memverifikasi efektivitas tindakan korektif dan melaporkannya melalui FKAP.",
                "wewenang": "Mengakses seluruh dokumen, rekaman, dan area kerja perusahaan selama proses audit internal berlangsung secara independen."
            },
            {
                "kode": "DC",
                "jabatan": "Admin / Document Control",
                "parent": "FIN",
                "pic": "Document Control",
                "fungsi": "Pengendali dokumen terkendali, penomoran, distribusi, pengarsipan, dan retensi rekaman SMAP.",
                "uraian_tugas": "Mencatat daftar master dokumen dan dokumen eksternal; mendistribusikan dokumen terbaru; menarik dan memusnahkan dokumen kadaluarsa; serta menjamin keaslian dan keamanan arsip rekaman SMAP.",
                "wewenang": "Memberikan nomor registrasi resmi dokumen SMAP dan menolak distribusi dokumen yang belum disahkan pimpinan berwenang."
            }
        ],
        "auditor_list": [
            {"nama": "Ketua Tim FKAP", "inisial": "FKAP", "unit": "Fungsi Kepatuhan Anti Penyuapan", "peran": "Lead Auditor"},
            {"nama": "Koordinator QHSE", "inisial": "QHSE", "unit": "HSSE & Quality Support", "peran": "Auditor"},
            {"nama": "Anggota FKAP", "inisial": "AFK", "unit": "Anggota FKAP", "peran": "Auditor"}
        ]
    }

def normalize_divisi_rows(divisi_list: list) -> list:
    normalized = []
    for item in (divisi_list or []):
        if not isinstance(item, dict):
            continue
        jab = safe_str(item.get("jabatan"), "-")
        fungsi_raw = item.get("fungsi")
        uraian_raw = item.get("uraian_tugas") if item.get("uraian_tugas") is not None else item.get("kompetensi")
        wewenang_raw = item.get("wewenang")
        normalized.append({
            "kode": safe_str(item.get("kode"), "DIV"),
            "jabatan": jab,
            "parent": safe_str(item.get("parent"), "DKM"),
            "pic": safe_str(item.get("pic"), "-"),
            "fungsi": safe_str(fungsi_raw, f"Melaksanakan fungsi operasional dan kepatuhan SMAP pada unit {jab}."),
            "uraian_tugas": safe_str(uraian_raw, "Melaksanakan pengendalian anti-penyuapan dan dokumentasi sesuai SNI ISO 37001:2016."),
            "wewenang": safe_str(wewenang_raw, "Mengambil tindakan pencegahan risiko penyuapan dan melaporkan pelanggaran pada lingkup unit kerjanya.")
        })
    return normalized

def normalize_auditor_rows(auditor_list: list) -> list:
    normalized = []
    for item in (auditor_list or []):
        if not isinstance(item, dict):
            continue
        normalized.append({
            "nama": safe_str(item.get("nama"), "-"),
            "inisial": safe_str(item.get("inisial"), "AUD"),
            "unit": safe_str(item.get("unit"), "-"),
            "peran": safe_str(item.get("peran"), "Auditor"),
        })
    return normalized


# ==============================================================================
# 4. MASTER KONTEN LENGKAP (SELURUH URAIAN TURUNAN & TABEL ANALISA RESIKO)
# ==============================================================================
def get_detailed_content_blocks(cfg: dict) -> dict:
    ini = cfg["inisial"]
    nama = cfg["nama_perusahaan"]
    nama_up = nama.upper()
    direktur = cfg["direktur"]
    dewan = cfg["dewan_pengawas"]

    no_manual = f"{ini}-MSMAP-01"
    no_dp_kebijakan = f"{ini}-SMAP-DP-05"

    toc_page1 = [
        ("<b>PENDAHULUAN</b>", "<b>3</b>"),
        ("   Sistem Manajemen Anti-Penyuapan", "6"),
        ("   Ruang Lingkup", "6"),
        ("<b>KLAUSUL 4. KONTEKS ORGANISASI</b>", "<b>8</b>"),
        ("   4.1 Memahami organisasi dan konteksnya", "8"),
        ("   4.2 Memahami kebutuhan dan harapan pemangku kepentingan", "8"),
        ("   4.3 Menentukan ruang lingkup sistem manajemen anti-penyuapan", "8"),
        ("   4.4 Sistem manajemen anti-penyuapan", "8"),
        ("   4.5 Penilaian Risiko Penyuapan (4.5.1, 4.5.2, 4.5.3, 4.5.4)", "8"),
        ("<b>5. KEPEMIMPINAN</b>", "<b>9</b>"),
        ("   5.1 Kepemimpinan dan komitmen (5.1.1 Governing body, 5.1.2 Manajemen puncak)", "9"),
        ("   5.2 Kebijakan anti-penyuapan", "9"),
        ("   5.3 Peran, tanggung jawab dan wewenang organisasi (5.3.1 & 5.3.2)", "9"),
        ("   5.3.3 Pengambilan keputusan yang terdelegasikan", "10"),
        ("<b>6. PERENCANAAN</b>", "<b>11</b>"),
        ("   6.1 Tindakan untuk mengatasi risiko dan Peluang", "11"),
        ("   6.2 Tujuan anti-penyuapan dan perencanaan untuk mencapainya", "11"),
        ("<b>7. SUPPORT</b>", "<b>12</b>"),
        ("   7.1 Sumber Daya | 7.2 Kompetensi (7.2.1 Umum, 7.2.2 Proses ketenagakerjaan)", "12"),
        ("   7.3 Awareness dan Pelatihan | 7.4 Komunikasi (7.4.1 & 7.4.2)", "12"),
        ("   7.5 Informasi terdokumentasi (7.5.1, 7.5.2, 7.5.3)", "13"),
        ("<b>8. OPERASI</b>", "<b>14</b>"),
        ("   8.1 Perencanaan & pengendalian operasional | 8.2 Due diligence | 8.3 Kontrol keuangan | 8.4 Kontrol non-finansial", "14"),
        ("   8.5 Pengendalian anti-penyuapan oleh organisasi & rekan bisnis (8.5.1 & 8.5.2) | 8.6 Komitmen anti-penyuapan", "14"),
        ("   8.7 Hadiah, keramahtamahan, donasi | 8.8 Mengelola ketidakcukupan kontrol | 8.9 Meningkatkan partisipasi", "15"),
        ("   8.10 Investigasi dan penanganan penyuapan", "16"),
        ("<b>9. EVALUASI KINERJA</b>", "<b>17</b>"),
        ("   9.1 Pemantauan, pengukuran, analisis dan evaluasi | 9.2 Audit internal (9.2.1, 9.2.2, 9.2.3)", "17"),
    ]

    toc_page2 = [
        ("   9.2.4 Objektivitas dan ketidakberpihakan program audit internal", "18"),
        ("   9.3 Tinjauan manajemen (9.3.1 Tinjauan Manajemen Puncak, 9.3.2 Tinjauan Governing body)", "18"),
        ("   9.4 Tinjauan anti-bribery compliance function", "18"),
        ("<b>10. PERBAIKAN (IMPROVEMENT)</b>", "<b>19</b>"),
        ("   10.1 Nonconformity and corrective action", "19"),
        ("   10.2 Perbaikan terus-menerus (Continual improvement)", "19"),
    ]

    manual_pages = {
        8: [
            ("h1", "Klausul 4. Konteks Organisasi"),
            ("h2", "4.1 Memahami organisasi dan konteksnya"),
            ("p", f"{nama_up} menentukan dan memantau isu eksternal dan internal yang relevan dengan tujuan strategis perusahaan serta berpengaruh terhadap kemampuan organisasi dalam mencapai hasil yang diharapkan dari Sistem Manajemen Anti-Penyuapan:"),
            ("b1", "• Isu eksternal yang relevan dengan tujuan dan arah strategis perusahaan (meliputi ketentuan peraturan perundang-undangan anti-korupsi/anti-suap, kondisi persaingan usaha dan tender, tata kelola mitra bisnis, serta ekspektasi sektor publik maupun swasta); dan"),
            ("b1", "• Isu internal yang mempengaruhi kemampuan organisasi untuk mencapai tujuan Sistem Manajemen Anti-Penyuapan (meliputi struktur organisasi, budaya integritas personel, proses pengadaan, pengelolaan keuangan, dan pengawasan proyek lapangan)."),
            ("h2", "4.2 Memahami kebutuhan dan harapan pemangku kepentingan"),
            ("p", f"{nama_up} mengidentifikasi dan meninjau secara berkala kebutuhan serta harapan para pemangku kepentingan dengan menetapkan:"),
            ("b1", "a) Pemangku kepentingan (stakeholders) yang relevan dengan Sistem Manajemen Anti-Penyuapan, antara lain pemegang saham/dewan pengawas, direksi, seluruh karyawan, pemberi kerja/klien, subkontraktor, pemasok/vendor, lembaga sertifikasi, serta instansi pemerintah/regulator;"),
            ("b1", "b) Persyaratan dan harapan yang relevan dari para pemangku kepentingan tersebut, termasuk kepatuhan penuh terhadap hukum anti-penyuapan, transparansi proses pengadaan, pelaksanaan kontrak secara jujur, serta perlindungan kerahasiaan pelapor."),
            ("h2", "4.3 Menentukan ruang lingkup sistem manajemen anti-penyuapan"),
            ("p", f"{nama_up} menetapkan batas dan penerapan Sistem Manajemen Anti-Penyuapan dengan mempertimbangkan isu eksternal dan internal (Klausul 4.1), persyaratan pemangku kepentingan (Klausul 4.2), serta hasil penilaian risiko penyuapan (Klausul 4.5), yaitu mencakup kegiatan usaha: {cfg['ruang_lingkup']}."),
            ("h2", "4.4 Sistem manajemen anti-penyuapan"),
            ("p", f"{nama_up} menetapkan, mendokumentasikan, melaksanakan, memelihara, dan secara berkelanjutan meninjau serta memperbaiki Sistem Manajemen Anti-Penyuapan, termasuk seluruh proses yang diperlukan dan interaksinya, sesuai dengan persyaratan standar SNI ISO 37001:2016."),
            ("h2", "4.5 Penilaian Risiko Penyuapan"),
            ("h3", "4.5.1 Penilaian risiko penyuapan berkala"),
            ("p", f"{nama_up} melaksanakan penilaian risiko penyuapan (Bribery Risk Assessment) secara berkala sekurang-kurangnya satu kali dalam setahun untuk mengidentifikasi, menganalisis, dan memprioritaskan potensi risiko penyuapan pada setiap aktivitas dan unit kerja."),
            ("h3", "4.5.2 Kriteria tingkat risiko penyuapan"),
            ("p", f"{nama_up} menetapkan kriteria evaluasi tingkat risiko penyuapan (Tingkat 1: Rendah, Tingkat 2: Sedang, Tingkat 3: Tinggi) dengan mempertimbangkan kebijakan anti-penyuapan, sasaran organisasi, nilai transaksi, serta tingkat interaksi dengan pihak eksternal maupun pejabat publik."),
            ("h3", "4.5.3 Tinjau ulang Penilaian risiko penyuapan"),
            ("p", f"Penilaian risiko penyuapan ditinjau ulang secara teratur berdasarkan jadwal yang ditetapkan oleh {nama_up}, serta wajib ditinjau ulang secara insidental apabila terjadi perubahan signifikan terhadap struktur organisasi, jenis proyek, peraturan perundangan, atau ditemukan insiden penyuapan."),
            ("h3", "4.5.4 Informasi terdokumentasi penilaian risiko penyuapan"),
            ("p", f"{nama_up} menyimpan dan memelihara informasi terdokumentasi penilaian risiko penyuapan ({ini}-SMAP-DP-03) sebagai bukti bahwa penilaian risiko telah dilaksanakan dan digunakan sebagai dasar merancang maupun memperbaiki pengendalian SMAP."),
        ],
        9: [
            ("h1", "5. Kepemimpinan"),
            ("h2", "5.1 Kepemimpinan dan komitmen"),
            ("h3", "5.1.1 Governing body"),
            ("p", f"{nama_up} memiliki Governing body ({dewan}) yang menunjukkan kepemimpinan dan komitmen terhadap Sistem Manajemen Anti-Penyuapan melalui persetujuan kebijakan anti-penyuapan, memastikan keselarasan strategi organisasi dengan kebijakan SMAP, menerima dan meninjau laporan kinerja SMAP secara berkala, serta menjalankan pengawasan independen terhadap keefektifan SMAP."),
            ("h3", "5.1.2 Manajemen puncak"),
            ("p", f"Manajemen puncak ({direktur}) {nama_up} menunjukkan kepemimpinan dan komitmen terhadap Sistem Manajemen Anti-Penyuapan dengan memastikan SMAP ditetapkan, diterapkan, dipelihara, dan ditinjau kecukupannya; mengintegrasikan persyaratan SMAP ke dalam proses bisnis perusahaan; menyediakan sumber daya yang memadai; mengomunikasikan pentingnya kepatuhan anti-penyuapan; serta melindungi pelapor dari segala bentuk tindakan pembalasan."),
            ("h2", "5.2 Kebijakan anti-penyuapan"),
            ("p", f"Manajemen puncak {nama_up} menetapkan, memelihara, dan meninjau kembali Kebijakan Anti-Penyuapan ({no_dp_kebijakan}) yang melarang segala bentuk penyuapan, mewajibkan kepatuhan terhadap peraturan perundangan yang berlaku, mendorong pelaporan dengan itikad baik tanpa rasa takut, menetapkan kewenangan Fungsi Kepatuhan Anti-Penyuapan (FKAP), serta menegaskan sanksi atas pelanggaran kebijakan."),
            ("h2", "5.3 Peran, tanggung jawab dan wewenang organisasi"),
            ("h3", "5.3.1 Peran dan tanggung jawab"),
            ("p", f"Manajemen puncak {nama_up} memegang tanggung jawab keseluruhan atas pelaksanaan dan kepatuhan terhadap SMAP serta memastikan peran, tanggung jawab, dan wewenang ditetapkan dan dikomunikasikan di seluruh tingkatan organisasi ({ini}-SMAP-DP-07). Setiap pimpinan unit wajib memastikan persyaratan SMAP diterapkan di unit kerjanya, dan seluruh personel wajib mematuhi kebijakan serta prosedur SMAP sesuai perannya."),
            ("h3", "5.3.2 Anti-bribery compliance function"),
            ("p", f"Manajemen puncak {nama_up} menetapkan tanggung jawab dan wewenang kepada Fungsi Kepatuhan Anti-Penyuapan (FKAP) untuk mengawasi rancangan dan penerapan SMAP, memberikan panduan anti-penyuapan kepada personel, memastikan kesesuaian SMAP dengan ISO 37001:2016, serta melaporkan kinerja SMAP. FKAP diberikan sumber daya yang memadai serta akses langsung dan segera kepada Governing body ({dewan}) dan Manajemen puncak ({direktur}) apabila ditemukan dugaan penyuapan atau kelemahan SMAP."),
        ],
        10: [
            ("h2", "5.3.3 Pengambilan keputusan yang terdelegasikan"),
            ("p", f"Apabila manajemen puncak {nama_up} mendelegasikan wewenang kepada personel untuk mengambil keputusan yang berkaitan dengan aktivitas yang memiliki risiko penyuapan di atas batas rendah (seperti persetujuan tender, seleksi rekan bisnis, penetapan harga/komisi, atau verifikasi pembayaran), maka {nama_up} menetapkan dan memelihara proses pengambilan keputusan dan serangkaian kontrol berjenjang yang mensyaratkan:"),
            ("b1", "• Proses pengambilan keputusan dilaksanakan secara objektif, transparan, dan terdokumentasi sesuai batas kewenangan yang ditetapkan; dan"),
            ("b1", "• Tingkat wewenang pembuat keputusan (decision-maker) adalah sesuai dengan kompetensi dan jabatannya serta bebas dari benturan/konflik kepentingan (conflict of interest) baik yang bersifat aktual maupun potensial."),
            ("p", f"Manajemen puncak {nama_up} memastikan bahwa proses pendelegasian wewenang tersebut ditinjau secara berkala sebagai bagian dari tanggung jawab kepemimpinan dalam menjamin kepatuhan terhadap Sistem Manajemen Anti-Penyuapan."),
        ],
        11: [
            ("h1", "6. Perencanaan"),
            ("h2", "6.1 Tindakan untuk mengatasi risiko dan Peluang"),
            ("p", f"Dalam merencanakan Sistem Manajemen Anti-Penyuapan, {nama_up} mempertimbangkan secara menyeluruh:"),
            ("b1", "• Permasalahan yang terkait dengan isu internal dan eksternal organisasi sebagaimana ditetapkan pada Klausul 4.1;"),
            ("b1", "• Persyaratan dan harapan yang diberikan oleh para pemangku kepentingan (stakeholders) sebagaimana ditetapkan pada Klausul 4.2;"),
            ("b1", "• Risiko penyuapan yang telah diidentifikasi dan dinilai pada saat pelaksanaan penilaian risiko penyuapan (Klausul 4.5);"),
            ("b1", "• Peluang untuk perbaikan berkelanjutan (improvement) yang perlu ditangani guna memperkuat sistem pengendalian perusahaan."),
            ("p", f"Berdasarkan pertimbangan tersebut, {nama_up} merencanakan:"),
            ("b1", "• Tindakan konkret untuk mencegah atau mengurangi risiko penyuapan serta memanfaatkan peluang perbaikan SMAP;"),
            ("b1", "• Tata cara mengintegrasikan dan menerapkan tindakan pengendalian risiko penyuapan serta peluang perbaikan tersebut ke dalam seluruh proses operasional dan proses SMAP;"),
            ("b1", "• Metode pemantauan dan evaluasi untuk mengukur keefektifan tindakan pengendalian risiko penyuapan dan peluang perbaikan yang telah dijalankan."),
            ("h2", "6.2 Tujuan anti-penyuapan dan perencanaan untuk mencapainya"),
            ("p", f"{nama_up} menetapkan sasaran/tujuan Sistem Manajemen Anti-Penyuapan ({ini}-SMAP-DP-06) pada fungsi dan tingkatan yang relevan yang bersifat terukur, selaras dengan kebijakan anti-penyuapan, mempertimbangkan hasil penilaian risiko, dikomunikasikan kepada seluruh personel, serta dipantau pencapaiannya melalui informasi terdokumentasi (meliputi aktivitas pencapaian, KPI, indikator keberhasilan, kebutuhan sumber daya, PIC penanggung jawab, jangka waktu, serta metode evaluasi)."),
        ],
        12: [
            ("h1", "7. Support"),
            ("h2", "7.1 Sumber Daya"),
            ("p", f"{nama_up} menentukan dan menyediakan sumber daya yang memadai—meliputi sumber daya manusia yang kompeten, alokasi anggaran operasional, infrastruktur teknologi informasi, serta sarana pelaporan pelanggaran—yang diperlukan untuk pembentukan, implementasi, pemeliharaan, dan perbaikan berkelanjutan dari Sistem Manajemen Anti-Penyuapan."),
            ("h2", "7.2 Kompetensi"),
            ("h3", "7.2.1 Umum"),
            ("p", f"Untuk menjamin setiap personel mampu menjalankan peran anti-penyuapan secara efektif, {nama_up}:"),
            ("b1", "a) Menentukan standar kompetensi yang diperlukan bagi setiap personel yang melakukan pekerjaan di bawah kendali {nama_up} yang dapat mempengaruhi kinerja anti-penyuapan;"),
            ("b1", "b) Memastikan bahwa personel tersebut memiliki kompetensi yang memadai atas dasar kualifikasi pendidikan, pelatihan khusus SMAP, atau pengalaman kerja yang relevan;"),
            ("b1", "c) Mengambil tindakan pengembangan yang diperlukan (seperti pembekalan, pelatihan, atau pendampingan) untuk memperoleh dan mempertahankan kompetensi tersebut, serta mengevaluasi keefektifan tindakan yang dilakukan;"),
            ("b1", "d) Menyimpan dan memelihara informasi terdokumentasi yang sesuai (daftar hadir, sertifikat, dan evaluasi pelatihan) sebagai bukti objektif kompetensi personel."),
            ("h3", "7.2.2 Proses ketenagakerjaan"),
            ("p", f"{nama_up} menerapkan ketentuan ketenagakerjaan yang mewajibkan seluruh personel mematuhi Kebijakan Anti-Penyuapan dan SMAP, menandatangani Komitmen Anti-Penyuapan Personil, serta memberikan kewenangan penuh kepada perusahaan untuk menjatuhkan sanksi disipliner apabila terjadi pelanggaran. Khusus untuk jabatan dengan risiko penyuapan di atas rendah, {nama_up} melaksanakan uji kelayakan (due diligence) terhadap calon personel sebelum dipekerjakan, dipindahkan, atau dipromosikan."),
            ("h2", "7.3 Awareness dan Pelatihan"),
            ("p", f"{nama_up} menyelenggarakan program kepedulian (awareness) dan pelatihan anti-penyuapan secara berkala dan tepat sasaran kepada seluruh personel serta rekan bisnis terkait mengenai kebijakan anti-penyuapan, jenis dan risiko penyuapan yang dihadapi, cara mengenali dan menolak permintaan/penawaran suap, prosedur pelaporan pelanggaran (whistleblowing), serta konsekuensi hukum dan sanksi internal atas pelanggaran."),
            ("h2", "7.4 Komunikasi"),
            ("h3", "7.4.1 Komunikasi internal dan eksternal"),
            ("p", f"{nama_up} menetapkan matriks dan tata cara komunikasi internal maupun eksternal yang relevan dengan SMAP, mencakup materi yang dikomunikasikan, waktu pelaksanaan, sasaran penerima, media komunikasi, serta penanggung jawab komunikasi."),
            ("h3", "7.4.2 Kebijakan anti-penyuapan"),
            ("p", f"Kebijakan Anti-Penyuapan {nama_up} tersedia bagi seluruh personel dan rekan bisnis, dikomunikasikan secara langsung kepada personel dan mitra yang memiliki risiko penyuapan di atas rendah, serta dipublikasikan melalui papan pengumuman perusahaan, kontrak kerja sama, maupun saluran resmi {nama_up}."),
        ],
        13: [
            ("h1", "7.5 Informasi terdokumentasi"),
            ("h2", "7.5.1 Umum"),
            ("p", f"Sistem Manajemen Anti-Penyuapan {nama_up} mencakup pengelolaan informasi terdokumentasi yang terdiri atas:"),
            ("b1", "a) Informasi terdokumentasi yang diwajibkan secara eksplisit oleh standar SNI ISO 37001:2016 (meliputi Manual SMAP, Kebijakan, Sasaran, Penilaian Risiko, Rekaman Due Diligence, Komitmen Anti-Penyuapan, Hasil Audit Internal, dan Tinjauan Manajemen);"),
            ("b1", "b) Informasi terdokumentasi tambahan yang ditentukan oleh {nama_up} (SOP, Instruksi Kerja, dan Formulir pendukung) yang diperlukan untuk menjamin keefektifan pelaksanaan SMAP."),
            ("h2", "7.5.2 Membuat dan memperbarui"),
            ("p", f"Pada saat membuat maupun memperbarui informasi terdokumentasi, {nama_up} memastikan kesesuaian aspek berikut sesuai prosedur {ini}-SMAP-SOP-01:"),
            ("b1", "a) Identifikasi dan deskripsi dokumen yang jelas (meliputi judul dokumen, nomor registrasi unik, tanggal terbit, nomor edisi/revisi, serta penyusun dokumen);"),
            ("b1", "b) Format penulisan dan media penyimpanan dokumen yang standar (baik dalam bentuk salinan cetak terkendali maupun arsip elektronik);"),
            ("b1", "c) Peninjauan kesesuaian oleh Fungsi Kepatuhan Anti-Penyuapan (FKAP) serta pengesahan resmi oleh Manajemen Puncak ({direktur}) sebelum diterbitkan."),
            ("h2", "7.5.3 Pengendalian informasi terdokumentasi"),
            ("p", f"Untuk mengendalikan seluruh informasi terdokumentasi agar selalu mutakhir dan terlindungi, {nama_up} mengatur kegiatan pengendalian sebagai berikut:"),
            ("b1", "• Distribusi, akses, pengambilan, dan penggunaan dokumen terkendali oleh pihak yang berwenang;"),
            ("b1", "• Penyimpanan dan pemeliharaan arsip secara aman untuk menjaga keterbacaan serta mencegah kehilangan atau kerusakan;"),
            ("b1", "• Kontrol perubahan/revisi dokumen serta penarikan segera dokumen kadaluarsa dari peredaran agar tidak digunakan secara tidak sengaja;"),
            ("b1", "• Penetapan masa simpan (retensi) serta tata cara pemusnahan/disposisi rekaman yang telah habis masa berlakunya melalui Berita Acara Pemusnahan."),
        ],
        14: [
            ("h1", "8. Operasi"),
            ("h2", "8.1 Perencanaan dan pengendalian operasional"),
            ("p", f"{nama_up} merencanakan, melaksanakan, mengkaji ulang, dan mengendalikan seluruh proses operasional yang diperlukan untuk memenuhi persyaratan SMAP serta menerapkan tindakan pengendalian risiko penyuapan (meliputi uji kelayakan, kontrol keuangan, kontrol non-finansial, komitmen rekan bisnis, serta pengendalian hadiah/gratifikasi)."),
            ("h2", "8.2 Due diligence"),
            ("p", f"Apabila penilaian risiko penyuapan {nama_up} mengidentifikasi adanya risiko penyuapan di atas tingkat rendah pada transaksi, proyek, aktivitas tender/pengadaan, rekan bisnis, maupun personel tertentu, maka {nama_up} melaksanakan uji kelayakan (due diligence) secara mendalam sebelum menjalin atau melanjutkan hubungan kerja sama untuk mengevaluasi reputasi, legalitas, rekam jejak kepatuhan, serta potensi konflik kepentingan."),
            ("h2", "8.3 Kontrol keuangan"),
            ("p", f"{nama_up} menerapkan pengendalian keuangan yang ketat untuk mencegah penyuapan melalui mekanisme pemisahan tugas (segregation of duties), verifikasi berlapis atas tagihan/invoice vendor, persetujuan berjenjang atas pengeluaran dana, larangan pembayaran tunai tanpa bukti sah, pembatasan nilai komisi/biaya representasi, serta audit keuangan secara berkala."),
            ("h2", "8.4 Kontrol non-finansial"),
            ("p", f"{nama_up} menerapkan pengendalian non-finansial pada proses pengadaan barang/jasa, operasional proyek, pengurusan perizinan, dan pengelolaan SDM melalui seleksi vendor secara objektif dan kompetitif, pemeriksaan fisik dan mutu material oleh tim independen (QA/QC), pendampingan FKAP pada pengurusan izin strategis, serta dokumentasi serah terima pekerjaan secara transparan."),
            ("h2", "8.5 Pelaksanaan pengendalian anti-penyuapan oleh organisasi dan rekan bisnis"),
            ("h3", "8.5.1 Prosedur pengendalian anti-penyuapan oleh organisasi lain yang terlibat"),
            ("p", f"Terhadap entitas, anak perusahaan, atau mitra usaha bersama yang berada di bawah kendali {nama_up}, perusahaan mewajibkan entitas tersebut untuk menerapkan Sistem Manajemen Anti-Penyuapan {nama_up} atau menerapkan kontrol anti-penyuapan internal mereka sendiri secara proporsional sesuai hasil penilaian risiko penyuapan."),
            ("h3", "8.5.2 Prosedur untuk organisasi lain yang tidak melakukan pengendalian anti-penyuapan"),
            ("p", f"Sehubungan dengan rekan bisnis yang tidak dikendalikan secara langsung oleh {nama_up} dimana penilaian risiko atau due diligence menunjukkan risiko penyuapan di atas rendah, maka {nama_up} mewajibkan penerapan kontrol anti-penyuapan dalam kontrak kerja sama atau melakukan pemantauan kepatuhan secara berkala."),
            ("h2", "8.6 Komitmen anti-penyuapan"),
            ("p", f"Bagi seluruh rekan bisnis yang memiliki potensi risiko penyuapan di atas tingkat rendah, {nama_up} menerapkan prosedur ({ini}-SMAP-SOP-07) yang mensyaratkan: a) rekan bisnis wajib menandatangani pernyataan komitmen tertulis untuk mencegah dan tidak melakukan penyuapan ({ini}-SMAP-FR-21); serta b) {nama_up} berhak menangguhkan atau menghentikan hubungan kerja sama secara sepihak apabila rekan bisnis terbukti melakukan penyuapan."),
        ],
        15: [
            ("h2", "8.7 Hadiah, keramahtamahan, donasi, dan keuntungan serupa lainnya"),
            ("p", f"{nama_up} menerapkan prosedur dan aturan pengendalian yang dirancang secara tegas untuk mencegah penawaran, pemberian, maupun penerimaan hadiah, gratifikasi, keramahtamahan (hospitality), hiburan, sumbangan/donasi politik maupun sosial, sponsor, atau keuntungan serupa lainnya yang dapat mempengaruhi objektivitas pengambilan keputusan atau dapat dianggap sebagai bentuk penyuapan. Setiap penerimaan yang tidak dapat dihindari wajib dilaporkan kepada FKAP untuk dicatat dan dievaluasi."),
            ("h2", "8.8 Mengelola ketidakcukupan atas Kontrol anti-penyuapan"),
            ("p", f"Apabila hasil uji kelayakan (due diligence) terhadap suatu transaksi, proyek, atau rekan bisnis menyimpulkan bahwa risiko penyuapan tidak dapat dikendalikan oleh kontrol yang tersedia dan rekan bisnis tidak mampu atau menolak menerapkan kontrol tambahan yang dipersyaratkan, maka {nama_up} wajib mengambil langkah tegas:"),
            ("b1", "a) Dalam hal transaksi, proyek, aktivitas, atau hubungan kerja sama yang sedang berjalan, segera mengambil langkah untuk menghentikan, tidak melanjutkan, menangguhkan, atau menarik diri dari hubungan tersebut sesegera mungkin dengan tetap menjaga keselamatan personel dan aset perusahaan;"),
            ("b1", "b) Dalam hal transaksi, proyek, aktivitas, atau hubungan kerja sama baru yang diusulkan, segera menunda atau menolak secara resmi untuk melanjutkannya."),
            ("h2", "8.9 Meningkatkan partisipasi anti-penyuapan"),
            ("p", f"{nama_up} menerapkan prosedur pelaporan pelanggaran (whistleblowing) yang mendorong keterlibatan aktif seluruh personel dan pihak eksternal dengan ketentuan:"),
            ("b1", "a) Mendorong dan memfasilitasi setiap orang untuk melaporkan dengan itikad baik atau atas dasar keyakinan yang wajar mengenai dugaan penyuapan, penyuapan aktual, pelanggaran kebijakan anti-penyuapan, maupun kelemahan SMAP langsung kepada FKAP;"),
            ("b1", "b) Memperlakukan setiap laporan secara sangat rahasia sehingga identitas pelapor serta pihak lain yang terlibat atau disebut dalam laporan terlindungi sepenuhnya;"),
            ("b1", "c) Mengizinkan dan menerima penyampaian laporan secara anonim (tanpa mencantumkan identitas pelapor);"),
            ("b1", "d) Melarang keras segala bentuk tindakan pembalasan, intimidasi, diskriminasi, atau sanksi disipliner terhadap pelapor yang beritikad baik, serta melindungi personel yang menolak terlibat dalam penyuapan meskipun penolakan tersebut berakibat hilangnya peluang bisnis;"),
            ("b1", "e) Memungkinkan setiap personel untuk berkonsultasi dan memperoleh nasihat atau panduan yang tepat dari FKAP apabila menghadapi situasi dilematis yang berpotensi melibatkan penyuapan."),
        ],
        16: [
            ("h2", "8.10 Investigasi dan penanganan penyuapan"),
            ("p", f"{nama_up} menetapkan dan melaksanakan prosedur investigasi serta penanganan penyuapan dengan ketentuan sebagai berikut:"),
            ("b1", "a) Mensyaratkan dilakukannya penilaian awal (assessment) dan, apabila terdapat indikasi yang memadai, penyelidikan menyeluruh terhadap setiap dugaan penyuapan atau pelanggaran kebijakan/SMAP yang dilaporkan, terdeteksi, maupun dicurigai;"),
            ("b1", "b) Mensyaratkan pengambilan tindakan korektif dan penjatuhan sanksi yang tegas dan proporsional (berupa sanksi disiplin, pemutusan hubungan kerja, pemutusan kontrak vendor/blacklist, hingga pelaporan kepada aparat penegak hukum) apabila hasil penyelidikan membuktikan terjadinya penyuapan atau pelanggaran SMAP;"),
            ("b1", "c) Memberdayakan dan memberikan kewenangan penuh kepada tim penyidik (investigators) yang independen dan bebas dari benturan kepentingan untuk mengakses dokumen, data, dan meminta keterangan;"),
            ("b1", "d) Mensyaratkan kerja sama penuh dari seluruh personel dan unit kerja yang relevan selama proses penyelidikan berlangsung;"),
            ("b1", "e) Mensyaratkan agar status perkembangan dan hasil akhir penyelidikan dilaporkan secara langsung kepada Fungsi Kepatuhan Anti-Penyuapan (FKAP), Manajemen Puncak ({direktur}), dan Governing body ({dewan});"),
            ("b1", "f) Mensyaratkan bahwa seluruh proses penyelidikan dilaksanakan secara tertutup dan rahasia serta seluruh dokumen hasil penyelidikan dijaga kerahasiaannya."),
        ],
        17: [
            ("h1", "9. Evaluasi kinerja"),
            ("h2", "9.1 Pemantauan, pengukuran, dan analisis dan evaluasi"),
            ("p", f"{nama_up} secara sistematis memantau, mengukur, menganalisis, dan mengevaluasi kinerja penerapan SMAP dengan menentukan:"),
            ("b1", "a) Apa saja indikator dan proses yang perlu dipantau dan diukur (meliputi pencapaian sasaran SMAP, efektivitas pengendalian risiko penyuapan, kepatuhan pelaksanaan due diligence, status laporan pelanggaran/gratifikasi, serta tindak lanjut hasil audit);"),
            ("b1", "b) Siapa personil atau fungsi yang bertanggung jawab melaksanakan pemantauan dan pengukuran pada masing-masing unit kerja;"),
            ("b1", "c) Metode pemantauan, pengukuran, analisis, dan evaluasi yang digunakan untuk memastikan hasil yang akurat, valid, dan dapat dipertanggungjawabkan;"),
            ("b1", "d) Kapan jadwal pemantauan dan pengukuran harus dilakukan (secara bulanan, triwulanan, maupun tahunan);"),
            ("b1", "e) Bilamana hasil pemantauan dan pengukuran tersebut dianalisis dan dievaluasi untuk menilai kecukupan sistem;"),
            ("b1", "f) Kepada siapa dan bagaimana informasi hasil evaluasi tersebut harus dilaporkan (kepada FKAP, Manajemen Puncak, dan Governing body)."),
            ("p", f"{nama_up} menyimpan seluruh informasi terdokumentasi sebagai bukti metode dan hasil pemantauan serta mengevaluasi efektivitas SMAP secara keseluruhan."),
            ("h2", "9.2 Audit internal"),
            ("h3", "9.2.1 Audit internal pada interval yang direncanakan"),
            ("p", f"{nama_up} melaksanakan audit internal pada interval yang telah direncanakan (sekurang-kurangnya satu kali setiap tahun) untuk memperoleh informasi objektif mengenai apakah Sistem Manajemen Anti-Penyuapan: a) memenuhi persyaratan internal {nama_up} sendiri serta persyaratan standar SNI ISO 37001:2016; dan b) telah diterapkan serta dipelihara secara efektif di seluruh unit kerja."),
            ("h3", "9.2.2 Kesiapan Audit Internal"),
            ("p", f"Dalam mengelola kegiatan audit internal, {nama_up}: a) merencanakan, menetapkan, melaksanakan, dan memelihara program audit tahunan ({ini}-SMAP-FR-08) yang mencakup frekuensi, metode, tanggung jawab, persyaratan perencanaan, dan pelaporan; b) menetapkan kriteria dan ruang lingkup setiap pelaksanaan audit ({ini}-SMAP-FR-10); c) memilih auditor internal yang kompeten ({ini}-SMAP-FR-09) dan menjamin objektivitas proses audit; d) memastikan hasil audit dilaporkan kepada manajemen unit relevan, FKAP, Manajemen Puncak, dan Governing body; serta e) menyimpan informasi terdokumentasi sebagai bukti pelaksanaan program dan hasil audit ({ini}-SMAP-FR-11 s.d. FR-13)."),
            ("h3", "9.2.3 Pelaksanaan Audit Internal"),
            ("p", f"{nama_up} memastikan bahwa pelaksanaan audit internal bersifat wajar (reasonable), proporsional terhadap tingkat risiko penyuapan yang dihadapi organisasi, dan dilaksanakan dengan pendekatan berbasis risiko (risk-based audit)."),
        ],
        18: [
            ("h3", "9.2.4 Objektivitas dan ketidakberpihakan program audit internal"),
            ("p", f"Untuk menjamin objektivitas dan ketidakberpihakan program audit internal, {nama_up} memastikan bahwa audit internal dilaksanakan oleh salah satu atau kombinasi pihak berikut:"),
            ("b1", "a) Fungsi atau personel internal independen yang dibentuk atau ditunjuk secara khusus untuk melaksanakan proses audit internal; atau"),
            ("b1", "b) Fungsi Kepatuhan Anti-Penyuapan (FKAP), kecuali apabila ruang lingkup audit mencakup evaluasi terhadap Sistem Manajemen Anti-Penyuapan itu sendiri atau pekerjaan operasional yang menjadi tanggung jawab langsung FKAP;"),
            ("b1", "c) Personel yang kompeten dan terlatih dari departemen atau fungsi lain yang berbeda dari unit kerja yang diaudit; atau"),
            ("b1", "d) Pihak ketiga eksternal yang independen dan memiliki kompetensi audit ISO 37001; atau"),
            ("b1", "e) Tim gabungan yang terdiri dari unsur a) sampai dengan d)."),
            ("p", f"{nama_up} menetapkan aturan tegas bahwa tidak ada satupun auditor internal yang diperbolehkan mengaudit bidang pekerjaannya sendiri."),
            ("h2", "9.3 Tinjauan manajemen"),
            ("h3", "9.3.1 Tinjauan Manajemen Puncak"),
            ("p", f"Manajemen puncak ({direktur}) meninjau Sistem Manajemen Anti-Penyuapan {nama_up} pada interval yang direncanakan (minimal sekali dalam setahun) untuk memastikan kesesuaian, kecukupan, dan keefektifannya secara berkelanjutan dengan membahas status tindakan tinjauan sebelumnya, perubahan isu internal/eksternal, kinerja SMAP (ketidaksesuaian, hasil audit, laporan penyuapan, hasil investigasi, dan efektivitas pengendalian risiko), serta peluang perbaikan. Hasil tinjauan manajemen disimpan sebagai informasi terdokumentasi."),
            ("h3", "9.3.2 Tinjauan Governing body"),
            ("p", f"Governing body ({dewan}) melaksanakan tinjauan berkala terhadap Sistem Manajemen Anti-Penyuapan berdasarkan informasi dan laporan yang disampaikan oleh Manajemen puncak ({direktur}), Fungsi Kepatuhan Anti-Penyuapan (FKAP), serta informasi lain yang diminta, dan menyimpan ringkasan hasil tinjauan tersebut sebagai informasi terdokumentasi."),
            ("h2", "9.4 Tinjauan anti-bribery compliance function"),
            ("p", f"Fungsi Kepatuhan Anti-Penyuapan (FKAP) secara terus-menerus menilai dan mengevaluasi apakah Sistem Manajemen Anti-Penyuapan {nama_up}: a) memadai untuk mengelola secara efektif seluruh risiko penyuapan yang dihadapi oleh perusahaan; dan b) telah diterapkan secara efektif di seluruh aktivitas operasional, serta melaporkan hasil penilaiannya kepada Manajemen puncak dan Governing body."),
        ],
        19: [
            ("h1", "10. Perbaikan (Improvement)"),
            ("h2", "10.1 Nonconformity and corrective action"),
            ("p", f"Apabila terjadi ketidaksesuaian (nonconformity) terhadap kebijakan, prosedur, maupun persyaratan SMAP—baik yang ditemukan melalui audit internal, pemantauan harian, maupun laporan pelanggaran—maka {nama_up} wajib mengambil langkah berikut:"),
            ("b1", "a) Segera bereaksi terhadap ketidaksesuaian tersebut, dan apabila dapat diterapkan melakukan:"),
            ("b2", "1) Mengambil tindakan koreksi segera untuk mengendalikan dan memperbaiki ketidaksesuaian yang terjadi;"),
            ("b2", "2) Menangani dan memitigasi seluruh konsekuensi atau dampak yang ditimbulkan oleh ketidaksesuaian tersebut;"),
            ("b1", "b) Mengevaluasi kebutuhan tindakan korektif untuk menghilangkan akar penyebab ketidaksesuaian agar tidak terulang kembali di masa mendatang maupun terjadi di unit kerja lain, dengan cara:"),
            ("b2", "1) Mengkaji dan menganalisis rincian ketidaksesuaian yang ditemukan;"),
            ("b2", "2) Menentukan akar penyebab utama (root cause) terjadinya ketidaksesuaian;"),
            ("b2", "3) Mengidentifikasi apakah terdapat ketidaksesuaian serupa di area lain atau yang berpotensi terjadi;"),
            ("b1", "c) Melaksanakan seluruh tindakan korektif yang dibutuhkan sesuai jadwal dan penanggung jawab yang ditetapkan;"),
            ("b1", "d) Meninjau dan memverifikasi keefektifan tindakan korektif yang telah diambil untuk memastikan masalah benar-benar terselesaikan;"),
            ("b1", "e) Melakukan perubahan atau pemutakhiran pada Sistem Manajemen Anti-Penyuapan (kebijakan, penilaian risiko, maupun prosedur) apabila diperlukan."),
            ("p", f"{nama_up} menyimpan informasi terdokumentasi sebagai bukti objektif mengenai sifat ketidaksesuaian, tindakan koreksi/korektif yang diambil, serta hasil verifikasi keefektifan tindakan korektif tersebut."),
            ("h2", "10.2 Perbaikan terus-menerus (Continual improvement)"),
            ("p", f"{nama_up} secara berkelanjutan meningkatkan kesesuaian, kecukupan, dan keefektifan Sistem Manajemen Anti-Penyuapan melalui evaluasi hasil audit, analisis risiko berkala, masukan pemangku kepentingan, serta tinjauan manajemen guna mewujudkan budaya organisasi yang bersih dan bebas dari penyuapan."),
        ]
    }

    sop07_sections = [
        ("h2", "1. TUJUAN"),
        ("b1", "1.1 Prosedur ini bertujuan sebagai panduan operasional dalam mengidentifikasi, mengevaluasi, dan mengendalikan rekan bisnis terkait dengan potensi risiko penyuapan di atas batas rendah."),
        ("b1", "1.2 Rekanan atau rekan bisnis yang diatur dalam prosedur ini dapat berupa klien pelanggan, usaha bersama (joint venture), rekan usaha bersama, penyedia alih daya (outsourcing), kontraktor, konsultan, subkontraktor, pemasok (supplier), vendor, advisor, agen, distributor, representative, maupun investor."),
        ("b1", "1.3 Prosedur ini mencakup pengelolaan seluruh dokumen dan rekaman komitmen anti-penyuapan yang disyaratkan oleh Sistem Manajemen Anti Penyuapan (SNI ISO 37001:2016)."),
        ("h2", "2. RUANG LINGKUP"),
        ("p", f"Prosedur ini berlaku untuk seluruh kegiatan operasional dan pengadaan di {nama} yang berhubungan dengan:"),
        ("b1", "• Identifikasi, klasifikasi, dan evaluasi rekan bisnis yang memiliki potensi risiko penyuapan di atas batas rendah;"),
        ("b1", "• Pelaksanaan penandatanganan dan pendokumentasian pernyataan komitmen anti-penyuapan oleh rekan bisnis;"),
        ("b1", "• Tindakan penolakan atau penghentian kerja sama apabila rekan bisnis menolak menandatangani komitmen anti-penyuapan atau melanggar ketentuan SMAP."),
        ("p", "Prosedur ini wajib diterapkan oleh seluruh fungsi terkait, khususnya Fungsi Kepatuhan Anti Penyuapan (FKAP), Bagian Pengadaan (Supply Chain & Procurement), Project Manager, dan unit pengguna (user)."),
        ("h2", "3. DEFINISI"),
        ("b1", "• SMAP (Sistem Manajemen Anti Penyuapan): Sistem manajemen yang diterapkan sesuai standar SNI ISO 37001:2016 untuk mencegah, mendeteksi, dan menanggapi risiko penyuapan."),
        ("b1", f"• Rekan Bisnis: Pihak eksternal yang memiliki atau akan menjalin hubungan kerja sama dengan {nama}, baik dalam bentuk kontrak konstruksi, pengadaan barang/jasa, kemitraan, maupun kesepakatan bisnis lainnya."),
        ("b1", "• Komitmen Anti Penyuapan: Pernyataan tertulis resmi yang ditandatangani oleh pimpinan rekan bisnis yang menyatakan kesediaan penuh untuk mencegah, menolak, dan tidak melakukan praktik penyuapan maupun gratifikasi."),
        ("b1", "• Fungsi Kepatuhan Anti Penyuapan (FKAP): Tim atau personel independen yang bertanggung jawab terhadap pengawasan, evaluasi, dan pengendalian implementasi SMAP."),
        ("b1", "• Bidang Terkait: Unit kerja yang berhubungan langsung dengan rekan bisnis, seperti Bagian Pengadaan, Keuangan, Proyek, atau Hukum/Legal."),
        ("h2", "4. DASAR HUKUM / REFERENSI"),
        ("b1", "4.1 SNI ISO 37001:2016 Klausul 8.5 — Pengendalian anti-penyuapan yang dikendalikan organisasi dan rekan bisnisnya."),
        ("b1", "4.2 SNI ISO 37001:2016 Klausul 8.6 — Komitmen anti-penyuapan."),
        ("b1", f"4.3 Manual Sistem Manajemen Anti Penyuapan {nama} ({no_manual})."),
        ("b1", f"4.4 Kebijakan Anti Penyuapan {nama} ({no_dp_kebijakan})."),
        ("b1", "4.5 Peraturan perundang-undangan Republik Indonesia terkait pemberantasan tindak pidana korupsi dan pengendalian gratifikasi."),
        ("h2", "5. TUGAS POKOK, FUNGSI, DAN WEWENANG"),
        ("h3", "5.1 Fungsi Kepatuhan Anti Penyuapan (FKAP)"),
        ("b2", "• Memastikan seluruh rekan bisnis teridentifikasi dan dinilai berdasarkan tingkat risiko penyuapan sebelum kerja sama dimulai."),
        ("b2", "• Memantau kepatuhan pelaksanaan penandatanganan pernyataan komitmen anti-penyuapan oleh seluruh rekan bisnis."),
        ("b2", "• Menyimpan salinan dokumen komitmen dan memastikan pengendalian rekaman sesuai ketentuan informasi terdokumentasi SMAP."),
        ("h3", "5.2 Bagian Pengadaan / Bidang Terkait"),
        ("b2", "• Melakukan identifikasi, pendataan, dan klasifikasi rekan bisnis berdasarkan jenis hubungan kerja sama pada formulir Identifikasi Rekan Bisnis."),
        ("b2", "• Memastikan setiap rekan bisnis menandatangani Komitmen Anti Penyuapan sebelum kontrak atau pesanan pembelian (PO) diterbitkan."),
        ("b2", "• Menolak dan menghentikan proses seleksi terhadap rekan bisnis yang tidak bersedia menandatangani komitmen anti-penyuapan."),
        ("h3", "5.3 Direktur"),
        ("b2", f"• Menyetujui kebijakan kerja sama strategis dengan rekan bisnis berdasarkan hasil identifikasi risiko penyuapan dan uji kelayakan (due diligence) di {nama}."),
        ("b2", "• Memberikan keputusan akhir terhadap penghentian hubungan kerja sama dan sanksi daftar hitam (blacklist) apabila terjadi pelanggaran komitmen anti-penyuapan."),
        ("h2", "6. PROSEDUR"),
        ("b1", f"6.1 Perwakilan Manajemen (Tim FKAP) bersama bagian Pengadaan melakukan identifikasi dan pendataan menyeluruh terhadap seluruh rekanan yang terkait dengan kegiatan usaha {nama_up} menggunakan formulir {ini}-SMAP-FR-20."),
        ("b1", "6.2 Rekanan yang diidentifikasi mencakup namun tidak terbatas pada: klien pelanggan, usaha bersama, rekan usaha bersama, penyedia alih daya, kontraktor, konsultan, subkontraktor, pemasok, vendor, advisor, agen, distributor, representative, dan investor."),
        ("b1", f"6.3 Berdasarkan hasil identifikasi risiko penyuapan yang telah dilakukan, Bidang Terkait wajib meminta rekanan untuk menandatangani Komitmen Anti Penyuapan ({ini}-SMAP-FR-21) dalam rangka mendukung {nama_up} menerapkan Sistem Manajemen Anti Penyuapan."),
        ("b1", f"6.4 Ketentuan penandatanganan Komitmen Anti Penyuapan ini wajib diberlakukan pula bagi seluruh calon rekanan baru sebelum menjalin kerja sama resmi dengan {nama_up}."),
        ("b1", f"6.5 Apabila rekanan atau calon rekanan menolak untuk menandatangani pernyataan komitmen penerapan anti-penyuapan, maka rekanan tersebut dinyatakan tidak memenuhi syarat dan tidak dapat digunakan sebagai rekanan {nama_up}."),
        ("b1", "6.6 Seluruh dokumen pernyataan komitmen anti-penyuapan yang telah ditandatangani oleh rekanan beserta rekaman pendukungnya disimpan dan dipelihara secara tertib oleh bidang terkait dan dilaporkan kepada FKAP."),
        ("h2", "7. DOKUMEN TERKAIT"),
        ("b1", f"7.1 {ini}-SMAP-FR-20 — Formulir Identifikasi Rekan Bisnis."),
        ("b1", f"7.2 {ini}-SMAP-FR-21 — Formulir Komitmen Anti Penyuapan (Rekan Bisnis & Personil)."),
    ]

    sop01_sections = [
        ("h2", "1. TUJUAN"),
        ("p", f"Prosedur/SOP Informasi Terdokumentasi ini bertujuan untuk menetapkan tata cara penyusunan, pembuatan, persetujuan/pengesahan, distribusi, perubahan atau revisi, dan penghapusan serta pengendalian dokumen dan data yang relevan dengan Sistem Manajemen Anti Penyuapan di {nama}. Selain itu, prosedur ini juga menjadi pedoman untuk pengarsipan, penyimpanan, pemeliharaan, kemudahan pencarian kembali, dan pemusnahan rekaman/catatan Sistem Manajemen Anti Penyuapan pada {nama}."),
        ("h2", "2. RUANG LINGKUP"),
        ("p", f"Informasi terdokumentasi dan data yang diatur dalam Prosedur ini berlaku atas seluruh dokumen, data, dan rekaman/catatan yang dipersyaratkan oleh Sistem Manajemen Anti Penyuapan {nama}, yang meliputi:"),
        ("b1", "a. Klasifikasi dan identifikasi dokumen, peninjauan dan pengesahan dokumen, penyusunan dan distribusi dokumen, penanggung jawab dokumen, perubahan/revisi dokumen, pencegahan penggunaan dokumen kadaluarsa, serta pengendalian dokumen eksternal;"),
        ("b1", "b. Identifikasi rekaman/catatan SMAP, tata cara penyimpanan rekaman dan penanggung jawabnya, penetapan masa simpan rekaman, peminjaman dokumen, serta pemusnahan rekaman kadaluarsa."),
        ("h2", "3. DEFINISI"),
        ("b1", f"• {ini}: Kependekan dari nama resmi perusahaan yaitu {nama}."),
        ("b1", f"• Fungsi Kepatuhan Anti Penyuapan (FKAP): Personil atau tim independen yang ditunjuk oleh Manajemen Puncak sebagai penanggung jawab penyiapan, pelaksanaan, pengawasan, sampai dengan pemeliharaan Sistem Manajemen Anti Penyuapan ISO 37001:2016 {nama}."),
        ("b1", f"• Document Control (DC): Personil atau pegawai yang ditunjuk dan bertanggung jawab mengelola administrasi, penomoran, distribusi, dan pengarsipan dokumen Sistem Manajemen Anti Penyuapan ISO 37001:2016 {nama}."),
        ("b1", "• Dokumen: Data atau informasi beserta sarana pendukungnya yang dapat berbentuk kertas cetak, dokumen elektronik, maupun media lainnya yang berisi kebijakan, prosedur, atau pedoman aktivitas yang harus diikuti."),
        ("b1", f"• Dokumen Internal: Seluruh dokumen SMAP yang diterbitkan dan disahkan secara internal oleh {nama} (meliputi Manual SMAP, Kebijakan, Sasaran, SOP, Instruksi Kerja, Dokumen Pendukung, dan Formulir)."),
        ("b1", f"• Dokumen Eksternal: Seluruh dokumen yang diterbitkan oleh pihak di luar {nama} namun menjadi acuan penerapan SMAP (seperti standar SNI ISO 37001:2016, undang-undang anti-korupsi, peraturan pengadaan, dan pedoman regulator)."),
        ("b1", "• Dokumen Terkendali: Dokumen yang peredarannya dicatat dan dikendalikan secara ketat oleh DC serta wajib ditarik dari peredaran apabila terdapat perubahan atau pencabutan."),
        ("b1", f"• Dokumen Tidak Terkendali: Dokumen yang diberikan semata-mata untuk tujuan informasi umum kepada pihak luar dan peredarannya tidak dikendalikan oleh {nama}, sehingga tidak wajib ditarik apabila terjadi perubahan."),
        ("b1", "• Dokumen Kadaluarsa: Dokumen versi lama yang dinyatakan sudah tidak berlaku lagi karena adanya revisi atau pencabutan dan wajib ditarik dari seluruh unit kerja."),
        ("b1", "• Form/List: Dokumen atau kertas kerja standar yang formatnya telah ditetapkan dan wajib diisi oleh personil terkait sebagai bukti objektif pelaksanaan suatu pekerjaan."),
        ("b1", "• Rekaman/Catatan: Bukti tercatat yang menunjukkan hasil yang dicapai atau bukti pelaksanaan kegiatan SMAP (seperti formulir yang telah terisi, daftar hadir, laporan audit, dan berita acara)."),
        ("b1", "• Masa Simpan, Kode Arsip, Urutan Penyimpanan & Penghapusan Dokumen: Jangka waktu penyimpanan rekaman sebelum dimusnahkan, kode klasifikasi lokasi penyimpanan arsip, metode pengurutan arsip (berdasarkan huruf, tanggal, nomor, atau kombinasi), serta penghapusan dokumen kadaluarsa dari daftar aktif."),
        ("h2", "4. DASAR HUKUM / REFERENSI"),
        ("b1", "4.1 SNI ISO 37001:2016 Klausul 7.5 — Informasi Terdokumentasi."),
        ("b1", f"4.2 Manual Sistem Manajemen Anti Penyuapan {nama} ({no_manual})."),
        ("h2", "5. TUGAS POKOK, FUNGSI DAN WEWENANG"),
        ("b1", "5.1 Document Control (DC) bertugas mengendalikan seluruh dokumen (internal dan eksternal) mulai dari proses registrasi nomor, pengesahan, penggandaan, distribusi ke bagian/divisi terkait, hingga penarikan dan pemusnahan dokumen kadaluarsa."),
        ("b1", f"5.2 FKAP dibantu oleh DC bertanggung jawab memastikan bahwa dokumen yang berlaku dan digunakan di lingkungan kerja {nama} adalah dokumen edisi/revisi terbaru, dan apabila mencabut versi sebelumnya maka versi lama wajib segera ditarik dari peredaran."),
        ("b1", f"5.3 DC memastikan bahwa setiap dokumen eksternal yang diterima oleh {nama} diidentifikasi, dicatat pada Daftar Dokumen Eksternal, dan pendistribusiannya terkendali."),
        ("b1", "5.4 Masing-masing bagian/divisi selaku Penanggung Jawab Unit Proses menjamin bahwa seluruh rekaman SMAP yang dihasilkan di unit prosesnya diidentifikasi, diberi label, dan disimpan sesuai ketentuan sehingga mudah ditemukan kembali saat dibutuhkan."),
        ("b1", "5.5 Masing-masing bagian/divisi dapat menentukan pengkodean arsip dan urutan penyimpanannya sesuai kebutuhan operasional unit kerja dengan tetap mengutamakan keamanan dan kemudahan pencarian kembali."),
        ("b1", "5.6 FKAP bersama-sama dengan DC melakukan pemantauan berkala untuk menjamin bahwa seluruh Unit Proses telah menangani dokumen dan rekaman SMAP sesuai dengan prosedur ini."),
        ("h2", "6. PROSEDUR — 6.1 Pengendalian Dokumen"),
        ("h3", "6.1.1 Penerbitan Dokumen Baru"),
        ("b2", f"6.1.1.1 Setiap bagian/divisi yang mengusulkan penerbitan dokumen SMAP baru wajib melaporkan kepada DC dan FKAP dengan mengisi Formulir Usulan Pembuatan/Perubahan Dokumen ({ini}-SMAP-FR-01) dilampiri konsep/draft dokumen."),
        ("b2", "6.1.1.2 Draft dokumen sistem manajemen anti-penyuapan diperiksa kesesuaian substansinya dengan persyaratan SNI ISO 37001:2016 oleh Fungsi Kepatuhan Anti Penyuapan (FKAP)."),
        ("b2", "6.1.1.3 Setelah kelengkapan format dan isi dokumen dinyatakan sesuai ketentuan, DC menyampaikan dokumen tersebut kepada FKAP untuk penetapan registrasi."),
        ("b2", "6.1.1.4 FKAP menginstruksikan DC untuk memberikan nomor identifikasi dokumen sesuai tabel klasifikasi penomoran dokumen SMAP."),
        ("b2", f"6.1.1.5 Dokumen yang telah diberi nomor diperiksa kembali oleh FKAP dan diajukan untuk disahkan oleh Direktur {nama} ({direktur})."),
        ("b2", f"6.1.1.6 Setelah disahkan, DC melakukan pendaftaran dokumen baru tersebut ke dalam Daftar Master Dokumen ({ini}-SMAP-FR-02)."),
        ("b2", "6.1.1.7 DC menggandakan dokumen terkendali tersebut sebanyak jumlah unit proses atau pemegang dokumen yang membutuhkan."),
        ("b2", f"6.1.1.8 DC mendistribusikan salinan dokumen terkendali kepada setiap bagian/divisi terkait dan meminta tanda tangan penerima pada Lembar Distribusi Dokumen ({ini}-SMAP-FR-03)."),
        ("b2", "6.1.1.9 DC menyimpan Dokumen Asli (Master) pada ruang atau lemari arsip khusus dokumen ISO secara aman."),
        ("h3", "6.1.2 Perubahan / Revisi Dokumen"),
        ("b2", f"6.1.2.1 Setiap bagian/divisi yang mengusulkan perubahan atau revisi atas dokumen SMAP yang berlaku wajib melaporkan kepada DC dan FKAP menggunakan Formulir Usulan Pembuatan/Perubahan Dokumen ({ini}-SMAP-FR-01)."),
        ("b2", "6.1.2.2 Formulir Usulan Perubahan Dokumen yang telah diisi lengkap diserahkan kepada DC dengan melampirkan draft naskah perubahan yang ditandai bagian perubahannya."),
        ("b2", "6.1.2.3 DC memeriksa kelengkapan administrasi draft perubahan dokumen dan menyampaikannya kepada FKAP untuk ditinjau."),
        ("b2", "6.1.2.4 Substansi perubahan dokumen ISO 37001 diperiksa kesesuaiannya oleh Fungsi Kepatuhan Anti Penyuapan (FKAP)."),
        ("b2", f"6.1.2.5 FKAP menyampaikan hasil pemeriksaan draft perubahan dokumen kepada Direktur ({direktur}) untuk dimintakan persetujuan dan pengesahan resmi."),
        ("b2", "6.1.2.6 Dokumen perubahan yang telah disahkan diberikan nomor Revisi baru oleh DC dan dicatat pada halaman Rekaman Revisi Dokumen serta Daftar Master Dokumen."),
        ("b2", "6.1.2.7 DC menggandakan dokumen revisi terbaru sejumlah bagian/divisi yang membutuhkan."),
        ("b2", "6.1.2.8 DC mendistribusikan dokumen revisi terbaru kepada setiap bagian/divisi terkait disertai bukti tanda terima distribusi."),
        ("b2", "6.1.2.9 Apabila status dokumen perubahan mencabut versi sebelumnya, DC wajib menarik seluruh salinan dokumen versi lama (kadaluarsa) dari bagian/divisi terkait."),
        ("b2", f"6.1.2.10 Salinan dokumen yang dinyatakan kadaluarsa dimusnahkan dengan disaksikan pihak terkait dan dituangkan dalam Berita Acara Pemusnahan Dokumen ({ini}-SMAP-FR-06), sedangkan dokumen asli lama disimpan khusus oleh DC sebagai arsip sejarah dengan cap 'KADALUARSA'."),
        ("h3", "6.1.3 Pengendalian Dokumen Eksternal"),
        ("b2", "6.1.3.1 Setiap dokumen eksternal yang diterima perusahaan dan relevan dengan penerapan SMAP wajib dilaporkan kepada FKAP dan DC untuk diidentifikasi."),
        ("b2", f"6.1.3.2 DC mendaftarkan identitas dokumen eksternal tersebut ke dalam Daftar Dokumen Eksternal ({ini}-SMAP-FR-04)."),
        ("b2", "6.1.3.3 Atas persetujuan FKAP, DC menggandakan dan mendistribusikan dokumen eksternal tersebut kepada unit kerja yang memerlukan."),
        ("b2", "6.1.3.4 DC menyimpan Dokumen Asli atau salinan utama dokumen eksternal pada lemari arsip dokumen ISO."),
        ("h2", "6.2 Pengendalian Rekaman / Catatan"),
        ("h3", "6.2.1 Identifikasi Rekaman/Catatan SMAP"),
        ("b2", "6.2.1.1 Setiap rekaman/catatan hasil pelaksanaan Sistem Manajemen Anti Penyuapan wajib memiliki Nama/Judul formulir dan Nomor Identifikasi dokumen yang jelas."),
        ("h3", "6.2.2 Penyimpanan dan Pemeliharaan Rekaman SMAP"),
        ("b2", "6.2.2.1 Setiap bagian/divisi wajib menyediakan tempat penyimpanan arsip rekaman SMAP yang memadai (folder/ordner/lemari arsip) serta memberi katalog atau label identifikasi yang jelas."),
        ("b2", "6.2.2.2 Rekaman SMAP wajib disimpan di lokasi yang aman dan terlindung dari risiko kehilangan, kerusakan fisik, kelembaban, maupun akses pihak yang tidak berwenang, serta mudah ditemukan kembali bila diperlukan."),
        ("b2", "6.2.2.3 Setiap kepala bagian/divisi bertanggung jawab menjaga dan mengawasi tempat penyimpanan rekaman di unitnya selama masa simpan berlangsung."),
        ("b2", f"6.2.2.4 Masa simpan setiap jenis rekaman SMAP ditetapkan secara rinci dalam Daftar Masa Simpan Dokumen {nama} ({ini}-SMAP-FR-07)."),
        ("b2", f"6.2.2.5 Apabila disyaratkan dalam kontrak proyek, audit, atau ketentuan peraturan perundangan, rekaman SMAP dapat diperlihatkan atau dipinjamkan kepada pihak berwenang dengan wajib menandatangani Berita Acara Peminjaman/Penyerahan Dokumen ({ini}-SMAP-FR-05)."),
        ("h3", "6.2.3 Pemusnahan Rekaman SMAP"),
        ("b2", "6.2.3.1 Rekaman SMAP yang telah melampaui batas masa penyimpanannya dapat dimusnahkan berdasarkan penetapan Penanggung Jawab Unit Proses bersama DC dan persetujuan FKAP."),
        ("b2", f"6.2.3.2 Jadwal retensi dan pelaksanaan pemusnahan rekaman berpedoman pada Daftar Masa Simpan Dokumen {nama} ({ini}-SMAP-FR-07) dan wajib didokumentasikan dalam Berita Acara Pemusnahan Dokumen ({ini}-SMAP-FR-06)."),
        ("h2", "7. DOKUMEN TERKAIT"),
        ("b1", f"7.1 {ini}-SMAP-FR-01 — Formulir Usulan Pembuatan / Perubahan Dokumen."),
        ("b1", f"7.2 {ini}-SMAP-FR-02 — Daftar Master Dokumen."),
        ("b1", f"7.3 {ini}-SMAP-FR-03 — Lembar Distribusi Dokumen."),
        ("b1", f"7.4 {ini}-SMAP-FR-04 — Daftar Dokumen Eksternal."),
        ("b1", f"7.5 {ini}-SMAP-FR-05 — Berita Acara Peminjaman / Penyerahan Dokumen."),
        ("b1", f"7.6 {ini}-SMAP-FR-06 — Berita Acara Pemusnahan Dokumen."),
        ("b1", f"7.7 {ini}-SMAP-FR-07 — Daftar Masa Simpan Dokumen."),
    ]

    return {
        "toc_page1": toc_page1,
        "toc_page2": toc_page2,
        "manual_pages": manual_pages,
        "sop07_sections": sop07_sections,
        "sop01_sections": sop01_sections,
    }


def get_analisa_risiko_rows(cfg: dict) -> list:
    nama_up = cfg["nama_perusahaan"].upper()
    return [
        ("1.", True, "PENENTUAN KEBIJAKAN", "", 0, "", "", ""),
        ("", False,
         "• Ekspansi Usaha",
         "Penyuapan terhadap aparatur pemerintah dalam pengurusan izin",
         1,
         "• Memastikan dalam pengurusan izin melaporkan kepada tim kepatuhan\n• Penandatanganan pakta integritas oleh seluruh personel\n• Review oleh tim kepatuhan",
         "• Pendampingan pengurusan izin oleh Tim kepatuhan.\n• Pelaporan ke manajemen senior.",
         "Setiap tahun"),
        ("", False,
         "• Promosi Jabatan",
         "Penyuapan dari personel yang ingin naik jabatan",
         3,
         "• Penandatanganan pakta integritas oleh seluruh personel\n• Penilaian berbasis KPI; hasil disetujui Direksi",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Pelaporan Keuangan",
         "• Penyuapan kepada auditor keuangan untuk membuat laporan keuangan yang tidak sesuai dengan kenyataan\n• Memberikan tekanan kepada bagian keuangan untuk membuat laporan keuangan yang tidak sesuai dengan kenyataan",
         1,
         "• Memastikan bahwa pelaporan dan pemeriksaan keuangan dilakukan personel yang independen\n• Penandatanganan pakta integritas oleh seluruh personel",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),

        ("2.", True, "HRD", "", 0, "", "", ""),
        ("", False,
         "• Merekrut dan menyeleksi karyawan",
         "• Perekrutan berdasarkan hubungan kekerabatan semata (Terjadinya nepotisme)\n• Penyuapan kepada HRD dari calon karyawan agar diloloskan dalam rekrutmen\n• Tidak sesuai dengan spesifikasi yang diminta",
         2,
         "• HRD dan divisi terkait, diawasi oleh Direktur bersama-sama dalam melakukan rekrutmen karyawan baru\n• Penandatanganan pakta integritas oleh seluruh personel\n• Melakukan seleksi secara berjenjang dengan atasan dan user",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Penugasan karyawan dalam training",
         "• Pemberian suap kepada HRD oleh karyawan untuk dipilih menjadi salah satu peserta training\n• Tidak menghadiri kegiatan training",
         2,
         "• HRD dan manager divisi terkait, diawasi oleh Direktur bersama-sama dalam menentukan karyawan yang akan ditugaskan training\n• Koordinasi dengan karyawan dan panitia training terkait kehadiran",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Memberikan gaji dan bonus",
         "Pemberian suap kepada HRD oleh karyawan untuk memanipulasi data:\n• Kehadiran\n• Kinerja\n• Pencapaian KPI",
         2,
         "HRD melakukan konfirmasi kepada atasan terkait",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Pengelolaan data perusahaan",
         "Memberikan data rahasia perusahaan kepada kompetitor/Pihak Luar",
         3,
         "Penandatanganan pakta integritas oleh seluruh personel",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),

        ("3.", True, "KEUANGAN", "", 0, "", "", ""),
        ("", False,
         "• Penetapan anggaran masing-masing divisi",
         "Penetapan anggaran tahunan untuk masing-masing divisi tidak sesuai dengan kebutuhan divisi",
         2,
         "Direktur, Keuangan, dan divisi terkait bersama-sama menentukan anggaran belanja untuk kebutuhan perusahaan",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Pembayaran pajak",
         "• Manipulasi laporan pajak perusahaan dan karyawan\n• Tidak membayar pajak sesuai dengan ketentuan peraturan dan perundangan",
         2,
         "• Memastikan bahwa pelaporan dan pemeriksaan pajak dilakukan personel yang independen\n• Melakukan Training mengenai penggunaan Web/Aplikasi Pajak",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Pembayaran vendor",
         "• Menunda (mendelay) pembayaran invoice dari vendor\n• Meminta imbalan kepada vendor sebelum dilakukan pembayaran\n• Mark up invoice yang bekerja sama dengan vendor",
         3,
         "Finance dan Purchasing bersama-sama dalam menentukan dan memeriksa invoice dari vendor",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),

        ("4.", True, "PENJUALAN", "", 0, "", "", ""),
        ("", False,
         "• Komisi",
         "• Menjanjikan pemberian komisi di atas batas yang telah ditetapkan\n• Pemberian cashback",
         1,
         "Keuangan hanya akan mengeluarkan besarnya komisi sesuai dengan batas maksimal yang telah ditetapkan",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Penentuan harga",
         "Memberikan harga lebih tinggi dari price list yang sudah ditentukan tanpa sepengetahuan Direktur/owner",
         3,
         "Marketing melaporkan segala aktivitas yang berkaitan dengan penjualan ke Direktur",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Keikutsertaan dalam tender",
         f"Membocorkan data yang berhubungan dengan {nama_up} kepada kompetitor",
         3,
         "Penandatanganan pakta integritas oleh seluruh personel",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Target penjualan dan perluasan wilayah penjualan",
         "• Menjanjikan pemberian komisi di atas batas yang telah ditetapkan\n• Membocorkan data pelanggan dan yang berhubungan dengan penjualan kepada kompetitor",
         3,
         "Penandatanganan pakta integritas oleh seluruh personel",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),

        ("5.", True, "PEMBELIAN BARANG & JASA", "", 0, "", "", ""),
        ("", False,
         "• Pengiriman barang/material",
         "Terjadinya pengiriman barang/material yang tidak sesuai, namun tetap diterima oleh Perusahaan",
         1,
         "Melakukan double checking oleh bagian selain Bagian Procurement",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Bulanan"),
        ("", False,
         "• Pemilihan penyedia jasa",
         f"Ada permainan suap antara oknum keuangan dengan pihak penyedia jasa, sehingga jasa/produknya selalu dipakai oleh {nama_up}",
         2,
         "Melakukan pengecekan terhadap hasil penilaian kinerja penyedia jasa/pihak ke-3",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Pemesanan produk/jasa kepada pihak ke-3",
         "Keterlambatan dalam pemesanan produk/jasa kepada pihak ke-3",
         2,
         "Memastikan pemesanan sesuai dengan waktu yang ditentukan oleh bagian Site/yang memesan produk/jasa tersebut",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),

        ("6.", True, "PENGAWAS LAPANGAN", "", 0, "", "", ""),
        ("", False,
         "• Mengelola Data Critical Perusahaan",
         "Memberikan data rahasia perusahaan kepada Pelanggan di Area Kerja",
         2,
         "Penandatanganan pakta integritas oleh seluruh personel",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Pekerjaan di luar kontrak",
         "Menerima pekerjaan di luar kontrak pekerjaan dengan dijanjikan mendapatkan upah lebih oleh Pelanggan",
         3,
         "Penandatanganan pakta integritas oleh seluruh personel",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),
        ("", False,
         "• Inspeksi Lapangan",
         "Petugas inspeksi menerima suap untuk tidak melaporkan temuannya",
         3,
         "QA/QC dan compliance mendampingi inspeksi; dokumentasi hasil inspeksi",
         "Pemberian sanksi kepada personel yang terbukti melakukan pelanggaran",
         "Setiap tahun"),

        ("7.", True, "PROYEK", "", 0, "", "", ""),
        ("", False,
         "• Pelaksanaan Proyek",
         "Penyuapan untuk percepatan izin atau persetujuan inspeksi proyek",
         1,
         "• Pendampingan tim kepatuhan\n• Dokumentasi lengkap setiap tahap proyek",
         "• Pemberian sanksi\n• Pelaporan ke otoritas jika pihak eksternal terbukti terlibat penyuapan",
         "Setiap proyek"),
        ("", False,
         "• Pengadaan Material",
         "Kolusi dengan vendor untuk mark-up harga atau penerimaan material di bawah standar",
         1,
         "• Material diawasi tim independen\n• Verifikasi kualitas oleh QA/QC",
         "• Pemberian sanksi\n• Blacklist vendor",
         "Setiap proyek"),
    ]


# ==============================================================================
# 5. GENERATOR GAMBAR BAGAN STRUKTUR ORGANISASI PRESISI (4 TINGKAT)
# ==============================================================================
def render_org_chart_png_bytes(cfg: dict) -> bytes:
    W, H = 1800, 1020
    img = PILImage.new("RGB", (W, H), "white")
    draw = ImageDraw.Draw(img)

    try:
        font_bold = ImageFont.truetype("arialbd.ttf", 21)
        font_sub = ImageFont.truetype("arial.ttf", 18)
        font_badge = ImageFont.truetype("arialbd.ttf", 17)
    except Exception:
        font_bold = ImageFont.load_default()
        font_sub = ImageFont.load_default()
        font_badge = ImageFont.load_default()

    divs = normalize_divisi_rows(cfg.get("divisi_jabatan", []))
    l0 = [x for x in divs if x["parent"] == "-"]
    l1 = [x for x in divs if x["kode"] in ("DKM", "FKAP")]
    l2 = [x for x in divs if x["kode"] in ("PM", "QHSE", "FIN", "SCM")]
    l3 = [x for x in divs if x["kode"] in ("OPS", "AUD", "DC")]

    if not l0 and divs:
        l0 = [divs[0]]
        rem = divs[1:]
        l1 = rem[:2]
        l2 = rem[2:6]
        l3 = rem[6:10]

    LINE_COLOR = (45, 55, 72)
    LINE_W = 4

    def wrap_two_lines(text: str, max_chars: int = 24):
        words = safe_str(text, "-").split()
        lines, cur = [], ""
        for w in words:
            if len(cur) + len(w) + 1 <= max_chars:
                cur = (cur + " " + w).strip()
            else:
                if cur:
                    lines.append(cur)
                cur = w
        if cur:
            lines.append(cur)
        if len(lines) > 2:
            lines = [lines[0], lines[1][:max_chars-2] + ".."]
        return lines

    def draw_node(cx, top_y, bw, bh, item, bg_rgb):
        x1 = int(cx - bw / 2)
        y1 = int(top_y)
        x2 = int(cx + bw / 2)
        y2 = int(top_y + bh)

        draw.rectangle([x1 + 5, y1 + 5, x2 + 5, y2 + 5], fill=(215, 222, 232))
        draw.rectangle([x1, y1, x2, y2], fill=bg_rgb, outline=(20, 35, 60), width=3)

        lines = wrap_two_lines(item["jabatan"], max_chars=25)
        ty = y1 + (22 if len(lines) == 1 else 12)
        for ln in lines:
            bbox = draw.textbbox((0, 0), ln, font=font_bold)
            tw = bbox[2] - bbox[0]
            draw.text((cx - tw / 2, ty), ln, fill="white", font=font_bold)
            ty += 25

        pic_txt = safe_str(item.get("pic"), "-")[:26]
        pbbox = draw.textbbox((0, 0), pic_txt, font=font_sub)
        pw = pbbox[2] - pbbox[0]
        draw.text((cx - pw / 2, y2 - 32), pic_txt, fill=(226, 238, 255), font=font_sub)

        badge_w, badge_h = 84, 28
        bx1, by1 = x2 - badge_w - 8, y2 - 12
        bx2, by2 = x2 - 8, y2 + 16
        draw.rectangle([bx1, by1, bx2, by2], fill="white", outline=(20, 35, 60), width=2)
        cbbox = draw.textbbox((0, 0), item["kode"][:6], font=font_badge)
        cw = cbbox[2] - cbbox[0]
        draw.text(((bx1 + bx2) / 2 - cw / 2, by1 + 4), item["kode"][:6], fill=(20, 35, 60), font=font_badge)
        return (cx, y1, y2)

    y_l0, bh = 35, 112
    spine_top = draw_node(900, y_l0, 420, bh, l0[0], (22, 54, 92))[2] if l0 else 147

    y_bus_l1, y_l1 = 215, 255
    y_bus_l2, y_l2 = 445, 495
    y_bus_l3, y_l3 = 710, 760

    draw.line([(900, spine_top), (900, y_bus_l2)], fill=LINE_COLOR, width=LINE_W)

    if l1:
        x_l1 = [340, 1460] if len(l1) >= 2 else [340]
        draw.line([(min(x_l1), y_bus_l1), (max(x_l1 + [900]), y_bus_l1)], fill=LINE_COLOR, width=LINE_W)
        for idx, item in enumerate(l1[:2]):
            cx = x_l1[idx]
            draw.line([(cx, y_bus_l1), (cx, y_l1)], fill=LINE_COLOR, width=LINE_W)
            draw_node(cx, y_l1, 380, bh, item, (31, 78, 120))

    if l2:
        x_l2_all = [235, 678, 1122, 1565]
        x_l2 = x_l2_all[:len(l2)]
        draw.line([(min(x_l2), y_bus_l2), (max(x_l2), y_bus_l2)], fill=LINE_COLOR, width=LINE_W)
        for idx, item in enumerate(l2[:4]):
            cx = x_l2[idx]
            draw.line([(cx, y_bus_l2), (cx, y_l2)], fill=LINE_COLOR, width=LINE_W)
            draw_node(cx, y_l2, 370, bh, item, (47, 117, 181))

    if l3:
        x_l3_all = [340, 900, 1460]
        x_l3 = x_l3_all[:len(l3)]
        draw.line([(900, y_l2 + bh), (900, y_bus_l3)], fill=LINE_COLOR, width=LINE_W)
        draw.line([(min(x_l3), y_bus_l3), (max(x_l3), y_bus_l3)], fill=LINE_COLOR, width=LINE_W)
        for idx, item in enumerate(l3[:3]):
            cx = x_l3[idx]
            draw.line([(cx, y_bus_l3), (cx, y_l3)], fill=LINE_COLOR, width=LINE_W)
            draw_node(cx, y_l3, 380, bh, item, (59, 136, 195))

    out = BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


# ==============================================================================
# 6. HELPER LOGO & HEADER DOKUMEN (REPORTLAB PDF — PORTRAIT & LANDSCAPE)
# ==============================================================================
def get_rl_logo_element(cfg: dict, max_w: float, max_h: float, styles, is_cover: bool = False):
    b64 = cfg.get("logo_base64", "")
    if b64:
        try:
            img_bytes = base64.b64decode(b64)
            pil_img = PILImage.open(BytesIO(img_bytes))
            iw, ih = pil_img.size
            ratio = min(max_w / float(iw), max_h / float(ih))
            rl_img = RLImage(BytesIO(img_bytes), width=iw * ratio, height=ih * ratio)
            rl_img.hAlign = "CENTER"
            return rl_img
        except Exception:
            pass

    if is_cover:
        return Paragraph(
            f"<b>{cfg['inisial']}</b><br/><font size='11'>{cfg['nama_perusahaan']}</font>",
            ParagraphStyle("CovLogoTxt", fontName="Helvetica-Bold", fontSize=22, alignment=TA_CENTER, leading=24, textColor=colors.HexColor("#16365C"))
        )
    return Paragraph(
        f"<b>{cfg['inisial']}</b><br/><font size='6.5'>{cfg['nama_perusahaan']}</font>",
        styles["HeaderLogo"]
    )

def build_doc_header_table(cfg, doc_title, doc_no, page_label, styles, is_landscape: bool = False):
    nama_pt = cfg["nama_perusahaan"].upper()
    rev = cfg["revisi"]
    tgl = cfg["tanggal_sah"]
    logo_cell = get_rl_logo_element(cfg, max_w=2.6*cm, max_h=1.45*cm, styles=styles, is_cover=False)

    col_w = [3.6*cm, 15.6*cm, 3.4*cm, 4.1*cm] if is_landscape else [3.2*cm, 8.3*cm, 3.0*cm, 3.5*cm]
    data = [
        [logo_cell, Paragraph(f"<b>{nama_pt}</b>", styles["HeaderTitle"]), Paragraph("Nomor Dokumen", styles["HeaderMetaLbl"]), Paragraph(f"<b>{doc_no}</b>", styles["HeaderMetaVal"])],
        ["", Paragraph(f"<b>{doc_title}</b>", styles["HeaderSubTitle"]), Paragraph("Revisi", styles["HeaderMetaLbl"]), Paragraph(f"{rev}", styles["HeaderMetaVal"])],
        ["", "", Paragraph("Tanggal", styles["HeaderMetaLbl"]), Paragraph(f"{tgl}", styles["HeaderMetaVal"])],
        ["", "", Paragraph("Halaman", styles["HeaderMetaLbl"]), Paragraph(f"{page_label}", styles["HeaderMetaVal"])]
    ]
    tbl = Table(data, colWidths=col_w)
    tbl.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
        ("SPAN", (0, 0), (0, 3)),
        ("SPAN", (1, 1), (1, 3)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (1, 3), "CENTER"),
        ("ALIGN", (2, 0), (2, 3), "LEFT"),
        ("ALIGN", (3, 0), (3, 3), "CENTER"),
        ("BACKGROUND", (0, 0), (0, 3), colors.HexColor("#F8FAFC")),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    return tbl


# ==============================================================================
# 7. GENERATOR PDF LENGKAP (URAIAN TURUNAN LENGKAP + PORTRAIT & LANDSCAPE)
# ==============================================================================
def generate_pdf_bytes(cfg: dict) -> bytes:
    cfg = dict(cfg)
    cfg["divisi_jabatan"] = normalize_divisi_rows(cfg.get("divisi_jabatan", []))
    cfg["auditor_list"] = normalize_auditor_rows(cfg.get("auditor_list", []))
    org_png_bytes = render_org_chart_png_bytes(cfg)
    detailed_blocks = get_detailed_content_blocks(cfg)

    buffer = BytesIO()
    doc = BaseDocTemplate(buffer, pagesize=A4)

    p_w, p_h = portrait(A4)
    l_w, l_h = landscape(A4)
    frame_p = Frame(1.5*cm, 1.2*cm, p_w - 3.0*cm, p_h - 2.4*cm, id="frame_p", topPadding=0, bottomPadding=0, leftPadding=0, rightPadding=0)
    frame_l = Frame(1.5*cm, 1.1*cm, l_w - 3.0*cm, l_h - 2.2*cm, id="frame_l", topPadding=0, bottomPadding=0, leftPadding=0, rightPadding=0)

    doc.addPageTemplates([
        PageTemplate(id="Portrait", frames=[frame_p], pagesize=portrait(A4)),
        PageTemplate(id="Landscape", frames=[frame_l], pagesize=landscape(A4)),
    ])

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="HeaderLogo", fontName="Helvetica-Bold", fontSize=10, alignment=TA_CENTER, leading=11))
    styles.add(ParagraphStyle(name="HeaderTitle", fontName="Helvetica-Bold", fontSize=10, alignment=TA_CENTER, leading=12))
    styles.add(ParagraphStyle(name="HeaderSubTitle", fontName="Helvetica-Bold", fontSize=9.2, alignment=TA_CENTER, leading=11))
    styles.add(ParagraphStyle(name="HeaderMetaLbl", fontName="Helvetica", fontSize=7.5, alignment=TA_LEFT, leading=9))
    styles.add(ParagraphStyle(name="HeaderMetaVal", fontName="Helvetica-Bold", fontSize=7.5, alignment=TA_CENTER, leading=9))

    styles.add(ParagraphStyle(name="BodyJustify", fontName="Helvetica", fontSize=9.0, alignment=TA_JUSTIFY, leading=12.6, spaceAfter=3.5))
    styles.add(ParagraphStyle(name="BulletJustify", fontName="Helvetica", fontSize=8.9, alignment=TA_JUSTIFY, leading=12.4, leftIndent=14, spaceAfter=2.2))
    styles.add(ParagraphStyle(name="SubBulletJustify", fontName="Helvetica", fontSize=8.8, alignment=TA_JUSTIFY, leading=12.2, leftIndent=26, spaceAfter=2.0))
    styles.add(ParagraphStyle(name="SectionH1", fontName="Helvetica-Bold", fontSize=10.8, alignment=TA_LEFT, leading=13.5, spaceBefore=5, spaceAfter=3.0, textColor=colors.HexColor("#16365C")))
    styles.add(ParagraphStyle(name="SectionH2", fontName="Helvetica-Bold", fontSize=9.4, alignment=TA_LEFT, leading=12.2, spaceBefore=4, spaceAfter=2.0))
    styles.add(ParagraphStyle(name="SectionH3", fontName="Helvetica-Bold", fontSize=9.0, alignment=TA_LEFT, leading=11.8, leftIndent=10, spaceBefore=3, spaceAfter=1.5))
    styles.add(ParagraphStyle(name="TblCellJustify", fontName="Helvetica", fontSize=7.8, alignment=TA_JUSTIFY, leading=10.1))
    styles.add(ParagraphStyle(name="TblCellLeft", fontName="Helvetica", fontSize=7.8, alignment=TA_LEFT, leading=10.1))
    styles.add(ParagraphStyle(name="TblCellCenter", fontName="Helvetica", fontSize=7.8, alignment=TA_CENTER, leading=10.1))
    styles.add(ParagraphStyle(name="TblHead", fontName="Helvetica-Bold", fontSize=7.8, alignment=TA_CENTER, leading=10.0, textColor=colors.white))

    ini = cfg["inisial"]
    nama = cfg["nama_perusahaan"]
    nama_up = nama.upper()
    tgl = cfg["tanggal_sah"]
    kota = cfg["kota"]
    alamat = cfg["alamat"]
    edisi = cfg["no_edisi"]
    tahun = cfg["tahun_program"]

    no_manual = f"{ini}-MSMAP-01"
    no_dp_risiko = f"{ini}-SMAP-DP-03"
    no_dp_kebijakan = f"{ini}-SMAP-DP-05"
    no_dp_sasaran = f"{ini}-SMAP-DP-06"
    no_dp_jobdesc = f"{ini}-SMAP-DP-07"
    no_dp_org = f"{ini}-SMAP-DP-08"
    no_sop_01 = f"{ini}-SMAP-SOP-01"
    no_sop_07 = f"{ini}-SMAP-SOP-07"

    story = []

    def switch_to_landscape():
        story.append(NextPageTemplate("Landscape"))
        story.append(PageBreak())

    def switch_to_portrait():
        story.append(NextPageTemplate("Portrait"))
        story.append(PageBreak())

    def render_blocks(blocks):
        for b_type, b_text in blocks:
            if b_type == "h1":
                story.append(Paragraph(b_text, styles["SectionH1"]))
            elif b_type == "h2":
                story.append(Paragraph(b_text, styles["SectionH2"]))
            elif b_type == "h3":
                story.append(Paragraph(b_text, styles["SectionH3"]))
            elif b_type == "p":
                story.append(Paragraph(b_text, styles["BodyJustify"]))
            elif b_type == "b1":
                story.append(Paragraph(b_text, styles["BulletJustify"]))
            elif b_type == "b2":
                story.append(Paragraph(b_text, styles["SubBulletJustify"]))

    def add_cover_page(judul_utama, sub_judul, kode_dok, tipe_dok):
        story.append(Spacer(1, 0.5*cm))
        cov_logo_el = get_rl_logo_element(cfg, max_w=5.5*cm, max_h=2.8*cm, styles=styles, is_cover=True)
        cov_rows = [[cov_logo_el]]
        if cfg.get("logo_base64"):
            cov_rows.append([Paragraph(f"<b>{nama_up}</b>", ParagraphStyle("CovPt", fontName="Helvetica-Bold", fontSize=14, alignment=TA_CENTER, textColor=colors.HexColor("#16365C")))])
        t_logo = Table(cov_rows, colWidths=[18*cm])
        t_logo.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 1.2, colors.HexColor("#16365C")),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 10),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8FAFC"))
        ]))
        story.append(t_logo)
        story.append(Spacer(1, 1.2*cm))

        story.append(Paragraph(f"<b>{judul_utama}</b>", ParagraphStyle("CovTitle", fontName="Helvetica-Bold", fontSize=19, alignment=TA_CENTER, leading=24, textColor=colors.HexColor("#16365C"))))
        if sub_judul:
            story.append(Spacer(1, 0.25*cm))
            story.append(Paragraph(f"<b>{sub_judul}</b>", ParagraphStyle("CovSub", fontName="Helvetica-Bold", fontSize=13, alignment=TA_CENTER, leading=17)))
        story.append(Spacer(1, 1.2*cm))

        meta_data = [
            [Paragraph("<b>STATUS DISTRIBUSI</b>", styles["TblCellCenter"]), Paragraph("<b>[ X ] TERKENDALI</b>", styles["TblCellCenter"]), Paragraph("<b>[   ] TAK TERKENDALI</b>", styles["TblCellCenter"]), ""],
            [Paragraph("<b>NOMOR EDISI</b>", styles["TblCellLeft"]), Paragraph(edisi, styles["TblCellCenter"]), Paragraph("<b>TANGGAL EDISI</b>", styles["TblCellLeft"]), Paragraph(tgl, styles["TblCellCenter"])],
            [Paragraph("<b>NOMOR DOKUMEN</b>", styles["TblCellLeft"]), Paragraph(f"<b>{kode_dok}</b>", styles["TblCellCenter"]), Paragraph("<b>TANGGAL AKTIF</b>", styles["TblCellLeft"]), Paragraph(tgl, styles["TblCellCenter"])],
            [Paragraph("<b>TIPE DOKUMEN</b>", styles["TblCellLeft"]), Paragraph(tipe_dok, styles["TblCellCenter"]), Paragraph("<b>TANGGAL REVISI</b>", styles["TblCellLeft"]), Paragraph("-", styles["TblCellCenter"])],
        ]
        t_meta = Table(meta_data, colWidths=[4.2*cm, 4.8*cm, 4.2*cm, 4.8*cm])
        t_meta.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.8, colors.black),
            ("SPAN", (2, 0), (3, 0)),
            ("BACKGROUND", (0, 0), (0, 3), colors.HexColor("#E9EEF5")),
            ("BACKGROUND", (2, 1), (2, 3), colors.HexColor("#E9EEF5")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 7),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ]))
        story.append(t_meta)
        story.append(Spacer(1, 1.5*cm))

        sign_data = [
            [Paragraph("<b>Disusun Oleh:</b>", styles["TblCellCenter"]), Paragraph("<b>Disahkan Oleh:</b>", styles["TblCellCenter"])],
            [Spacer(1, 1.8*cm), Spacer(1, 1.8*cm)],
            [Paragraph(f"<b><u>{cfg['ketua_fkap']}</u></b><br/>FKAP", styles["TblCellCenter"]), Paragraph(f"<b><u>{cfg['direktur']}</u></b><br/>DIREKTUR", styles["TblCellCenter"])]
        ]
        t_sign = Table(sign_data, colWidths=[9*cm, 9*cm])
        t_sign.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.8, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(t_sign)
        story.append(Spacer(1, 1.2*cm))

        t_addr = Table([[Paragraph(f"<b>{nama_up}</b><br/>{alamat}", ParagraphStyle("Addr", fontName="Helvetica", fontSize=8.5, alignment=TA_CENTER, leading=12))]], colWidths=[18*cm])
        t_addr.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.8, colors.black),
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8F9FA")),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(t_addr)
        story.append(PageBreak())

    def add_rekaman_revisi_page(judul_sop, kode_sop, hal_str, jumlah_baris=8):
        story.append(build_doc_header_table(cfg, judul_sop, kode_sop, hal_str, styles))
        story.append(Spacer(1, 0.3*cm))
        story.append(Paragraph("<b>REKAMAN REVISI DOKUMEN</b>", ParagraphStyle("RevT", fontName="Helvetica-Bold", fontSize=11, alignment=TA_CENTER, spaceAfter=6)))
        story.append(Paragraph("Setiap perubahan yang berhubungan dengan dokumen ini harus dicatat dalam catatan perubahan dengan cara:", styles["BodyJustify"]))
        for rn in [
            "1. Catat setiap perubahan ke dalam kolom yang sesuai.",
            "2. Tulis alasan perubahan secara ringkas dan jelas di dalam kolom keterangan.",
            "3. Keluarkan lembar dokumen yang lama.",
            "4. Masukkan lembar dokumen yang baru.",
            "5. Lembar dokumen yang lama dimusnahkan, kecuali lembar asli dokumen kadaluarsa yang lama disimpan sebagai arsip sejarah oleh DC."
        ]:
            story.append(Paragraph(rn, styles["BulletJustify"]))
        story.append(Spacer(1, 0.3*cm))

        rev_tbl_data = [
            [Paragraph("<b>No</b>", styles["TblHead"]), Paragraph("<b>PERUBAHAN</b>", styles["TblHead"]), Paragraph("<b>MENCABUT</b>", styles["TblHead"]), "", "", Paragraph("<b>MEMASUKKAN</b>", styles["TblHead"]), "", "", Paragraph("<b>KET.</b>", styles["TblHead"])],
            ["", Paragraph("<b>Tanggal</b>", styles["TblHead"]), Paragraph("<b>Butir</b>", styles["TblHead"]), Paragraph("<b>Hal</b>", styles["TblHead"]), Paragraph("<b>Rev</b>", styles["TblHead"]), Paragraph("<b>Butir</b>", styles["TblHead"]), Paragraph("<b>Hal</b>", styles["TblHead"]), Paragraph("<b>Rev</b>", styles["TblHead"]), ""]
        ]
        for r_i in range(1, jumlah_baris + 1):
            rev_tbl_data.append([str(r_i), "", "", "", "", "", "", "", ""])

        t_rev = Table(rev_tbl_data, colWidths=[1.0*cm, 2.5*cm, 1.5*cm, 1.3*cm, 1.3*cm, 1.5*cm, 1.3*cm, 1.3*cm, 6.3*cm])
        t_rev.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("BACKGROUND", (0, 0), (-1, 1), colors.HexColor("#16365C")),
            ("SPAN", (0, 0), (0, 1)), ("SPAN", (2, 0), (4, 0)), ("SPAN", (5, 0), (7, 0)), ("SPAN", (8, 0), (8, 1)),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTSIZE", (0, 2), (-1, -1), 8.0), ("TOPPADDING", (0, 2), (-1, -1), 7), ("BOTTOMPADDING", (0, 2), (-1, -1), 7),
        ]))
        story.append(t_rev)
        story.append(PageBreak())

    # REKAPITULASI INPUTAN AKTIF
    story.append(Paragraph("REKAPITULASI IDENTITAS PERUSAHAAN & PARAMETER DOKUMEN SMAP", styles["SectionH1"]))
    story.append(Paragraph(f"Ringkasan parameter aktif yang digunakan untuk menyusun seluruh paket dokumen Sistem Manajemen Anti Penyuapan (SMAP) SNI ISO 37001:2016 pada <b>{nama}</b>.", styles["BodyJustify"]))
    rekap_rows = [
        [Paragraph("<b>Parameter</b>", styles["TblHead"]), Paragraph("<b>Nilai Inputan Aktif</b>", styles["TblHead"])],
        ["Nama Perusahaan Lengkap", Paragraph(nama, styles["TblCellJustify"])],
        ["Singkatan / Inisial", Paragraph(ini, styles["TblCellLeft"])],
        ["Kode Nomor Dokumen Dasar", Paragraph(f"{ini}-MSMAP-01 / {ini}-SMAP-SOP/DP/FR-XX", styles["TblCellLeft"])],
        ["Alamat Lengkap", Paragraph(alamat, styles["TblCellJustify"])],
        ["Kota & Tanggal Pengesahan", Paragraph(f"{kota}, {tgl}", styles["TblCellLeft"])],
        ["Direktur (Manajemen Puncak)", Paragraph(cfg["direktur"], styles["TblCellLeft"])],
        ["Dewan Pengawas / Komisaris", Paragraph(cfg["dewan_pengawas"], styles["TblCellLeft"])],
        ["Ketua Tim FKAP", Paragraph(cfg["ketua_fkap"], styles["TblCellLeft"])],
        ["Tahun Program / Audit", Paragraph(tahun, styles["TblCellLeft"])],
        ["Ruang Lingkup Sertifikasi", Paragraph(cfg["ruang_lingkup"], styles["TblCellJustify"])],
    ]
    t_rekap = Table(rekap_rows, colWidths=[6.0*cm, 12.0*cm])
    t_rekap.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"), ("FONTSIZE", (0, 1), (0, -1), 8.2), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    story.append(t_rekap)
    story.append(PageBreak())

    # COVER MANUAL SMAP
    add_cover_page("MANUAL<br/>SISTEM MANAJEMEN ANTI PENYUAPAN", "SNI ISO 37001:2016", no_manual, "MANUAL")

    # CEKLIS KESESUAIAN DOKUMEN PENERAPAN SMAP
    story.append(Paragraph("CEKLIS KESESUAIAN DOKUMEN PENERAPAN SMAP", ParagraphStyle("CekTitle", fontName="Helvetica-Bold", fontSize=12, alignment=TA_CENTER, spaceAfter=6)))
    ceklis_items = [
        ("I.", "DOKUMEN PERENCANAAN SMAP", "", "", True),
        ("1.", "Kebijakan anti penyuapan (Klausul 5.2)\n• Lampiran Kebijakan Anti Penyuapan", "ada", "sesuai", False),
        ("2.", "Identifikasi risiko (Klausul 4.5)\n• Prosedur Analisa dan Penilaian Risiko\n• Formulir Analisa dan Penilaian Risiko", "ada", "sesuai", False),
        ("3.", "Memahami organisasi, dan konteksnya (Klausul 4.1)\n• Lampiran Identifikasi Isu Internal Eksternal", "ada", "sesuai", False),
        ("4.", "Sasaran anti penyuapan dan perencanaan untuk mencapainya (Klausul 6.2)\n• Lampiran Sasaran Anti Penyuapan", "ada", "sesuai", False),
        ("5.", "Sumber daya, Struktur organisasi, dan Pertanggungjawaban (Klausul 7.1)\n• Lampiran Struktur Organisasi\n• Lampiran Tugas, Tanggungjawab dan Wewenang", "ada", "sesuai", False),
        ("6.", "Kompetensi, Pelatihan, dan Kepedulian (Klausul 7.2)\n• Prosedur Pengelolaan Personel\n• Prosedur Pelatihan Personel", "ada", "sesuai", False),
        ("7.", "Komunikasi, Partisipasi, dan Konsultasi (Klausul 7.4)\n• Lampiran Tabel Komunikasi", "ada", "sesuai", False),
        ("8.", "Dokumentasi (Klausul 7.5)\n• Prosedur Pengendalian Informasi Terdokumentasi", "ada", "sesuai", False),
        ("9.", "Pengendalian Dokumen (Klausul 7.5.3)\n• Prosedur Pengendalian Informasi Terdokumentasi", "ada", "sesuai", False),
        ("10.", "Pengendalian Operasional (Klausul 8.1)\n• Pedoman Pengendalian Operasional", "ada", "sesuai", False),
        ("11.", "Kesiagaan dan Tanggap Darurat (Klausul 8.8)\n• Formulir Uji Kelayakan personil\n• Formulir Uji Kelayakan Mitra Bisnis\n• Formulir Tindakan Perbaikan", "ada", "sesuai", False),
        ("12.", "Pengukuran dan Pemantauan (Klausul 9.1)\n• Prosedur Pemantauan Dan Pengukuran", "ada", "sesuai", False),
        ("13.", "Tinjauan fungsi kepatuhan anti Penyuapan (Klausul 9.4)\n• Prosedur Tinjauan Tim Kepatuhan (FKAP)", "ada", "sesuai", False),
        ("14.", "Pengendalian informasi terdokumentasi (Klausul 7.5.3)\n• Prosedur Pengendalian Informasi Terdokumentasi", "ada", "sesuai", False),
        ("15.", "Audit Internal (Klausul 9.2)\n• Prosedur Internal Audit", "ada", "sesuai", False),
        ("16.", "Tinjauan Manajemen (Klausul 9.3)\n• Prosedur Tinjauan Manajemen", "ada", "sesuai", False),
        ("II.", "DOKUMEN REKAMAN PELAKSANAAN SMAP", "", "", True),
        ("1.", "Kepemimpinan dan komitmen (Klausul 5.1)\n• Rekaman Kebijakan Anti Penyuapan\n• Rekaman Sasaran Anti Penyuapan\n• Rekaman Tabel Komunikasi\n• Rekaman Struktur Organisasi\n• Rekaman Tugas, Tanggungjawab dan Wewenang", "ada", "sesuai", False),
        ("2.", "Komitmen anti penyuapan (Klausul 8.6)\n• Rekaman Komitmen Anti Penyuapan Rekan Bisnis", "ada", "sesuai", False),
        ("3.", "Penilaian risiko penyuapan (Klausul 4.5)\n• Rekaman Analisa dan Penilaian Resiko", "ada", "sesuai", False),
        ("4.", "Informasi terdokumentasi (Klausul 7.5)\n• Rekaman Daftar Induk Dokumen\n• Rekaman Daftar Induk Arsip\n• Rekaman Daftar Distribusi Dokumen\n• Rekaman Usulan Perubahan Dokumen\n• Rekaman Berita Acara Pemusnahan Dokumen\n• Rekaman Tanda terima distribusi dokumen\n• Rekaman Daftar Induk Dokumen Eksternal", "ada", "sesuai", False),
        ("5.", "Pemantauan, pengukuran, analisis, dan evaluasi (Klausul 9.1)\n• Logbook Laporan Suap & pungli\n• Analisa Pelaporan Suap & pungli\n• Pelaporan Penerimaan Suap dan Pungli", "ada", "sesuai", False),
        ("6.", "Laporan hasil audit internal (Klausul 9.2)\n• Program Audit Internal\n• Rekaman Jadwal & Rencana Audit Internal\n• Rekaman Check List Audit Internal\n• Rekaman Laporan Ketidaksesuaian\n• Rekaman Laporan Audit Internal\n• Rekaman Daftar Hadir Audit Internal", "ada", "sesuai", False),
    ]
    cek_data = [
        [Paragraph("<b>No</b>", styles["TblHead"]), Paragraph("<b>Persyaratan</b>", styles["TblHead"]), Paragraph("<b>Dokumen</b>", styles["TblHead"]), "", Paragraph("<b>Kesesuaian Terhadap Standar</b>", styles["TblHead"]), "", Paragraph("<b>Keterangan</b>", styles["TblHead"])],
        ["", "", Paragraph("<b>Ada</b>", styles["TblHead"]), Paragraph("<b>Tidak Ada</b>", styles["TblHead"]), Paragraph("<b>Sesuai</b>", styles["TblHead"]), Paragraph("<b>Tidak Sesuai</b>", styles["TblHead"]), ""],
        [Paragraph("<b>1</b>", styles["TblCellCenter"]), Paragraph("<b>2</b>", styles["TblCellCenter"]), Paragraph("<b>3</b>", styles["TblCellCenter"]), Paragraph("<b>4</b>", styles["TblCellCenter"]), Paragraph("<b>5</b>", styles["TblCellCenter"]), Paragraph("<b>6</b>", styles["TblCellCenter"]), Paragraph("<b>7</b>", styles["TblCellCenter"])]
    ]
    for no_c, req_c, ada_c, ses_c, is_sec in ceklis_items:
        if is_sec:
            cek_data.append([Paragraph(f"<b>{no_c}</b>", styles["TblCellCenter"]), Paragraph(f"<b>{req_c}</b>", styles["TblCellLeft"]), "", "", "", "", ""])
        else:
            cek_data.append([Paragraph(no_c, styles["TblCellCenter"]), Paragraph(req_c.replace("\n", "<br/>"), styles["TblCellJustify"]), Paragraph(ada_c, styles["TblCellCenter"]), "", Paragraph(ses_c, styles["TblCellCenter"]), "", ""])
    t_cek = Table(cek_data, colWidths=[1.0*cm, 8.6*cm, 1.3*cm, 1.5*cm, 1.4*cm, 1.6*cm, 2.6*cm], repeatRows=3)
    t_cek.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 1), colors.HexColor("#16365C")), ("BACKGROUND", (0, 2), (-1, 2), colors.HexColor("#E9EEF5")),
        ("SPAN", (0, 0), (0, 1)), ("SPAN", (1, 0), (1, 1)), ("SPAN", (2, 0), (3, 0)), ("SPAN", (4, 0), (5, 0)), ("SPAN", (6, 0), (6, 1)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(t_cek)
    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph(f"Dibuat di: {kota}<br/>Tanggal: {tgl}<br/><b>{nama}</b><br/><br/><br/><b><u>({cfg['direktur']})</u></b><br/>Direktur", styles["BodyJustify"]))
    story.append(PageBreak())

    # MANUAL SMAP (19 HALAMAN)
    def add_manual_header(hal_num):
        story.append(build_doc_header_table(cfg, "SISTEM MANAJEMEN ANTI PENYUAPAN<br/>ISO 37001 : 2016", no_manual, f"{hal_num} Dari 19", styles))
        story.append(Spacer(1, 0.25*cm))

    add_manual_header(1)
    story.append(Paragraph("<b>DAFTAR ISI</b>", ParagraphStyle("TocT", fontName="Helvetica-Bold", fontSize=12, alignment=TA_CENTER, spaceAfter=5)))
    t_toc1 = Table([[Paragraph(a, styles["TblCellLeft"]), Paragraph(b, styles["TblCellCenter"])] for a, b in detailed_blocks["toc_page1"]], colWidths=[15.8*cm, 2.2*cm])
    t_toc1.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.3, colors.lightgrey), ("TOPPADDING", (0, 0), (-1, -1), 1.8), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8)]))
    story.append(t_toc1)
    story.append(PageBreak())

    add_manual_header(2)
    t_toc2 = Table([[Paragraph(a, styles["TblCellLeft"]), Paragraph(b, styles["TblCellCenter"])] for a, b in detailed_blocks["toc_page2"]], colWidths=[15.8*cm, 2.2*cm])
    t_toc2.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.3, colors.lightgrey), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
    story.append(t_toc2)
    story.append(PageBreak())

    add_manual_header(3)
    story.append(Paragraph("PENDAHULUAN", styles["SectionH1"]))
    for para in cfg["pendahuluan"].replace("{NAMA}", nama).replace("{INISIAL}", ini).split("\n"):
        if para.strip():
            story.append(Paragraph(para.strip(), styles["BodyJustify"]))
    story.append(Paragraph("VISI", styles["SectionH1"]))
    story.append(Paragraph(cfg["visi"], styles["BodyJustify"]))
    story.append(Paragraph("MISI", styles["SectionH1"]))
    for idx_m, m_item in enumerate(cfg["misi"], 1):
        story.append(Paragraph(f"{idx_m}. {m_item}", styles["BulletJustify"]))
    story.append(PageBreak())

    add_manual_header(4)
    rl_org_img1 = RLImage(BytesIO(org_png_bytes), width=17.5*cm, height=9.9*cm)
    rl_org_img1.hAlign = "CENTER"
    story.append(rl_org_img1)
    story.append(Spacer(1, 0.2*cm))
    story.append(Paragraph("Untuk mendukung pemenuhan dan penerapan sistem manajemen anti penyuapan, top manajemen menunjuk Fungsi Kepatuhan Anti Penyuapan (FKAP) sebagai wakil manajemen yang memiliki tugas dan fungsi meliputi namun tidak terbatas pada:", styles["BodyJustify"]))
    story.append(Paragraph("<b>Memastikan:</b>", styles["SectionH2"]))
    for item in [
        "Sistem manajemen anti penyuapan, termasuk kebijakan dan sasaran, ditetapkan, diterapkan, dipelihara, dan ditinjau secara cukup yang dimaksudkan untuk mengatasi risiko penyuapan pada organisasi;",
        f"Integrasi persyaratan sistem manajemen anti penyuapan ke dalam proses {nama_up};",
        "Sistem manajemen anti penyuapan dirancang secara tepat untuk mencapai sasarannya;",
        "Tidak ada personel yang menderita tindakan pembalasan, diskriminasi atau disipliner terhadap laporan yang dibuat terhadap pelanggaran atau pelanggaran yang dicurigai dari kebijakan anti penyuapan organisasi, atau menolak terlibat dalam penyuapan walaupun penolakan ini dapat mengakibatkan hilangnya bisnis organisasi."
    ]:
        story.append(Paragraph(f"• {item}", styles["BulletJustify"]))
    story.append(PageBreak())

    add_manual_header(5)
    for title_grp, items_grp in [
        ("Mengomunikasikan:", [
            "Kebijakan anti penyuapan secara internal dan eksternal;",
            "Secara internal pentingnya manajemen anti penyuapan yang efektif dan memenuhi persyaratan sistem manajemen anti penyuapan."
        ]),
        ("Mempromosikan:", [
            "Budaya anti penyuapan yang sesuai di organisasi;",
            "Peningkatan berkelanjutan."
        ]),
        ("Mengarahkan dan mendukung:", [
            "Personel untuk berkontribusi pada keefektifan sistem manajemen anti penyuapan;",
            "Peran manajemen untuk memperagakan kepemimpinannya dalam mencegah dan mendeteksi penyuapan yang terjadi di bidang tanggung jawab mereka."
        ]),
        ("Melaporkan ke Top Manajemen mengenai:", [
            "Isi dan operasi dari sistem manajemen anti penyuapan; dan",
            "Atas tuduhan serius atau penyuapan terstruktur."
        ]),
        ("Mendorong & Menyediakan:", [
            "Mendorong penggunaan prosedur pelaporan untuk penyuapan yang dicurigai dan aktual;",
            "Menyediakan sumber daya yang cukup dan tepat untuk operasi yang efektif dari sistem manajemen anti penyuapan."
        ]),
    ]:
        story.append(Paragraph(f"<b>{title_grp}</b>", styles["SectionH2"]))
        for ig in items_grp:
            story.append(Paragraph(f"• {ig}", styles["BulletJustify"]))
    story.append(Paragraph(f"Dalam rangka penerapan sistem manajemen anti penyuapan di {nama_up}, fungsi pengawasan dijalankan oleh {cfg['dewan_pengawas']} bersama Direktur ({cfg['direktur']}) untuk menyetujui kebijakan anti penyuapan organisasi, memastikan strategi dan kebijakan sejalan, menerima dan meninjau informasi operasi SMAP pada waktu yang direncanakan, serta melaksanakan pengawasan yang wajar terhadap penerapan dan keefektifan SMAP di {nama_up}.", styles["BodyJustify"]))
    story.append(PageBreak())

    add_manual_header(6)
    story.append(Paragraph("Sistem Manajemen Anti-Penyuapan", styles["SectionH1"]))
    story.append(Paragraph(f"Standar Sistem Manajemen Anti-Penyuapan {nama_up} ini menentukan persyaratan dan memberikan panduan untuk menetapkan, menerapkan, memelihara, meninjau, dan memperbaiki sistem manajemen anti-penyuapan (anti-bribery management system). Standar ini membahas hal-hal berikut sehubungan dengan aktivitas organisasi:", styles["BodyJustify"]))
    for s_item in [
        "Penyuapan di sektor publik, swasta, dan sektor bukan-nirlaba;",
        "Penyuapan oleh organisasi maupun oleh personil organisasi yang bertindak atas nama organisasi atau untuk keuntungannya;",
        "Penyuapan oleh rekan/asosiasi bisnis organisasi yang bertindak atas nama organisasi atau untuk keuntungannya;",
        "Penyuapan langsung dan tidak langsung (misalnya sogokan yang ditawarkan atau diterima melalui atau oleh pihak ketiga)."
    ]:
        story.append(Paragraph(f"• {s_item}", styles["BulletJustify"]))
    story.append(Paragraph(f"Standar Sistem Manajemen Anti-Penyuapan {nama_up} dirancang untuk membantu organisasi: (1) Mencegah penyuapan, (2) Mendeteksi penyuapan, (3) Merespons penyuapan, (4) Mematuhi undang-undang anti-suap, dan (5) Memenuhi komitmen sukarela yang berlaku untuk aktivitasnya.", styles["BodyJustify"]))
    story.append(PageBreak())

    add_manual_header(7)
    story.append(Paragraph("Ruang Lingkup", styles["SectionH1"]))
    story.append(Paragraph(f"{nama_up} dengan ini menetapkan Ruang Lingkup penerapan Sistem Manajemen Anti-Penyuapan sebagai Perusahaan yang bergerak dalam bidang: <b>{cfg['ruang_lingkup']}</b> dengan alamat di {alamat}.", styles["BodyJustify"]))
    story.append(PageBreak())

    for hal_no in range(8, 20):
        add_manual_header(hal_no)
        render_blocks(detailed_blocks["manual_pages"][hal_no])
        story.append(PageBreak())

    # KEBIJAKAN SISTEM MANAJEMEN ANTI PENYUAPAN (12 POIN — PORTRAIT)
    story.append(build_doc_header_table(cfg, "KEBIJAKAN SISTEM MANAJEMEN<br/>ANTI PENYUAPAN", no_dp_kebijakan, "1 Dari 1", styles))
    story.append(Spacer(1, 0.35*cm))
    story.append(Paragraph(f"<b>{nama_up}</b> adalah Perusahaan dengan Ruang Lingkup <i>\"{cfg['ruang_lingkup']}\"</i> yang bertekad untuk selalu memberikan pelayanan yang bermutu tinggi untuk peningkatan kepuasan pelanggan dan selalu memberikan pelayanan jasa yang terbebas dari ancaman keberpihakan dari pihak internal maupun pihak eksternal.", styles["BodyJustify"]))
    story.append(Paragraph(f"Untuk mewujudkan tekad tersebut serta menjadi perusahaan jasa yang unggul, terpercaya dan terbebas dari penyuapan maka segenap Pimpinan, Staf dan karyawan <b>{nama_up}</b> berkomitmen untuk:", styles["BodyJustify"]))
    for kp in [
        f"Melarang seluruh personil {nama_up} terlibat dalam praktik Penyuapan;",
        "Konsisten menerapkan dan melaksanakan Sistem Manajemen Anti Penyuapan SNI ISO 37001:2016 sesuai dengan peraturan yang berlaku;",
        "Memberikan nilai tambah / kesejahteraan bagi pemegang saham, karyawan dan mitra perusahaan dalam meraih kesuksesan bersama;",
        "Membuka jalur komunikasi dengan pelanggan selama 24/7 termasuk cepat tanggap terhadap keluhan;",
        "Menjadi agen perubahan dalam penerapan sistem manajemen anti penyuapan di bidang usaha perusahaan;",
        "Menjadikan sistem manajemen anti penyuapan sebagai alat dalam meningkatkan kredibilitas perusahaan;",
        f"Menindak tegas oknum/personil {nama_up} yang terbukti melakukan praktik penyuapan;",
        "Patuh dan taat terhadap peraturan perundangan anti penyuapan yang berlaku;",
        "Meningkatkan kepedulian dengan itikad baik, atau atas dasar keyakinan yang wajar tanpa takut tindakan balasan;",
        "Peningkatan berkelanjutan terhadap Sistem Manajemen Anti Penyuapan;",
        "Pengawasan Sistem Manajemen Anti Penyuapan oleh Tim Fungsi Kepatuhan Anti Penyuapan (FKAP);",
        f"Memberikan sanksi kepada Karyawan/Oknum ataupun Rekan Bisnis yang tidak sesuai dengan Kebijakan Anti Penyuapan yang sudah ditetapkan oleh {nama_up}."
    ]:
        story.append(Paragraph(f"• {kp}", styles["BulletJustify"]))
    story.append(Paragraph(f"Pernyataan tekad tersebut merupakan Kebijakan Anti Penyuapan Perusahaan yang akan selalu dikomunikasikan kepada seluruh karyawan untuk dapat dipahami serta dievaluasi secara berkala.", styles["BodyJustify"]))
    story.append(Spacer(1, 0.4*cm))
    story.append(Paragraph(f"{kota}, {tgl}<br/><b>{nama_up}</b><br/><br/><br/><br/><b><u>{cfg['direktur']}</u></b><br/>Direktur", styles["BodyJustify"]))

    # SASARAN SMAP (3 HALAMAN — LANDSCAPE)
    switch_to_landscape()
    sasaran_pages = [
        (1, [
            ("1", "Penerapan Sistem Manajemen Anti Penyuapan", f"Seluruh karyawan memahami sistem manajemen Anti Penyuapan {nama_up} dan tidak melakukan penyuapan kepada pihak eksternal", "100%", f"Tidak ada laporan keluhan yang mempengaruhi bisnis dan penyuapan oleh karyawan {nama_up}", "Materi pelatihan, narasumber, anggaran sosialisasi", "Seluruh Divisi & HRD", "1 Tahun", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"),
            ("2", "Karyawan memahami prinsip manajemen Anti Penyuapan", "Seluruh karyawan memahami sistem manajemen Anti Penyuapan; Tidak terjadi penyuapan baik oleh pihak internal dan eksternal", "100%", "Tidak terjadi penyuapan di lingkungan perusahaan", "Materi pelatihan, narasumber, anggaran sosialisasi", "Tim Kepatuhan (FKAP)", "1 Tahun", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"),
        ]),
        (2, [
            ("3", "Komunikasi sistem manajemen Anti Penyuapan kepada pihak eksternal", f"Karyawan memahami aturan penerimaan hadiah, gratifikasi yang telah ditetapkan oleh {nama_up}; Komunikasi SMAP secara berkala; Vendor baru mendapatkan pemahaman SMAP", "100%", "Karyawan melaporkan gratifikasi; Sosialisasi terlaksana kepada seluruh vendor", "Training & Sosialisasi", "HRD & Tim Kepatuhan (FKAP)", "Per tahun", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"),
            ("4", "Penyelesaian kasus keluhan pelanggan dan penyuapan", "Laporan keluhan dan penyuapan terselesaikan; Menjaga dan melindungi pelapor", "100%", "Kasus terselesaikan serta pelapor dijaga dan dilindungi", "Personel investigator & whistleblowing", "Tim Kepatuhan (FKAP)", "Per tahun", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"),
            ("5", "Penegakan sanksi", "Pemberian sanksi kepada terlapor yang terbukti melanggar", "100%", "Terlapor mendapatkan sanksi tegas", "Aturan hukuman & sanksi", "Tim Kepatuhan & Direktur", "Per kasus", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"),
        ]),
        (3, [
            ("6", "Pelaksanaan evaluasi", "1. Internal audit\n2. Tinjauan manajemen\n3. Review tim kepatuhan\n4. Audit eksternal", "1 kali\n1 kali\n1 kali\n1 kali", "Seluruh kegiatan evaluasi terlaksana sesuai jadwal tahunan", "Rekaman penerapan sistem manajemen anti penyuapan", "Tim Kepatuhan (FKAP)", "Per tahun", "Audit Eksternal", "Badan Sertifikasi / Manajemen Puncak"),
            ("7", "Pelaporan penerimaan gratifikasi, hadiah oleh seluruh karyawan", "Karyawan melaporkan apabila menerima hadiah, gratifikasi; Evaluasi setiap laporan pemberian hadiah, gratifikasi", "100%", "Laporan masuk dan dievaluasi secara terdokumentasi", "Sistem whistleblowing, personel evaluasi", "Tim Kepatuhan (FKAP)", "Per tahun", "Review kepatuhan & Internal Audit", "Manajemen Puncak / Tim Kepatuhan"),
        ])
    ]
    for p_sas, rows_sas in sasaran_pages:
        story.append(build_doc_header_table(cfg, "SASARAN", no_dp_sasaran, f"{p_sas} Dari 3", styles, is_landscape=True))
        story.append(Spacer(1, 0.25*cm))
        story.append(Paragraph("<b>Rencana Pencapaian Sasaran SNI ISO 37001:2016</b>", styles["SectionH2"]))
        t_sas_data = [[Paragraph(f"<b>{h}</b>", styles["TblHead"]) for h in ["NO", "SASARAN", "AKTIVITAS PENCAPAIAN SASARAN", "KPI", "INDIKATOR", "KEBUTUHAN SUMBER DAYA", "PIC", "JANGKA WAKTU", "EVALUASI", "PIC PEMBERIAN HUKUMAN"]]]
        for r_s in rows_sas:
            t_sas_data.append([Paragraph(r_s[0], styles["TblCellCenter"]), Paragraph(r_s[1], styles["TblCellJustify"]), Paragraph(r_s[2].replace("\n", "<br/>"), styles["TblCellJustify"]), Paragraph(r_s[3].replace("\n", "<br/>"), styles["TblCellCenter"]), Paragraph(r_s[4], styles["TblCellJustify"]), Paragraph(r_s[5], styles["TblCellJustify"]), Paragraph(r_s[6], styles["TblCellCenter"]), Paragraph(r_s[7], styles["TblCellCenter"]), Paragraph(r_s[8], styles["TblCellCenter"]), Paragraph(r_s[9], styles["TblCellCenter"])])
        t_sas = Table(t_sas_data, colWidths=[0.9*cm, 3.3*cm, 4.2*cm, 1.3*cm, 3.4*cm, 2.9*cm, 2.6*cm, 1.9*cm, 3.1*cm, 3.1*cm])
        t_sas.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
        story.append(t_sas)
        story.append(PageBreak())

    # TABEL JABATAN: NO, JABATAN, FUNGSI, URAIAN TUGAS, DAN WEWENANG (LANDSCAPE)
    story.append(build_doc_header_table(cfg, "TUGAS, TANGGUNG JAWAB & WEWENANG PERSONEL SMAP", no_dp_jobdesc, "1 Dari 1", styles, is_landscape=True))
    story.append(Spacer(1, 0.25*cm))
    story.append(Paragraph("<b>Struktur Jabatan, Fungsi, Uraian Tugas, dan Wewenang Personel</b>", styles["SectionH2"]))
    jd_rows = [[
        Paragraph("<b>No</b>", styles["TblHead"]),
        Paragraph("<b>Jabatan</b>", styles["TblHead"]),
        Paragraph("<b>Fungsi</b>", styles["TblHead"]),
        Paragraph("<b>Uraian Tugas</b>", styles["TblHead"]),
        Paragraph("<b>Wewenang</b>", styles["TblHead"])
    ]]
    for idx_j, d_item in enumerate(cfg["divisi_jabatan"], 1):
        jd_rows.append([
            Paragraph(str(idx_j), styles["TblCellCenter"]),
            Paragraph(f"<b>{d_item['jabatan']}</b><br/><i>(PIC: {d_item['pic']})</i>", styles["TblCellLeft"]),
            Paragraph(d_item["fungsi"], styles["TblCellJustify"]),
            Paragraph(d_item["uraian_tugas"], styles["TblCellJustify"]),
            Paragraph(d_item["wewenang"], styles["TblCellJustify"])
        ])
    t_jd = Table(jd_rows, colWidths=[1.0*cm, 4.7*cm, 6.2*cm, 8.2*cm, 6.6*cm], repeatRows=1)
    t_jd.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(t_jd)

    # STRUKTUR ORGANISASI (PORTRAIT)
    switch_to_portrait()
    story.append(build_doc_header_table(cfg, "STRUKTUR ORGANISASI", no_dp_org, "1 Dari 1", styles))
    story.append(Spacer(1, 0.4*cm))
    rl_org_img2 = RLImage(BytesIO(org_png_bytes), width=17.6*cm, height=9.97*cm)
    rl_org_img2.hAlign = "CENTER"
    story.append(rl_org_img2)
    story.append(Spacer(1, 0.6*cm))
    t_org_sign = Table([
        [Paragraph("<b>DIAJUKAN</b>", styles["TblCellCenter"]), Paragraph("<b>DISETUJUI</b>", styles["TblCellCenter"])],
        [Spacer(1, 1.6*cm), Spacer(1, 1.6*cm)],
        [Paragraph(f"<b><u>{cfg['ketua_fkap']}</u></b><br/>Ketua FKAP", styles["TblCellCenter"]), Paragraph(f"<b><u>{cfg['direktur']}</u></b><br/>Direktur", styles["TblCellCenter"])]
    ], colWidths=[9*cm, 9*cm])
    t_org_sign.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.7, colors.black), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    story.append(t_org_sign)
    story.append(PageBreak())

    # PROSEDUR KOMITMEN REKAN BISNIS (SOP-07 LENGKAP) + FR-20 & FR-21
    add_cover_page("PROSEDUR<br/>KOMITMEN ANTI PENYUAPAN<br/>REKAN BISNIS", "SNI ISO 37001:2016", no_sop_07, "PROSEDUR")
    add_rekaman_revisi_page("KOMITMEN ANTI PENYUAPAN<br/>REKAN BISNIS", no_sop_07, "2 Dari 6", jumlah_baris=8)
    story.append(build_doc_header_table(cfg, "KOMITMEN ANTI PENYUAPAN<br/>REKAN BISNIS", no_sop_07, "3 - 6 Dari 6", styles))
    story.append(Spacer(1, 0.25*cm))
    render_blocks(detailed_blocks["sop07_sections"])
    story.append(PageBreak())

    story.append(build_doc_header_table(cfg, "IDENTIFIKASI REKAN BISNIS", f"{ini}-SMAP-FR-20", "1 Dari 1", styles))
    story.append(Spacer(1, 0.3*cm))
    fr20_rows = [[Paragraph(f"<b>{h}</b>", styles["TblHead"]) for h in ["NO", "NAMA PERUSAHAAN", "TIPE REKAN BISNIS", "ALAMAT", "PERSONEL PENGHUBUNG", "KETERKAITAN DALAM OPERASIONAL"]]]
    for i in range(1, 10):
        fr20_rows.append([str(i), "", "", "", "", ""])
    t_fr20 = Table(fr20_rows, colWidths=[1.0*cm, 3.8*cm, 2.8*cm, 4.2*cm, 3.1*cm, 3.1*cm])
    t_fr20.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("TOPPADDING", (0, 1), (-1, -1), 8), ("BOTTOMPADDING", (0, 1), (-1, -1), 8)]))
    story.append(t_fr20)
    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph(f"{kota}, ...................................... {tahun}<br/>Ketua Tim Kepatuhan Anti Penyuapan ({cfg['ketua_fkap']})<br/><br/><br/>(....................................................)", styles["BodyJustify"]))
    story.append(PageBreak())

    story.append(build_doc_header_table(cfg, "KOMITMEN ANTI PENYUAPAN", f"{ini}-SMAP-FR-21", "1 Dari 2", styles))
    story.append(Spacer(1, 0.35*cm))
    story.append(Paragraph("<b>KOMITMEN ANTI PENYUAPAN REKAN BISNIS</b>", ParagraphStyle("SubFR", fontName="Helvetica-Bold", fontSize=11, alignment=TA_CENTER, spaceAfter=8)))
    story.append(Paragraph("Saya yang bertandatangan di bawah ini:<br/>Nama : ..............................................................................<br/>Institusi/Perusahaan : ..............................................................................<br/>Jabatan : ..............................................................................<br/>Alamat : ..............................................................................<br/>Telepon/HP : ..............................................................................", styles["BodyJustify"]))
    story.append(Paragraph(f"Saya dan personil yang bertindak dari perusahaan atas nama perusahaan/perorangan mendukung penerapan sistem manajemen anti penyuapan pada <b>{nama_up}</b>, berjanji dan berkomitmen untuk:", styles["BodyJustify"]))
    for c_rb in [
        "1. Tidak memberi hadiah dan pemberian dalam bentuk apapun kepada pemberi layanan atas pelayanan yang diterima;",
        "2. Tidak memberikan janji atau fasilitas apapun kepada pemberi layanan;",
        "3. Siap menerima sanksi sesuai dengan ketentuan yang berlaku atas praktik penyuapan yang dilakukan;"
    ]:
        story.append(Paragraph(c_rb, styles["BulletJustify"]))
    story.append(Spacer(1, 0.7*cm))
    story.append(Table([
        [Paragraph("Mengetahui,<br/>Pemimpin Perusahaan", styles["TblCellCenter"]), Paragraph(f"{kota}, .................... {tahun}<br/>Yang Membuat Komitmen,", styles["TblCellCenter"])],
        [Spacer(1, 1.5*cm), Spacer(1, 1.5*cm)],
        [Paragraph("(....................................................)", styles["TblCellCenter"]), Paragraph("(....................................................)", styles["TblCellCenter"])]
    ], colWidths=[9*cm, 9*cm]))
    story.append(PageBreak())

    story.append(build_doc_header_table(cfg, "KOMITMEN ANTI PENYUAPAN", f"{ini}-SMAP-FR-21", "2 Dari 2", styles))
    story.append(Spacer(1, 0.35*cm))
    story.append(Paragraph("<b>KOMITMEN ANTI PENYUAPAN PERSONIL</b>", ParagraphStyle("SubFR2", fontName="Helvetica-Bold", fontSize=11, alignment=TA_CENTER, spaceAfter=8)))
    story.append(Paragraph("Saya yang bertandatangan di bawah ini:<br/>Nama : ..............................................................................<br/>Alamat : ..............................................................................<br/>Jabatan : ..............................................................................", styles["BodyJustify"]))
    story.append(Paragraph("Menyatakan berkomitmen dengan sepenuh hati:", styles["BodyJustify"]))
    for c_pr in [
        f"1. Melaksanakan Tugas pokok dan Fungsi di {nama_up} secara profesional sesuai dengan standar yang telah ditetapkan;",
        "2. Menjalankan tugas dan kewajiban dengan penuh tanggungjawab;",
        "3. Tidak menerima hadiah dan pemberian dalam bentuk apapun, dari siapapun atas pelayanan yang dilakukan;",
        "4. Tidak menerima janji atau pemberian dari siapapun terkait pelayanan yang diberikan;",
        "5. Siap menerima sanksi sesuai dengan ketentuan yang berlaku atas praktik penyuapan yang dilakukan;"
    ]:
        story.append(Paragraph(c_pr, styles["BulletJustify"]))
    story.append(Spacer(1, 0.7*cm))
    story.append(Table([
        [Paragraph("Mengetahui,<br/>Direktur,", styles["TblCellCenter"]), Paragraph(f"{kota}, .................... {tahun}<br/>Yang Membuat Komitmen,", styles["TblCellCenter"])],
        [Spacer(1, 1.5*cm), Spacer(1, 1.5*cm)],
        [Paragraph(f"<b><u>({cfg['direktur']})</u></b>", styles["TblCellCenter"]), Paragraph("(....................................................)", styles["TblCellCenter"])]
    ], colWidths=[9*cm, 9*cm]))

    # ANALISA RESIKO (5 HALAMAN — LANDSCAPE, SAMA PERSIS DENGAN ANALUSA RESIKO.PDF)
    switch_to_landscape()
    all_risk_rows = get_analisa_risiko_rows(cfg)
    risk_chunks = [
        (1, all_risk_rows[0:4]),    # 1. PENENTUAN KEBIJAKAN
        (2, all_risk_rows[4:9]),    # 2. HRD
        (3, all_risk_rows[9:15]),   # 3. KEUANGAN & 4. PENJUALAN (Komisi, Penentuan harga)
        (4, all_risk_rows[15:23]),  # 4. PENJUALAN (lanjutan), 5. PEMBELIAN BARANG & JASA, 6. PENGAWAS LAPANGAN (awal)
        (5, all_risk_rows[23:]),    # 6. PENGAWAS LAPANGAN (lanjutan) & 7. PROYEK
    ]
    for p_r, chunk_rows in risk_chunks:
        story.append(build_doc_header_table(cfg, "ANALISA RESIKO", no_dp_risiko, f"{p_r} Dari 5", styles, is_landscape=True))
        story.append(Spacer(1, 0.25*cm))
        t_r_data = [
            [
                Paragraph("<b>NO</b>", styles["TblHead"]),
                Paragraph("<b>AKTIVITAS</b>", styles["TblHead"]),
                Paragraph("<b>POTENSI RISIKO PENYUAPAN</b>", styles["TblHead"]),
                Paragraph("<b>TINGKATAN RISIKO</b>", styles["TblHead"]), "", "",
                Paragraph("<b>PENGENDALIAN</b>", styles["TblHead"]),
                Paragraph("<b>TINDAKAN PENANGANAN</b>", styles["TblHead"]),
                Paragraph("<b>FREKUENSI EVALUASI</b>", styles["TblHead"])
            ],
            [
                "", "", "",
                Paragraph("<b>1</b>", styles["TblHead"]),
                Paragraph("<b>2</b>", styles["TblHead"]),
                Paragraph("<b>3</b>", styles["TblHead"]),
                "", "", ""
            ]
        ]
        tbl_cmds = [
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("BACKGROUND", (0, 0), (-1, 1), colors.HexColor("#16365C")),
            ("SPAN", (0, 0), (0, 1)),
            ("SPAN", (1, 0), (1, 1)),
            ("SPAN", (2, 0), (2, 1)),
            ("SPAN", (3, 0), (5, 0)),
            ("SPAN", (6, 0), (6, 1)),
            ("SPAN", (7, 0), (7, 1)),
            ("SPAN", (8, 0), (8, 1)),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 3.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
        ]
        for r_idx_offset, (r_no, is_grp, akt, pot, lvl, peng, tind, frek) in enumerate(chunk_rows):
            row_num = 2 + r_idx_offset
            if is_grp:
                t_r_data.append([
                    Paragraph(f"<b>{r_no}</b>", styles["TblCellCenter"]),
                    Paragraph(f"<b>{akt}</b>", styles["TblCellLeft"]),
                    "", "", "", "", "", "", ""
                ])
                tbl_cmds.append(("BACKGROUND", (0, row_num), (-1, row_num), colors.HexColor("#E9EEF5")))
                tbl_cmds.append(("SPAN", (1, row_num), (-1, row_num)))
            else:
                c1 = "V" if lvl == 1 else ""
                c2 = "V" if lvl == 2 else ""
                c3 = "V" if lvl == 3 else ""
                t_r_data.append([
                    Paragraph(r_no, styles["TblCellCenter"]),
                    Paragraph(akt.replace("\n", "<br/>"), styles["TblCellLeft"]),
                    Paragraph(pot.replace("\n", "<br/>"), styles["TblCellJustify"]),
                    Paragraph(f"<b>{c1}</b>", styles["TblCellCenter"]),
                    Paragraph(f"<b>{c2}</b>", styles["TblCellCenter"]),
                    Paragraph(f"<b>{c3}</b>", styles["TblCellCenter"]),
                    Paragraph(peng.replace("\n", "<br/>"), styles["TblCellJustify"]),
                    Paragraph(tind.replace("\n", "<br/>"), styles["TblCellJustify"]),
                    Paragraph(frek, styles["TblCellCenter"]),
                ])
        t_r = Table(t_r_data, colWidths=[1.0*cm, 4.3*cm, 5.7*cm, 0.8*cm, 0.8*cm, 0.8*cm, 5.7*cm, 5.2*cm, 2.4*cm], repeatRows=2)
        t_r.setStyle(TableStyle(tbl_cmds))
        story.append(t_r)
        story.append(PageBreak())

    # PROSEDUR INFORMASI TERDOKUMENTASI (SOP-01 LENGKAP, PORTRAIT)
    switch_to_portrait()
    add_cover_page("PROSEDUR<br/>INFORMASI TERDOKUMENTASI", "SNI ISO 37001:2016", no_sop_01, "PROSEDUR")
    add_rekaman_revisi_page("INFORMASI TERDOKUMENTASI", no_sop_01, "2 Dari 9", jumlah_baris=11)
    story.append(build_doc_header_table(cfg, "INFORMASI TERDOKUMENTASI", no_sop_01, "3 - 9 Dari 9", styles))
    story.append(Spacer(1, 0.25*cm))
    render_blocks(detailed_blocks["sop01_sections"])
    story.append(Spacer(1, 0.25*cm))
    story.append(Paragraph("6.1.4 Tabel Kode/Klasifikasi dan Identifikasi Dokumen dan Bagian", styles["SectionH3"]))
    kode_rows = [
        [Paragraph("<b>NO.</b>", styles["TblHead"]), Paragraph("<b>JENIS DOKUMEN</b>", styles["TblHead"]), Paragraph("<b>KODE DOKUMEN</b>", styles["TblHead"])],
        ["1", "Manual Sistem Manajemen Anti Penyuapan", f"{ini}-MSMAP-XX"],
        ["2", "Standar Operasional Prosedur (SOP)", f"{ini}-SMAP-SOP-XX"],
        ["3", "Formulir", f"{ini}-SMAP-FR-XX"],
        ["4", "Dokumen Pendukung", f"{ini}-SMAP-DP-XX"],
        ["5", "Instruksi Kerja", f"{ini}-SMAP-IK-XX"],
    ]
    t_kode = Table(kode_rows, colWidths=[1.5*cm, 9.5*cm, 7.0*cm])
    t_kode.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("FONTSIZE", (0, 1), (-1, -1), 8.5), ("ALIGN", (0, 1), (0, -1), "CENTER"), ("ALIGN", (2, 1), (2, -1), "CENTER"), ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5)]))
    story.append(t_kode)
    story.append(PageBreak())

    # FORMULIR FR-01 S.D. FR-07 (PORTRAIT)
    story.append(build_doc_header_table(cfg, "PEMBUATAN DAN PERUBAHAN<br/>DOKUMEN", f"{ini}-SMAP-FR-01", "1 Dari 1", styles))
    story.append(Spacer(1, 0.3*cm))
    fr01_data = [
        [Paragraph("<b>DOKUMEN SEBELUMNYA</b>", styles["TblHead"]), "", Paragraph("<b>JUDUL</b>", styles["TblHead"])],
        [Paragraph("<b>NOMOR</b>", styles["TblHead"]), Paragraph("<b>TANGGAL</b>", styles["TblHead"]), ""],
        ["", "", ""],
        [Paragraph("<b>USULAN PEMBUATAN / PERUBAHAN</b> <i>(*coret salah satu)</i>", styles["TblCellLeft"]), "", ""],
        [Paragraph("<b>Hal Yang Dibuat/Dirubah:</b><br/><br/><br/><br/>", styles["TblCellLeft"]), "", ""],
        [Paragraph("<b>Alasan Pembuatan/Perubahan:</b><br/><br/><br/><br/>", styles["TblCellLeft"]), "", ""],
        [Paragraph("<b>TANGGAL EFEKTIF PERUBAHAN:</b>", styles["TblCellLeft"]), "", ""],
        [Paragraph("<b>Dibuat Oleh:</b><br/><br/><br/>Bagian/Divisi", styles["TblCellCenter"]), Paragraph("<b>Diketahui Oleh:</b><br/><br/><br/>Document Control", styles["TblCellCenter"]), Paragraph(f"<b>Diperiksa Oleh:</b><br/><br/><br/>{cfg['ketua_fkap']} (FKAP)", styles["TblCellCenter"])],
        [Paragraph("<b>Keputusan Perubahan:</b><br/>[  ] Disetujui<br/>[  ] Ditolak", styles["TblCellLeft"]), Paragraph(f"<b>Disahkan Oleh:</b><br/><br/><br/><u>({cfg['direktur']})</u><br/>Direktur", styles["TblCellCenter"]), ""]
    ]
    t_fr01 = Table(fr01_data, colWidths=[6.0*cm, 6.0*cm, 6.0*cm])
    t_fr01.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.6, colors.black), ("BACKGROUND", (0, 0), (-1, 1), colors.HexColor("#16365C")), ("SPAN", (0, 0), (1, 0)), ("SPAN", (2, 0), (2, 1)), ("SPAN", (0, 3), (2, 3)), ("SPAN", (0, 4), (2, 4)), ("SPAN", (0, 5), (2, 5)), ("SPAN", (0, 6), (2, 6)), ("SPAN", (1, 8), (2, 8)), ("TOPPADDING", (0, 2), (2, 2), 10), ("BOTTOMPADDING", (0, 2), (2, 2), 10)]))
    story.append(t_fr01)
    story.append(PageBreak())

    story.append(build_doc_header_table(cfg, "MASTER DOKUMEN", f"{ini}-SMAP-FR-02", "1 Dari 1", styles))
    story.append(Spacer(1, 0.25*cm))
    story.append(Paragraph("Jenis Dokumen:   [  ] Manual      [  ] Formulir      [  ] Prosedur/SOP      [  ] Dokumen Pendukung", styles["BodyJustify"]))
    fr02_rows = [
        [Paragraph("<b>NO</b>", styles["TblHead"]), Paragraph("<b>DOKUMEN</b>", styles["TblHead"]), "", "", Paragraph("<b>STATUS</b><br/><font size='6.5'>[B] Baru [R] Merubah [C] Mencabut</font>", styles["TblHead"]), Paragraph("<b>DOKUMEN SEBELUMNYA</b>", styles["TblHead"]), ""],
        ["", Paragraph("<b>NOMOR</b>", styles["TblHead"]), Paragraph("<b>TANGGAL</b>", styles["TblHead"]), Paragraph("<b>JUDUL</b>", styles["TblHead"]), "", Paragraph("<b>NOMOR</b>", styles["TblHead"]), Paragraph("<b>TANGGAL</b>", styles["TblHead"])]
    ]
    for i in range(1, 11):
        fr02_rows.append([str(i), "", "", "", "", "", ""])
    t_fr02 = Table(fr02_rows, colWidths=[1.0*cm, 3.2*cm, 2.3*cm, 4.5*cm, 2.2*cm, 2.6*cm, 2.2*cm])
    t_fr02.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 1), colors.HexColor("#16365C")), ("SPAN", (0, 0), (0, 1)), ("SPAN", (1, 0), (3, 0)), ("SPAN", (4, 0), (4, 1)), ("SPAN", (5, 0), (6, 0)), ("TOPPADDING", (0, 2), (-1, -1), 7), ("BOTTOMPADDING", (0, 2), (-1, -1), 7)]))
    story.append(t_fr02)
    story.append(PageBreak())

    other_forms = [
        ("DISTRIBUSI DOKUMEN", f"{ini}-SMAP-FR-03", ["NO", "NAMA DOKUMEN", "NOMOR DOKUMEN", "PENERIMAAN (TGL & PARAF)", "PENGEMBALIAN (TGL & PARAF)", "KETERANGAN"]),
        ("DAFTAR DOKUMEN EKSTERNAL", f"{ini}-SMAP-FR-04", ["NO", "TANGGAL CATAT", "PENERBIT", "NOMOR DOKUMEN", "TENTANG", "PENANGGUNG JAWAB"]),
        ("BERITA ACARA PEMINJAMAN DOKUMEN", f"{ini}-SMAP-FR-05", ["NO", "NAMA DOKUMEN", "NOMOR / KODE", "PEMINJAM & KEPERLUAN", "TANGGAL PINJAM", "PENGEMBALIAN (TGL & PARAF)"]),
        ("BERITA ACARA PEMUSNAHAN DOKUMEN", f"{ini}-SMAP-FR-06", ["NO", "JENIS DOKUMEN", "NOMOR", "TANGGAL", "JUDUL DOKUMEN", "KETERANGAN"]),
        ("MASA SIMPAN DOKUMEN", f"{ini}-SMAP-FR-07", ["NO", "JENIS REKAMAN", "MASA SIMPAN", "LOKASI SIMPAN", "PENANGGUNG JAWAB", "KETERANGAN"]),
    ]
    for f_title, f_no, f_cols in other_forms:
        story.append(build_doc_header_table(cfg, f_title, f_no, "1 Dari 1", styles))
        story.append(Spacer(1, 0.3*cm))
        if f_no.endswith("FR-03"):
            story.append(Paragraph("NAMA PENERIMA : .................................................   |   BAGIAN/DIVISI : .................................................", styles["BodyJustify"]))
        elif f_no.endswith("FR-05"):
            story.append(Paragraph(f"Pada hari ini .................... tanggal .................... {tahun}, diserahkan dokumen SMAP {nama_up} sebagaimana tercantum di bawah ini:", styles["BodyJustify"]))
        elif f_no.endswith("FR-06"):
            story.append(Paragraph(f"Pada hari ini .................... tanggal .................... bertempat di {kota}, dilakukan pemusnahan salinan dokumen kadaluarsa sebagai berikut:", styles["BodyJustify"]))

        f_tbl_data = [[Paragraph(f"<b>{h}</b>", styles["TblHead"]) for h in f_cols]]
        for r_idx in range(1, 9):
            row_v = [str(r_idx)] + [""] * (len(f_cols) - 1)
            if f_no.endswith("FR-07") and r_idx <= 4:
                defaults_fr07 = [
                    ["1", "Manual & Kebijakan SMAP", "Selama berlaku + 5 Tahun", "Lemari Arsip DC", "Document Control", "Arsip Permanen"],
                    ["2", "Rekaman Penilaian Risiko", "5 Tahun", "Folder FKAP", "Ketua FKAP", "Evaluasi Tahunan"],
                    ["3", "Komitmen Anti Penyuapan Rekan Bisnis", "5 Tahun setelah kontrak", "Arsip Pengadaan", "Divisi Pengadaan", "Terkendali"],
                    ["4", "Laporan & Temuan Audit Internal", "5 Tahun", "Folder FKAP", "Ketua FKAP", "Tinjauan Manajemen"],
                ]
                row_v = defaults_fr07[r_idx - 1]
            f_tbl_data.append(row_v)
        t_of = Table(f_tbl_data, colWidths=[1.0*cm, 3.7*cm, 3.1*cm, 4.2*cm, 3.0*cm, 3.0*cm])
        t_of.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("FONTSIZE", (0, 1), (-1, -1), 7.8), ("TOPPADDING", (0, 1), (-1, -1), 7), ("BOTTOMPADDING", (0, 1), (-1, -1), 7)]))
        story.append(t_of)
        story.append(Spacer(1, 0.4*cm))
        story.append(Paragraph(f"Dibuat Oleh: Document Control  |  Mengetahui FKAP: <b>{cfg['ketua_fkap']}</b>  |  Disetujui Direktur: <b>{cfg['direktur']}</b>", styles["TblCellLeft"]))
        story.append(PageBreak())

    # PERANGKAT AUDIT INTERNAL (FR-08 LANDSCAPE, FR-09..11 PORTRAIT, FR-12 LANDSCAPE, FR-13 PORTRAIT)
    switch_to_landscape()
    story.append(build_doc_header_table(cfg, "PROGRAM INTERNAL AUDIT", f"{ini}-SMAP-FR-08", "1 Dari 1", styles, is_landscape=True))
    story.append(Spacer(1, 0.3*cm))
    prog_head = [Paragraph("<b>No</b>", styles["TblHead"]), Paragraph("<b>Unit / Divisi Audit</b>", styles["TblHead"])] + [Paragraph(f"<b>{m}</b>", styles["TblHead"]) for m in range(1, 13)] + [Paragraph("<b>Keterangan</b>", styles["TblHead"])]
    prog_rows = [prog_head]
    for idx_p, d_item in enumerate(cfg["divisi_jabatan"], 1):
        prog_rows.append([str(idx_p), d_item["jabatan"]] + ["[X]" if m == 8 else "[ ]" for m in range(1, 13)] + ["Terjadwal"])
    t_prog = Table(prog_rows, colWidths=[1.0*cm, 7.5*cm] + [1.2*cm]*12 + [3.8*cm])
    t_prog.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("FONTSIZE", (0, 1), (-1, -1), 7.8), ("ALIGN", (2, 1), (13, -1), "CENTER"), ("TOPPADDING", (0, 1), (-1, -1), 4), ("BOTTOMPADDING", (0, 1), (-1, -1), 4)]))
    story.append(t_prog)
    story.append(Spacer(1, 0.4*cm))
    story.append(Paragraph(f"Tahun: {tahun} | Dibuat Oleh: <b>{cfg['ketua_fkap']}</b> (FKAP)", styles["BodyJustify"]))

    switch_to_portrait()
    story.append(build_doc_header_table(cfg, "DAFTAR AUDITOR INTERNAL", f"{ini}-SMAP-FR-09", "1 Dari 1", styles))
    story.append(Spacer(1, 0.35*cm))
    story.append(Paragraph(f"Berikut ini adalah nama Pegawai <b>{nama_up}</b> yang memiliki kompetensi sebagai Auditor Internal:", styles["BodyJustify"]))
    aud_rows = [[Paragraph(f"<b>{h}</b>", styles["TblHead"]) for h in ["No", "Nama & Inisial", "Unit / Divisi", "Peran Auditor"]]]
    for idx_a, a_item in enumerate(cfg["auditor_list"], 1):
        aud_rows.append([str(idx_a), f"{a_item['nama']} ({a_item['inisial']})", f"Dari {a_item['unit']}", f"Sebagai {a_item['peran']}"])
    t_aud = Table(aud_rows, colWidths=[1.2*cm, 6.0*cm, 6.3*cm, 4.5*cm])
    t_aud.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("FONTSIZE", (0, 1), (-1, -1), 8.5)]))
    story.append(t_aud)
    story.append(Spacer(1, 0.4*cm))
    story.append(Paragraph(f"Demikian Daftar Auditor Internal ini dibuat sebagai dasar penunjukan auditor untuk pelaksanaan Internal Audit di <b>{nama_up}</b>.<br/><br/>{kota}, {tgl}<br/>Menyetujui, FKAP: <b>{cfg['ketua_fkap']}</b>  |  Direktur: <b>{cfg['direktur']}</b>", styles["BodyJustify"]))
    story.append(PageBreak())

    story.append(build_doc_header_table(cfg, "JADWAL INTERNAL AUDIT", f"{ini}-SMAP-FR-10", "1 Dari 1", styles))
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph(f"<b>LOKASI:</b> {kota}, Kantor {nama_up} | <b>RENCANA PELAKSANAAN KEGIATAN INTERNAL AUDIT TAHUN {tahun}</b>", styles["BodyJustify"]))
    lead_ini = cfg["auditor_list"][0]["inisial"] if cfg["auditor_list"] else "FKAP"
    aud2_ini = cfg["auditor_list"][1]["inisial"] if len(cfg["auditor_list"]) > 1 else "QHSE"
    sched_rows = [[Paragraph(f"<b>{h}</b>", styles["TblHead"]) for h in ["TANGGAL", "WAKTU", "KLAUSUL", "DIVISI", "AUDITOR"]], [cfg["tanggal_pelaksanaan_audit"], "08.30 - 09.00", "Opening Meeting", "All", "All"]]
    for idx_s, d_item in enumerate(cfg["divisi_jabatan"]):
        sched_rows.append(["", "09.00 - 16.00", "4; 5; 6; 7; 8; 9; 10" if idx_s < 3 else "4; 6; 7; 8; 9; 10", d_item["jabatan"], aud2_ini if idx_s % 2 == 0 else lead_ini])
    sched_rows.append(["", "17.00 - 18.00", "Reporting Audit", "-", "ALL"])
    sched_rows.append(["", "18.00 - 19.00", "Rapat Penutupan Internal Audit", "All", "ALL"])
    t_sched = Table(sched_rows, colWidths=[3.2*cm, 2.8*cm, 3.5*cm, 5.8*cm, 2.7*cm])
    t_sched.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("FONTSIZE", (0, 1), (-1, -1), 8.0)]))
    story.append(t_sched)
    story.append(Spacer(1, 0.35*cm))
    story.append(Paragraph(f"{kota}, {cfg['tanggal_jadwal_audit']} — Dibuat Oleh: Ketua Tim IA ({lead_ini})", styles["BodyJustify"]))
    story.append(PageBreak())

    story.append(build_doc_header_table(cfg, "DAFTAR HADIR", f"{ini}-SMAP-FR-11", "1 Dari 1", styles))
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph(f"Tanggal : {cfg['tanggal_pelaksanaan_audit']} | Tempat : Ruang Meeting {nama_up} | Agenda : Internal Audit Tahunan {tahun}", styles["BodyJustify"]))
    dh_rows = [[Paragraph(f"<b>{h}</b>", styles["TblHead"]) for h in ["No", "Nama", "Posisi", "Tanda Tangan"]]] + [[str(i), "", "", ""] for i in range(1, 11)]
    t_dh = Table(dh_rows, colWidths=[1.2*cm, 6.2*cm, 5.8*cm, 4.8*cm])
    t_dh.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("TOPPADDING", (0, 1), (-1, -1), 8), ("BOTTOMPADDING", (0, 1), (-1, -1), 8)]))
    story.append(t_dh)

    # FR-12 (LANDSCAPE)
    switch_to_landscape()
    story.append(build_doc_header_table(cfg, "TEMUAN INTERNAL AUDIT", f"{ini}-SMAP-FR-12", "1 Dari 1", styles, is_landscape=True))
    story.append(Spacer(1, 0.25*cm))
    story.append(Paragraph(f"<b>Tgl Pelaksanaan:</b> {cfg['tanggal_pelaksanaan_audit']} &nbsp;|&nbsp; <b>Standar:</b> SNI ISO 37001:2016 &nbsp;|&nbsp; <b>Ruang Lingkup:</b> {cfg['ruang_lingkup']}", styles["BodyJustify"]))
    t_tem_data = [
        [Paragraph(f"<b>{h}</b>", styles["TblHead"]) for h in ["No", "Divisi", "Temuan Internal Audit", "Kategori", "Tindak Lanjut (Auditee)", "Hasil Verifikasi (Auditor)"]],
        [Paragraph("1", styles["TblCellCenter"]), Paragraph("Top Management", styles["TblCellLeft"]), Paragraph("Kebijakan anti-penyuapan sudah ditetapkan, namun belum sepenuhnya dikomunikasikan ke seluruh level organisasi.", styles["TblCellJustify"]), Paragraph("Observasi", styles["TblCellCenter"]), Paragraph(f"Telah dilakukan sosialisasi kebijakan SMAP {nama_up} disertai daftar hadir dan notulen.", styles["TblCellJustify"]), Paragraph("Closed", styles["TblCellCenter"])],
        [Paragraph("2", styles["TblCellCenter"]), Paragraph("FKAP", styles["TblCellLeft"]), Paragraph("Struktur fungsi kepatuhan sudah ditunjuk, namun prosedur pelaporan pelanggaran (whistleblowing) belum disosialisasikan ke seluruh karyawan.", styles["TblCellJustify"]), Paragraph("Minor", styles["TblCellCenter"]), Paragraph("Prosedur pelaporan pelanggaran disebarkan ke seluruh karyawan via email internal dan ditempel di area kerja.", styles["TblCellJustify"]), Paragraph("Closed", styles["TblCellCenter"])],
        [Paragraph("3", styles["TblCellCenter"]), Paragraph("Business, Finance & HR", styles["TblCellLeft"]), Paragraph("Form due diligence vendor telah dibuat, tetapi belum diterapkan pada seluruh vendor aktif.", styles["TblCellJustify"]), Paragraph("Minor", styles["TblCellCenter"]), Paragraph("Verifikasi awal dilakukan terhadap seluruh vendor aktif utama dan jadwal penerapan penuh ditetapkan.", styles["TblCellJustify"]), Paragraph("Closed", styles["TblCellCenter"])],
        [Paragraph("4", styles["TblCellCenter"]), Paragraph("Supply Chain (SCM)", styles["TblCellLeft"]), Paragraph("Belum terdapat dokumentasi pembekalan integritas atau pernyataan bebas gratifikasi pada staf pengadaan.", styles["TblCellJustify"]), Paragraph("Minor", styles["TblCellCenter"]), Paragraph("Form pernyataan Pakta Integritas ditandatangani seluruh staf pengadaan dan diarsipkan.", styles["TblCellJustify"]), Paragraph("Closed", styles["TblCellCenter"])],
        [Paragraph("5", styles["TblCellCenter"]), Paragraph("Operation & Site", styles["TblCellLeft"]), Paragraph("Sosialisasi SMAP belum sepenuhnya mencakup personel lapangan dan kontraktor di site.", styles["TblCellJustify"]), Paragraph("Minor", styles["TblCellCenter"]), Paragraph("Briefing SMAP dilaksanakan bersama Toolbox Meeting dengan dokumentasi foto & daftar hadir.", styles["TblCellJustify"]), Paragraph("Closed", styles["TblCellCenter"])],
    ]
    t_tem = Table(t_tem_data, colWidths=[1.0*cm, 3.8*cm, 7.6*cm, 2.3*cm, 9.2*cm, 2.8*cm])
    t_tem.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    story.append(t_tem)

    # FR-13 (PORTRAIT)
    switch_to_portrait()
    story.append(build_doc_header_table(cfg, "LAPORAN INTERNAL AUDIT", f"{ini}-SMAP-FR-13", "1 Dari 1", styles))
    story.append(Spacer(1, 0.25*cm))
    story.append(Paragraph(f"1. <b>Tanggal Pelaksana Audit :</b> {cfg['tanggal_pelaksanaan_audit']} &nbsp;|&nbsp; 2. <b>Standar / Kriteria :</b> SNI ISO 37001:2016<br/>3. <b>Ruang Lingkup :</b> {cfg['ruang_lingkup']}<br/>4. <b>Tujuan Audit :</b> (1) Memenuhi persyaratan ISO 37001:2016; (2) Bahan Monev Organisasi; (3) Mencegah potensi ketidaksesuaian; (4) Peningkatan sistem berkesinambungan.", styles["BodyJustify"]))
    lap_rows = [[Paragraph(f"<b>{h}</b>", styles["TblHead"]) for h in ["Aktivitas yang diaudit", "Klausul / Doc Referensi", "Sesuai", "Tidak Sesuai", "Keterangan"]]]
    for idx_l, d_item in enumerate(cfg["divisi_jabatan"]):
        is_m = idx_l in (0, 2, 5, 6, 7)
        ket_str = "1 Observasi (Closed)" if idx_l == 0 else ("1 Minor (Closed)" if is_m else "Sesuai standar")
        lap_rows.append([Paragraph(d_item["jabatan"], styles["TblCellLeft"]), Paragraph("4; 5; 6; 7; 8; 9; 10", styles["TblCellCenter"]), Paragraph("" if is_m else "V", styles["TblCellCenter"]), Paragraph("V" if is_m else "", styles["TblCellCenter"]), Paragraph(ket_str, styles["TblCellLeft"])])
    t_lap = Table(lap_rows, colWidths=[6.2*cm, 3.2*cm, 1.6*cm, 2.0*cm, 5.0*cm])
    t_lap.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16365C")), ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5)]))
    story.append(t_lap)
    story.append(Spacer(1, 0.2*cm))
    story.append(Paragraph("<b>Saran Untuk Perbaikan:</b>", styles["SectionH2"]))
    for idx_sr, sr in enumerate([
        "Disarankan untuk segera menjadwalkan pelatihan ulang SMAP dan memastikan kehadiran seluruh karyawan disertai dokumentasi (daftar hadir, foto, dan notulen).",
        "Disarankan untuk melakukan sosialisasi kebijakan anti-penyuapan kepada subkontraktor dan mitra kerja, serta mendokumentasikan hasil kegiatan tersebut sebagai bukti penerapan SMAP.",
        "Disarankan untuk memastikan seluruh vendor baru menandatangani Pakta Integritas dan Pernyataan Anti-Gratifikasi sebelum dimulainya kerja sama.",
        "Disarankan untuk melakukan evaluasi berkala terhadap transaksi keuangan dan non-keuangan, guna mendeteksi potensi penyuapan serta menyimpan seluruh rekaman hasil pemeriksaan.",
        "Disarankan untuk melakukan proses due diligence terhadap seluruh vendor aktif, mencakup pemeriksaan legalitas, reputasi, dan kepatuhan terhadap kebijakan anti-penyuapan.",
        "Disarankan agar FKAP melakukan peninjauan triwulanan terhadap efektivitas penerapan SMAP, termasuk pelaporan pelanggaran, hasil audit, dan tindakan korektif.",
        "Disarankan agar SCM dan Business Support berkoordinasi lebih erat dalam verifikasi pembayaran vendor untuk memperkuat kontrol anti-penyuapan.",
        "Disarankan agar Operation Support dan HSSE Support mengintegrasikan materi SMAP ke dalam briefing keselamatan (Toolbox Meeting) secara rutin dan terdokumentasi.",
        "Disarankan untuk memastikan semua form SMAP (kebijakan, due diligence, form risiko, dan laporan pelanggaran) digunakan secara konsisten di seluruh proyek dan site."
    ], 1):
        story.append(Paragraph(f"{idx_sr}. {sr}", styles["SubBulletJustify"]))

    doc.build(story)
    return buffer.getvalue()


# ==============================================================================
# 8. GENERATOR WORD (.DOCX) — 100% IDENTIK DENGAN PDF (SEMUA URAIAN + ORIENTASI)
# ==============================================================================
def set_cell_bg(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def format_cell_text(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, color_rgb=None, size_pt=8.0, bg_hex=None):
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if bg_hex:
        set_cell_bg(cell, bg_hex)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(size_pt)
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)

def generate_docx_bytes(cfg: dict) -> bytes:
    cfg = dict(cfg)
    cfg["divisi_jabatan"] = normalize_divisi_rows(cfg.get("divisi_jabatan", []))
    cfg["auditor_list"] = normalize_auditor_rows(cfg.get("auditor_list", []))
    org_png_bytes = render_org_chart_png_bytes(cfg)
    detailed_blocks = get_detailed_content_blocks(cfg)

    document = docx.Document()

    def configure_section(sec, is_landscape=False):
        if is_landscape:
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width = Cm(29.7)
            sec.page_height = Cm(21.0)
        else:
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width = Cm(21.0)
            sec.page_height = Cm(29.7)
        sec.top_margin = Cm(1.2)
        sec.bottom_margin = Cm(1.2)
        sec.left_margin = Cm(1.5)
        sec.right_margin = Cm(1.5)

    configure_section(document.sections[0], is_landscape=False)

    def add_oriented_section(is_landscape=False):
        new_sec = document.add_section(WD_SECTION.NEW_PAGE)
        configure_section(new_sec, is_landscape=is_landscape)
        return new_sec

    normal_style = document.styles["Normal"]
    normal_style.font.name = "Arial"
    normal_style.font.size = Pt(9.2)

    ini = cfg["inisial"]
    nama = cfg["nama_perusahaan"]
    nama_up = nama.upper()
    tgl = cfg["tanggal_sah"]
    kota = cfg["kota"]
    alamat = cfg["alamat"]
    edisi = cfg["no_edisi"]
    tahun = cfg["tahun_program"]
    logo_b64 = cfg.get("logo_base64", "")

    no_manual = f"{ini}-MSMAP-01"
    no_dp_risiko = f"{ini}-SMAP-DP-03"
    no_dp_kebijakan = f"{ini}-SMAP-DP-05"
    no_dp_sasaran = f"{ini}-SMAP-DP-06"
    no_dp_jobdesc = f"{ini}-SMAP-DP-07"
    no_dp_org = f"{ini}-SMAP-DP-08"
    no_sop_01 = f"{ini}-SMAP-SOP-01"
    no_sop_07 = f"{ini}-SMAP-SOP-07"

    NAVY = "16365C"
    LIGHT_BG = "F8FAFC"
    META_BG = "E9EEF5"

    def add_p_justify(text, bold=False, space_after=3.5, size_pt=9.1, left_indent_cm=0.0):
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(space_after)
        if left_indent_cm > 0:
            p.paragraph_format.left_indent = Cm(left_indent_cm)
        run = p.add_run(text)
        run.bold = bold
        run.font.size = Pt(size_pt)
        return p

    def add_p_center(text, bold=False, space_after=4, size_pt=11, color_rgb=None):
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(space_after)
        run = p.add_run(text)
        run.bold = bold
        run.font.size = Pt(size_pt)
        if color_rgb:
            run.font.color.rgb = RGBColor(*color_rgb)
        return p

    def add_heading_navy(text, size_pt=10.8):
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after = Pt(2.5)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(size_pt)
        run.font.color.rgb = RGBColor(22, 54, 92)
        return p

    def add_sub_heading(text, size_pt=9.4, left_indent_cm=0.0):
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(2)
        if left_indent_cm > 0:
            p.paragraph_format.left_indent = Cm(left_indent_cm)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(size_pt)
        return p

    def render_docx_blocks(blocks):
        for b_type, b_text in blocks:
            if b_type == "h1":
                add_heading_navy(b_text, size_pt=10.8)
            elif b_type == "h2":
                add_sub_heading(b_text, size_pt=9.5, left_indent_cm=0.0)
            elif b_type == "h3":
                add_sub_heading(b_text, size_pt=9.1, left_indent_cm=0.35)
            elif b_type == "p":
                add_p_justify(b_text, size_pt=9.0, left_indent_cm=0.0)
            elif b_type == "b1":
                add_p_justify(b_text, size_pt=8.9, left_indent_cm=0.45)
            elif b_type == "b2":
                add_p_justify(b_text, size_pt=8.8, left_indent_cm=0.90)

    def insert_logo(paragraph, width_cm=2.0):
        if logo_b64:
            try:
                img_bytes = base64.b64decode(logo_b64)
                run = paragraph.add_run()
                run.add_picture(BytesIO(img_bytes), width=Cm(width_cm))
                return True
            except Exception:
                pass
        return False

    def add_docx_header(doc_title, doc_no, page_label, is_landscape=False):
        tbl = document.add_table(rows=4, cols=4)
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.cell(0, 0).merge(tbl.cell(3, 0))
        tbl.cell(1, 1).merge(tbl.cell(3, 1))

        widths = [Cm(3.6), Cm(15.6), Cm(3.4), Cm(4.1)] if is_landscape else [Cm(3.2), Cm(8.3), Cm(3.0), Cm(3.5)]
        for row in tbl.rows:
            for idx_c, w in enumerate(widths):
                row.cells[idx_c].width = w

        c0 = tbl.cell(0, 0)
        c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_bg(c0, LIGHT_BG)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if not insert_logo(p0, width_cm=1.9):
            r = p0.add_run(f"{ini}\n{nama}")
            r.bold = True
            r.font.size = Pt(8.5)

        format_cell_text(tbl.cell(0, 1), nama_up, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=9.5)
        format_cell_text(tbl.cell(1, 1), doc_title, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=9.0)
        format_cell_text(tbl.cell(0, 2), "Nomor Dokumen", bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=8.0)
        format_cell_text(tbl.cell(0, 3), doc_no, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.0)
        format_cell_text(tbl.cell(1, 2), "Revisi", bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=8.0)
        format_cell_text(tbl.cell(1, 3), cfg["revisi"], bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.0)
        format_cell_text(tbl.cell(2, 2), "Tanggal", bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=8.0)
        format_cell_text(tbl.cell(2, 3), tgl, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.0)
        format_cell_text(tbl.cell(3, 2), "Halaman", bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=8.0)
        format_cell_text(tbl.cell(3, 3), page_label, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.0)

        sp = document.add_paragraph()
        sp.paragraph_format.space_after = Pt(3)

    def add_docx_cover(judul_utama, sub_judul, kode_dok, tipe_dok):
        t_logo = document.add_table(rows=1, cols=1)
        t_logo.style = "Table Grid"
        c_l = t_logo.cell(0, 0)
        c_l.width = Cm(18.0)
        set_cell_bg(c_l, LIGHT_BG)
        pl = c_l.paragraphs[0]
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if insert_logo(pl, width_cm=3.5):
            r_pt = pl.add_run(f"\n{nama_up}")
            r_pt.bold = True
            r_pt.font.size = Pt(14)
            r_pt.font.color.rgb = RGBColor(22, 54, 92)
        else:
            r_pt = pl.add_run(f"{ini}\n{nama_up}")
            r_pt.bold = True
            r_pt.font.size = Pt(18)
            r_pt.font.color.rgb = RGBColor(22, 54, 92)

        document.add_paragraph()
        add_p_center(judul_utama, bold=True, size_pt=18, color_rgb=(22, 54, 92))
        if sub_judul:
            add_p_center(sub_judul, bold=True, size_pt=13)
        document.add_paragraph()

        t_m = document.add_table(rows=4, cols=4)
        t_m.style = "Table Grid"
        t_m.cell(0, 2).merge(t_m.cell(0, 3))
        m_widths = [Cm(4.2), Cm(4.8), Cm(4.2), Cm(4.8)]
        for r in t_m.rows:
            for i_c, w in enumerate(m_widths):
                r.cells[i_c].width = w
        format_cell_text(t_m.cell(0, 0), "STATUS DISTRIBUSI", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex=META_BG)
        format_cell_text(t_m.cell(0, 1), "[ X ] TERKENDALI", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_m.cell(0, 2), "[   ] TAK TERKENDALI", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_m.cell(1, 0), "NOMOR EDISI", bold=True, bg_hex=META_BG)
        format_cell_text(t_m.cell(1, 1), edisi, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_m.cell(1, 2), "TANGGAL EDISI", bold=True, bg_hex=META_BG)
        format_cell_text(t_m.cell(1, 3), tgl, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_m.cell(2, 0), "NOMOR DOKUMEN", bold=True, bg_hex=META_BG)
        format_cell_text(t_m.cell(2, 1), kode_dok, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_m.cell(2, 2), "TANGGAL AKTIF", bold=True, bg_hex=META_BG)
        format_cell_text(t_m.cell(2, 3), tgl, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_m.cell(3, 0), "TIPE DOKUMEN", bold=True, bg_hex=META_BG)
        format_cell_text(t_m.cell(3, 1), tipe_dok, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_m.cell(3, 2), "TANGGAL REVISI", bold=True, bg_hex=META_BG)
        format_cell_text(t_m.cell(3, 3), "-", align=WD_ALIGN_PARAGRAPH.CENTER)

        document.add_paragraph()
        t_s = document.add_table(rows=3, cols=2)
        t_s.style = "Table Grid"
        for r in t_s.rows:
            r.cells[0].width = Cm(9.0)
            r.cells[1].width = Cm(9.0)
        format_cell_text(t_s.cell(0, 0), "Disusun Oleh:", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_s.cell(0, 1), "Disahkan Oleh:", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_s.cell(1, 0), "\n\n", align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_s.cell(1, 1), "\n\n", align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_s.cell(2, 0), f"{cfg['ketua_fkap']}\nFKAP", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        format_cell_text(t_s.cell(2, 1), f"{cfg['direktur']}\nDIREKTUR", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

        document.add_paragraph()
        t_a = document.add_table(rows=1, cols=1)
        t_a.style = "Table Grid"
        t_a.cell(0, 0).width = Cm(18.0)
        format_cell_text(t_a.cell(0, 0), f"{nama_up}\n{alamat}", bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, bg_hex=LIGHT_BG)
        document.add_page_break()

    def build_styled_table(headers, rows_data, col_widths_cm, justify_cols=None):
        if justify_cols is None:
            justify_cols = []
        tbl = document.add_table(rows=1 + len(rows_data), cols=len(headers))
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        for c_i, h_text in enumerate(headers):
            cell = tbl.rows[0].cells[c_i]
            cell.width = Cm(col_widths_cm[c_i])
            format_cell_text(cell, h_text, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, color_rgb=(255, 255, 255), size_pt=8.0, bg_hex=NAVY)
        for r_i, r_vals in enumerate(rows_data, 1):
            for c_i, val in enumerate(r_vals):
                cell = tbl.rows[r_i].cells[c_i]
                cell.width = Cm(col_widths_cm[c_i])
                al = WD_ALIGN_PARAGRAPH.JUSTIFY if c_i in justify_cols else (WD_ALIGN_PARAGRAPH.CENTER if c_i == 0 else WD_ALIGN_PARAGRAPH.LEFT)
                format_cell_text(cell, val, bold=False, align=al, size_pt=8.0)
        sp = document.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)
        return tbl

    # 1. REKAPITULASI
    add_heading_navy("REKAPITULASI IDENTITAS PERUSAHAAN & PARAMETER DOKUMEN SMAP", 11)
    add_p_justify(f"Ringkasan parameter aktif untuk paket dokumen Sistem Manajemen Anti Penyuapan (SMAP) SNI ISO 37001:2016 pada {nama}.")
    build_styled_table(
        ["Parameter", "Nilai Inputan Aktif"],
        [
            ["Nama Perusahaan Lengkap", nama],
            ["Singkatan / Inisial", ini],
            ["Kode Nomor Dokumen Dasar", f"{ini}-MSMAP-01 / {ini}-SMAP-SOP/DP/FR-XX"],
            ["Alamat Lengkap", alamat],
            ["Kota & Tanggal Pengesahan", f"{kota}, {tgl}"],
            ["Direktur (Manajemen Puncak)", cfg["direktur"]],
            ["Dewan Pengawas / Komisaris", cfg["dewan_pengawas"]],
            ["Ketua Tim FKAP", cfg["ketua_fkap"]],
            ["Tahun Program / Audit", tahun],
            ["Ruang Lingkup Sertifikasi", cfg["ruang_lingkup"]],
        ],
        [6.0, 12.0],
        justify_cols=[1]
    )
    document.add_page_break()

    # 2. COVER MANUAL SMAP
    add_docx_cover("MANUAL\nSISTEM MANAJEMEN ANTI PENYUAPAN", "SNI ISO 37001:2016", no_manual, "MANUAL")

    # 3. CEKLIS KESESUAIAN DOKUMEN
    add_p_center("CEKLIS KESESUAIAN DOKUMEN PENERAPAN SMAP", bold=True, size_pt=12)
    build_styled_table(
        ["No", "Persyaratan & Dokumen SMAP", "Ada", "Sesuai", "Keterangan"],
        [
            ["I", "DOKUMEN PERENCANAAN SMAP", "", "", ""],
            ["1", "Kebijakan anti penyuapan (Klausul 5.2) — Lampiran Kebijakan Anti Penyuapan", "ada", "sesuai", ""],
            ["2", "Identifikasi risiko (Klausul 4.5) — Prosedur & Formulir Analisa dan Penilaian Risiko", "ada", "sesuai", ""],
            ["3", "Memahami organisasi, dan konteksnya (Klausul 4.1) — Lampiran Identifikasi Isu Internal Eksternal", "ada", "sesuai", ""],
            ["4", "Sasaran anti penyuapan dan perencanaan untuk mencapainya (Klausul 6.2) — Lampiran Sasaran Anti Penyuapan", "ada", "sesuai", ""],
            ["5", "Sumber daya, Struktur organisasi, dan Pertanggungjawaban (Klausul 7.1) — Lampiran Struktur Organisasi & Tugas Wewenang", "ada", "sesuai", ""],
            ["6", "Kompetensi, Pelatihan, dan Kepedulian (Klausul 7.2) — Prosedur Pengelolaan & Pelatihan Personel", "ada", "sesuai", ""],
            ["7", "Komunikasi, Partisipasi, dan Konsultasi (Klausul 7.4) — Lampiran Tabel Komunikasi", "ada", "sesuai", ""],
            ["8", "Dokumentasi (Klausul 7.5) — Prosedur Pengendalian Informasi Terdokumentasi", "ada", "sesuai", ""],
            ["9", "Pengendalian Dokumen (Klausul 7.5.3) — Prosedur Pengendalian Informasi Terdokumentasi", "ada", "sesuai", ""],
            ["10", "Pengendalian Operasional (Klausul 8.1) — Pedoman Pengendalian Operasional", "ada", "sesuai", ""],
            ["11", "Kesiagaan dan Tanggap Darurat (Klausul 8.8) — Formulir Uji Kelayakan Personil, Mitra Bisnis & Tindakan Perbaikan", "ada", "sesuai", ""],
            ["12", "Pengukuran dan Pemantauan (Klausul 9.1) — Prosedur Pemantauan dan Pengukuran", "ada", "sesuai", ""],
            ["13", "Tinjauan fungsi kepatuhan anti Penyuapan (Klausul 9.4) — Prosedur Tinjauan Tim Kepatuhan (FKAP)", "ada", "sesuai", ""],
            ["14", "Pengendalian informasi terdokumentasi (Klausul 7.5.3) — Prosedur Pengendalian Informasi Terdokumentasi", "ada", "sesuai", ""],
            ["15", "Audit Internal (Klausul 9.2) — Prosedur Internal Audit", "ada", "sesuai", ""],
            ["16", "Tinjauan Manajemen (Klausul 9.3) — Prosedur Tinjauan Manajemen", "ada", "sesuai", ""],
            ["II", "DOKUMEN REKAMAN PELAKSANAAN SMAP", "", "", ""],
            ["1", "Kepemimpinan dan komitmen (Klausul 5.1) — Rekaman Kebijakan, Sasaran, Komunikasi, Struktur & Tugas Wewenang", "ada", "sesuai", ""],
            ["2", "Komitmen anti penyuapan (Klausul 8.6) — Rekaman Komitmen Anti Penyuapan Rekan Bisnis", "ada", "sesuai", ""],
            ["3", "Penilaian risiko penyuapan (Klausul 4.5) — Rekaman Analisa dan Penilaian Resiko", "ada", "sesuai", ""],
            ["4", "Informasi terdokumentasi (Klausul 7.5) — Rekaman Daftar Induk Dokumen, Arsip, Distribusi, Usulan Perubahan, Pemusnahan & Eksternal", "ada", "sesuai", ""],
            ["5", "Pemantauan, pengukuran, analisis, dan evaluasi (Klausul 9.1) — Logbook, Analisa & Pelaporan Suap & Pungli", "ada", "sesuai", ""],
            ["6", "Laporan hasil audit internal (Klausul 9.2) — Program, Jadwal, Checklist, Laporan Ketidaksesuaian, Laporan & Daftar Hadir Audit", "ada", "sesuai", ""],
        ],
        [1.0, 10.6, 1.8, 2.0, 2.6],
        justify_cols=[1]
    )
    add_p_justify(f"Dibuat di: {kota} | Tanggal: {tgl}\nDirektur {nama}: ({cfg['direktur']})")
    document.add_page_break()

    # 4. MANUAL SMAP — DAFTAR ISI LENGKAP PER NOMOR TURUNAN
    add_docx_header("SISTEM MANAJEMEN ANTI PENYUAPAN\nISO 37001 : 2016", no_manual, "1 Dari 19")
    add_p_center("DAFTAR ISI", bold=True, size_pt=12)
    clean_toc_rows = [[re.sub(r"<[^>]+>", "", a), re.sub(r"<[^>]+>", "", b)] for a, b in (detailed_blocks["toc_page1"] + detailed_blocks["toc_page2"])]
    build_styled_table(["Bab / Sub-Klausul Manual SMAP", "Hal"], clean_toc_rows, [15.8, 2.2])
    document.add_page_break()

    add_docx_header("SISTEM MANAJEMEN ANTI PENYUAPAN\nISO 37001 : 2016", no_manual, "3 - 7 Dari 19")
    add_heading_navy("PENDAHULUAN")
    for para in cfg["pendahuluan"].replace("{NAMA}", nama).replace("{INISIAL}", ini).split("\n"):
        if para.strip():
            add_p_justify(para.strip())
    add_heading_navy("VISI")
    add_p_justify(cfg["visi"])
    add_heading_navy("MISI")
    for idx_m, m in enumerate(cfg["misi"], 1):
        add_p_justify(f"{idx_m}. {m}", left_indent_cm=0.4)

    add_heading_navy("TUGAS & FUNGSI FKAP SERTA PENGELOLAAN SMAP")
    add_p_justify("Untuk mendukung pemenuhan dan penerapan sistem manajemen anti penyuapan, top manajemen menunjuk Fungsi Kepatuhan Anti Penyuapan (FKAP) sebagai wakil manajemen yang memiliki tugas dan fungsi meliputi namun tidak terbatas pada:")
    for t_grp, it_grp in [
        ("Memastikan:", [
            "Sistem manajemen anti penyuapan, termasuk kebijakan dan sasaran, ditetapkan, diterapkan, dipelihara, dan ditinjau secara cukup yang dimaksudkan untuk mengatasi risiko penyuapan pada organisasi;",
            f"Integrasi persyaratan sistem manajemen anti penyuapan ke dalam proses {nama_up};",
            "Sistem manajemen anti penyuapan dirancang secara tepat untuk mencapai sasarannya;",
            "Tidak ada personel yang menderita tindakan pembalasan, diskriminasi atau disipliner terhadap laporan yang dibuat terhadap pelanggaran atau pelanggaran yang dicurigai dari kebijakan anti penyuapan organisasi, atau menolak terlibat dalam penyuapan walaupun penolakan ini dapat mengakibatkan hilangnya bisnis organisasi."
        ]),
        ("Mengomunikasikan, Mempromosikan, Mengarahkan, Melaporkan & Menyediakan:", [
            "Mengomunikasikan kebijakan anti penyuapan secara internal dan eksternal serta pentingnya manajemen anti penyuapan yang efektif;",
            "Mempromosikan budaya anti penyuapan yang sesuai di organisasi dan peningkatan berkelanjutan;",
            "Mengarahkan dan mendukung personel untuk berkontribusi pada keefektifan SMAP serta memperagakan kepemimpinan dalam mencegah dan mendeteksi penyuapan;",
            "Melaporkan ke Top Manajemen mengenai isi dan operasi SMAP serta atas tuduhan serius atau penyuapan terstruktur;",
            "Mendorong penggunaan prosedur pelaporan untuk penyuapan yang dicurigai dan aktual serta menyediakan sumber daya yang cukup dan tepat untuk operasi SMAP."
        ]),
    ]:
        add_sub_heading(t_grp)
        for ig in it_grp:
            add_p_justify(f"• {ig}", left_indent_cm=0.45)

    add_heading_navy("SISTEM MANAJEMEN ANTI-PENYUAPAN & RUANG LINGKUP")
    add_p_justify(f"Standar Sistem Manajemen Anti-Penyuapan {nama_up} membahas penyuapan di sektor publik, swasta, dan bukan-nirlaba; penyuapan oleh organisasi maupun personelnya; penyuapan oleh rekan bisnis yang bertindak atas nama organisasi; serta penyuapan langsung dan tidak langsung untuk membantu organisasi mencegah, mendeteksi, merespons penyuapan, mematuhi undang-undang anti-suap, dan memenuhi komitmen sukarela.")
    add_p_justify(f"{nama_up} dengan ini menetapkan Ruang Lingkup penerapan Sistem Manajemen Anti-Penyuapan sebagai Perusahaan yang bergerak dalam bidang: {cfg['ruang_lingkup']} dengan alamat di {alamat}.")
    document.add_page_break()

    # RENDER SELURUH KLAUSUL 4 S.D. 10 (HALAMAN 8 S.D. 19) SECARA UTUH PER NOMOR TURUNAN
    for hal_no in range(8, 20):
        add_docx_header("SISTEM MANAJEMEN ANTI PENYUAPAN\nISO 37001 : 2016", no_manual, f"{hal_no} Dari 19")
        render_docx_blocks(detailed_blocks["manual_pages"][hal_no])
        document.add_page_break()

    # 5. KEBIJAKAN SISTEM MANAJEMEN ANTI PENYUAPAN (12 POIN)
    add_docx_header("KEBIJAKAN SISTEM MANAJEMEN\nANTI PENYUAPAN", no_dp_kebijakan, "1 Dari 1")
    add_p_justify(f"{nama_up} adalah Perusahaan dengan Ruang Lingkup \"{cfg['ruang_lingkup']}\" yang bertekad untuk selalu memberikan pelayanan yang bermutu tinggi untuk peningkatan kepuasan pelanggan dan selalu memberikan pelayanan jasa yang terbebas dari ancaman keberpihakan dari pihak internal maupun pihak eksternal.")
    for idx_k, kp in enumerate([
        f"Melarang seluruh personil {nama_up} terlibat dalam praktik Penyuapan;",
        "Konsisten menerapkan dan melaksanakan Sistem Manajemen Anti Penyuapan SNI ISO 37001:2016 sesuai dengan peraturan yang berlaku;",
        "Memberikan nilai tambah / kesejahteraan bagi pemegang saham, karyawan dan mitra perusahaan dalam meraih kesuksesan bersama;",
        "Membuka jalur komunikasi dengan pelanggan selama 24/7 termasuk cepat tanggap terhadap keluhan;",
        "Menjadi agen perubahan dalam penerapan sistem manajemen anti penyuapan di bidang usaha perusahaan;",
        "Menjadikan sistem manajemen anti penyuapan sebagai alat dalam meningkatkan kredibilitas perusahaan;",
        f"Menindak tegas oknum/personil {nama_up} yang terbukti melakukan praktik penyuapan;",
        "Patuh dan taat terhadap peraturan perundangan anti penyuapan yang berlaku;",
        "Meningkatkan kepedulian dengan itikad baik, atau atas dasar keyakinan yang wajar tanpa takut tindakan balasan;",
        "Peningkatan berkelanjutan terhadap Sistem Manajemen Anti Penyuapan;",
        "Pengawasan Sistem Manajemen Anti Penyuapan oleh Tim Fungsi Kepatuhan Anti Penyuapan (FKAP);",
        f"Memberikan sanksi kepada Karyawan/Oknum ataupun Rekan Bisnis yang tidak sesuai dengan Kebijakan Anti Penyuapan yang sudah ditetapkan oleh {nama_up}."
    ], 1):
        add_p_justify(f"{idx_k}. {kp}", left_indent_cm=0.4)
    add_p_justify(f"\n{kota}, {tgl}\nDirektur {nama_up}\n\n\n({cfg['direktur']})")

    # 6. SASARAN SMAP (LANDSCAPE — SAMA DENGAN PDF)
    add_oriented_section(is_landscape=True)
    add_docx_header("SASARAN", no_dp_sasaran, "1 Dari 1", is_landscape=True)
    build_styled_table(
        ["NO", "SASARAN", "AKTIVITAS PENCAPAIAN SASARAN", "KPI", "INDIKATOR", "KEBUTUHAN SUMBER DAYA", "PIC", "JANGKA WAKTU", "EVALUASI", "PIC PEMBERIAN HUKUMAN"],
        [
            ["1", "Penerapan Sistem Manajemen Anti Penyuapan", f"Seluruh karyawan memahami SMAP {nama_up} dan tidak melakukan penyuapan kepada pihak eksternal", "100%", f"Tidak ada laporan keluhan dan penyuapan oleh karyawan {nama_up}", "Materi pelatihan, narasumber, anggaran", "Seluruh Divisi & HRD", "1 Tahun", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"],
            ["2", "Karyawan memahami prinsip manajemen Anti Penyuapan", "Seluruh karyawan memahami prinsip SMAP; Tidak terjadi penyuapan baik oleh pihak internal dan eksternal", "100%", "Tidak terjadi penyuapan di lingkungan perusahaan", "Materi pelatihan & sosialisasi", "Tim Kepatuhan (FKAP)", "1 Tahun", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"],
            ["3", "Komunikasi SMAP kepada pihak eksternal", f"Karyawan memahami aturan gratifikasi {nama_up}; Komunikasi SMAP berkala; Vendor baru memahami SMAP", "100%", "Karyawan melaporkan gratifikasi; Sosialisasi terlaksana kepada vendor", "Training & Sosialisasi", "HRD & Tim Kepatuhan", "Per tahun", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"],
            ["4", "Penyelesaian kasus keluhan & penyuapan", "Laporan keluhan dan penyuapan terselesaikan; Menjaga dan melindungi pelapor", "100%", "Kasus terselesaikan serta pelapor dilindungi", "Personel investigator & whistleblowing", "Tim Kepatuhan (FKAP)", "Per tahun", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"],
            ["5", "Penegakan sanksi", "Pemberian sanksi kepada terlapor yang terbukti melanggar", "100%", "Terlapor mendapatkan sanksi tegas", "Aturan hukuman & sanksi", "Tim Kepatuhan & Direktur", "Per kasus", "Review kepatuhan & Internal Audit", "Tim Kepatuhan (FKAP)"],
            ["6", "Pelaksanaan evaluasi", "1. Internal audit\n2. Tinjauan manajemen\n3. Review tim kepatuhan\n4. Audit eksternal", "1 kali/thn", "Seluruh kegiatan evaluasi terlaksana sesuai jadwal tahunan", "Rekaman penerapan SMAP", "Tim Kepatuhan (FKAP)", "Per tahun", "Audit Eksternal", "Badan Sertifikasi / Manajemen Puncak"],
            ["7", "Pelaporan penerimaan gratifikasi & hadiah", "Karyawan melaporkan apabila menerima hadiah/gratifikasi; Evaluasi setiap laporan", "100%", "Laporan masuk dan dievaluasi secara terdokumentasi", "Sistem whistleblowing & evaluasi", "Tim Kepatuhan (FKAP)", "Per tahun", "Review kepatuhan & Internal Audit", "Manajemen Puncak / FKAP"],
        ],
        [0.9, 3.3, 4.2, 1.3, 3.4, 2.9, 2.6, 1.9, 3.1, 3.1],
        justify_cols=[2, 4, 5]
    )
    document.add_page_break()

    # 7. TABEL JABATAN: NO, JABATAN, FUNGSI, URAIAN TUGAS, DAN WEWENANG (LANDSCAPE)
    add_docx_header("TUGAS, TANGGUNG JAWAB & WEWENANG PERSONEL SMAP", no_dp_jobdesc, "1 Dari 1", is_landscape=True)
    add_heading_navy("Struktur Jabatan, Fungsi, Uraian Tugas, dan Wewenang Personel")
    jd_docx_rows = []
    for idx_j, d_item in enumerate(cfg["divisi_jabatan"], 1):
        jd_docx_rows.append([
            str(idx_j),
            f"{d_item['jabatan']}\n(PIC: {d_item['pic']})",
            d_item["fungsi"],
            d_item["uraian_tugas"],
            d_item["wewenang"]
        ])
    build_styled_table(
        ["No", "Jabatan", "Fungsi", "Uraian Tugas", "Wewenang"],
        jd_docx_rows,
        [1.0, 4.7, 6.2, 8.2, 6.6],
        justify_cols=[2, 3, 4]
    )

    # 8. STRUKTUR ORGANISASI (PORTRAIT)
    add_oriented_section(is_landscape=False)
    add_docx_header("STRUKTUR ORGANISASI", no_dp_org, "1 Dari 1")
    p_img = document.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(BytesIO(org_png_bytes), width=Cm(17.5))
    document.add_paragraph()
    t_os = document.add_table(rows=3, cols=2)
    t_os.style = "Table Grid"
    for r in t_os.rows:
        r.cells[0].width = Cm(9.0)
        r.cells[1].width = Cm(9.0)
    format_cell_text(t_os.cell(0, 0), "DIAJUKAN", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    format_cell_text(t_os.cell(0, 1), "DISETUJUI", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    format_cell_text(t_os.cell(1, 0), "\n\n", align=WD_ALIGN_PARAGRAPH.CENTER)
    format_cell_text(t_os.cell(1, 1), "\n\n", align=WD_ALIGN_PARAGRAPH.CENTER)
    format_cell_text(t_os.cell(2, 0), f"{cfg['ketua_fkap']}\nKetua FKAP", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    format_cell_text(t_os.cell(2, 1), f"{cfg['direktur']}\nDirektur", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    document.add_page_break()

    # 9. PROSEDUR KOMITMEN REKAN BISNIS (SOP-07 LENGKAP) + FR-20 & FR-21
    add_docx_cover("PROSEDUR\nKOMITMEN ANTI PENYUAPAN\nREKAN BISNIS", "SNI ISO 37001:2016", no_sop_07, "PROSEDUR")
    add_docx_header("KOMITMEN ANTI PENYUAPAN REKAN BISNIS", no_sop_07, "3 - 6 Dari 6")
    render_docx_blocks(detailed_blocks["sop07_sections"])
    document.add_page_break()

    add_docx_header("IDENTIFIKASI REKAN BISNIS", f"{ini}-SMAP-FR-20", "1 Dari 1")
    build_styled_table(
        ["NO", "NAMA PERUSAHAAN", "TIPE REKAN BISNIS", "ALAMAT", "PERSONEL PENGHUBUNG", "KETERKAITAN DALAM OPERASIONAL"],
        [[str(i), "", "", "", "", ""] for i in range(1, 10)],
        [1.0, 3.8, 2.8, 4.2, 3.1, 3.1]
    )
    add_p_justify(f"{kota}, ...................................... {tahun}\nKetua Tim Kepatuhan Anti Penyuapan ({cfg['ketua_fkap']})\n\n(....................................................)")
    document.add_page_break()

    add_docx_header("KOMITMEN ANTI PENYUAPAN", f"{ini}-SMAP-FR-21", "1 - 2 Dari 2")
    add_sub_heading("A. KOMITMEN ANTI PENYUAPAN REKAN BISNIS")
    add_p_justify(f"Saya yang bertandatangan di bawah ini (Nama / Institusi / Jabatan / Alamat / Telepon) mendukung penerapan SMAP pada {nama_up}, berjanji dan berkomitmen untuk:\n1. Tidak memberi hadiah dan pemberian dalam bentuk apapun kepada pemberi layanan atas pelayanan yang diterima;\n2. Tidak memberikan janji atau fasilitas apapun kepada pemberi layanan;\n3. Siap menerima sanksi sesuai dengan ketentuan yang berlaku atas praktik penyuapan yang dilakukan;")
    add_sub_heading("B. KOMITMEN ANTI PENYUAPAN PERSONIL")
    add_p_justify(f"Menyatakan berkomitmen dengan sepenuh hati:\n1. Melaksanakan Tugas pokok dan Fungsi di {nama_up} secara profesional sesuai dengan standar yang telah ditetapkan;\n2. Menjalankan tugas dan kewajiban dengan penuh tanggungjawab;\n3. Tidak menerima hadiah dan pemberian dalam bentuk apapun, dari siapapun atas pelayanan yang dilakukan;\n4. Tidak menerima janji atau pemberian dari siapapun terkait pelayanan yang diberikan;\n5. Siap menerima sanksi sesuai dengan ketentuan yang berlaku atas praktik penyuapan yang dilakukan;")

    # 10. ANALISA RESIKO (LANDSCAPE — SAMA PERSIS DENGAN ANALUSA RESIKO.PDF)
    add_oriented_section(is_landscape=True)
    add_docx_header("ANALISA RESIKO", no_dp_risiko, "1 - 5 Dari 5", is_landscape=True)
    all_risk_rows = get_analisa_risiko_rows(cfg)

    t_risk = document.add_table(rows=2 + len(all_risk_rows), cols=9)
    t_risk.style = "Table Grid"
    t_risk.alignment = WD_TABLE_ALIGNMENT.CENTER
    risk_widths = [Cm(1.0), Cm(4.3), Cm(5.7), Cm(0.8), Cm(0.8), Cm(0.8), Cm(5.7), Cm(5.2), Cm(2.4)]
    for row in t_risk.rows:
        for i_c, w in enumerate(risk_widths):
            row.cells[i_c].width = w

    for col_m in [0, 1, 2, 6, 7, 8]:
        t_risk.cell(0, col_m).merge(t_risk.cell(1, col_m))
    t_risk.cell(0, 3).merge(t_risk.cell(0, 5))

    hdr_top = [(0, "NO"), (1, "AKTIVITAS"), (2, "POTENSI RISIKO PENYUAPAN"), (3, "TINGKATAN RISIKO"), (6, "PENGENDALIAN"), (7, "TINDAKAN PENANGANAN"), (8, "FREKUENSI EVALUASI")]
    for c_i, h_txt in hdr_top:
        format_cell_text(t_risk.cell(0, c_i), h_txt, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, color_rgb=(255, 255, 255), size_pt=8.0, bg_hex=NAVY)
    for idx_lv, lv_txt in [(3, "1"), (4, "2"), (5, "3")]:
        format_cell_text(t_risk.cell(1, idx_lv), lv_txt, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, color_rgb=(255, 255, 255), size_pt=8.0, bg_hex=NAVY)

    for idx_r, (r_no, is_grp, akt, pot, lvl, peng, tind, frek) in enumerate(all_risk_rows):
        row_obj = t_risk.rows[2 + idx_r]
        if is_grp:
            row_obj.cells[1].merge(row_obj.cells[8])
            format_cell_text(row_obj.cells[0], r_no, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.0, bg_hex=META_BG)
            format_cell_text(row_obj.cells[1], akt, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=8.0, bg_hex=META_BG)
        else:
            format_cell_text(row_obj.cells[0], r_no, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=7.8)
            format_cell_text(row_obj.cells[1], akt, align=WD_ALIGN_PARAGRAPH.LEFT, size_pt=7.8)
            format_cell_text(row_obj.cells[2], pot, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size_pt=7.8)
            format_cell_text(row_obj.cells[3], "V" if lvl == 1 else "", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.0)
            format_cell_text(row_obj.cells[4], "V" if lvl == 2 else "", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.0)
            format_cell_text(row_obj.cells[5], "V" if lvl == 3 else "", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=8.0)
            format_cell_text(row_obj.cells[6], peng, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size_pt=7.8)
            format_cell_text(row_obj.cells[7], tind, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size_pt=7.8)
            format_cell_text(row_obj.cells[8], frek, align=WD_ALIGN_PARAGRAPH.CENTER, size_pt=7.8)

    # 11. PROSEDUR INFORMASI TERDOKUMENTASI (SOP-01 LENGKAP) & FORMULIR FR-01 S.D. FR-07 (PORTRAIT)
    add_oriented_section(is_landscape=False)
    add_docx_cover("PROSEDUR\nINFORMASI TERDOKUMENTASI", "SNI ISO 37001:2016", no_sop_01, "PROSEDUR")
    add_docx_header("INFORMASI TERDOKUMENTASI", no_sop_01, "3 - 9 Dari 9")
    render_docx_blocks(detailed_blocks["sop01_sections"])
    add_sub_heading("6.1.4 Tabel Kode/Klasifikasi dan Identifikasi Dokumen dan Bagian", left_indent_cm=0.35)
    build_styled_table(
        ["NO.", "JENIS DOKUMEN", "KODE DOKUMEN"],
        [
            ["1", "Manual Sistem Manajemen Anti Penyuapan", f"{ini}-MSMAP-XX"],
            ["2", "Standar Operasional Prosedur (SOP)", f"{ini}-SMAP-SOP-XX"],
            ["3", "Formulir", f"{ini}-SMAP-FR-XX"],
            ["4", "Dokumen Pendukung", f"{ini}-SMAP-DP-XX"],
            ["5", "Instruksi Kerja", f"{ini}-SMAP-IK-XX"],
        ],
        [1.5, 9.5, 7.0]
    )
    document.add_page_break()

    add_docx_header("FORMULIR PENGENDALIAN INFORMASI TERDOKUMENTASI", f"{ini}-SMAP-FR-01 s.d. FR-07", "1 Dari 1")
    add_sub_heading(f"1. Formulir Usulan Pembuatan / Perubahan Dokumen ({ini}-SMAP-FR-01)")
    build_styled_table(
        ["Nomor Dokumen Sebelumnya", "Tanggal", "Judul Dokumen", "Alasan & Rincian Perubahan", "Pengesahan"],
        [["", "", "", "", f"FKAP: {cfg['ketua_fkap']} | Direktur: {cfg['direktur']}"]],
        [3.6, 2.4, 4.2, 4.5, 3.3]
    )
    add_sub_heading(f"2. Daftar Master Dokumen ({ini}-SMAP-FR-02) & Daftar Masa Simpan Dokumen ({ini}-SMAP-FR-07)")
    build_styled_table(
        ["NO", "JENIS REKAMAN / DOKUMEN", "KODE DOKUMEN", "MASA SIMPAN", "LOKASI SIMPAN", "PENANGGUNG JAWAB"],
        [
            ["1", "Manual & Kebijakan SMAP", f"{no_manual} / {no_dp_kebijakan}", "Selama berlaku + 5 Tahun", "Lemari Arsip DC", "Document Control"],
            ["2", "Rekaman Penilaian Risiko", no_dp_risiko, "5 Tahun", "Folder FKAP", "Ketua FKAP"],
            ["3", "Komitmen Anti Penyuapan Rekan Bisnis", f"{ini}-SMAP-FR-21", "5 Tahun setelah kontrak", "Arsip Pengadaan", "Divisi Pengadaan"],
            ["4", "Laporan & Temuan Audit Internal", f"{ini}-SMAP-FR-12 / FR-13", "5 Tahun", "Folder FKAP", "Ketua FKAP"],
        ],
        [1.0, 4.5, 3.5, 3.2, 2.9, 2.9]
    )
    add_sub_heading(f"3. Formulir Distribusi ({ini}-SMAP-FR-03), Dokumen Eksternal ({ini}-SMAP-FR-04), Peminjaman ({ini}-SMAP-FR-05) & Pemusnahan ({ini}-SMAP-FR-06)")
    build_styled_table(
        ["NO", "KODE FORMULIR", "NAMA FORMULIR", "KETERANGAN PENGGUNAAN"],
        [
            ["1", f"{ini}-SMAP-FR-03", "Lembar Distribusi Dokumen", "Tanda terima distribusi dokumen terkendali kepada seluruh unit kerja"],
            ["2", f"{ini}-SMAP-FR-04", "Daftar Dokumen Eksternal", "Registrasi standar ISO 37001, peraturan perundangan & dokumen eksternal"],
            ["3", f"{ini}-SMAP-FR-05", "Berita Acara Peminjaman Dokumen", "Kendali peminjaman dan pengembalian rekaman SMAP oleh pihak berwenang"],
            ["4", f"{ini}-SMAP-FR-06", "Berita Acara Pemusnahan Dokumen", "Bukti pemusnahan salinan dokumen kadaluarsa dan arsip habis masa simpan"],
        ],
        [1.0, 3.6, 5.2, 8.2]
    )

    # 12. PERANGKAT AUDIT INTERNAL (FR-08 LANDSCAPE, FR-09..11 PORTRAIT, FR-12 LANDSCAPE, FR-13 PORTRAIT)
    add_oriented_section(is_landscape=True)
    add_docx_header("PROGRAM INTERNAL AUDIT", f"{ini}-SMAP-FR-08", "1 Dari 1", is_landscape=True)
    prog_docx_rows = []
    for idx_p, d_item in enumerate(cfg["divisi_jabatan"], 1):
        prog_docx_rows.append([str(idx_p), d_item["jabatan"]] + ["[X]" if m == 8 else "[ ]" for m in range(1, 13)] + ["Terjadwal"])
    build_styled_table(
        ["No", "Unit / Divisi Audit"] + [str(m) for m in range(1, 13)] + ["Keterangan"],
        prog_docx_rows,
        [1.0, 7.5] + [1.2]*12 + [3.8]
    )

    add_oriented_section(is_landscape=False)
    add_docx_header("DAFTAR AUDITOR & JADWAL INTERNAL AUDIT", f"{ini}-SMAP-FR-09 / FR-10 / FR-11", "1 Dari 1")
    add_heading_navy(f"1. Daftar Auditor Internal {nama_up} Tahun {tahun} ({ini}-SMAP-FR-09)")
    build_styled_table(
        ["No", "Nama & Inisial", "Unit / Divisi", "Peran Auditor"],
        [[str(i), f"{a['nama']} ({a['inisial']})", f"Dari {a['unit']}", f"Sebagai {a['peran']}"] for i, a in enumerate(cfg["auditor_list"], 1)],
        [1.2, 6.0, 6.3, 4.5]
    )
    add_heading_navy(f"2. Jadwal Internal Audit ({ini}-SMAP-FR-10) — Pelaksanaan: {cfg['tanggal_pelaksanaan_audit']}")
    lead_ini = cfg["auditor_list"][0]["inisial"] if cfg["auditor_list"] else "FKAP"
    aud2_ini = cfg["auditor_list"][1]["inisial"] if len(cfg["auditor_list"]) > 1 else "QHSE"
    sched_docx_rows = [[cfg["tanggal_pelaksanaan_audit"], "08.30 - 09.00", "Opening Meeting", "All", "All"]]
    for idx_s, d_item in enumerate(cfg["divisi_jabatan"]):
        sched_docx_rows.append(["", "09.00 - 16.00", "4; 5; 6; 7; 8; 9; 10" if idx_s < 3 else "4; 6; 7; 8; 9; 10", d_item["jabatan"], aud2_ini if idx_s % 2 == 0 else lead_ini])
    sched_docx_rows.append(["", "17.00 - 19.00", "Reporting & Closing Meeting", "All", "ALL"])
    build_styled_table(["TANGGAL", "WAKTU", "KLAUSUL", "DIVISI", "AUDITOR"], sched_docx_rows, [3.2, 2.8, 3.5, 5.8, 2.7])

    add_oriented_section(is_landscape=True)
    add_docx_header("TEMUAN INTERNAL AUDIT", f"{ini}-SMAP-FR-12", "1 Dari 1", is_landscape=True)
    build_styled_table(
        ["No", "Divisi", "Temuan Internal Audit", "Kategori", "Tindak Lanjut (Auditee)", "Hasil Verifikasi (Auditor)"],
        [
            ["1", "Top Management", "Kebijakan anti-penyuapan sudah ditetapkan, namun belum sepenuhnya dikomunikasikan ke seluruh level organisasi.", "Observasi", f"Telah dilakukan sosialisasi kebijakan SMAP {nama_up} disertai daftar hadir dan notulen.", "Closed"],
            ["2", "FKAP", "Struktur fungsi kepatuhan sudah ditunjuk, namun prosedur pelaporan pelanggaran (whistleblowing) belum disosialisasikan ke seluruh karyawan.", "Minor", "Prosedur pelaporan pelanggaran disebarkan ke seluruh karyawan via email internal dan ditempel di area kerja.", "Closed"],
            ["3", "Business, Finance & HR", "Form due diligence vendor telah dibuat, tetapi belum diterapkan pada seluruh vendor aktif.", "Minor", "Verifikasi awal dilakukan terhadap seluruh vendor aktif utama dan jadwal penerapan penuh ditetapkan.", "Closed"],
            ["4", "Supply Chain (SCM)", "Belum terdapat dokumentasi pembekalan integritas atau pernyataan bebas gratifikasi pada staf pengadaan.", "Minor", "Form pernyataan Pakta Integritas ditandatangani seluruh staf pengadaan dan diarsipkan.", "Closed"],
            ["5", "Operation & Site", "Sosialisasi SMAP belum sepenuhnya mencakup personel lapangan dan kontraktor di site.", "Minor", "Briefing SMAP dilaksanakan bersama Toolbox Meeting dengan dokumentasi foto & daftar hadir.", "Closed"],
        ],
        [1.0, 3.8, 7.6, 2.3, 9.2, 2.8],
        justify_cols=[2, 4]
    )

    add_oriented_section(is_landscape=False)
    add_docx_header("LAPORAN INTERNAL AUDIT", f"{ini}-SMAP-FR-13", "1 Dari 1")
    add_heading_navy(f"Hasil Audit Internal ({ini}-SMAP-FR-13) — Tanggal: {cfg['tanggal_pelaksanaan_audit']}")
    build_styled_table(
        ["Aktivitas yang diaudit", "Klausul / Doc Referensi", "Sesuai", "Tidak Sesuai", "Keterangan"],
        [[d["jabatan"], "4; 5; 6; 7; 8; 9; 10", "" if idx in (0, 2, 5, 6, 7) else "V", "V" if idx in (0, 2, 5, 6, 7) else "", "1 Observasi (Closed)" if idx == 0 else ("1 Minor (Closed)" if idx in (2, 5, 6, 7) else "Sesuai standar")] for idx, d in enumerate(cfg["divisi_jabatan"])],
        [6.2, 3.2, 1.6, 2.0, 5.0]
    )
    add_sub_heading("Saran Untuk Perbaikan (1 - 9):")
    for idx_sr, sr in enumerate([
        "Disarankan untuk segera menjadwalkan pelatihan ulang SMAP dan memastikan kehadiran seluruh karyawan disertai dokumentasi (daftar hadir, foto, dan notulen).",
        "Disarankan untuk melakukan sosialisasi kebijakan anti-penyuapan kepada subkontraktor dan mitra kerja, serta mendokumentasikan hasil kegiatan tersebut sebagai bukti penerapan SMAP.",
        "Disarankan untuk memastikan seluruh vendor baru menandatangani Pakta Integritas dan Pernyataan Anti-Gratifikasi sebelum dimulainya kerja sama.",
        "Disarankan untuk melakukan evaluasi berkala terhadap transaksi keuangan dan non-keuangan, guna mendeteksi potensi penyuapan serta menyimpan seluruh rekaman hasil pemeriksaan.",
        "Disarankan untuk melakukan proses due diligence terhadap seluruh vendor aktif, mencakup pemeriksaan legalitas, reputasi, dan kepatuhan terhadap kebijakan anti-penyuapan.",
        "Disarankan agar FKAP melakukan peninjauan triwulanan terhadap efektivitas penerapan SMAP, termasuk pelaporan pelanggaran, hasil audit, dan tindakan korektif.",
        "Disarankan agar SCM dan Business Support berkoordinasi lebih erat dalam verifikasi pembayaran vendor untuk memperkuat kontrol anti-penyuapan.",
        "Disarankan agar Operation Support dan HSSE Support mengintegrasikan materi SMAP ke dalam briefing keselamatan (Toolbox Meeting) secara rutin dan terdokumentasi.",
        "Disarankan untuk memastikan semua form SMAP (kebijakan, due diligence, form risiko, dan laporan pelanggaran) digunakan secara konsisten di seluruh proyek dan site."
    ], 1):
        add_p_justify(f"{idx_sr}. {sr}", left_indent_cm=0.4, size_pt=8.8)

    out_buf = BytesIO()
    document.save(out_buf)
    return out_buf.getvalue()


# ==============================================================================
# 9. ANTARMUKA VISUAL STREAMLIT MODERN & LABEL "Manual" DI ATAS SAVE WORD / PDF
# ==============================================================================
def main():
    st.set_page_config(page_title="SMAP ISO 37001:2016 Document Studio", page_icon="🛡️", layout="wide")
    init_db()

    st.markdown("""
        <style>
        .main-banner {
            background: linear-gradient(135deg, #0F294A 0%, #1E4E8C 100%);
            padding: 1.4rem 1.8rem;
            border-radius: 12px;
            color: white;
            margin-bottom: 1.2rem;
            box-shadow: 0 4px 14px rgba(15, 41, 74, 0.18);
        }
        .main-banner h1 { margin: 0; font-size: 1.65rem; font-weight: 700; color: #FFFFFF; }
        .main-banner p { margin: 0.35rem 0 0 0; font-size: 0.92rem; color: #DCE8F8; }
        .badge-code {
            background-color: #E6F0FA;
            color: #16365C;
            padding: 3px 9px;
            border-radius: 6px;
            font-weight: 700;
            font-size: 0.82rem;
            border: 1px solid #B8D0EB;
        }
        .manual-action-label {
            background-color: #F1F5F9;
            color: #0F294A;
            font-weight: 700;
            font-size: 0.86rem;
            text-align: center;
            padding: 4px 8px;
            border-radius: 6px;
            border: 1px solid #CBD5E1;
            margin-top: 6px;
            margin-bottom: 6px;
            letter-spacing: 0.4px;
        }
        </style>
    """, unsafe_allow_html=True)

    if "form_data" not in st.session_state:
        st.session_state.form_data = get_default_config()
    if "editing_id" not in st.session_state:
        st.session_state.editing_id = None
    if "active_view" not in st.session_state:
        st.session_state.active_view = "Daftar Perusahaan"

    st.markdown("""
        <div class="main-banner">
            <h1>🛡️ Sistem Generator Dokumen SMAP — SNI ISO 37001:2016</h1>
            <p>Otomatisasi Manual, Kebijakan, Sasaran, Struktur Jabatan (No, Jabatan, Fungsi, Uraian Tugas, Wewenang), Bagan Organisasi, Analisa Resiko, SOP & Formulir Audit dalam format PDF & Word (.docx) dengan orientasi Portrait & Landscape presisi.</p>
        </div>
    """, unsafe_allow_html=True)

    companies = get_all_companies()
    if not companies:
        save_company_to_db(st.session_state.form_data)
        companies = get_all_companies()

    col_nav1, col_nav2, col_nav3 = st.columns([2.2, 2.2, 1.6])
    with col_nav1:
        if st.button("📋 Daftar Inputan Perusahaan", use_container_width=True, type="primary" if st.session_state.active_view == "Daftar Perusahaan" else "secondary"):
            st.session_state.active_view = "Daftar Perusahaan"
            st.rerun()
    with col_nav2:
        lbl_form_btn = f"✏️ Edit Profil (#{st.session_state.editing_id})" if st.session_state.editing_id else "📝 Form Input Identitas Perusahaan"
        if st.button(lbl_form_btn, use_container_width=True, type="primary" if st.session_state.active_view == "Form Input" else "secondary"):
            st.session_state.active_view = "Form Input"
            st.rerun()
    with col_nav3:
        if st.button("➕ Tambah Perusahaan", use_container_width=True, type="primary"):
            blank_cfg = get_default_config()
            blank_cfg["nama_perusahaan"] = ""
            blank_cfg["inisial"] = ""
            blank_cfg["direktur"] = ""
            blank_cfg["alamat"] = ""
            blank_cfg["logo_base64"] = ""
            st.session_state.form_data = blank_cfg
            st.session_state.editing_id = None
            st.session_state.active_view = "Form Input"
            st.rerun()

    st.markdown("---")

# ==============================================================================
# 8B. GENERATOR DOKUMEN TAMBAHAN (SOP PERSONIL & UJI KELAYAKAN REKAN BISNIS)
# ==============================================================================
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


def build_sop_personil_docx(cfg):
    doc = docx.Document()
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


def build_rekan_bisnis_docx(cfg):
    doc = docx.Document()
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

    tbl_meta = doc.add_table(rows=3, cols=2)
    tbl_meta.style = "Table Grid"
    tbl_meta.cell(0, 0).text = f"Tanggal Pengisian: {tgl_sah}"
    tbl_meta.cell(0, 1).text = f"Entitas Pengadaan: {nama_pt} ({inisial})"
    tbl_meta.cell(1, 0).text = "Kategori Rekan Bisnis: [ ] Vendor/Pemasok  [ ] Kontraktor/Subkontraktor  [ ] Konsultan/Agen  [ ] Mitra/JV"
    tbl_meta.cell(1, 1).text = "Tujuan Uji Kelayakan: [ ] Registrasi Baru  [ ] Evaluasi Berkala  [ ] Perpanjangan Kontrak"
    tbl_meta.cell(2, 0).text = "Nomor Registrasi / Proyek: "
    tbl_meta.cell(2, 1).text = f"Kota / Lokasi: {kota}"

    doc.add_paragraph()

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

    # VIEW 1: DAFTAR INPUTAN PERUSAHAAN
    if st.session_state.active_view == "Daftar Perusahaan":
        m1, m2, m3 = st.columns(3)
        m1.metric("Total Profil Perusahaan", f"{len(companies)} Perusahaan")
        m2.metric("Standar Sistem", "SNI ISO 37001:2016")
        m3.metric("Tata Letak Kertas", "Portrait & Landscape Otomatis")

        st.subheader("Daftar Profil Perusahaan Tersimpan")
        for rec_id, nama_pt, inisial_pt, data_json_str, updated_at in companies:
            rec_data = json.loads(data_json_str)
            rec_data["divisi_jabatan"] = normalize_divisi_rows(rec_data.get("divisi_jabatan", []))
            rec_data["auditor_list"] = normalize_auditor_rows(rec_data.get("auditor_list", []))

            with st.container(border=True):
                c_logo, c_det, c_act = st.columns([0.85, 2.75, 2.1])
                with c_logo:
                    if rec_data.get("logo_base64"):
                        st.image(base64.b64decode(rec_data["logo_base64"]), width=88)
                    else:
                        st.markdown(f"<div style='background:#E9EEF5;border-radius:8px;padding:18px 6px;text-align:center;font-weight:700;color:#16365C;'>{inisial_pt}</div>", unsafe_allow_html=True)

                with c_det:
                    st.markdown(f"#### {nama_pt} &nbsp; <span class='badge-code'>{inisial_pt}</span>", unsafe_allow_html=True)
                    st.write(f"**Direktur:** {rec_data.get('direktur')} &nbsp;|&nbsp; **Ketua FKAP:** {rec_data.get('ketua_fkap')} &nbsp;|&nbsp; **Tahun:** {rec_data.get('tahun_program')}")
                    st.write(f"**Alamat:** {rec_data.get('alamat')}")
                    st.caption(f"Kode Dokumen: `{inisial_pt}-MSMAP-01` • Terakhir diperbarui: {updated_at}")

                with c_act:
                    b1, b2 = st.columns(2)
                    if b1.button("✏️ Edit", key=f"edit_{rec_id}", use_container_width=True):
                        st.session_state.form_data = rec_data
                        st.session_state.editing_id = rec_id
                        st.session_state.active_view = "Form Input"
                        st.rerun()

                    if b2.button("🗑️ Hapus", key=f"del_{rec_id}", use_container_width=True):
                        delete_company_from_db(rec_id)
                        if st.session_state.editing_id == rec_id:
                            st.session_state.editing_id = None
                        st.rerun()

                    st.markdown("<div class='manual-action-label'>Manual</div>", unsafe_allow_html=True)

                    clean_cfg = {k: sanitize_text(v, rec_data) if isinstance(v, str) and k != "logo_base64" else v for k, v in rec_data.items()}
                    pdf_bytes = generate_pdf_bytes(clean_cfg)
                    docx_bytes = generate_docx_bytes(clean_cfg)

                    d1, d2 = st.columns(2)
                    d1.download_button(
                        label="💾 Save Word",
                        data=docx_bytes,
                        file_name=f"SMAP_ISO37001_{inisial_pt}_{rec_data.get('tahun_program')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"docx_{rec_id}",
                        use_container_width=True
                    )
                    d2.download_button(
                        label="📄 PDF / Regen",
                        data=pdf_bytes,
                        file_name=f"SMAP_ISO37001_{inisial_pt}_{rec_data.get('tahun_program')}.pdf",
                        mime="application/pdf",
                        key=f"pdf_{rec_id}",
                        use_container_width=True
                    )

                with st.expander("👁️ Pratinjau Bagan Struktur Organisasi & Tabel Jabatan (No, Jabatan, Fungsi, Uraian Tugas, Wewenang)"):
                    st.image(render_org_chart_png_bytes(clean_cfg), caption=f"Bagan Struktur Organisasi — {nama_pt}", width=650)
                    preview_tbl = [
                        {
                            "No": i,
                            "Jabatan": f"{d['jabatan']} ({d['pic']})",
                            "Fungsi": d["fungsi"],
                            "Uraian Tugas": d["uraian_tugas"],
                            "Wewenang": d["wewenang"]
                        }
                        for i, d in enumerate(clean_cfg["divisi_jabatan"], 1)
                    ]
                    st.dataframe(preview_tbl, use_container_width=True, hide_index=True)

    # VIEW 2: FORM INPUT IDENTITAS, LOGO & STRUKTUR JABATAN
    else:
        cfg_cur = st.session_state.form_data
        cfg_cur["divisi_jabatan"] = normalize_divisi_rows(cfg_cur.get("divisi_jabatan", []))
        cfg_cur["auditor_list"] = normalize_auditor_rows(cfg_cur.get("auditor_list", []))
        mode_label = f"Edit Profil Perusahaan (ID #{st.session_state.editing_id})" if st.session_state.editing_id else "Tambah Inputan Perusahaan Baru"
        st.subheader(f"📝 Form Input Identitas Perusahaan — {mode_label}")

        with st.form("form_identitas_smap"):
            st.markdown("##### 1. Logo & Identitas Utama Perusahaan")
            col_l1, col_l2 = st.columns([2.5, 1])
            uploaded_logo = col_l1.file_uploader("Upload Logo Perusahaan (PNG / JPG)", type=["png", "jpg", "jpeg"])
            hapus_logo = col_l1.checkbox("Hapus logo yang tersimpan saat ini")
            with col_l2:
                if cfg_cur.get("logo_base64") and not hapus_logo:
                    st.image(base64.b64decode(cfg_cur["logo_base64"]), caption="Logo Aktif", width=110)

            c1, c2, c3 = st.columns([2.2, 1, 1])
            nama_perusahaan = c1.text_input("Nama Perusahaan Lengkap *", value=cfg_cur["nama_perusahaan"], placeholder="Contoh: PT ROYAL SAKTI MANDIRI")
            inisial = c2.text_input("Singkatan / Inisial *", value=cfg_cur["inisial"], placeholder="Contoh: RSM")
            tahun_program = c3.text_input("Tahun Program / Audit", value=cfg_cur["tahun_program"])

            c4, c5, c6 = st.columns(3)
            kota = c4.text_input("Kota Pengesahan", value=cfg_cur["kota"])
            tanggal_sah = c5.text_input("Tanggal Penetapan / Pengesahan", value=cfg_cur["tanggal_sah"])
            no_edisi = c6.text_input("Nomor Edisi / Revisi", value=cfg_cur["no_edisi"])

            alamat = st.text_area("Alamat Lengkap Kantor", value=cfg_cur["alamat"], height=68)

            st.markdown("##### 2. Pimpinan, Dewan Pengawas & Jadwal Audit")
            c7, c8, c9 = st.columns(3)
            direktur = c7.text_input("Nama Direktur (Manajemen Puncak)", value=cfg_cur["direktur"])
            dewan_pengawas = c8.text_input("Dewan Pengawas / Komisaris", value=cfg_cur["dewan_pengawas"])
            ketua_fkap = c9.text_input("Nama Ketua FKAP", value=cfg_cur["ketua_fkap"])

            c10, c11 = st.columns(2)
            tgl_jadwal_ia = c10.text_input("Tanggal Pembuatan Jadwal Audit", value=cfg_cur["tanggal_jadwal_audit"])
            tgl_pelaksanaan_ia = c11.text_input("Tanggal Pelaksanaan Audit Internal", value=cfg_cur["tanggal_pelaksanaan_audit"])

            ruang_lingkup = st.text_area("Ruang Lingkup Sertifikasi SMAP", value=cfg_cur["ruang_lingkup"], height=68)
            pendahuluan = st.text_area("Narasi Pendahuluan Perusahaan (Gunakan {NAMA} & {INISIAL})", value=cfg_cur["pendahuluan"], height=88)
            visi = st.text_input("Visi Perusahaan", value=cfg_cur["visi"])
            misi_text = st.text_area("Misi Perusahaan (1 baris per poin)", value="\n".join(cfg_cur["misi"]), height=105)

            st.markdown("---")
            st.markdown("##### 3. Struktur Organisasi & Tabel Jabatan (Jabatan, Fungsi, Uraian Tugas, Wewenang)")
            edited_divisi = st.data_editor(
                cfg_cur["divisi_jabatan"],
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "kode": st.column_config.TextColumn("Kode", width="small"),
                    "jabatan": st.column_config.TextColumn("Jabatan", width="medium"),
                    "parent": st.column_config.TextColumn("Atasan", width="small"),
                    "pic": st.column_config.TextColumn("Nama PIC", width="medium"),
                    "fungsi": st.column_config.TextColumn("Fungsi", width="large"),
                    "uraian_tugas": st.column_config.TextColumn("Uraian Tugas", width="large"),
                    "wewenang": st.column_config.TextColumn("Wewenang", width="large"),
                }
            )

            st.markdown("##### 4. Daftar Tim Auditor Internal SMAP")
            edited_auditor = st.data_editor(
                cfg_cur["auditor_list"],
                num_rows="dynamic",
                use_container_width=True
            )

            col_sub1, col_sub2 = st.columns([1, 1])
            submitted = col_sub1.form_submit_button("💾 Simpan & Lihat Daftar Perusahaan", type="primary", use_container_width=True)
            save_as_new = col_sub2.form_submit_button("➕ Simpan Sebagai Profil Baru", use_container_width=True)

            if submitted or save_as_new:
                if not nama_perusahaan.strip() or not inisial.strip():
                    st.error("Nama Perusahaan Lengkap dan Singkatan / Inisial wajib diisi!")
                else:
                    final_logo_b64 = "" if hapus_logo else cfg_cur.get("logo_base64", "")
                    if uploaded_logo is not None:
                        final_logo_b64 = base64.b64encode(uploaded_logo.read()).decode("utf-8")

                    new_cfg = {
                        "nama_perusahaan": nama_perusahaan.strip(),
                        "inisial": inisial.strip().upper(),
                        "kode_smap": "SMAP",
                        "no_edisi": no_edisi.strip(),
                        "revisi": no_edisi.strip(),
                        "tanggal_sah": tanggal_sah.strip(),
                        "kota": kota.strip(),
                        "tahun_program": tahun_program.strip(),
                        "tanggal_jadwal_audit": tgl_jadwal_ia.strip(),
                        "tanggal_pelaksanaan_audit": tgl_pelaksanaan_ia.strip(),
                        "alamat": alamat.strip(),
                        "direktur": direktur.strip(),
                        "dewan_pengawas": dewan_pengawas.strip(),
                        "ketua_fkap": ketua_fkap.strip(),
                        "logo_base64": final_logo_b64,
                        "ruang_lingkup": ruang_lingkup.strip(),
                        "pendahuluan": pendahuluan.strip(),
                        "visi": visi.strip(),
                        "misi": [line.strip() for line in misi_text.split("\n") if line.strip()],
                        "divisi_jabatan": normalize_divisi_rows(edited_divisi),
                        "auditor_list": normalize_auditor_rows(edited_auditor),
                    }

                    cfg_for_check = {k: v for k, v in new_cfg.items() if k != "logo_base64"}
                    check_issues = validate_clean_document([json.dumps(cfg_for_check)])
                    if check_issues:
                        cleaned_sub = json.loads(sanitize_text(json.dumps(cfg_for_check), new_cfg))
                        cleaned_sub["logo_base64"] = final_logo_b64
                        new_cfg = cleaned_sub

                    target_id = None if save_as_new else st.session_state.editing_id
                    saved_id = save_company_to_db(new_cfg, target_id)
                    st.session_state.form_data = new_cfg
                    st.session_state.editing_id = saved_id
                    st.session_state.active_view = "Daftar Perusahaan"
                    st.rerun()

if __name__ == "__main__":
    main()