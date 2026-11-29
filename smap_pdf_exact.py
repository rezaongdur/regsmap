import base64
import re
from io import BytesIO

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    Image as RLImage,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# Karakter kotak centang bersih menggunakan font bawaan ZapfDingbats
CB = '<font name="ZapfDingbats" size="10">o</font>'


class NumberedFooterCanvas(canvas.Canvas):
    """Menambahkan garis batas & footer 'Page X of Y' persis seperti PDF acuan."""

    def __init__(self, *args, footer_left_text="", **kwargs):
        super().__init__(*args, **kwargs)
        self._saved_page_states = []
        self.footer_left_text = footer_left_text

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self._draw_footer(total_pages)
            super().showPage()
        super().save()

    def _draw_footer(self, total_pages):
        self.saveState()
        self.setStrokeColor(colors.HexColor("#CBD5E1"))
        self.setLineWidth(0.6)
        self.line(51, 46, 544.5, 46)

        self.setFont("Helvetica", 8.2)
        self.setFillColor(colors.HexColor("#64748B"))
        self.drawString(51, 34, self.footer_left_text)
        self.drawRightString(544.5, 34, f"Page {self._pageNumber} of {total_pages}")
        self.restoreState()


def _clean_val(val, default=""):
    if val is None:
        return default
    s = str(val).strip()
    return s if s else default


def _apply_company_tokens(text: str, cfg: dict) -> str:
    nama_pt = _clean_val(cfg.get("nama_perusahaan"), "[Nama Perusahaan Anda]")
    inisial = _clean_val(cfg.get("inisial"), "SMAP")
    kota = _clean_val(cfg.get("kota"), "[Kota]")
    tgl = _clean_val(cfg.get("tanggal_sah"), "[Tanggal / Bulan / Tahun]")

    res = str(text)
    replacements = {
        "[Nama Perusahaan Anda]": nama_pt,
        "[LOGO & NAMA PERUSAHAAN]": nama_pt,
        "[Kota]": kota,
        "[Tanggal / Bulan / Tahun]": tgl,
        "[DD/MM/YYYY]": tgl,
    }
    for k, v in replacements.items():
        res = res.replace(k, v)
    res = re.sub(r"PT\.?\s*Dwi\s*Sura\s*Prima", nama_pt, res, flags=re.IGNORECASE)
    res = re.sub(r"\bDSP\b", inisial, res)
    return res


def _build_logo_block(cfg: dict, text_color_hex: str):
    nama_pt = _clean_val(cfg.get("nama_perusahaan"), "[LOGO & NAMA PERUSAHAAN]")
    logo_b64 = _clean_val(cfg.get("logo_base64"), "")
    st_logo_txt = ParagraphStyle(
        "LogoTxt",
        fontName="Helvetica-Bold",
        fontSize=9.2,
        leading=11,
        alignment=TA_CENTER,
        textColor=colors.HexColor(text_color_hex),
    )
    items = []
    if logo_b64:
        try:
            img_bytes = base64.b64decode(logo_b64)
            img = RLImage(BytesIO(img_bytes), width=1.35 * cm, height=1.35 * cm, kind="proportional")
            img.hAlign = "CENTER"
            items.append(img)
            items.append(Spacer(1, 3))
        except Exception:
            pass
    items.append(Paragraph(f"<b>{nama_pt}</b>", st_logo_txt))
    return items


# ==============================================================================
# 1. GENERATOR PDF: SOP & PEDOMAN PENGENDALIAN PERSONIL (SAMA PERSIS + LAMPIRAN 1 HAL)
# ==============================================================================
def build_sop_personil_pdf(cfg: dict) -> bytes:
    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=51,
        rightMargin=51,
        topMargin=42,
        bottomMargin=56,
        title="SOP dan Pedoman Pengendalian Personil SMAP — SNI ISO 37001:2016",
    )

    # Palet warna persis sesuai PDF SOP Personil
    C_TEAL = colors.HexColor("#134E4A")
    C_TEAL_BG = colors.HexColor("#F0FDFA")
    C_TEAL_HDR = colors.HexColor("#CCFBF1")
    C_SLATE_BG = colors.HexColor("#F1F5F9")
    C_ALT_BG = colors.HexColor("#F8FAFC")
    C_BORDER = colors.HexColor("#64748B")
    C_TEXT = colors.HexColor("#1E293B")
    C_MUTED = colors.HexColor("#475569")
    C_AMBER = colors.HexColor("#B45309")

    nama_pt = _clean_val(cfg.get("nama_perusahaan"), "[Nama Perusahaan Anda]")
    inisial = _clean_val(cfg.get("inisial"), "SMAP")
    kota = _clean_val(cfg.get("kota"), "[Kota]")
    tgl_sah = _clean_val(cfg.get("tanggal_sah"), "[DD/MM/YYYY]")
    revisi = _clean_val(cfg.get("revisi"), "00")
    direktur = _clean_val(cfg.get("direktur"), "……………………………")
    ketua_fkap = _clean_val(cfg.get("ketua_fkap"), "……………………………")
    doc_no = f"SOP-{inisial}-07.2-01"

    # Styles
    st_doc_title = ParagraphStyle("DocTitle", fontName="Helvetica-Bold", fontSize=12, leading=15, alignment=TA_CENTER, textColor=C_TEAL)
    st_doc_sub = ParagraphStyle("DocSub", fontName="Helvetica-Bold", fontSize=9, leading=12, alignment=TA_CENTER, textColor=C_MUTED)
    st_meta = ParagraphStyle("Meta", fontName="Helvetica-Bold", fontSize=8.8, leading=12, alignment=TA_LEFT, textColor=C_TEAL)
    st_sec_bar = ParagraphStyle("SecBar", fontName="Helvetica-Bold", fontSize=11, leading=14, alignment=TA_LEFT, textColor=colors.white)
    st_sub_h = ParagraphStyle("SubH", fontName="Helvetica-Bold", fontSize=10.2, leading=13.5, alignment=TA_LEFT, textColor=C_TEAL, spaceBefore=6, spaceAfter=3)
    st_body = ParagraphStyle("Body", fontName="Helvetica", fontSize=9.8, leading=14, alignment=TA_JUSTIFY, textColor=C_TEXT, spaceAfter=5)
    st_bullet = ParagraphStyle("Bullet", fontName="Helvetica", fontSize=9.8, leading=13.8, alignment=TA_JUSTIFY, textColor=C_TEXT, leftIndent=14, firstLineIndent=-10, spaceAfter=4)
    st_tbl_hdr = ParagraphStyle("TblHdr", fontName="Helvetica-Bold", fontSize=9, leading=11.5, alignment=TA_LEFT, textColor=C_TEAL)
    st_tbl_hdr_c = ParagraphStyle("TblHdrC", fontName="Helvetica-Bold", fontSize=9, leading=11.5, alignment=TA_CENTER, textColor=C_TEAL)
    st_tbl_cell = ParagraphStyle("TblCell", fontName="Helvetica", fontSize=8.8, leading=11.8, alignment=TA_LEFT, textColor=C_TEXT)
    st_tbl_cell_c = ParagraphStyle("TblCellC", fontName="Helvetica", fontSize=8.8, leading=11.8, alignment=TA_CENTER, textColor=C_TEXT)
    st_tbl_lbl = ParagraphStyle("TblLbl", fontName="Helvetica-Bold", fontSize=8.8, leading=11.8, alignment=TA_LEFT, textColor=colors.HexColor("#0F172A"))
    st_sign_muted = ParagraphStyle("SignMuted", fontName="Helvetica-Oblique", fontSize=8.5, leading=11, alignment=TA_CENTER, textColor=C_BORDER)

    # Styles khusus Lampiran (dioptimalkan agar setiap Lampiran muat 1 halaman penuh & rapi)
    st_lamp_tag = ParagraphStyle("LampTag", fontName="Helvetica-Bold", fontSize=9, leading=11, textColor=C_AMBER, spaceAfter=2)
    st_lamp_title = ParagraphStyle("LampTitle", fontName="Helvetica-Bold", fontSize=13.5, leading=16.5, textColor=C_TEAL, spaceAfter=2)
    st_lamp_sub = ParagraphStyle("LampSub", fontName="Helvetica", fontSize=9, leading=12, textColor=C_MUTED, spaceAfter=6)
    st_lamp_sec = ParagraphStyle("LampSec", fontName="Helvetica-Bold", fontSize=10, leading=13, textColor=C_TEAL, spaceBefore=5, spaceAfter=3)
    st_lamp_body = ParagraphStyle("LampBody", fontName="Helvetica", fontSize=9.2, leading=12.8, alignment=TA_JUSTIFY, textColor=C_TEXT, spaceAfter=4)
    st_lamp_item = ParagraphStyle("LampItem", fontName="Helvetica", fontSize=9.1, leading=12.5, alignment=TA_JUSTIFY, textColor=C_TEXT, leftIndent=14, firstLineIndent=-14, spaceAfter=4)

    def section_banner(title_text: str):
        t = Table([[Paragraph(title_text, st_sec_bar)]], colWidths=[493.5])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), C_TEAL),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ]))
        return t

    def subheading_with_rule(text_title: str):
        t = Table([[Paragraph(text_title, st_sub_h)]], colWidths=[493.5])
        t.setStyle(TableStyle([
            ("LINEBELOW", (0, 0), (-1, -1), 0.7, C_TEAL),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ]))
        return t

    story = []

    # --------------------------------------------------------------------------
    # HALAMAN 1 - 2: DOKUMEN UTAMA SOP & PEDOMAN PENGENDALIAN PERSONIL
    # --------------------------------------------------------------------------
    hdr_data = [[
        _build_logo_block(cfg, "#134E4A"),
        [
            Paragraph("SOP & PEDOMAN PENGENDALIAN<br/>PERSONIL", st_doc_title),
            Spacer(1, 3),
            Paragraph("Sistem Manajemen Anti Penyuapan (SNI ISO<br/>37001:2016)", st_doc_sub),
        ],
        [
            Paragraph(f"No. Dok: {doc_no}", st_meta),
            Spacer(1, 2),
            Paragraph(f"Revisi: {revisi}", st_meta),
            Spacer(1, 2),
            Paragraph(f"Tgl. Efektif: {tgl_sah}", st_meta),
        ],
    ]]
    t_hdr = Table(hdr_data, colWidths=[129, 226.5, 138])
    t_hdr.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.8, C_TEAL),
        ("BACKGROUND", (0, 0), (0, 0), C_TEAL_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_hdr)
    story.append(Spacer(1, 10))

    # Tabel Persetujuan
    app_data = [
        [
            Paragraph("<b>Disusun oleh<br/>(Fungsi SDM / HRD)</b>", st_tbl_hdr_c),
            Paragraph("<b>Direviu oleh<br/>(Fungsi Kepatuhan Anti<br/>Penyuapan)</b>", st_tbl_hdr_c),
            Paragraph("<b>Disetujui oleh<br/>(Manajemen Puncak / Direktur<br/>Utama)</b>", st_tbl_hdr_c),
        ],
        [
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
        ],
        [
            Paragraph(f"<b>Nama:</b> {ketua_fkap}<br/><b>Jabatan:</b> Fungsi SDM / HRD", st_tbl_cell),
            Paragraph(f"<b>Nama:</b> {ketua_fkap}<br/><b>Jabatan:</b> Ketua FKAP", st_tbl_cell),
            Paragraph(f"<b>Nama:</b> {direktur}<br/><b>Jabatan:</b> Direktur", st_tbl_cell),
        ],
    ]
    t_app = Table(app_data, colWidths=[164.5, 164.5, 164.5], rowHeights=[42, 46, 32])
    t_app.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.7, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_SLATE_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(t_app)
    story.append(Spacer(1, 12))

    # 1. TUJUAN DAN RUANG LINGKUP
    story.append(section_banner("1. TUJUAN DAN RUANG LINGKUP"))
    story.append(Spacer(1, 7))
    story.append(Paragraph(
        "<b>1.1 Tujuan:</b> Prosedur dan pedoman ini menetapkan mekanisme pengendalian sumber daya manusia "
        "dalam penerapan Sistem Manajemen Anti Penyuapan (SMAP) guna memastikan seluruh personil memiliki kompetensi, "
        "integritas, serta mematuhi kebijakan anti penyuapan sesuai persyaratan <b>SNI ISO 37001:2016 Klausul 7.2.2 dan 7.3.</b>",
        st_body,
    ))
    story.append(Paragraph(
        f"<b>1.2 Ruang Lingkup:</b> Dokumen ini berlaku bagi seluruh calon karyawan, karyawan tetap, karyawan kontrak (PKWT), "
        f"tenaga alih daya (<i>outsourcing</i>), peserta magang, serta jajaran manajemen di seluruh unit kerja <b>{nama_pt}</b>.",
        st_body,
    ))
    story.append(Spacer(1, 6))

    # 2. DEFINISI DAN ISTILAH
    story.append(section_banner("2. DEFINISI DAN ISTILAH"))
    story.append(Spacer(1, 7))
    definisi_items = [
        ("Personil:", "Seluruh individu yang bekerja untuk atau atas nama organisasi, baik berstatus pegawai tetap, tidak tetap, maupun pejabat struktural."),
        ("Posisi Berisiko Penyuapan di Atas Batas Rendah:", "Jabatan atau fungsi yang memiliki kewenangan pengadaan, keuangan/pembayaran, perizinan/hubungan pemerintah, penjualan/pemasaran, hukum, audit, serta Fungsi Kepatuhan Anti Penyuapan (FKAP)."),
        ("Uji Kelayakan Personil (Personnel Due Diligence):", "Proses verifikasi latar belakang, rekam jejak integritas, kualifikasi, serta potensi benturan kepentingan terhadap calon personil atau personil yang akan dipromosikan/dirotasi."),
        ("Benturan Kepentingan (Conflict of Interest):", "Situasi di mana kepentingan pribadi, keluarga, atau afiliasi keuangan seorang personil dapat memengaruhi objektivitas dan independensi dalam menjalankan tugas jabatannya."),
    ]
    for title_d, desc_d in definisi_items:
        story.append(Paragraph(f"• <b>{title_d}</b> {desc_d}", st_bullet))

    story.append(PageBreak())

    # 3. PEDOMAN UMUM PENGENDALIAN PERSONIL
    story.append(section_banner("3. PEDOMAN UMUM PENGENDALIAN PERSONIL"))
    story.append(Spacer(1, 4))

    story.append(subheading_with_rule("3.1 Komitmen Kepatuhan dan Pakta Integritas"))
    story.append(Spacer(1, 4))
    story.append(Paragraph("Seluruh personil wajib mematuhi Kebijakan Anti Penyuapan, Kode Etik, dan prosedur SMAP yang berlaku.", st_body))
    story.append(Paragraph(
        "Setiap personil baru wajib menandatangani <b>Pakta Integritas Anti Penyuapan Personil (Lampiran 2)</b> pada hari pertama kerja sebagai bagian yang tidak terpisahkan dari perjanjian kerja.",
        st_body,
    ))
    story.append(Paragraph(
        "Personil lama wajib menandatangani pembaruan Pakta Integritas dan <b>Formulir Deklarasi Benturan Kepentingan (Lampiran 3)</b> sekurang-kurangnya 1 (satu) kali setiap tahun atau saat terjadi perubahan status/jabatan.",
        st_body,
    ))

    story.append(subheading_with_rule("3.2 Penataan Remunerasi, Bonus, dan Target Kinerja"))
    story.append(Spacer(1, 4))
    story.append(Paragraph(
        "Fungsi SDM bersama FKAP wajib meninjau struktur kompensasi, bonus, insentif, dan target kinerja (KPI) secara berkala, khususnya pada fungsi penjualan, pengadaan, dan perizinan.",
        st_body,
    ))
    story.append(Paragraph(
        "Sistem pemberian insentif dilarang dirancang sedemikian rupa sehingga mendorong atau memberi tekanan kepada personil untuk melakukan praktik suap demi mencapai target finansial maupun operasional.",
        st_body,
    ))

    story.append(subheading_with_rule("3.3 Pelatihan dan Peningkatan Kesadaran (Klausul 7.3)"))
    story.append(Spacer(1, 4))
    story.append(Paragraph(
        "Seluruh personil baru wajib mengikuti program induksi SMAP maksimal 30 (tiga puluh) hari sejak tanggal bergabung.",
        st_body,
    ))
    story.append(Paragraph(
        "Personil pada posisi berisiko penyuapan di atas batas rendah wajib mengikuti pelatihan pendalaman anti penyuapan minimal 1 (satu) kali dalam setahun, mencakup studi kasus modus suap, tata cara penolakan permintaan suap, dan prosedur pelaporan <i>whistleblowing</i>.",
        st_body,
    ))

    story.append(subheading_with_rule("3.4 Penegakan Disiplin dan Perlindungan Pelapor"))
    story.append(Spacer(1, 4))
    story.append(Paragraph(
        "Setiap pelanggaran terhadap kebijakan anti penyuapan dikenai sanksi disiplin tegas mulai dari Surat Peringatan (SP I–III), penurunan jabatan, pemutusan hubungan kerja (PHK) secara tidak hormat, hingga pelaporan kepada aparat penegak hukum.",
        st_body,
    ))
    story.append(Paragraph(
        "Perusahaan menjamin perlindungan penuh dari segala bentuk tindakan pembalasan (<i>retaliation</i>), intimidasi, atau diskriminasi bagi personil yang menolak terlibat penyuapan atau melaporkan dugaan pelanggaran dengan iktikad baik.",
        st_body,
    ))
    story.append(Spacer(1, 6))

    # 4. ALUR PROSEDUR PENGENDALIAN PERSONIL (SOP)
    story.append(section_banner("4. ALUR PROSEDUR PENGENDALIAN PERSONIL (SOP)"))
    story.append(Spacer(1, 6))

    sop_rows = [
        [
            Paragraph("<b>No</b>", st_tbl_hdr_c),
            Paragraph("<b>Tahapan Proses</b>", st_tbl_hdr),
            Paragraph("<b>Uraian Aktivitas Pengendalian</b>", st_tbl_hdr),
            Paragraph("<b>Pelaksana</b>", st_tbl_hdr),
            Paragraph("<b>Rekaman</b>", st_tbl_hdr),
        ],
        [
            Paragraph("1", st_tbl_cell_c),
            Paragraph("<b>Identifikasi Risiko Jabatan</b>", st_tbl_cell),
            Paragraph("Menetapkan klasifikasi tingkat risiko penyuapan (Rendah, Sedang, Tinggi) untuk setiap posisi yang dibuka atau akan diisi melalui mutasi/promosi.", st_tbl_cell),
            Paragraph("SDM & FKAP", st_tbl_cell),
            Paragraph("Matriks Risiko Jabatan", st_tbl_cell),
        ],
        [
            Paragraph("2", st_tbl_cell_c),
            Paragraph("<b>Seleksi & Uji Kelayakan Personil</b>", st_tbl_cell),
            Paragraph("Melakukan verifikasi identitas, keaslian ijazah, referensi kerja 2 tempat terakhir, penelusuran rekam jejak hukum/media, serta wawancara integritas. Untuk posisi berisiko Sedang/Tinggi wajib meminta SKCK dan deklarasi COI.", st_tbl_cell),
            Paragraph("Fungsi SDM", st_tbl_cell),
            Paragraph("Lampiran 1 (FM-07.2-01)", st_tbl_cell),
        ],
        [
            Paragraph("3", st_tbl_cell_c),
            Paragraph("<b>Reviu Kelayakan Integritas</b>", st_tbl_cell),
            Paragraph("Mengevaluasi hasil uji kelayakan. Apabila ditemukan potensi benturan kepentingan atau catatan integritas, FKAP memberikan rekomendasi mitigasi atau penolakan kandidat.", st_tbl_cell),
            Paragraph("FKAP", st_tbl_cell),
            Paragraph("Lampiran 1 Bagian III", st_tbl_cell),
        ],
        [
            Paragraph("4", st_tbl_cell_c),
            Paragraph("<b>Penandatanganan Komitmen</b>", st_tbl_cell),
            Paragraph("Kandidat terpilih menandatangani Perjanjian Kerja yang memuat klausul anti penyuapan, Pakta Integritas Personil, dan Deklarasi Benturan Kepentingan.", st_tbl_cell),
            Paragraph("SDM & Personil", st_tbl_cell),
            Paragraph("Lampiran 2 & Lampiran 3", st_tbl_cell),
        ],
        [
            Paragraph("5", st_tbl_cell_c),
            Paragraph("<b>Induksi & Pelatihan SMAP</b>", st_tbl_cell),
            Paragraph("Memberikan pembekalan kebijakan SMAP, kode etik, larangan gratifikasi, serta mekanisme saluran pengaduan (<i>whistleblowing</i>).", st_tbl_cell),
            Paragraph("SDM & FKAP", st_tbl_cell),
            Paragraph("Daftar Hadir & Sertifikat", st_tbl_cell),
        ],
        [
            Paragraph("6", st_tbl_cell_c),
            Paragraph("<b>Pemantauan & Evaluasi Berkala</b>", st_tbl_cell),
            Paragraph("Melakukan pembaruan deklarasi benturan kepentingan tahunan, evaluasi skema bonus/KPI, serta uji kelayakan ulang sebelum promosi/rotasi ke jabatan strategis.", st_tbl_cell),
            Paragraph("SDM, Atasan, & FKAP", st_tbl_cell),
            Paragraph("Arsip Evaluasi Tahunan", st_tbl_cell),
        ],
    ]
    t_sop = Table(sop_rows, colWidths=[28, 114, 218, 68, 65.5], repeatRows=1)
    t_sop.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.7, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_TEAL_HDR),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_sop)
    story.append(Spacer(1, 8))

    # Catatan Pengendalian Box
    t_note = Table([[Paragraph(
        "<b>Catatan Pengendalian:</b> Tidak seorang pun personil diperbolehkan mulai bertugas pada posisi dengan "
        "risiko penyuapan Sedang atau Tinggi sebelum tahapan Uji Kelayakan Personil (Lampiran 1) dan "
        "penandatanganan Pakta Integritas (Lampiran 2) dinyatakan lengkap dan disetujui oleh FKAP.",
        st_tbl_cell,
    )]], colWidths=[493.5])
    t_note.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.7, C_TEAL),
        ("LINEBEFORE", (0, 0), (0, -1), 3.0, C_TEAL),
        ("BACKGROUND", (0, 0), (-1, -1), C_TEAL_BG),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.append(t_note)

    # --------------------------------------------------------------------------
    # LAMPIRAN 1 (HALAMAN 3 — PAS 1 HALAMAN PENUH & RAPI)
    # --------------------------------------------------------------------------
    story.append(PageBreak())
    story.append(Paragraph(f"LAMPIRAN 1 — SOP PENGENDALIAN PERSONIL (FM-{inisial}-07.2-01)", st_lamp_tag))
    story.append(Paragraph("FORMULIR UJI KELAYAKAN PERSONIL (PERSONNEL DUE DILIGENCE)", st_lamp_title))
    story.append(Paragraph(f"Verifikasi Latar Belakang & Integritas Calon Karyawan / Promosi / Mutasi — {nama_pt}", st_lamp_sub))

    story.append(Paragraph("Bagian I: Data Kandidat & Posisi yang Dituju", st_lamp_sec))
    l1_b1 = [
        [Paragraph("Nama Lengkap Kandidat", st_tbl_lbl), Paragraph("", st_tbl_cell)],
        [Paragraph("Nomor KTP / Paspor", st_tbl_lbl), Paragraph("", st_tbl_cell)],
        [
            Paragraph("Jenis Proses Kepegawaian", st_tbl_lbl),
            Paragraph(
                f"{CB} Rekrutmen Baru &nbsp;&nbsp;&nbsp; {CB} Promosi Jabatan &nbsp;&nbsp;&nbsp; "
                f"{CB} Rotasi / Mutasi &nbsp;&nbsp;&nbsp; {CB} Evaluasi Berkala",
                st_tbl_cell,
            ),
        ],
        [
            Paragraph("Jabatan & Unit Kerja Tujuan", st_tbl_lbl),
            Paragraph("Jabatan: ……………………………………………… &nbsp;&nbsp; Unit: …………………………………", st_tbl_cell),
        ],
        [
            Paragraph("Klasifikasi Risiko Jabatan", st_tbl_lbl),
            Paragraph(f"{CB} Rendah &nbsp;&nbsp;&nbsp;&nbsp; {CB} Sedang &nbsp;&nbsp;&nbsp;&nbsp; {CB} Tinggi", st_tbl_cell),
        ],
    ]
    t_l1_b1 = Table(l1_b1, colWidths=[168, 325.5])
    t_l1_b1.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (0, -1), C_ALT_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_l1_b1)
    story.append(Spacer(1, 6))

    story.append(Paragraph("Bagian II: Hasil Verifikasi Latar Belakang (Diisi oleh Fungsi SDM)", st_lamp_sec))
    l1_b2 = [
        [
            Paragraph("<b>No</b>", st_tbl_hdr_c),
            Paragraph("<b>Aspek Pemeriksaan</b>", st_tbl_hdr),
            Paragraph("<b>Hasil Verifikasi</b>", st_tbl_hdr),
            Paragraph("<b>Bukti / Sumber Verifikasi</b>", st_tbl_hdr),
        ],
        [Paragraph("1", st_tbl_cell_c), Paragraph("Keabsahan identitas & domisili", st_tbl_cell), Paragraph(f"{CB} Sesuai &nbsp;&nbsp; {CB} Tidak Sesuai", st_tbl_cell), Paragraph("KTP / KK / Wawancara", st_tbl_cell)],
        [Paragraph("2", st_tbl_cell_c), Paragraph("Kualifikasi pendidikan & sertifikasi", st_tbl_cell), Paragraph(f"{CB} Terverifikasi &nbsp;&nbsp; {CB} Tidak Valid", st_tbl_cell), Paragraph("Ijazah / PDDIKTI", st_tbl_cell)],
        [Paragraph("3", st_tbl_cell_c), Paragraph("Konfirmasi referensi kerja sebelumnya", st_tbl_cell), Paragraph(f"{CB} Baik &nbsp;&nbsp; {CB} Ada Catatan", st_tbl_cell), Paragraph("Telepon / Email HR Sebelumnya", st_tbl_cell)],
        [Paragraph("4", st_tbl_cell_c), Paragraph("Catatan kepolisian (SKCK) & putusan hukum", st_tbl_cell), Paragraph(f"{CB} Bersih &nbsp;&nbsp; {CB} Ada Temuan", st_tbl_cell), Paragraph("SKCK / Direktori Putusan MA", st_tbl_cell)],
        [Paragraph("5", st_tbl_cell_c), Paragraph("Penelusuran rekam jejak media terbuka", st_tbl_cell), Paragraph(f"{CB} Bersih &nbsp;&nbsp; {CB} Ada Temuan", st_tbl_cell), Paragraph("Media Massa / Sumber Terbuka", st_tbl_cell)],
        [Paragraph("6", st_tbl_cell_c), Paragraph("Deklarasi Benturan Kepentingan (COI)", st_tbl_cell), Paragraph(f"{CB} Tidak Ada &nbsp;&nbsp; {CB} Ada Potensi", st_tbl_cell), Paragraph("Formulir Lampiran 3", st_tbl_cell)],
    ]
    t_l1_b2 = Table(l1_b2, colWidths=[26, 174, 152, 141.5])
    t_l1_b2.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_TEAL_HDR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_l1_b2)
    story.append(Spacer(1, 6))

    story.append(Paragraph("Bagian III: Rekomendasi Kelayakan & Pengesahan", st_lamp_sec))
    l1_b3 = [
        [
            Paragraph("Keputusan Uji Kelayakan", st_tbl_lbl),
            Paragraph(
                f"<b>{CB} MEMENUHI SYARAT &nbsp;&nbsp;&nbsp; {CB} MEMENUHI DENGAN MITIGASI<br/>"
                f"{CB} TIDAK MEMENUHI SYARAT</b>",
                st_tbl_cell,
            ),
        ],
        [
            Paragraph("Catatan / Mitigasi Khusus", st_tbl_lbl),
            Paragraph("<br/><br/>", st_tbl_cell),
        ],
    ]
    t_l1_b3 = Table(l1_b3, colWidths=[168, 325.5])
    t_l1_b3.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (0, -1), C_ALT_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_l1_b3)
    story.append(Spacer(1, 6))

    l1_sig = [
        [
            Paragraph("<b>Diverifikasi oleh (Fungsi SDM)</b>", st_tbl_hdr_c),
            Paragraph("<b>Direviu & Disetujui oleh (FKAP)</b>", st_tbl_hdr_c),
        ],
        [
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
        ],
        [
            Paragraph(f"<b>Nama:</b> {ketua_fkap}<br/><b>Jabatan:</b> Fungsi SDM / HRD", st_tbl_cell),
            Paragraph(f"<b>Nama:</b> {ketua_fkap}<br/><b>Jabatan:</b> Ketua FKAP", st_tbl_cell),
        ],
    ]
    t_l1_sig = Table(l1_sig, colWidths=[246.75, 246.75], rowHeights=[24, 46, 30])
    t_l1_sig.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_SLATE_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_l1_sig)

    # --------------------------------------------------------------------------
    # LAMPIRAN 2 (HALAMAN 4 — PAS 1 HALAMAN PENUH & RAPI)
    # --------------------------------------------------------------------------
    story.append(PageBreak())
    story.append(Paragraph(f"LAMPIRAN 2 — SOP PENGENDALIAN PERSONIL (FM-{inisial}-07.2-02)", st_lamp_tag))
    story.append(Paragraph("PAKTA INTEGRITAS ANTI PENYUAPAN PERSONIL", st_lamp_title))
    story.append(Paragraph("Pernyataan Komitmen Kepatuhan Personil terhadap SMAP SNI ISO 37001:2016", st_lamp_sub))

    story.append(Paragraph("Saya yang bertanda tangan di bawah ini:", st_lamp_body))
    l2_id = [
        [Paragraph("Nama Lengkap", st_tbl_lbl), Paragraph("", st_tbl_cell)],
        [Paragraph("NIK / Nomor Pegawai", st_tbl_lbl), Paragraph("", st_tbl_cell)],
        [Paragraph("Jabatan & Departemen", st_tbl_lbl), Paragraph("", st_tbl_cell)],
        [
            Paragraph("Status Kepegawaian", st_tbl_lbl),
            Paragraph(f"{CB} Karyawan Tetap &nbsp;&nbsp;&nbsp; {CB} Kontrak (PKWT) &nbsp;&nbsp;&nbsp; {CB} Alih Daya / Magang", st_tbl_cell),
        ],
    ]
    t_l2_id = Table(l2_id, colWidths=[168, 325.5], rowHeights=[23, 23, 23, 25])
    t_l2_id.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (0, -1), C_ALT_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_l2_id)
    story.append(Spacer(1, 8))

    story.append(Paragraph("Dengan ini menyatakan dengan sadar dan sungguh-sungguh berkomitmen untuk:", st_lamp_body))
    komitmen_personil = [
        ("1. Menolak Segala Bentuk Penyuapan:", "Tidak akan melakukan, menawarkan, menjanjikan, memberikan, meminta, atau menerima suap, uang pelicin (<i>facilitation payment</i>), gratifikasi ilegal, maupun imbalan dalam bentuk apa pun yang bertentangan dengan hukum dan kebijakan perusahaan."),
        ("2. Mematuhi Kebijakan & Prosedur SMAP:", f"Memahami, mematuhi, dan melaksanakan Kebijakan Anti Penyuapan, Kode Etik, serta seluruh prosedur Sistem Manajemen Anti Penyuapan (SMAP) SNI ISO 37001:2016 yang ditetapkan oleh <b>{nama_pt}</b>."),
        ("3. Menghindari Benturan Kepentingan:", "Menjaga objektivitas dalam setiap pengambilan keputusan dan tidak menyalahgunakan jabatan, wewenang, maupun aset perusahaan untuk kepentingan pribadi, keluarga, atau pihak terafiliasi."),
        ("4. Melaporkan Pelanggaran (Whistleblowing):", "Segera melaporkan setiap upaya permintaan suap, penawaran gratifikasi, atau dugaan pelanggaran SMAP melalui saluran pelaporan pelanggaran resmi perusahaan atau langsung kepada Fungsi Kepatuhan Anti Penyuapan (FKAP)."),
        ("5. Menerima Konsekuensi Sanksi:", "Apabila terbukti melanggar Pakta Integritas ini, saya bersedia menerima sanksi disiplin sesuai Peraturan Perusahaan/Perjanjian Kerja hingga pemutusan hubungan kerja (PHK) serta diproses sesuai hukum yang berlaku."),
    ]
    for k_head, k_body in komitmen_personil:
        story.append(Paragraph(f"<b>{k_head}</b> {k_body}", st_lamp_item))

    story.append(Spacer(1, 12))

    # Kotak Tanda Tangan Kanan
    sig_l2_inner = Table(
        [
            [Paragraph(f"<b>{kota}, {tgl_sah}</b>", ParagraphStyle("R1", fontName="Helvetica-Bold", fontSize=9.2, alignment=TA_CENTER, textColor=C_TEAL))],
            [Paragraph("<b>Yang Menyatakan,</b>", ParagraphStyle("R2", fontName="Helvetica-Bold", fontSize=9.2, alignment=TA_CENTER, textColor=C_TEAL))],
            [Paragraph("[Tanda Tangan di atas Meterai Rp10.000]", st_sign_muted)],
            [Paragraph("<b>Nama Lengkap:</b> ……………………………………………<br/><b>NIK:</b> …………………………………………………………", st_tbl_cell)],
        ],
        colWidths=[250],
        rowHeights=[18, 18, 52, 32],
    )
    sig_l2_inner.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("LINEBELOW", (0, 1), (0, 1), 0.5, colors.HexColor("#CBD5E1")),
        ("LINEABOVE", (0, 3), (0, 3), 0.5, colors.HexColor("#CBD5E1")),
        ("BACKGROUND", (0, 0), (0, 1), C_ALT_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
    ]))
    t_l2_wrap = Table([["", sig_l2_inner]], colWidths=[243.5, 250])
    t_l2_wrap.setStyle(TableStyle([
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
    ]))
    story.append(t_l2_wrap)

    # --------------------------------------------------------------------------
    # LAMPIRAN 3 (HALAMAN 5 — PAS 1 HALAMAN PENUH & RAPI)
    # --------------------------------------------------------------------------
    story.append(PageBreak())
    story.append(Paragraph(f"LAMPIRAN 3 — SOP PENGENDALIAN PERSONIL (FM-{inisial}-07.2-03)", st_lamp_tag))
    story.append(Paragraph("FORMULIR DEKLARASI BENTURAN KEPENTINGAN (CONFLICT OF INTEREST)", st_lamp_title))
    story.append(Paragraph(f"Pengungkapan Hubungan Afiliasi & Potensi Benturan Kepentingan Personil — {nama_pt}", st_lamp_sub))

    l3_id = [
        [
            Paragraph("Nama & NIK Personil", st_tbl_lbl),
            Paragraph("Nama: ………………………………………………… &nbsp;&nbsp; NIK: …………………………", st_tbl_cell),
        ],
        [
            Paragraph("Jabatan & Unit Kerja", st_tbl_lbl),
            Paragraph("", st_tbl_cell),
        ],
        [
            Paragraph("Periode Deklarasi", st_tbl_lbl),
            Paragraph(
                f"{CB} Personil Baru &nbsp;&nbsp;&nbsp; {CB} Deklarasi Tahunan (Tahun: ………) &nbsp;&nbsp;&nbsp; "
                f"{CB} Perubahan Kondisi (Ad-Hoc)",
                st_tbl_cell,
            ),
        ],
    ]
    t_l3_id = Table(l3_id, colWidths=[168, 325.5], rowHeights=[25, 24, 26])
    t_l3_id.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (0, -1), C_ALT_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_l3_id)
    story.append(Spacer(1, 7))

    story.append(Paragraph("Berikan tanda centang pada salah satu pernyataan di bawah ini sesuai kondisi aktual Anda saat ini:", st_lamp_body))

    coi_choices = [
        [
            Paragraph(CB, st_tbl_cell_c),
            Paragraph(
                "<b>TIDAK ADA BENTURAN KEPENTINGAN:</b> Saya menyatakan bahwa saya maupun keluarga inti saya "
                "tidak memiliki kepemilikan saham, jabatan rangkap, hubungan bisnis, maupun afiliasi dengan rekan bisnis "
                "(vendor/kontraktor/konsultan), kompetitor, atau pejabat publik yang berinteraksi dengan lingkup pekerjaan saya.",
                st_tbl_cell,
            ),
        ],
        [
            Paragraph(CB, st_tbl_cell_c),
            Paragraph(
                "<b>TERDAPAT POTENSI / KONDISI BENTURAN KEPENTINGAN:</b> Saya mengungkapkan adanya hubungan "
                "atau kepentingan sebagaimana dirinci pada tabel di bawah ini:",
                st_tbl_cell,
            ),
        ],
    ]
    t_coi_choice = Table(coi_choices, colWidths=[28, 465.5])
    t_coi_choice.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_TEAL_BG),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_coi_choice)
    story.append(Spacer(1, 7))

    coi_tbl_data = [
        [
            Paragraph("<b>No</b>", st_tbl_hdr_c),
            Paragraph("<b>Nama Pihak / Perusahaan Terkait</b>", st_tbl_hdr),
            Paragraph("<b>Bentuk Hubungan / Afiliasi</b>", st_tbl_hdr),
            Paragraph("<b>Keterkaitan dengan Tugas Jabatan</b>", st_tbl_hdr),
        ],
        [Paragraph("1", st_tbl_cell_c), Paragraph("", st_tbl_cell), Paragraph("", st_tbl_cell), Paragraph("", st_tbl_cell)],
        [Paragraph("2", st_tbl_cell_c), Paragraph("", st_tbl_cell), Paragraph("", st_tbl_cell), Paragraph("", st_tbl_cell)],
        [Paragraph("3", st_tbl_cell_c), Paragraph("", st_tbl_cell), Paragraph("", st_tbl_cell), Paragraph("", st_tbl_cell)],
    ]
    t_coi_tbl = Table(coi_tbl_data, colWidths=[26, 155, 145, 167.5], rowHeights=[26, 26, 26, 26])
    t_coi_tbl.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_TEAL_HDR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_coi_tbl)
    story.append(Spacer(1, 8))

    l3_sig = [
        [
            Paragraph("<b>Dibuat oleh Personil</b>", st_tbl_hdr_c),
            Paragraph("<b>Tindak Lanjut Mitigasi oleh Atasan / FKAP</b>", st_tbl_hdr_c),
        ],
        [
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
            Paragraph(
                f"{CB} Tidak perlu tindakan<br/>"
                f"{CB} Recusal (tidak dilibatkan dalam keputusan terkait)<br/>"
                f"{CB} Lainnya: ……………………………………………",
                st_tbl_cell,
            ),
        ],
        [
            Paragraph(f"<b>Nama:</b> ……………………………………………<br/><b>Tanggal:</b> {tgl_sah}", st_tbl_cell),
            Paragraph(f"<b>Nama & Paraf FKAP:</b> {ketua_fkap}<br/><b>Tanggal:</b> {tgl_sah}", st_tbl_cell),
        ],
    ]
    t_l3_sig = Table(l3_sig, colWidths=[246.75, 246.75], rowHeights=[24, 52, 32])
    t_l3_sig.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_SLATE_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_l3_sig)

    doc.build(
        story,
        canvasmaker=lambda *args, **kwargs: NumberedFooterCanvas(
            *args,
            footer_left_text="Sistem Manajemen Anti Penyuapan (SNI ISO 37001:2016) — SOP & Pedoman Pengendalian Personil",
            **kwargs,
        ),
    )
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# 2. GENERATOR PDF: FORMULIR UJI KELAYAKAN REKAN BISNIS & PAKTA INTEGRITAS
# ==============================================================================
def build_rekan_bisnis_pdf(cfg: dict) -> bytes:
    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=51,
        rightMargin=51,
        topMargin=42,
        bottomMargin=56,
        title="Formulir Uji Kelayakan Rekan Bisnis & Pakta Integritas SMAP",
    )

    # Palet warna persis sesuai PDF Uji Kelayakan Rekan Bisnis
    C_NAVY = colors.HexColor("#0F294A")
    C_NAVY_HDR = colors.HexColor("#E2E8F0")
    C_SLATE_LBL = colors.HexColor("#F1F5F9")
    C_BOX_BG = colors.HexColor("#F8FAFC")
    C_BORDER = colors.HexColor("#94A3B8")
    C_TEXT = colors.HexColor("#1E293B")
    C_MUTED = colors.HexColor("#475569")
    C_AMBER = colors.HexColor("#B45309")

    nama_pt = _clean_val(cfg.get("nama_perusahaan"), "[Nama Perusahaan Anda]")
    inisial = _clean_val(cfg.get("inisial"), "SMAP")
    kota = _clean_val(cfg.get("kota"), "[Kota]")
    tgl_sah = _clean_val(cfg.get("tanggal_sah"), "[DD/MM/YYYY]")
    revisi = _clean_val(cfg.get("revisi"), "00")
    direktur = _clean_val(cfg.get("direktur"), "……………………………")
    ketua_fkap = _clean_val(cfg.get("ketua_fkap"), "……………………………")
    doc_no = f"FM-{inisial}-08.2-01"

    st_title = ParagraphStyle("RBTitle", fontName="Helvetica-Bold", fontSize=12.5, leading=15, alignment=TA_CENTER, textColor=C_NAVY)
    st_sub = ParagraphStyle("RBSub", fontName="Helvetica-Bold", fontSize=9, leading=11.5, alignment=TA_CENTER, textColor=C_MUTED)
    st_meta = ParagraphStyle("RBMeta", fontName="Helvetica-Bold", fontSize=8.8, leading=12, alignment=TA_LEFT, textColor=C_NAVY)
    st_banner = ParagraphStyle("RBBanner", fontName="Helvetica-Bold", fontSize=10.5, leading=13.5, alignment=TA_LEFT, textColor=colors.white)
    st_sub_sec = ParagraphStyle("RBSubSec", fontName="Helvetica-Bold", fontSize=10, leading=13, textColor=C_NAVY, spaceBefore=5, spaceAfter=3)
    st_tbl_hdr = ParagraphStyle("RBTblHdr", fontName="Helvetica-Bold", fontSize=8.8, leading=11.5, alignment=TA_LEFT, textColor=C_NAVY)
    st_tbl_hdr_c = ParagraphStyle("RBTblHdrC", fontName="Helvetica-Bold", fontSize=8.8, leading=11.5, alignment=TA_CENTER, textColor=C_NAVY)
    st_tbl_lbl = ParagraphStyle("RBTblLbl", fontName="Helvetica-Bold", fontSize=8.8, leading=11.5, alignment=TA_LEFT, textColor=C_NAVY)
    st_cell = ParagraphStyle("RBCell", fontName="Helvetica", fontSize=8.7, leading=11.5, alignment=TA_LEFT, textColor=C_TEXT)
    st_cell_c = ParagraphStyle("RBCellC", fontName="Helvetica", fontSize=8.7, leading=11.5, alignment=TA_CENTER, textColor=C_TEXT)
    st_note_italic = ParagraphStyle("RBNoteIt", fontName="Helvetica-Oblique", fontSize=8.5, leading=11, textColor=C_MUTED, spaceBefore=3, spaceAfter=5)
    st_sign_muted = ParagraphStyle("RBSignM", fontName="Helvetica-Oblique", fontSize=8.5, leading=11, alignment=TA_CENTER, textColor=colors.HexColor("#64748B"))

    # Styles khusus Lampiran 1 Pakta Integritas Rekan Bisnis (muat pas 1 halaman!)
    st_l1_tag = ParagraphStyle("L1Tag", fontName="Helvetica-Bold", fontSize=8.8, leading=11, textColor=C_AMBER, spaceAfter=2)
    st_l1_title = ParagraphStyle("L1Title", fontName="Helvetica-Bold", fontSize=13, leading=15.5, textColor=C_NAVY, spaceAfter=1)
    st_l1_sub = ParagraphStyle("L1Sub", fontName="Helvetica", fontSize=8.8, leading=11, textColor=C_MUTED, spaceAfter=5)
    st_l1_body = ParagraphStyle("L1Body", fontName="Helvetica", fontSize=8.8, leading=11.5, alignment=TA_JUSTIFY, textColor=C_TEXT, spaceAfter=3.5)
    st_l1_item = ParagraphStyle("L1Item", fontName="Helvetica", fontSize=8.6, leading=11.2, alignment=TA_JUSTIFY, textColor=C_TEXT, leftIndent=13, firstLineIndent=-13, spaceAfter=3.2)

    def navy_banner(title_txt: str):
        t = Table([[Paragraph(title_txt, st_banner)]], colWidths=[493.5])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), C_NAVY),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ]))
        return t

    story = []

    # --------------------------------------------------------------------------
    # HEADER & METADATA REKAN BISNIS
    # --------------------------------------------------------------------------
    hdr_rb = [[
        _build_logo_block(cfg, "#0F294A"),
        [
            Paragraph("FORMULIR UJI KELAYAKAN<br/>REKAN BISNIS", st_title),
            Spacer(1, 3),
            Paragraph("Sistem Manajemen Anti Penyuapan (SNI ISO<br/>37001:2016)", st_sub),
        ],
        [
            Paragraph(f"No. Dok: {doc_no}", st_meta),
            Spacer(1, 2),
            Paragraph(f"Revisi: {revisi}", st_meta),
            Spacer(1, 2),
            Paragraph(f"Tgl. Terbit: {tgl_sah}", st_meta),
        ],
    ]]
    t_hdr = Table(hdr_rb, colWidths=[138, 216.75, 138.75])
    t_hdr.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.8, C_NAVY),
        ("BACKGROUND", (0, 0), (0, 0), C_BOX_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_hdr)
    story.append(Spacer(1, 8))

    meta_grid = [
        [
            Paragraph("Tanggal Pengisian", st_tbl_lbl),
            Paragraph(tgl_sah, st_cell),
            Paragraph("Nomor Registrasi / Proyek", st_tbl_lbl),
            Paragraph("[Isi Nomor Registrasi]", st_cell),
        ],
        [
            Paragraph("Kategori Rekan Bisnis", st_tbl_lbl),
            Paragraph(
                f"{CB} Vendor / Pemasok &nbsp;&nbsp;&nbsp; {CB} Kontraktor / Subkontraktor &nbsp;&nbsp;&nbsp; {CB} Konsultan / Agen<br/>"
                f"{CB} Mitra Kerja Sama / JV &nbsp;&nbsp;&nbsp; {CB} Lainnya: …………………",
                st_cell,
            ),
            "",
            "",
        ],
        [
            Paragraph("Tujuan Uji Kelayakan", st_tbl_lbl),
            Paragraph(
                f"{CB} Registrasi Baru &nbsp;&nbsp;&nbsp; {CB} Evaluasi Berkala &nbsp;&nbsp;&nbsp; {CB} Perpanjangan Kontrak<br/>"
                f"{CB} Perubahan Lingkup Kerja",
                st_cell,
            ),
            "",
            "",
        ],
    ]
    t_meta = Table(meta_grid, colWidths=[118, 115.5, 119, 141])
    t_meta.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("SPAN", (1, 1), (3, 1)),
        ("SPAN", (1, 2), (3, 2)),
        ("BACKGROUND", (0, 0), (0, -1), C_SLATE_LBL),
        ("BACKGROUND", (2, 0), (2, 0), C_SLATE_LBL),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_meta)
    story.append(Spacer(1, 10))

    # --------------------------------------------------------------------------
    # BAGIAN I: IDENTITAS & LEGALITAS REKAN BISNIS
    # --------------------------------------------------------------------------
    story.append(navy_banner("BAGIAN I: IDENTITAS & LEGALITAS REKAN BISNIS (Diisi oleh Calon Rekan Bisnis)"))
    story.append(Spacer(1, 5))

    b1_rows = [
        [Paragraph("<b>No</b>", st_tbl_hdr_c), Paragraph("<b>Data Perusahaan</b>", st_tbl_hdr), Paragraph("<b>Keterangan / Isian</b>", st_tbl_hdr)],
        [Paragraph("1", st_cell_c), Paragraph("<b>Nama Resmi Perusahaan / Badan Usaha</b>", st_cell), Paragraph("", st_cell)],
        [Paragraph("2", st_cell_c), Paragraph("<b>Bentuk Badan Usaha</b>", st_cell), Paragraph(f"{CB} PT &nbsp;&nbsp; {CB} CV &nbsp;&nbsp; {CB} Firma &nbsp;&nbsp; {CB} Koperasi &nbsp;&nbsp; {CB} Perorangan<br/>{CB} Lainnya: ………", st_cell)],
        [Paragraph("3", st_cell_c), Paragraph("<b>Alamat Kantor Pusat & Operasional</b>", st_cell), Paragraph("", st_cell)],
        [Paragraph("4", st_cell_c), Paragraph("<b>Nomor Telepon & Email Resmi</b>", st_cell), Paragraph("Telp: ……………………………… &nbsp;&nbsp; Email: ………………………………", st_cell)],
        [Paragraph("5", st_cell_c), Paragraph("<b>Nomor Induk Berusaha (NIB) & KBLI</b>", st_cell), Paragraph("NIB: ……………………………… &nbsp;&nbsp; KBLI: ………………………………", st_cell)],
        [Paragraph("6", st_cell_c), Paragraph("<b>Nomor Pokok Wajib Pajak (NPWP)</b>", st_cell), Paragraph("", st_cell)],
        [Paragraph("7", st_cell_c), Paragraph("<b>Akta Pendirian & Perubahan Terakhir</b>", st_cell), Paragraph("No: …………………… Tgl: ………………… Notaris: …………………………", st_cell)],
        [Paragraph("8", st_cell_c), Paragraph("<b>Pengesahan Kemenkumham</b>", st_cell), Paragraph("No. SK: ………………………………………… Tgl: ………………………", st_cell)],
        [Paragraph("9", st_cell_c), Paragraph("<b>Rekening Bank Resmi Perusahaan</b>", st_cell), Paragraph("Bank: ………………… No. Rek: …………………… A/N: ……………………", st_cell)],
    ]
    t_b1 = Table(b1_rows, colWidths=[28, 178, 287.5], repeatRows=1)
    t_b1.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_NAVY_HDR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_b1)
    story.append(PageBreak())

    # --------------------------------------------------------------------------
    # BAGIAN II: STRUKTUR KEPENGURUSAN & PEMILIK MANFAAT
    # --------------------------------------------------------------------------
    story.append(navy_banner("BAGIAN II: STRUKTUR KEPENGURUSAN & PEMILIK MANFAAT (Diisi oleh Calon Rekan Bisnis)"))
    story.append(Spacer(1, 5))

    story.append(Paragraph("A. Susunan Direksi dan Dewan Komisaris / Pengurus", st_sub_sec))
    t2a_data = [
        [
            Paragraph("<b>No</b>", st_tbl_hdr_c),
            Paragraph("<b>Nama Lengkap</b>", st_tbl_hdr),
            Paragraph("<b>Jabatan</b>", st_tbl_hdr),
            Paragraph("<b>Nomor KTP / Paspor</b>", st_tbl_hdr),
            Paragraph("<b>Kewarganegaraan</b>", st_tbl_hdr),
        ],
        [Paragraph("1", st_cell_c), "", "", "", ""],
        [Paragraph("2", st_cell_c), "", "", "", ""],
        [Paragraph("3", st_cell_c), "", "", "", ""],
    ]
    t_2a = Table(t2a_data, colWidths=[28, 156, 111, 102, 96.5], rowHeights=[26, 22, 22, 22])
    t_2a.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_NAVY_HDR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_2a)
    story.append(Spacer(1, 6))

    story.append(Paragraph("B. Pemilik Manfaat Akhir (Beneficial Owner) — Kepemilikan ≥ 25% atau Kendali Efektif", st_sub_sec))
    t2b_data = [
        [
            Paragraph("<b>No</b>", st_tbl_hdr_c),
            Paragraph("<b>Nama Lengkap</b>", st_tbl_hdr),
            Paragraph("<b>Saham (%)</b>", st_tbl_hdr_c),
            Paragraph("<b>Nomor KTP / Paspor</b>", st_tbl_hdr),
            Paragraph("<b>Terkait Pejabat Negara / PEP*</b>", st_tbl_hdr_c),
        ],
        [Paragraph("1", st_cell_c), "", "", "", Paragraph(f"{CB} Ya &nbsp;&nbsp;&nbsp; {CB} Tidak", st_cell_c)],
        [Paragraph("2", st_cell_c), "", "", "", Paragraph(f"{CB} Ya &nbsp;&nbsp;&nbsp; {CB} Tidak", st_cell_c)],
    ]
    t_2b = Table(t2b_data, colWidths=[28, 156, 66, 114, 129.5], rowHeights=[26, 23, 23])
    t_2b.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_NAVY_HDR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_2b)
    story.append(Paragraph(
        "*PEP (Politically Exposed Person): Penyelenggara negara, pejabat BUMN/BUMD, pengurus partai politik, atau keluarga inti/pihak terasosiasi dekatnya.",
        st_note_italic,
    ))

    # --------------------------------------------------------------------------
    # BAGIAN III: KUESIONER INTEGRITAS, KEPATUHAN & BENTURAN KEPENTINGAN
    # --------------------------------------------------------------------------
    story.append(navy_banner("BAGIAN III: KUESIONER INTEGRITAS, KEPATUHAN & BENTURAN KEPENTINGAN"))
    story.append(Spacer(1, 4))
    story.append(Paragraph(
        'Berikan tanda centang pada kolom yang sesuai. Jika menjawab "Ya" pada poin 1 s.d. 6, wajib melampirkan penjelasan tertulis pada lembar terpisah.',
        st_cell,
    ))
    story.append(Spacer(1, 4))

    q_list = [
        ("1", "Apakah perusahaan, pengurus, atau pemilik manfaat dalam 5 (lima) tahun terakhir pernah diselidiki, didakwa, atau dihukum atas kasus penyuapan, korupsi, gratifikasi ilegal, pencucian uang, atau kecurangan (fraud)?"),
        ("2", "Apakah perusahaan pernah masuk dalam Daftar Hitam (Blacklist) pengadaan barang/jasa pemerintah maupun swasta dalam 5 (lima) tahun terakhir?"),
        ("3", "Apakah ada direksi, komisaris, pemilik manfaat, atau personil kunci yang merupakan Pejabat Publik / Penyelenggara Negara (PEP) atau memiliki hubungan keluarga dekat dengan pejabat berwenang atas proyek terkait?"),
        ("4", f"Apakah ada pengurus, pemegang saham, atau karyawan perusahaan yang memiliki hubungan keluarga atau afiliasi keuangan dengan karyawan/manajemen <b>{nama_pt}</b>?"),
        ("5", "Apakah dalam pelaksanaan pekerjaan nantinya perusahaan akan menggunakan subkontraktor, agen, atau perantara pihak ketiga untuk berinteraksi dengan instansi pemerintah atau pihak eksternal?"),
        ("6", "Apakah perusahaan pernah dikenai sanksi pembekuan atau pencabutan izin usaha oleh otoritas berwenang terkait pelanggaran hukum/kepatuhan?"),
        ("7", "Apakah perusahaan telah memiliki Kebijakan Anti Penyuapan / Kode Etik internal dan mensosialisasikannya kepada seluruh personil?"),
        ("8", f"Apakah perusahaan bersedia menandatangani Pakta Integritas Anti Penyuapan (Lampiran 1), mematuhi klausul anti-penyuapan dalam kontrak, serta memberikan hak audit kepada <b>{nama_pt}</b> jika ditemukan indikasi pelanggaran?"),
    ]
    b3_rows = [[
        Paragraph("<b>No</b>", st_tbl_hdr_c),
        Paragraph("<b>Pertanyaan Verifikasi</b>", st_tbl_hdr),
        Paragraph("<b>Ya</b>", st_tbl_hdr_c),
        Paragraph("<b>Tidak</b>", st_tbl_hdr_c),
        Paragraph("<b>Keterangan / Penjelasan</b>", st_tbl_hdr),
    ]]
    for q_no, q_txt in q_list:
        b3_rows.append([
            Paragraph(q_no, st_cell_c),
            Paragraph(q_txt, st_cell),
            Paragraph(CB, st_cell_c),
            Paragraph(CB, st_cell_c),
            Paragraph("", st_cell),
        ])

    t_b3 = Table(b3_rows, colWidths=[26, 278, 34, 38, 117.5], repeatRows=1)
    t_b3.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_NAVY_HDR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_b3)
    story.append(Spacer(1, 8))

    # --------------------------------------------------------------------------
    # BAGIAN IV: DAFTAR KELENGKAPAN DOKUMEN PENDUKUNG
    # --------------------------------------------------------------------------
    story.append(navy_banner("BAGIAN IV: DAFTAR KELENGKAPAN DOKUMEN PENDUKUNG"))
    story.append(Spacer(1, 5))
    dok_pendukung = [
        "Salinan Akta Pendirian & Akta Perubahan Terakhir beserta SK Pengesahan Kemenkumham",
        "Salinan Nomor Induk Berusaha (NIB) dan Izin Usaha terkait (OSS)",
        "Salinan NPWP Perusahaan & Bukti Lapor SPT Tahunan terakhir",
        "Salinan KTP / Paspor Direksi dan Pemilik Manfaat (Beneficial Owner)",
        "Company Profile dan Daftar Pengalaman Kerja (Track Record) 3 tahun terakhir",
        "Pakta Integritas Anti Penyuapan (Lampiran 1) yang telah ditandatangani di atas meterai Rp10.000",
        "Dokumen Kebijakan Anti Penyuapan / Kode Etik Perusahaan (jika ada)",
    ]
    for item_dok in dok_pendukung:
        story.append(Paragraph(f"{CB} &nbsp; {item_dok}", ParagraphStyle("DokItem", fontName="Helvetica", fontSize=9, leading=13, textColor=C_TEXT, leftIndent=6, spaceAfter=2.5)))

    story.append(Spacer(1, 6))

    # --------------------------------------------------------------------------
    # BAGIAN V: PERNYATAAN & PENGESAHAN CALON REKAN BISNIS (DIJAGA TETAP UTUH)
    # --------------------------------------------------------------------------
    sig_b5 = Table(
        [
            [Paragraph("<b>Dibuat oleh (Direktur Utama / Pimpinan Berwenang)</b>", st_tbl_hdr_c)],
            [Paragraph("[Tanda Tangan, Stempel Perusahaan, & Meterai Rp10.000]", st_sign_muted)],
            [Paragraph(f"<b>Nama Lengkap:</b> …………………………………………………<br/><b>Jabatan:</b> …………………………………………………………<br/><b>Tanggal:</b> {tgl_sah}", st_cell)],
        ],
        colWidths=[260],
        rowHeights=[22, 54, 42],
    )
    sig_b5.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (0, 0), C_SLATE_LBL),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
    ]))
    b5_box = Table(
        [
            [Paragraph(
                "Dengan menandatangani formulir ini, saya selaku perwakilan sah dari <b>[Nama Calon Rekan Bisnis]</b> "
                "menyatakan bahwa seluruh informasi dan dokumen yang disampaikan adalah benar, akurat, lengkap, "
                "dan terkini. Apabila di kemudian hari ditemukan ketidaksesuaian, pemalsuan data, atau pelanggaran "
                "terhadap komitmen anti penyuapan, kami bersedia menerima sanksi berupa pembatalan proses "
                "pengadaan, pemutusan kontrak secara sepihak tanpa ganti rugi, dan/atau proses hukum sesuai peraturan "
                "perundang-undangan yang berlaku.",
                ParagraphStyle("B5Txt", fontName="Helvetica", fontSize=9.2, leading=13, alignment=TA_JUSTIFY, textColor=C_TEXT),
            )],
            [Table([["", sig_b5]], colWidths=[215, 260])],
        ],
        colWidths=[493.5],
    )
    b5_box.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, -1), C_BOX_BG),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 9),
    ]))
    story.append(KeepTogether([
        navy_banner("BAGIAN V: PERNYATAAN & PENGESAHAN CALON REKAN BISNIS"),
        Spacer(1, 5),
        b5_box,
    ]))
    story.append(Spacer(1, 10))

    # --------------------------------------------------------------------------
    # BAGIAN VI: LEMBAR VERIFIKASI & PENILAIAN RISIKO INTERNAL
    # --------------------------------------------------------------------------
    story.append(navy_banner("BAGIAN VI: LEMBAR VERIFIKASI & PENILAIAN RISIKO INTERNAL (Diisi oleh Pengadaan & FKAP)"))
    story.append(Spacer(1, 5))

    story.append(Paragraph("1. Hasil Verifikasi Mandiri (Background Check Internal)", st_sub_sec))
    b6_1 = [
        [
            Paragraph("<b>No</b>", st_tbl_hdr_c),
            Paragraph("<b>Aspek Pemeriksaan</b>", st_tbl_hdr),
            Paragraph("<b>Hasil Verifikasi</b>", st_tbl_hdr),
            Paragraph("<b>Sumber / Bukti Pengecekan</b>", st_tbl_hdr),
        ],
        [Paragraph("1", st_cell_c), Paragraph("Keabsahan legalitas & kesesuaian KBLI", st_cell), Paragraph(f"{CB} Sesuai &nbsp;&nbsp; {CB} Tidak Sesuai", st_cell), Paragraph("AHU Online / OSS", st_cell)],
        [Paragraph("2", st_cell_c), Paragraph("Penelusuran media & rekam jejak hukum", st_cell), Paragraph(f"{CB} Bersih &nbsp;&nbsp; {CB} Ada Temuan", st_cell), Paragraph("Media / Direktori Putusan MA", st_cell)],
        [Paragraph("3", st_cell_c), Paragraph("Pengecekan Daftar Hitam (Blacklist)", st_cell), Paragraph(f"{CB} Tidak Terdaftar &nbsp;&nbsp; {CB} Terdaftar", st_cell), Paragraph("Portal INAPROC / LKPP", st_cell)],
        [Paragraph("4", st_cell_c), Paragraph("Kewajaran harga & kapasitas teknis", st_cell), Paragraph(f"{CB} Wajar &nbsp;&nbsp; {CB} Tidak Wajar", st_cell), Paragraph("HPS / Evaluasi Teknis User", st_cell)],
        [Paragraph("5", st_cell_c), Paragraph("Potensi Benturan Kepentingan (COI)", st_cell), Paragraph(f"{CB} Tidak Ada &nbsp;&nbsp; {CB} Ada (Jelaskan)", st_cell), Paragraph("Database Karyawan / Deklarasi", st_cell)],
    ]
    t_b6_1 = Table(b6_1, colWidths=[26, 182, 158, 127.5])
    t_b6_1.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_NAVY_HDR),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_b6_1)
    story.append(Spacer(1, 6))

    story.append(Paragraph("2. Penetapan Tingkat Risiko & Rekomendasi Keputusan", st_sub_sec))
    b6_2 = [
        [
            Paragraph("Klasifikasi Risiko Penyuapan", st_tbl_lbl),
            Paragraph(f"<b>{CB} RENDAH &nbsp;&nbsp;&nbsp;&nbsp; {CB} SEDANG &nbsp;&nbsp;&nbsp;&nbsp; {CB} TINGGI</b>", st_cell),
        ],
        [
            Paragraph("Rekomendasi Keputusan", st_tbl_lbl),
            Paragraph(
                f"<b>{CB} DISETUJUI</b> (Memenuhi seluruh kriteria integritas & kelayakan)<br/>"
                f"<b>{CB} DISETUJUI DENGAN SYARAT / MITIGASI TAMBAHAN</b><br/>"
                f"Uraian Mitigasi: ……………………………………………………………………………………………<br/>"
                f"<b>{CB} DITOLAK</b> (Alasan: ………………………………………………………………………………)",
                st_cell,
            ),
        ],
    ]
    t_b6_2 = Table(b6_2, colWidths=[148, 345.5])
    t_b6_2.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (0, -1), C_SLATE_LBL),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_b6_2)
    story.append(Spacer(1, 6))

    story.append(Paragraph("3. Pengesahan Internal", st_sub_sec))
    b6_3 = [
        [
            Paragraph("<b>Diperiksa oleh<br/>(Fungsi Pengadaan / User)</b>", st_tbl_hdr_c),
            Paragraph("<b>Direviu oleh<br/>(Fungsi Kepatuhan Anti<br/>Penyuapan)</b>", st_tbl_hdr_c),
            Paragraph("<b>Disetujui oleh<br/>(Manajemen Puncak / Pejabat<br/>Berwenang)</b>", st_tbl_hdr_c),
        ],
        [
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
            Paragraph("[Tanda Tangan & Tanggal]", st_sign_muted),
        ],
        [
            Paragraph("<b>Nama:</b> ……………………………<br/><b>Jabatan:</b> Fungsi Pengadaan", st_cell),
            Paragraph(f"<b>Nama:</b> {ketua_fkap}<br/><b>Jabatan:</b> Ketua FKAP", st_cell),
            Paragraph(f"<b>Nama:</b> {direktur}<br/><b>Jabatan:</b> Direktur", st_cell),
        ],
    ]
    t_b6_3 = Table(b6_3, colWidths=[164.5, 164.5, 164.5], rowHeights=[38, 44, 30])
    t_b6_3.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (-1, 0), C_SLATE_LBL),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_b6_3)

    # --------------------------------------------------------------------------
    # LAMPIRAN 1 (HALAMAN TERAKHIR — PAS 1 HALAMAN PENUH & RAPI)
    # --------------------------------------------------------------------------
    story.append(PageBreak())
    story.append(Paragraph(f"LAMPIRAN 1 — FORMULIR UJI KELAYAKAN REKAN BISNIS ({doc_no})", st_l1_tag))
    story.append(Paragraph("PAKTA INTEGRITAS ANTI PENYUAPAN REKAN BISNIS", st_l1_title))
    story.append(Paragraph(f"Komitmen Kepatuhan Sistem Manajemen Anti Penyuapan (SNI ISO 37001:2016) — {nama_pt}", st_l1_sub))

    story.append(Paragraph("Saya yang bertanda tangan di bawah ini, bertindak untuk dan atas nama rekan bisnis:", st_l1_body))
    l1_rb_id = [
        [Paragraph("Nama Lengkap Penandatangan", st_tbl_lbl), Paragraph("", st_cell)],
        [Paragraph("Jabatan", st_tbl_lbl), Paragraph("", st_cell)],
        [Paragraph("Nomor KTP / Paspor", st_tbl_lbl), Paragraph("", st_cell)],
        [Paragraph("Nama Perusahaan / Badan Usaha", st_tbl_lbl), Paragraph("", st_cell)],
        [Paragraph("Alamat Perusahaan", st_tbl_lbl), Paragraph("", st_cell)],
        [Paragraph("Nomor Telepon / Email", st_tbl_lbl), Paragraph("", st_cell)],
    ]
    t_l1_rb_id = Table(l1_rb_id, colWidths=[176, 317.5], rowHeights=[19, 19, 19, 19, 19, 19])
    t_l1_rb_id.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("BACKGROUND", (0, 0), (0, -1), C_BOX_BG),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(t_l1_rb_id)
    story.append(Spacer(1, 5))

    story.append(Paragraph(
        f"Dalam rangka mengikuti proses seleksi/pengadaan serta melaksanakan hubungan kerja sama bisnis "
        f"dengan <b>{nama_pt}</b>, dengan ini menyatakan komitmen dan berjanji secara sungguh-sungguh hal-hal sebagai berikut:",
        st_l1_body,
    ))

    komitmen_rb = [
        ("1. Larangan Penyuapan dan Korupsi:", f"Tidak akan melakukan, menawarkan, menjanjikan, memberikan, meminta, atau menerima suap, uang pelicin (<i>facilitation payment</i>), gratifikasi ilegal, komisi tersembunyi (<i>kickback</i>), maupun bentuk imbalan tidak sah lainnya baik secara langsung maupun melalui pihak ketiga kepada/dari personil <b>{nama_pt}</b>, pejabat publik, atau pihak lain yang berkaitan dengan hubungan bisnis ini."),
        ("2. Kepatuhan Hukum dan Kebijakan SMAP:", f"Mematuhi seluruh peraturan perundang-undangan tindak pidana korupsi dan anti penyuapan yang berlaku di Republik Indonesia serta mematuhi Kebijakan Sistem Manajemen Anti Penyuapan (SMAP) SNI ISO 37001:2016 yang diterapkan oleh <b>{nama_pt}</b>."),
        ("3. Transparansi dan Benturan Kepentingan:", "Menyampaikan informasi yang benar, akurat, dan transparan selama proses uji kelayakan maupun pelaksanaan kontrak, serta segera mengungkapkan secara tertulis apabila terdapat potensi maupun kondisi nyata benturan kepentingan (<i>conflict of interest</i>)."),
        ("4. Pengendalian Pihak Ketiga / Subkontraktor:", "Memastikan bahwa seluruh karyawan, agen, konsultan, maupun subkontraktor yang dilibatkan dalam pelaksanaan pekerjaan mematuhi prinsip anti penyuapan yang setara dengan Pakta Integritas ini."),
        ("5. Kewajiban Pelaporan (Whistleblowing):", f"Segera melaporkan kepada Fungsi Kepatuhan Anti Penyuapan (FKAP) atau melalui saluran pelaporan pelanggaran (<i>Whistleblowing System</i>) <b>{nama_pt}</b> apabila mengetahui adanya permintaan suap, pemerasan, atau indikasi pelanggaran SMAP oleh personil internal maupun pihak eksternal."),
        ("6. Hak Audit dan Investigasi:", f"Memberikan akses dan kerja sama penuh kepada <b>{nama_pt}</b> atau auditor independen yang ditunjuk untuk melakukan pemeriksaan, verifikasi dokumen, atau audit kepatuhan apabila terdapat indikasi pelanggaran terhadap komitmen anti penyuapan."),
        ("7. Konsekuensi Hukum dan Sanksi:", "Apabila di kemudian hari terbukti melanggar salah satu atau seluruh pernyataan dalam Pakta Integritas ini, kami bersedia menerima sanksi berupa pembatalan keikutsertaan pengadaan, pemutusan kontrak secara sepihak tanpa tuntutan ganti rugi dalam bentuk apa pun, pencantuman dalam Daftar Hitam (<i>Blacklist</i>), serta diproses secara hukum sesuai ketentuan yang berlaku."),
    ]
    for p_head, p_body in komitmen_rb:
        story.append(Paragraph(f"<b>{p_head}</b> {p_body}", st_l1_item))

    story.append(Spacer(1, 3))
    story.append(Paragraph(
        "Demikian Pakta Integritas ini dibuat dan ditandatangani dengan penuh kesadaran dan tanggung jawab tanpa paksaan dari pihak mana pun untuk dipergunakan sebagaimana mestinya.",
        st_l1_body,
    ))
    story.append(Spacer(1, 5))

    sig_l1_rb = Table(
        [
            [Paragraph(f"<b>{kota}, {tgl_sah}</b>", ParagraphStyle("RB1", fontName="Helvetica-Bold", fontSize=8.8, alignment=TA_CENTER, textColor=C_NAVY))],
            [Paragraph("<b>Yang Membuat Pernyataan,</b>", ParagraphStyle("RB2", fontName="Helvetica-Bold", fontSize=8.8, alignment=TA_CENTER, textColor=C_NAVY))],
            [Paragraph("[Tanda Tangan, Stempel Perusahaan, & Meterai Rp10.000]", st_sign_muted)],
            [Paragraph("<b>Nama Lengkap:</b> …………………………………………………<br/><b>Jabatan:</b> …………………………………………………………<br/><b>Perusahaan:</b> ……………………………………………………", st_cell)],
        ],
        colWidths=[280],
        rowHeights=[16, 16, 44, 40],
    )
    sig_l1_rb.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.65, C_BORDER),
        ("LINEBELOW", (0, 1), (0, 1), 0.5, colors.HexColor("#CBD5E1")),
        ("LINEABOVE", (0, 3), (0, 3), 0.5, colors.HexColor("#CBD5E1")),
        ("BACKGROUND", (0, 0), (0, 1), C_SLATE_LBL),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
    ]))
    t_l1_rb_wrap = Table([["", sig_l1_rb]], colWidths=[213.5, 280])
    t_l1_rb_wrap.setStyle(TableStyle([
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
    ]))
    story.append(t_l1_rb_wrap)

    doc.build(
        story,
        canvasmaker=lambda *args, **kwargs: NumberedFooterCanvas(
            *args,
            footer_left_text="Sistem Manajemen Anti Penyuapan (SNI ISO 37001:2016) — Formulir Uji Kelayakan & Pakta Integritas",
            **kwargs,
        ),
    )
    buf.seek(0)
    return buf.getvalue()