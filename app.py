code_content = '''from datetime import date, datetime
from io import BytesIO
from pathlib import Path
import re
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="AWAS PEDAS — Pendampingan & Monitoring",
    page_icon="🔥",
    layout="centered",
)

APP_DIR = Path(__file__).parent
AUTOSAVE_DIR = APP_DIR / "data"
REGISTERED_FILE = APP_DIR / "pengawas_terdaftar.xlsx"
REGISTERED_SHEET = "Pengawas"

MASTER_EXCEL_CANDIDATES = [
    APP_DIR / "AWAS PEDAS_2026.xlsx",
    AUTOSAVE_DIR / "AWAS PEDAS_2026.xlsx",
]

DEFAULT_REGISTERED_ROWS = [
    {
        "email": "yusbuset11@gmail.com",
        "nama": "Yustinus Budi Setyanta, S.Pd., M.Pd.",
        "nip": "",
    },
]

MANUAL_OPTION = "-- Input Manual --"
ALL_MONTHS_OPTION = "Semua Bulan"

BULAN_INDO = {
    1: "Januari",
    2: "Februari",
    3: "Maret",
    4: "April",
    5: "Mei",
    6: "Juni",
    7: "Juli",
    8: "Agustus",
    9: "September",
    10: "Oktober",
    11: "November",
    12: "Desember",
}

COLUMNS = [
    "Tanggal",
    "Nama Pengawas",
    "NIP",
    "Nama Sekolah",
    "Jenis Kegiatan",
    "Uraian Kegiatan",
    "Skor",
    "Predikat",
    "Temuan",
    "Rekomendasi / Tindak Lanjut",
    "Rincian Instrumen",
]

LEGACY_COLUMNS = [
    "Tanggal",
    "Nama Pengawas",
    "NIP",
    "Nama Sekolah",
    "Jenis Kegiatan",
    "Uraian Kegiatan",
    "Skor",
    "Predikat",
    "Temuan",
    "Rekomendasi / Tindak Lanjut",
]

MASTER_KEGIATAN = [
    (
        "Persiapan Praktik Kinerja",
        "Berdiskusi dengan KS terkait pengelolaan kinerja KS",
    ),
    (
        "Observasi Praktik Kinerja",
        "Melakukan observasi praktik kinerja KS di satpen",
    ),
    (
        "Tindak Lanjut Praktik Kinerja",
        "Pelaksanaan Praktik Kinerja: Tindak Lanjut.",
    ),
    (
        "Diskusi Rapor Pendidikan, Penyusunan RKJM, RKT, dan RKAS",
        "Melakukan diskusi dan pendampingan kepada kepala sekolah serta tim pengembang sekolah dalam menganalisis Rapor Pendidikan, menetapkan program prioritas, serta menyusun RKJM, RKT, dan RKAS.",
    ),
    (
        "Pelaksanaan Metode Pendampingan",
        "Memberikan dukungan pelaksanaan program kerja sekolah, termasuk memfasilitasi penyelesaian hambatan program, dengan mengaplikasikan metode pendampingan",
    ),
    (
        "Unjuk Kerja Kepala Sekolah",
        "Mendampingi kepala sekolah melakukan unjuk kerja yang telah dirumuskan dalam RKAS",
    ),
    (
        "Supervisi Akademik",
        "Memeriksa perangkat pembelajaran (RPP/Modul Ajar, Silabus, Prota/Prosem), melakukan observasi kelas, serta membimbing guru dalam asesmen dan pengembangan profesionalisme.",
    ),
    (
        "Supervisi Akademik (Pelaksanaan Pembelajaran)",
        "Melakukan observasi kelas untuk menilai metode, media, dan interaksi pembelajaran.",
    ),
    (
        "Supervisi Manajerial (KSP)",
        "Mendampingi sekolah dalam menyusun Kurikulum Satuan Pendidikan",
    ),
    (
        "Monev TKA",
        "Monitoring dan evaluasi untuk memastikan pelaksanaan TKA berjalan sesuai standar, objektif, dan lancar. Monev bertujuan mengidentifikasi capaian, mengatasi kendala lapangan, serta memastikan kualitas asesmen",
    ),
    (
        "Monev PSAJ",
        "Monitoring dan evaluasi untuk memastikan pelaksanaan ujian akhir sekolah berjalan sesuai prosedur, jujur, dan berstandar. Monev mencakup pengecekan administrasi, kesiapan teknis, dan kepatuhan POS (Prosedur Operasional Standar)",
    ),
    (
        "Monev UKK",
        "Monitoring dan evaluasi pelaksanaan Uji Kompetensi Keahlian di SMK untuk memastikan kesesuaian dengan standar kompetensi, kelengkapan administrasi, serta kesiapan sarana-prasarana.",
    ),
    (
        "Monev MPLS",
        "Monitoring dan evaluasi untuk memastikan bahwa Masa Pengenalan Lingkungan Sekolah (MPLS) berjalan sesuai peraturan, edukatif, kreatif, dan menyenangkan",
    ),
    (
        "Monev SPMB",
        "Monitoring dan evaluasi terhadap pelaksanaan penerimaan murid baru untuk memastikan bahwa proses SPMB di satuan pendidikan berjalan sesuai aturan, objektif, transparan, dan efisien.",
    ),
    (
        "Monev Pengendalian Gadget",
        "Melakukan monitoring pengendalian gadget di satuan pendidikan",
    ),
    (
        "Verifikasi Kelulusan",
        "Melakukan verifikasi data kelulusan peserta didik berdasarkan data pada dapodik",
    ),
    (
        "Monitoring Kelulusan",
        "Melakukan monitoring kelulusan peserta didik sesuai arahan dari Dinas Pendidikan Provinsi Jawa Timur",
    ),
]

INSTRUMEN_KEGIATAN: dict[str, list[tuple[str, str]]] = {
    "Persiapan Praktik Kinerja": [
        ("Pemahaman alur pengelolaan kinerja KS", "KS memahami tahapan perencanaan, pelaksanaan, pemantauan, dan evaluasi kinerja."),
        ("Penyelarasan sasaran dengan mutu sekolah", "Target kinerja KS selaras dengan prioritas peningkatan mutu satuan pendidikan."),
        ("Kesiapan RHK dan bukti dukung awal", "Rencana Hasil Kerja (RHK) terukur dan rencana pengumpulan bukti dukung jelas."),
        ("Kualitas diskusi dan komitmen KS", "Dialog berlangsung terbuka dan menghasilkan komitmen tindak lanjut yang nyata."),
    ],
    "Observasi Praktik Kinerja": [
        ("Kesesuaian jadwal dan instrumen observasi", "Observasi dilaksanakan sesuai kesepakatan dengan rubrik/catatan yang terstruktur."),
        ("Kepemimpinan pembelajaran KS", "KS menunjukkan peran aktif membina iklim belajar dan budaya refleksi guru."),
        ("Pengelolaan sumber daya & iklim satuan pendidikan", "Lingkungan sekolah kondusif, aman, dan mendukung layanan murid."),
        ("Objektivitas catatan bukti observasi", "Temuan dicatat berbasis fakta lapangan dan dilengkapi catatan umpan balik."),
    ],
    "Tindak Lanjut Praktik Kinerja": [
        ("Analisis hasil observasi & evaluasi", "KS mengkaji kekuatan serta area pengembangan berdasarkan hasil observasi."),
        ("Ketepatan rencana perbaikan (RTL)", "Langkah tindak lanjut spesifik, realistis, berbatas waktu, dan ada penanggung jawab."),
        ("Penguatan kapasitas GTK", "Tindak lanjut mendorong pengembangan kompetensi guru/tendik terkait."),
        ("Dokumentasi & pemantauan awal", "Progres pelaksanaan tindak lanjut mulai berjalan dan terdokumentasi."),
    ],
    "Diskusi Rapor Pendidikan, Penyusunan RKJM, RKT, dan RKAS": [
        ("Analisis data Rapor Pendidikan", "Identifikasi masalah dan akar masalah merujuk pada indikator Rapor Pendidikan."),
        ("Penetapan program prioritas", "Program pembenahan tepat sasaran sesuai kebutuhan riil satuan pendidikan."),
        ("Konsistensi RKJM, RKT, dan RKAS", "Rumusan program, target, jadwal, dan alokasi anggaran saling sinkron."),
        ("Keterlibatan Tim Pengembang Sekolah (TPS)", "Penyusunan melibatkan KS, guru, komite, dan pemangku kepentingan secara partisipatif."),
    ],
    "Pelaksanaan Metode Pendampingan": [
        ("Ketepatan metode pendampingan", "Metode (coaching, mentoring, fasilitasi, atau konsultasi) sesuai konteks masalah."),
        ("Identifikasi hambatan pelaksanaan", "Kendala teknis, SDM, maupun administrasi terpetakan secara akurat."),
        ("Kualitas fasilitasi pemecahan masalah", "Pendampingan menghasilkan alternatif solusi yang aplikatif bagi sekolah."),
        ("Kemandirian & tindak lanjut sekolah", "Tim sekolah mampu melanjutkan eksekusi program setelah sesi pendampingan."),
    ],
    "Unjuk Kerja Kepala Sekolah": [
        ("Keterkaitan dengan RKAS", "Unjuk kerja mencerminkan program/target yang telah dirumuskan dalam RKAS."),
        ("Kualitas presentasi & penguasaan substansi", "KS memaparkan capaian, strategi, dan inovasi secara runtut dan berbasis data."),
        ("Dampak pada warga & layanan sekolah", "Hasil unjuk kerja terukur dan memberi manfaat nyata bagi peserta didik."),
        ("Respons terhadap umpan balik", "KS mampu menjawab klarifikasi dan merumuskan penguatan lanjutan."),
    ],
    "Supervisi Akademik": [
        ("Kelengkapan perangkat pembelajaran", "Modul ajar/RPP, ATP, silabus, dan prota/prosem tersedia serta relevan."),
        ("Kualitas observasi kelas", "Pelaksanaan pembelajaran mencerminkan interaksi aktif, diferensiasi, dan media tepat."),
        ("Ketepatan asesmen pembelajaran", "Instrumen formatif/sumatif selaras dengan tujuan pembelajaran dan CP."),
        ("Pembinaan & refleksi profesional guru", "Ada diskusi umpan balik konstruktif serta rencana pengembangan guru."),
    ],
    "Supervisi Akademik (Pelaksanaan Pembelajaran)": [
        ("Pembukaan & apersepsi", "Guru mengaitkan tujuan belajar, konteks dunia kerja/SMK, dan kesiapan murid."),
        ("Ketepatan metode & media ajar", "Strategi dan media mendukung keterlibatan aktif seluruh peserta didik."),
        ("Pengelolaan kelas & komunikasi", "Suasana kelas kondusif, inklusif, dan manajemen waktu efektif."),
        ("Penutup & asesmen ketercapaian", "Ada simpulan bersama, cek pemahaman, dan tindak lanjut pembelajaran."),
    ],
    "Supervisi Manajerial (KSP)": [
        ("Kesesuaian struktur & kerangka KSP", "Dokumen KSP memuat analisis karakteristik, visi-misi, tujuan, dan pengorganisasian."),
        ("Integrasi kurikulum & kebutuhan DUDIKA", "Konten/konsentrasi keahlian selaras dengan capaian dan kebutuhan industri (SMK)."),
        ("Rencana pembelajaran & asesmen KSP", "Pengaturan beban belajar, P5/kokurikuler, dan kalender pendidikan konsisten."),
        ("Mekanisme evaluasi & revisi KSP", "Tersedia jadwal peninjauan berkala dan pelibatan pemangku kepentingan."),
    ],
    "Monev TKA": [
        ("Kesiapan administrasi & POS", "SK kepanitiaan, tata tertib, daftar peserta, dan berita acara lengkap."),
        ("Kesiapan sarana, ruang & teknis", "Perangkat, jaringan, daya cadangan, dan simulasi berjalan baik."),
        ("Pelaksanaan & integritas asesmen", "Pengawasan tertib, objektif, dan bebas pelanggaran prosedur."),
        ("Pelaporan & penanganan kendala", "Log kendala tercatat dan ditindaklanjuti sesuai alur pelaporan."),
    ],
    "Monev PSAJ": [
        ("Kepatuhan terhadap POS & regulasi", "Pelaksanaan ujian akhir sesuai ketentuan POS dan jadwal resmi."),
        ("Kualitas naskah & administrasi ujian", "Kelengkapan soal, kisi-kisi, kartu peserta, dan arsip terkelola aman."),
        ("Kesiapan teknis & keamanan ruang", "Ruang ujian, pengawas ruang, dan sistem pendukung siap pakai."),
        ("Evaluasi & dokumentasi hasil", "Rekap kehadiran, berita acara, dan rencana pengolahan nilai tertib."),
    ],
    "Monev UKK": [
        ("Kesesuaian skema & standar kompetensi", "Materi uji selaras dengan konsentrasi keahlian dan standar industri/BNSP."),
        ("Kesiapan bengkel, alat & bahan", "Sarana praktik, BHP, dan K3 memadai untuk seluruh asesor/asesi."),
        ("Keterlibatan penguji eksternal / DUDIKA", "Penilaian melibatkan mitra industri atau asesor kompeten sesuai ketentuan."),
        ("Administrasi & tindak lanjut kelulusan", "Portofolio, nilai praktik, dan rekap sertifikasi terdokumentasi rapi."),
    ],
    "Monev MPLS": [
        ("Kepatuhan regulasi & larangan perpeloncoan", "Seluruh rangkaian kegiatan bebas kekerasan, perundungan, dan pungutan tidak sah."),
        ("Muatan edukatif & pengenalan lingkungan", "Materi mengenalkan profil sekolah, budaya, tata tertib, dan tata kelola belajar."),
        ("Kreativitas & kenyamanan peserta didik baru", "Aktivitas ramah anak/remaja, inklusif, dan membangun adaptasi positif."),
        ("Dokumentasi & evaluasi panitia", "Jadwal, absensi, dan evaluasi harian MPLS tersusun lengkap."),
    ],
    "Monev SPMB": [
        ("Keterbukaan informasi & sosialisasi", "Jalur, syarat, jadwal, dan kuota diinformasikan jelas serta mudah diakses."),
        ("Kepatuhan prosedur & objektivitas seleksi", "Verifikasi berkas dan penetapan hasil sesuai aturan serta bebas manipulasi."),
        ("Layanan & sarana pendaftaran", "Alur pendaftaran (daring/luring) tertib dan petugas membantu secara responsif."),
        ("Pelaporan & arsip pertanggungjawaban", "Rekap pendaftar, daftar ulang, dan berita acara terarsip akuntabel."),
    ],
    "Monev Pengendalian Gadget": [
        ("Keberadaan kebijakan / tata tertib", "Aturan penggunaan gawai di sekolah jelas dan disosialisasikan ke murid & ortu."),
        ("Mekanisme pengendalian di kelas", "Pengaturan penyimpanan/penggunaan gawai mendukung fokus belajar."),
        ("Pemanfaatan edukatif yang terkontrol", "Penggunaan gawai untuk pembelajaran terarah dan diawasi guru."),
        ("Penanganan pelanggaran & pembinaan", "Sanksi/pembinaan bersifat edukatif serta melibatkan BK/orang tua."),
    ],
    "Verifikasi Kelulusan": [
        ("Akurasi data Dapodik peserta didik", "Identitas, rombel, dan status akhir murid sinkron dengan Dapodik."),
        ("Kelengkapan syarat kelulusan", "Data penyelesaian program, nilai, dan kehadiran memenuhi kriteria."),
        ("Validasi dokumen pendukung", "Berita acara rapat dewan guru dan bukti kelulusan dapat diverifikasi."),
        ("Ketepatan waktu & berita acara verifikasi", "Proses verifikasi tuntas tepat jadwal dengan catatan revisi jelas."),
    ],
    "Monitoring Kelulusan": [
        ("Kepatuhan arahan Dinas Pendidikan", "Pengumuman dan tahapan kelulusan mengikuti edaran/arahan Provinsi Jawa Timur."),
        ("Pengendalian ketertiban pasca-kelulusan", "Ada langkah pencegahan konvoi, vandalisme, atau euforia berlebihan."),
        ("Kesiapan layanan administrasi alumni", "Kebutuhan surat keterangan lulus, legalisir, dan data tracer terfasilitasi."),
        ("Pelaporan akhir monitoring", "Laporan rekap kelulusan terkirim tepat waktu dan terdokumentasi."),
    ],
}

DEFAULT_INSTRUMEN: list[tuple[str, str]] = [
    ("Kesesuaian perencanaan & dasar kegiatan", "Ada rencana kerja, sasaran, dan acuan regulasi yang jelas."),
    ("Keterlibatan warga sekolah", "KS, guru, dan tim terkait berpartisipasi aktif sesuai peran."),
    ("Kualitas pelaksanaan & bukti dukung", "Kegiatan berjalan tertib dan didukung dokumen/fakta lapangan."),
    ("Rencana tindak lanjut", "Ada langkah perbaikan terukur, berbatas waktu, dan terdokumentasi."),
]


def format_skor(val: float) -> int | float:
    if float(val).is_integer():
        return int(val)
    return round(float(val), 2)


def get_predikat(skor: float) -> str:
    if skor >= 85:
        return "Sangat Baik"
    if skor >= 75:
        return "Baik"
    if skor >= 60:
        return "Cukup"
    return "Kurang"


def clean_str(val: object) -> str:
    if val is None or pd.isna(val):
        return ""
    text = str(val).strip()
    if text.lower() in ("nan", "none"):
        return ""
    if text.endswith(".0"):
        text = text[:-2]
    return text


def load_master_kegiatan() -> tuple[list[tuple[str, str]], str]:
    for path_cand in MASTER_EXCEL_CANDIDATES:
        if path_cand.exists():
            try:
                xls = pd.ExcelFile(path_cand)
                sheet_name = "Sheet1" if "Sheet1" in xls.sheet_names else xls.sheet_names[0]
                df_m = pd.read_excel(path_cand, sheet_name=sheet_name, dtype=str).fillna("")
                if len(df_m.columns) >= 2:
                    col_jenis = df_m.columns[0]
                    col_uraian = df_m.columns[1]
                    pairs: list[tuple[str, str]] = []
                    last_jenis = ""
                    for _, r in df_m.iterrows():
                        j_val = clean_str(r.get(col_jenis, ""))
                        u_val = clean_str(r.get(col_uraian, ""))
                        if j_val:
                            last_jenis = j_val
                        if last_jenis and u_val:
                            pairs.append((last_jenis, u_val))
                        elif j_val and not u_val:
                            pairs.append((j_val, ""))
                    if pairs:
                        return pairs, f"Sumber: {path_cand.name} ({sheet_name})"
            except Exception:
                pass
    return MASTER_KEGIATAN, "Sumber: Daftar Bawaan Aplikasi"


def is_valid_email(email: str) -> bool:
    return bool(re.match(r"^[^@\\s]+@[^@\\s]+\\.[^@\\s]+$", email.strip()))


def ensure_registered_file() -> None:
    APP_DIR.mkdir(parents=True, exist_ok=True)
    if not REGISTERED_FILE.exists():
        df_init = pd.DataFrame(DEFAULT_REGISTERED_ROWS, columns=["email", "nama", "nip"])
        with pd.ExcelWriter(REGISTERED_FILE, engine="openpyxl") as writer:
            df_init.to_excel(writer, index=False, sheet_name=REGISTERED_SHEET)
            ws = writer.sheets[REGISTERED_SHEET]
            header_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
            thin_side = Side(style="thin", color="CBD5E1")
            border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
            for c_idx in range(1, 4):
                cell = ws.cell(row=1, column=c_idx)
                cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
            for r_idx in range(2, ws.max_row + 1):
                for c_idx in range(1, 4):
                    cell = ws.cell(row=r_idx, column=c_idx)
                    cell.font = Font(name="Calibri", size=10, color="0F172A")
                    cell.border = border
            ws.column_dimensions["A"].width = 32
            ws.column_dimensions["B"].width = 38
            ws.column_dimensions["C"].width = 24


def load_registered_pengawas() -> dict[str, dict[str, str]]:
    ensure_registered_file()
    result: dict[str, dict[str, str]] = {}
    try:
        xls = pd.ExcelFile(REGISTERED_FILE)
        target_sheet = REGISTERED_SHEET if REGISTERED_SHEET in xls.sheet_names else xls.sheet_names[0]
        df_reg = pd.read_excel(REGISTERED_FILE, sheet_name=target_sheet, dtype=str).fillna("")
        df_reg.columns = [clean_str(c).lower() for c in df_reg.columns]
        if "email" not in df_reg.columns:
            return result
        for _, r in df_reg.iterrows():
            em = clean_str(r.get("email", "")).lower()
            if em and is_valid_email(em):
                result[em] = {
                    "nama": clean_str(r.get("nama", "")),
                    "nip": clean_str(r.get("nip", "")),
                }
    except Exception:
        pass
    return result


def is_registered_email(email: str, registered_map: dict[str, dict[str, str]]) -> bool:
    return email.strip().lower() in registered_map


def email_to_slug(email: str) -> str:
    cleaned = re.sub(r"[^a-z0-9]+", "_", email.strip().lower()).strip("_")
    return cleaned or "default_user"


def get_user_autosave_file(email: str) -> Path:
    return AUTOSAVE_DIR / f"awas_pedas_{email_to_slug(email)}.csv"


def parse_date_safe(val: object) -> date:
    if isinstance(val, date) and not isinstance(val, datetime):
        return val
    if isinstance(val, datetime):
        return val.date()
    s = clean_str(val)
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return date.today()


def format_tanggal_indo(val: object) -> str:
    dt = parse_date_safe(val)
    return f"{dt.day} {BULAN_INDO[dt.month]} {dt.year}"


def get_bulan_key_label(val: object) -> tuple[str, str]:
    dt = parse_date_safe(val)
    key = f"{dt.year:04d}-{dt.month:02d}"
    label = f"{BULAN_INDO[dt.month]} {dt.year}"
    return key, label


def sanitize_filename_part(text: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", text.strip())
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    return cleaned[:40]


def _parse_rincian_instrumen(rincian_text: str) -> list[tuple[str, str]]:
    parts = [p.strip() for p in clean_str(rincian_text).split(";") if p.strip()]
    parsed: list[tuple[str, str]] = []
    for p in parts:
        if ":" in p:
            indikator, nilai = p.rsplit(":", 1)
            parsed.append((indikator.strip(), nilai.strip()))
        else:
            parsed.append((p, "-"))
    return parsed


def save_user_autosave(email: str, records: list[dict]) -> None:
    AUTOSAVE_DIR.mkdir(parents=True, exist_ok=True)
    target = get_user_autosave_file(email)
    if records:
        df_save = pd.DataFrame(records)
        for col in COLUMNS:
            if col not in df_save.columns:
                df_save[col] = ""
        df_save[COLUMNS].to_csv(target, index=False, encoding="utf-8-sig")
    elif target.exists():
        target.unlink()


def load_user_autosave(email: str) -> list[dict]:
    target = get_user_autosave_file(email)
    if not target.exists():
        return []
    try:
        df_load = pd.read_csv(target, dtype=str, encoding="utf-8-sig").fillna("")
        rows: list[dict] = []
        for _, r in df_load.iterrows():
            skor_num = pd.to_numeric(r.get("Skor", 0), errors="coerce")
            skor_val = format_skor(float(skor_num)) if pd.notna(skor_num) else 0
            pred_val = clean_str(r.get("Predikat", "")) or get_predikat(float(skor_val))
            tgl_bersih = parse_date_safe(r.get("Tanggal", "")).strftime("%Y-%m-%d")
            rows.append(
                {
                    "Tanggal": tgl_bersih,
                    "Nama Pengawas": clean_str(r.get("Nama Pengawas", "")),
                    "NIP": clean_str(r.get("NIP", "")),
                    "Nama Sekolah": clean_str(r.get("Nama Sekolah", "")),
                    "Jenis Kegiatan": clean_str(r.get("Jenis Kegiatan", "")),
                    "Uraian Kegiatan": clean_str(r.get("Uraian Kegiatan", "")),
                    "Skor": skor_val,
                    "Predikat": pred_val,
                    "Temuan": clean_str(r.get("Temuan", "")),
                    "Rekomendasi / Tindak Lanjut": clean_str(r.get("Rekomendasi / Tindak Lanjut", "")),
                    "Rincian Instrumen": clean_str(r.get("Rincian Instrumen", "")),
                }
            )
        return rows
    except Exception:
        return []


def to_excel_bytes(df: pd.DataFrame, periode_label: str = ALL_MONTHS_OPTION) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export = df.copy()
        df_export.insert(0, "No", range(1, len(df_export) + 1))
        df_export.to_excel(writer, index=False, sheet_name="Data AWAS PEDAS", startrow=5)
        ws = writer.sheets["Data AWAS PEDAS"]

        total_cols = len(df_export.columns)
        last_col_letter = get_column_letter(total_cols)

        navy_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
        sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        zebra_fill = PatternFill(start_color="F7F9FC", end_color="F7F9FC", fill_type="solid")
        white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

        predikat_fills = {
            "Sangat Baik": PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
            "Baik": PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid"),
            "Cukup": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
            "Kurang": PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"),
        }

        thin_side = Side(style="thin", color="CBD5E1")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        ws.merge_cells(f"A1:{last_col_letter}1")
        ws["A1"] = "AWAS PEDAS — DATA PENDAMPINGAN & MONITORING SATUAN PENDIDIKAN"
        ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        ws["A1"].fill = navy_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        pengawas_unik = list(
            dict.fromkeys([clean_str(p) for p in df["Nama Pengawas"] if clean_str(p)])
        )
        rata_skor = pd.to_numeric(df["Skor"], errors="coerce").mean()
        info_ringkas = (
            f"Bulan: {periode_label}   |   "
            f"Pengawas: {\x27, \x27.join(pengawas_unik) if pengawas_unik else \x27-\x27}   |   "
            f"Tanggal Unduh: {format_tanggal_indo(date.today())}   |   "
            f"Jumlah Data: {len(df)}   |   "
            f"Rata-rata Skor: {rata_skor:.1f}"
        )
        ws.merge_cells(f"A2:{last_col_letter}2")
        ws["A2"] = info_ringkas
        ws["A2"].font = Font(name="Calibri", size=10, bold=True, color="1F3864")
        ws["A2"].fill = sub_fill
        ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 22

        header_row = 6
        ws.row_dimensions[header_row].height = 26
        for col_idx in range(1, total_cols + 1):
            cell = ws.cell(row=header_row, column=col_idx)
            cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            cell.fill = navy_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = cell_border

        predikat_col_idx = list(df_export.columns).index("Predikat") + 1
        skor_col_idx = list(df_export.columns).index("Skor") + 1
        tanggal_col_idx = list(df_export.columns).index("Tanggal") + 1
        nip_col_idx = list(df_export.columns).index("NIP") + 1

        for r_offset, row_cells in enumerate(
            ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, min_col=1, max_col=total_cols)
        ):
            row_fill = zebra_fill if r_offset % 2 == 1 else white_fill
            max_lines = 1
            for c_idx, cell in enumerate(row_cells, start=1):
                cell.font = Font(name="Calibri", size=10, color="0F172A")
                cell.border = cell_border
                cell.fill = row_fill

                if c_idx in (1, tanggal_col_idx, nip_col_idx, skor_col_idx, predikat_col_idx):
                    cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

                if c_idx == predikat_col_idx:
                    pred_val = str(cell.value)
                    if pred_val in predikat_fills:
                        cell.fill = predikat_fills[pred_val]
                        cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")

                text_val = str(cell.value or "")
                est_lines = max(1, (len(text_val) // 42) + text_val.count("\\n") + 1)
                max_lines = max(max_lines, est_lines)

            ws.row_dimensions[header_row + 1 + r_offset].height = max(22, min(max_lines * 15, 110))

        custom_widths = {
            "No": 6,
            "Tanggal": 13,
            "Nama Pengawas": 22,
            "NIP": 22,
            "Nama Sekolah": 24,
            "Jenis Kegiatan": 28,
            "Uraian Kegiatan": 42,
            "Skor": 10,
            "Predikat": 15,
            "Temuan": 36,
            "Rekomendasi / Tindak Lanjut": 38,
            "Rincian Instrumen": 46,
        }
        for col_idx, col_name in enumerate(df_export.columns, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = custom_widths.get(col_name, 20)

        ws.freeze_panes = f"A{header_row + 1}"
        ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{ws.max_row}"

    return output.getvalue()


def set_cell_shading(cell, hex_color: str) -> None:
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), hex_color)
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=80, bottom=80, left=110, right=110) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def to_word_sekolah_bytes(
    df_sekolah: pd.DataFrame, nama_sekolah: str, periode_label: str = ALL_MONTHS_OPTION
) -> bytes:
    """Membuat dokumen Word (.docx) khusus untuk satu sekolah dengan tabel instrumen penilaian."""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.85)
        section.right_margin = Inches(0.85)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(2)
    run_title = p_title.add_run("LAPORAN PENDAMPINGAN & MONITORING SATUAN PENDIDIKAN")
    run_title.bold = True
    run_title.font.size = Pt(14)
    run_title.font.color.rgb = RGBColor(31, 56, 100)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(12)
    run_sub = p_sub.add_run("AWAS PEDAS — Aplikasi Pengawas dalam Pendampingan Sekolah")
    run_sub.italic = True
    run_sub.font.size = Pt(10.5)
    run_sub.font.color.rgb = RGBColor(71, 85, 105)

    pengawas_unik = list(
        dict.fromkeys([clean_str(p) for p in df_sekolah["Nama Pengawas"] if clean_str(p)])
    )
    nip_unik = list(dict.fromkeys([clean_str(n) for n in df_sekolah["NIP"] if clean_str(n)]))
    tgl_kegiatan_list = [parse_date_safe(t) for t in df_sekolah["Tanggal"] if clean_str(t)]
    tgl_indo_unik = list(dict.fromkeys([format_tanggal_indo(d_item) for d_item in tgl_kegiatan_list]))
    rata_skor = pd.to_numeric(df_sekolah["Skor"], errors="coerce").mean()
    predikat_rata = get_predikat(float(rata_skor)) if pd.notna(rata_skor) else "-"

    identitas_rows = [
        ("Satuan Pendidikan", clean_str(nama_sekolah)),
        ("Nama Pengawas Sekolah", ", ".join(pengawas_unik) if pengawas_unik else "-"),
        ("NIP", ", ".join(nip_unik) if nip_unik else "-"),
        ("Bulan Kegiatan", periode_label),
        (
            "Tanggal Kegiatan",
            ", ".join(tgl_indo_unik) if tgl_indo_unik else format_tanggal_indo(date.today()),
        ),
        (
            "Capaian Skor",
            f"{rata_skor:.1f} ({predikat_rata})  —  {len(df_sekolah)} Kegiatan"
            if pd.notna(rata_skor)
            else f"{len(df_sekolah)} Kegiatan",
        ),
    ]

    id_table = doc.add_table(rows=len(identitas_rows), cols=2)
    id_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    id_table.style = "Table Grid"
    for idx, (label, val) in enumerate(identitas_rows):
        row = id_table.rows[idx]
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(2.25)
        c1.width = Inches(4.55)
        set_cell_shading(c0, "D9E1F2")
        set_cell_shading(c1, "F8FAFC")
        set_cell_margins(c0)
        set_cell_margins(c1)

        r0 = c0.paragraphs[0].add_run(label)
        r0.bold = True
        r0.font.size = Pt(10)
        r0.font.color.rgb = RGBColor(31, 56, 100)

        r1 = c1.paragraphs[0].add_run(str(val))
        r1.bold = False
        r1.font.size = Pt(10)

    p_sec = doc.add_paragraph()
    p_sec.paragraph_format.space_before = Pt(14)
    p_sec.paragraph_format.space_after = Pt(6)
    r_sec = p_sec.add_run("Rincian Pelaksanaan Kegiatan")
    r_sec.bold = True
    r_sec.font.size = Pt(12)
    r_sec.font.color.rgb = RGBColor(31, 56, 100)

    for _, row in df_sekolah.iterrows():
        tgl_keg_indo = format_tanggal_indo(row["Tanggal"])
        p_item = doc.add_paragraph()
        p_item.paragraph_format.space_before = Pt(8)
        p_item.paragraph_format.space_after = Pt(4)
        r_item = p_item.add_run(f"{clean_str(row[\x27Jenis Kegiatan\x27])} ({tgl_keg_indo})")
        r_item.bold = True
        r_item.font.size = Pt(10.5)
        r_item.font.color.rgb = RGBColor(31, 56, 100)

        temuan_val = clean_str(row["Temuan"]) or "-"
        rek_val = clean_str(row["Rekomendasi / Tindak Lanjut"]) or "-"
        rincian_ins = clean_str(row.get("Rincian Instrumen", ""))

        detail_pairs = [
            ("Uraian Kegiatan", clean_str(row["Uraian Kegiatan"]), True),
            ("Skor & Predikat", f"{row[\x27Skor\x27]} ({clean_str(row[\x27Predikat\x27])})", False),
            ("Temuan", temuan_val, True),
            ("Rekomendasi / Tindak Lanjut", rek_val, True),
        ]

        detail_tbl = doc.add_table(rows=len(detail_pairs), cols=2)
        detail_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        detail_tbl.style = "Table Grid"
        for d_idx, (k_label, k_val, is_justify) in enumerate(detail_pairs):
            d_row = detail_tbl.rows[d_idx]
            dc0, dc1 = d_row.cells[0], d_row.cells[1]
            dc0.width = Inches(2.1)
            dc1.width = Inches(4.7)
            set_cell_shading(dc0, "EEF2F6")
            set_cell_shading(dc1, "FFFFFF")
            set_cell_margins(dc0, top=70, bottom=70, left=100, right=100)
            set_cell_margins(dc1, top=70, bottom=70, left=100, right=100)

            rk0 = dc0.paragraphs[0].add_run(k_label)
            rk0.bold = True
            rk0.font.size = Pt(9.5)

            if is_justify:
                dc1.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            rk1 = dc1.paragraphs[0].add_run(str(k_val))
            rk1.font.size = Pt(9.5)

        parsed_ins = _parse_rincian_instrumen(rincian_ins)
        if parsed_ins:
            p_ins_hdr = doc.add_paragraph()
            p_ins_hdr.paragraph_format.space_before = Pt(6)
            p_ins_hdr.paragraph_format.space_after = Pt(3)
            r_ins_hdr = p_ins_hdr.add_run("Instrumen Penilaian")
            r_ins_hdr.bold = True
            r_ins_hdr.font.size = Pt(9.5)
            r_ins_hdr.font.color.rgb = RGBColor(31, 56, 100)

            ins_tbl = doc.add_table(rows=len(parsed_ins) + 2, cols=3)
            ins_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            ins_tbl.style = "Table Grid"

            headers = [("No", Inches(0.55)), ("Indikator Penilaian", Inches(4.95)), ("Skor", Inches(1.3))]
            hdr_cells = ins_tbl.rows[0].cells
            for h_idx, (h_text, h_w) in enumerate(headers):
                hdr_cells[h_idx].width = h_w
                set_cell_shading(hdr_cells[h_idx], "1F3864")
                set_cell_margins(hdr_cells[h_idx], top=55, bottom=55, left=80, right=80)
                hp = hdr_cells[h_idx].paragraphs[0]
                hp.alignment = WD_ALIGN_PARAGRAPH.CENTER if h_idx != 1 else WD_ALIGN_PARAGRAPH.LEFT
                hr = hp.add_run(h_text)
                hr.bold = True
                hr.font.size = Pt(9)
                hr.font.color.rgb = RGBColor(255, 255, 255)

            total_diperoleh = 0.0
            total_maks = 0.0
            for i_pos, (indikator, nilai_str) in enumerate(parsed_ins, start=1):
                r_cells = ins_tbl.rows[i_pos].cells
                r_cells[0].width = Inches(0.55)
                r_cells[1].width = Inches(4.95)
                r_cells[2].width = Inches(1.3)
                bg = "F8FAFC" if i_pos % 2 == 0 else "FFFFFF"
                for c_cell in r_cells:
                    set_cell_shading(c_cell, bg)
                    set_cell_margins(c_cell, top=50, bottom=50, left=80, right=80)

                p0 = r_cells[0].paragraphs[0]
                p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p0.add_run(str(i_pos)).font.size = Pt(9)

                p1 = r_cells[1].paragraphs[0]
                p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p1.add_run(indikator).font.size = Pt(9)

                p2 = r_cells[2].paragraphs[0]
                p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p2.add_run(nilai_str).font.size = Pt(9)

                if "/" in nilai_str:
                    try:
                        a_str, b_str = nilai_str.split("/", 1)
                        total_diperoleh += float(a_str.strip())
                        total_maks += float(b_str.strip())
                    except ValueError:
                        pass

            foot_cells = ins_tbl.rows[-1].cells
            foot_cells[0].merge(foot_cells[1])
            foot_cells[0].width = Inches(5.5)
            foot_cells[2].width = Inches(1.3)
            for fc in (foot_cells[0], foot_cells[2]):
                set_cell_shading(fc, "D9E1F2")
                set_cell_margins(fc, top=55, bottom=55, left=80, right=80)

            pf0 = foot_cells[0].paragraphs[0]
            pf0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            rf0 = pf0.add_run("Total Skor Instrumen")
            rf0.bold = True
            rf0.font.size = Pt(9)

            pf2 = foot_cells[2].paragraphs[0]
            pf2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if total_maks > 0:
                persen = round((total_diperoleh / total_maks) * 100, 1)
                rekap_txt = f"{format_skor(total_diperoleh)}/{format_skor(total_maks)} ({persen})"
            else:
                rekap_txt = "-"
            rf2 = pf2.add_run(rekap_txt)
            rf2.bold = True
            rf2.font.size = Pt(9)

    p_space = doc.add_paragraph()
    p_space.paragraph_format.space_before = Pt(18)

    ttd_table = doc.add_table(rows=1, cols=2)
    ttd_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = ttd_table.rows[0].cells[0], ttd_table.rows[0].cells[1]
    c_left.width = Inches(3.8)
    c_right.width = Inches(3.0)

    nama_ttd = pengawas_unik[-1] if pengawas_unik else "........................................"
    nip_ttd = nip_unik[-1] if nip_unik else ""
    baris_nip = f"\\nNIP. {nip_ttd}" if nip_ttd else ""
    tanggal_ttd_indo = (
        format_tanggal_indo(max(tgl_kegiatan_list))
        if tgl_kegiatan_list
        else format_tanggal_indo(date.today())
    )

    r_ttd = c_right.paragraphs[0].add_run(
        f"Bangkalan, {tanggal_ttd_indo}\\n"
        f"Pengawas Sekolah,\\n\\n\\n\\n"
        f"{nama_ttd}{baris_nip}"
    )
    r_ttd.font.size = Pt(10)

    out = BytesIO()
    doc.save(out)
    return out.getvalue()


if "active_email_awas" not in st.session_state:
    st.session_state.active_email_awas = ""
if "records" not in st.session_state:
    st.session_state.records = []
if "form_nonce" not in st.session_state:
    st.session_state.form_nonce = 0
if "edit_nonce" not in st.session_state:
    st.session_state.edit_nonce = 0
if "notif_awas" not in st.session_state:
    st.session_state.notif_awas = ""

registered_map = load_registered_pengawas()

st.markdown(
    """
    <div style="
        background: linear-gradient(135deg, #162B4D 0%, #274C77 58%, #8A3324 100%);
        border: 1px solid rgba(251, 191, 36, 0.35);
        border-radius: 14px;
        padding: 20px 24px 16px 24px;
        margin-bottom: 12px;
        text-align: center;
        color: #F8FAFC;
        box-shadow: 0 8px 20px rgba(0, 0, 0, 0.25);
    ">
        <h2 style="margin: 0 0 6px 0; color: #FFFFFF; font-weight: 700; letter-spacing: 0.4px;">
            AWAS PEDAS 🔥
        </h2>
        <div style="font-weight: 600; font-size: 1rem; color: #F1F5F9;">
            Aplikasi Pengawas dalam Pendampingan Sekolah
        </div>
        <div style="font-size: 0.88rem; color: #CBD5E1; margin-top: 2px; margin-bottom: 12px;">
            Monitoring Kepengawasan Berbasis Digital
        </div>
        <div style="
            border-top: 1px solid rgba(253, 224, 71, 0.28);
            padding-top: 10px;
            display: inline-block;
            color: #FDE68A;
            font-size: 0.88rem;
            font-weight: 600;
            letter-spacing: 0.2px;
        ">
            Yustinus Budi Setyanta - PS Cabdin Bangkalan
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)
st.divider()

if not st.session_state.active_email_awas:
    st.subheader("Masuk dengan Email Pengawas")
    st.write(
        "Masukkan alamat email pengawas yang terdaftar pada file `pengawas_terdaftar.xlsx` "
        "agar data pendampingan & monitoring tersimpan terpisah khusus untuk masing-masing user."
    )
    with st.form(key="form_login_awas"):
        input_email = st.text_input(
            "Email Pengawas",
            placeholder="contoh: yusbuset11@gmail.com",
        )
        submit_login = st.form_submit_button("Masuk ke AWAS PEDAS", type="primary")
        if submit_login:
            cleaned_email = input_email.strip().lower()
            if not is_valid_email(cleaned_email):
                st.warning("Masukkan format email yang valid, misalnya `nama@gmail.com`.")
            elif not is_registered_email(cleaned_email, registered_map):
                st.error(
                    f"Email `{cleaned_email}` belum terdaftar di `pengawas_terdaftar.xlsx`. "
                    "Silakan tambahkan email tersebut ke file Excel daftar pengawas terlebih dahulu."
                )
            else:
                st.session_state.active_email_awas = cleaned_email
                st.session_state.records = load_user_autosave(cleaned_email)
                st.session_state.form_nonce += 1
                st.session_state.edit_nonce += 1
                st.session_state.notif_awas = f"Masuk sebagai {cleaned_email}."
                st.rerun()
    st.stop()

if not is_registered_email(st.session_state.active_email_awas, registered_map):
    st.session_state.active_email_awas = ""
    st.session_state.records = []
    st.rerun()

current_email = st.session_state.active_email_awas
st.session_state.records = load_user_autosave(current_email)
profil_terdaftar = registered_map.get(current_email, {"nama": "", "nip": ""})

top_col1, top_col2 = st.columns([3, 1])
with top_col1:
    st.info(f"Akun Terdaftar Aktif: **{current_email}** — Data tersimpan terpisah untuk user ini.")
with top_col2:
    if st.button("Ganti Email / Keluar", width="stretch"):
        st.session_state.active_email_awas = ""
        st.session_state.records = []
        st.session_state.notif_awas = ""
        st.rerun()

master_pairs, master_source_label = load_master_kegiatan()
master_df = pd.DataFrame(master_pairs, columns=["Jenis", "Uraian"])
jenis_options = list(dict.fromkeys(master_df["Jenis"].tolist())) + [MANUAL_OPTION]

st.subheader("Form Input Pendampingan / Monitoring")
st.caption(master_source_label)

tanggal_kegiatan = st.date_input("Tanggal Kegiatan", value=date.today())
nama_pengawas = st.text_input(
    "Nama Pengawas",
    value=profil_terdaftar.get("nama", ""),
    placeholder="Masukkan nama pengawas",
    key=f"nama_pengawas_input_{email_to_slug(current_email)}_{st.session_state.form_nonce}",
)
nip_pengawas = st.text_input(
    "NIP",
    value=profil_terdaftar.get("nip", ""),
    placeholder="Masukkan NIP pengawas",
    key=f"nip_pengawas_input_{email_to_slug(current_email)}_{st.session_state.form_nonce}",
)
nama_sekolah = st.text_input(
    "Nama Sekolah",
    placeholder="Ketik nama satuan pendidikan secara manual",
    key=f"nama_sekolah_input_{email_to_slug(current_email)}_{st.session_state.form_nonce}",
)

jenis_pilihan = st.selectbox(
    "Jenis Kegiatan Pendampingan/Monitoring",
    options=jenis_options,
    index=0,
    key=f"jenis_kegiatan_select_{email_to_slug(current_email)}_{st.session_state.form_nonce}",
    help="Pilih jenis kegiatan dari daftar atau pilih \x27-- Input Manual --\x27 jika kegiatan di luar daftar.",
)

if jenis_pilihan == MANUAL_OPTION:
    jenis_kegiatan_final = st.text_input(
        "Jenis Kegiatan Pendampingan/Monitoring (Manual)",
        key=f"jenis_kegiatan_manual_{email_to_slug(current_email)}_{st.session_state.form_nonce}",
        placeholder="Ketik jenis kegiatan secara manual...",
    ).strip()
    uraian_kegiatan_final = st.text_area(
        "Uraian Kegiatan Pendampingan (Manual)",
        height=95,
        key=f"uraian_kegiatan_manual_full_{email_to_slug(current_email)}_{st.session_state.form_nonce}",
        placeholder="Ketik uraian kegiatan secara manual...",
    ).strip()
else:
    jenis_kegiatan_final = jenis_pilihan
    uraian_cocok = [
        u for u in master_df.loc[master_df["Jenis"] == jenis_pilihan, "Uraian"].tolist() if u
    ]
    uraian_options = (uraian_cocok if uraian_cocok else [""]) + [MANUAL_OPTION]
    uraian_pilihan = st.selectbox(
        "Uraian Kegiatan Pendampingan",
        options=uraian_options,
        index=0,
        key=f"uraian_kegiatan_select_{email_to_slug(current_email)}_{st.session_state.form_nonce}_{jenis_pilihan}",
    )
    if uraian_pilihan == MANUAL_OPTION:
        uraian_kegiatan_final = st.text_area(
            "Uraian Kegiatan Pendampingan (Manual)",
            height=95,
            key=f"uraian_kegiatan_manual_sub_{email_to_slug(current_email)}_{st.session_state.form_nonce}_{jenis_pilihan}",
            placeholder="Ketik uraian kegiatan secara manual...",
        ).strip()
    else:
        uraian_kegiatan_final = uraian_pilihan

jenis_instrumen_key = jenis_kegiatan_final or MANUAL_OPTION
butir_instrumen = INSTRUMEN_KEGIATAN.get(jenis_instrumen_key, DEFAULT_INSTRUMEN)
skor_state_key = f"skor_input_{email_to_slug(current_email)}_{st.session_state.form_nonce}"
if skor_state_key not in st.session_state:
    st.session_state[skor_state_key] = 80.0

ringkasan_instrumen_parts: list[str] = []
with st.expander(f"📋 Instrumen Penilaian — {jenis_instrumen_key}", expanded=True):
    st.caption("Skala per butir: 0 = Belum Ada, 1 = Kurang, 2 = Cukup, 3 = Baik, 4 = Sangat Baik.")
    nilai_butir: list[int] = []
    for idx_b, (indikator, ket) in enumerate(butir_instrumen):
        c_desk, c_skor = st.columns([4, 1])
        with c_desk:
            st.markdown(f"**{idx_b + 1}. {indikator}**")
            st.caption(ket)
        with c_skor:
            val_b = st.selectbox(
                f"Nilai {idx_b + 1}",
                options=[0, 1, 2, 3, 4],
                index=3,
                key=f"ins_{email_to_slug(current_email)}_{st.session_state.form_nonce}_{jenis_instrumen_key}_{idx_b}",
                label_visibility="collapsed",
            )
            nilai_butir.append(val_b)
            ringkasan_instrumen_parts.append(f"{indikator}: {val_b}/4")

    skor_hitung = round((sum(nilai_butir) / (len(nilai_butir) * 4)) * 100, 1)
    c_info, c_btn = st.columns([3, 1])
    with c_info:
        st.info(f"Skor Hitung Instrumen: **{skor_hitung}** ({get_predikat(skor_hitung)})")
    with c_btn:
        if st.button("Terapkan Skor", width="stretch"):
            st.session_state[skor_state_key] = float(skor_hitung)
            st.rerun()

skor_input = st.number_input(
    "Skor (Puluhan, 0 - 100)",
    min_value=0.0,
    max_value=100.0,
    step=1.0,
    help="Ketik nilai skor secara manual dalam skala puluhan (0 - 100), atau terapkan dari Instrumen di atas.",
    key=skor_state_key,
)
predikat_otomatis = get_predikat(skor_input)
st.caption(
    f"Predikat Skor Otomatis: **{predikat_otomatis}** "
    "(≥85: Sangat Baik | 75–84,9: Baik | 60–74,9: Cukup | <60: Kurang)"
)

temuan = st.text_area(
    "Temuan",
    height=100,
    placeholder="Tuliskan temuan / kondisi di satuan pendidikan...",
    key=f"temuan_input_{email_to_slug(current_email)}_{st.session_state.form_nonce}",
)

rekomendasi = st.text_area(
    "Rekomendasi / Tindak Lanjut",
    height=100,
    placeholder="Tuliskan rekomendasi atau rencana tindak lanjut untuk satuan pendidikan...",
    key=f"rekomendasi_input_{email_to_slug(current_email)}_{st.session_state.form_nonce}",
)

col_btn1, col_btn2 = st.columns([1, 1])
with col_btn1:
    simpan_klik = st.button("Simpan ke Daftar Sesi", type="primary", width="stretch")
with col_btn2:
    reset_klik = st.button("Reset Data Sesi Ini", width="stretch")

if reset_klik:
    st.session_state.records = []
    save_user_autosave(current_email, [])
    st.session_state.edit_nonce += 1
    st.session_state.notif_awas = f"Semua data sesi untuk {current_email} telah direset."
    st.rerun()

if simpan_klik:
    errors = []
    if not nama_pengawas.strip():
        errors.append("Nama Pengawas wajib diisi.")
    if not nama_sekolah.strip():
        errors.append("Nama Sekolah wajib diisi.")
    if not jenis_kegiatan_final:
        errors.append("Jenis Kegiatan wajib dipilih atau diisi secara manual.")
    if not uraian_kegiatan_final:
        errors.append("Uraian Kegiatan wajib dipilih atau diisi secara manual.")
    if not (0.0 <= skor_input <= 100.0):
        errors.append("Skor harus berada pada rentang 0 sampai 100.")

    if errors:
        for err in errors:
            st.warning(err)
    else:
        skor_bersih = format_skor(skor_input)
        st.session_state.records.append(
            {
                "Tanggal": tanggal_kegiatan.strftime("%Y-%m-%d"),
                "Nama Pengawas": nama_pengawas.strip(),
                "NIP": nip_pengawas.strip(),
                "Nama Sekolah": nama_sekolah.strip(),
                "Jenis Kegiatan": jenis_kegiatan_final,
                "Uraian Kegiatan": uraian_kegiatan_final,
                "Skor": skor_bersih,
                "Predikat": get_predikat(float(skor_bersih)),
                "Temuan": temuan.strip(),
                "Rekomendasi / Tindak Lanjut": rekomendasi.strip(),
                "Rincian Instrumen": "; ".join(ringkasan_instrumen_parts),
            }
        )
        save_user_autosave(current_email, st.session_state.records)
        st.session_state.form_nonce += 1
        st.session_state.edit_nonce += 1
        st.session_state.notif_awas = "Data berhasil ditambahkan dan tersimpan otomatis!"
        st.rerun()

if st.session_state.notif_awas:
    st.success(st.session_state.notif_awas)
    st.session_state.notif_awas = ""

st.divider()
st.subheader("Data Hasil Sesi & Unduhan")
st.caption("Data tersimpan otomatis ke file cadangan lokal per akun email sehingga tetap ada meskipun halaman di-refresh.")

if not st.session_state.records:
    st.info("Belum ada catatan pada sesi ini. Isi form di atas lalu klik **Simpan ke Daftar Sesi**.")
else:
    df_hasil = pd.DataFrame(st.session_state.records)
    for col in COLUMNS:
        if col not in df_hasil.columns:
            df_hasil[col] = ""
    df_hasil = df_hasil[COLUMNS]

    m1, m2, m3 = st.columns(3)
    m1.metric("Jumlah Catatan", len(df_hasil))
    m2.metric("Jumlah Sekolah", df_hasil["Nama Sekolah"].nunique())
    rata_skor = pd.to_numeric(df_hasil["Skor"], errors="coerce").mean()
    m3.metric("Rata-rata Skor", f"{rata_skor:.1f}" if pd.notna(rata_skor) else "-")

    st.dataframe(df_hasil[LEGACY_COLUMNS], width="stretch", hide_index=True)

    with st.expander("Edit / Hapus Data Sesi", expanded=False):
        pilihan_baris = [
            f"Baris {i + 1}: {format_tanggal_indo(row[\x27Tanggal\x27])} | {row[\x27Nama Sekolah\x27]} | {row[\x27Jenis Kegiatan\x27]} (Skor: {row[\x27Skor\x27]} - {row[\x27Predikat\x27]})"
            for i, row in df_hasil.iterrows()
        ]
        baris_dipilih = st.selectbox(
            "Pilih baris data yang ingin diedit atau dihapus",
            options=pilihan_baris,
            key=f"pilih_baris_kelola_{email_to_slug(current_email)}_{st.session_state.edit_nonce}",
        )
        idx_kelola = pilihan_baris.index(baris_dipilih)
        data_edit = st.session_state.records[idx_kelola]

        with st.form(
            key=f"form_edit_baris_{email_to_slug(current_email)}_{idx_kelola}_{st.session_state.edit_nonce}"
        ):
            e_col1, e_col2 = st.columns(2)
            with e_col1:
                edit_tgl = st.date_input(
                    "Tanggal Kegiatan",
                    value=parse_date_safe(data_edit.get("Tanggal", "")),
                )
                edit_nama_pengawas = st.text_input(
                    "Nama Pengawas",
                    value=clean_str(data_edit.get("Nama Pengawas", "")),
                )
                edit_nip = st.text_input(
                    "NIP",
                    value=clean_str(data_edit.get("NIP", "")),
                )
            with e_col2:
                edit_nama_sekolah = st.text_input(
                    "Nama Sekolah",
                    value=clean_str(data_edit.get("Nama Sekolah", "")),
                )
                skor_awal = float(pd.to_numeric(data_edit.get("Skor", 80.0), errors="coerce") or 80.0)
                edit_skor = st.number_input(
                    "Skor (0 - 100)",
                    min_value=0.0,
                    max_value=100.0,
                    value=max(0.0, min(100.0, skor_awal)),
                    step=1.0,
                )

            edit_jenis = st.text_input(
                "Jenis Kegiatan Pendampingan/Monitoring",
                value=clean_str(data_edit.get("Jenis Kegiatan", "")),
            )
            edit_uraian = st.text_area(
                "Uraian Kegiatan Pendampingan",
                value=clean_str(data_edit.get("Uraian Kegiatan", "")),
                height=85,
            )
            edit_temuan = st.text_area(
                "Temuan",
                value=clean_str(data_edit.get("Temuan", "")),
                height=85,
            )
            edit_rekomendasi = st.text_area(
                "Rekomendasi / Tindak Lanjut",
                value=clean_str(data_edit.get("Rekomendasi / Tindak Lanjut", "")),
                height=85,
            )
            edit_rincian_ins = st.text_area(
                "Rincian Instrumen",
                value=clean_str(data_edit.get("Rincian Instrumen", "")),
                height=65,
            )

            f_col1, f_col2 = st.columns(2)
            with f_col1:
                simpan_edit_klik = st.form_submit_button(
                    "💾 Simpan Perubahan", type="primary", width="stretch"
                )
            with f_col2:
                hapus_baris_klik = st.form_submit_button(
                    "🗑️ Hapus Baris Ini", width="stretch"
                )

            if simpan_edit_klik:
                err_edit = []
                if not edit_nama_pengawas.strip():
                    err_edit.append("Nama Pengawas wajib diisi.")
                if not edit_nama_sekolah.strip():
                    err_edit.append("Nama Sekolah wajib diisi.")
                if not edit_jenis.strip():
                    err_edit.append("Jenis Kegiatan wajib diisi.")
                if not edit_uraian.strip():
                    err_edit.append("Uraian Kegiatan wajib diisi.")

                if err_edit:
                    for e_msg in err_edit:
                        st.warning(e_msg)
                else:
                    skor_bersih_edit = format_skor(edit_skor)
                    st.session_state.records[idx_kelola] = {
                        "Tanggal": edit_tgl.strftime("%Y-%m-%d"),
                        "Nama Pengawas": edit_nama_pengawas.strip(),
                        "NIP": edit_nip.strip(),
                        "Nama Sekolah": edit_nama_sekolah.strip(),
                        "Jenis Kegiatan": edit_jenis.strip(),
                        "Uraian Kegiatan": edit_uraian.strip(),
                        "Skor": skor_bersih_edit,
                        "Predikat": get_predikat(float(skor_bersih_edit)),
                        "Temuan": edit_temuan.strip(),
                        "Rekomendasi / Tindak Lanjut": edit_rekomendasi.strip(),
                        "Rincian Instrumen": edit_rincian_ins.strip(),
                    }
                    save_user_autosave(current_email, st.session_state.records)
                    st.session_state.edit_nonce += 1
                    st.session_state.notif_awas = f"Baris {idx_kelola + 1} berhasil diperbarui!"
                    st.rerun()

            if hapus_baris_klik:
                st.session_state.records.pop(idx_kelola)
                save_user_autosave(current_email, st.session_state.records)
                st.session_state.edit_nonce += 1
                st.session_state.notif_awas = f"Baris {idx_kelola + 1} berhasil dihapus!"
                st.rerun()

    st.markdown("#### Menu Unduh per Bulan & Sekolah")
    bulan_map: dict[str, str] = {}
    for tgl_item in df_hasil["Tanggal"]:
        b_key, b_label = get_bulan_key_label(tgl_item)
        bulan_map[b_key] = b_label

    sorted_bulan_keys = sorted(bulan_map.keys())
    bulan_options = [bulan_map[k] for k in sorted_bulan_keys] + [ALL_MONTHS_OPTION]
    label_to_key = {bulan_map[k]: k for k in sorted_bulan_keys}

    bulan_terpilih = st.selectbox(
        "1. Pilih Bulan",
        options=bulan_options,
        index=0,
        key=f"unduh_bulan_select_{email_to_slug(current_email)}",
        help="Pilih bulan tertentu (misalnya Januari, Februari, dst.) untuk melihat daftar sekolah pada bulan tersebut.",
    )

    if bulan_terpilih == ALL_MONTHS_OPTION:
        df_bulan = df_hasil.copy()
        periode_slug = "Semua_Bulan"
    else:
        target_key = label_to_key[bulan_terpilih]
        mask_bulan = df_hasil["Tanggal"].apply(lambda t: get_bulan_key_label(t)[0] == target_key)
        df_bulan = df_hasil[mask_bulan].copy()
        periode_slug = sanitize_filename_part(bulan_terpilih.replace(" ", "_")) or "Bulan"

    daftar_sekolah_bulan = list(dict.fromkeys(df_bulan["Nama Sekolah"].tolist()))
    sekolah_word = st.selectbox(
        f"2. Pilih Sekolah ({bulan_terpilih})",
        options=daftar_sekolah_bulan,
        key=f"unduh_sekolah_select_{email_to_slug(current_email)}_{periode_slug}",
    )

    df_sekolah_bulan = df_bulan[df_bulan["Nama Sekolah"] == sekolah_word].copy()

    st.caption(
        f"Periode: **{bulan_terpilih}** | Sekolah: **{sekolah_word}** "
        f"({len(df_sekolah_bulan)} kegiatan) | Total catatan pada {bulan_terpilih}: **{len(df_bulan)}**."
    )

    pengawas_part = sanitize_filename_part(str(df_sekolah_bulan["Nama Pengawas"].iloc[-1]))
    sekolah_part = sanitize_filename_part(sekolah_word)
    tgl_part = date.today().strftime("%Y%m%d")

    nama_file_word = (
        f"Laporan_{sekolah_part}_{periode_slug}_{pengawas_part}_{tgl_part}.docx"
        if pengawas_part
        else f"Laporan_{sekolah_part}_{periode_slug}_{tgl_part}.docx"
    )
    nama_file_excel = (
        f"AWAS_PEDAS_{periode_slug}_{pengawas_part}_{tgl_part}.xlsx"
        if pengawas_part
        else f"AWAS_PEDAS_{periode_slug}_{tgl_part}.xlsx"
    )
    nama_file_csv = (
        f"AWAS_PEDAS_{periode_slug}_{pengawas_part}_{tgl_part}.csv"
        if pengawas_part
        else f"AWAS_PEDAS_{periode_slug}_{tgl_part}.csv"
    )

    dl_col1, dl_col2, dl_col3 = st.columns(3)
    with dl_col1:
        st.download_button(
            label="⬇️ Word Sekolah Ini (.docx)",
            data=to_word_sekolah_bytes(df_sekolah_bulan, sekolah_word, bulan_terpilih),
            file_name=nama_file_word,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            width="stretch",
        )
    with dl_col2:
        st.download_button(
            label=f"⬇️ Excel {bulan_terpilih} (.xlsx)",
            data=to_excel_bytes(df_bulan, bulan_terpilih),
            file_name=nama_file_excel,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    with dl_col3:
        st.download_button(
            label=f"⬇️ CSV {bulan_terpilih} (.csv)",
            data=df_bulan.to_csv(index=False).encode("utf-8-sig"),
            file_name=nama_file_csv,
            mime="text/csv",
            width="stretch",
        )
'''

with open("app.py", "w", encoding="utf-8") as f:
    f.write(code_content)

# Validasi sintaks Python
compile(code_content, "app.py", "exec")
print("app.py berhasil dibuat dan lolos validasi sintaks.")
