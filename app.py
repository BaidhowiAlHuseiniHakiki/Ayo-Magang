import io
import re
import time
from datetime import date, datetime
import pandas as pd
import plotly.express as px
import requests
import streamlit as st
import torch
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Cm, Pt, RGBColor
from transformers import pipeline

st.set_page_config(
    page_title="Ayo Magang | NLP Agent Dashboard",
    page_icon="🎓",
    layout="wide",
)

# --- Pemetaan Jurusan FST UIN SGD -> Bidang Magang ---
BIDANG_PER_JURUSAN = {
    "Teknik Informatika": [
        "Software Engineering",
        "Data Science",
        "UI/UX Designer",
        "Mobile Development",
        "Information System",
    ],
    "Teknik Elektro": [
        "Embedded Systems & IoT",
        "Control & Automation",
        "Power Systems",
        "Telecommunications",
    ],
    "Teknik Lingkungan": [
        "Environmental Monitoring",
        "Water & Wastewater Treatment",
        "AMDAL & Sustainability",
        "Waste Management",
    ],
    "Agroteknologi": [
        "Precision Agriculture",
        "Agronomy & Crop Management",
        "Soil & Seed Technology",
        "Agribusiness Operations",
    ],
    "Biologi": [
        "Biotechnology & Lab Research",
        "Environmental Microbiology",
        "Conservation & Ecology",
        "Quality Control (Bio)",
    ],
    "Kimia": [
        "Analytical Chemistry & QC",
        "Industrial Formulation",
        "Material & Process Chemistry",
        "Environmental Testing",
    ],
    "Fisika": [
        "Instrumentation & Sensors",
        "Computational Physics",
        "Renewable Energy Systems",
        "Photonics & Materials",
    ],
    "Matematika": [
        "Data Analytics & Statistics",
        "Actuarial & Risk Modeling",
        "Operations Research",
        "Quantitative Software",
    ],
}

JURUSAN_LIST = list(BIDANG_PER_JURUSAN.keys())

BULAN_ID = {
    1: "Januari", 2: "Februari", 3: "Maret", 4: "April",
    5: "Mei", 6: "Juni", 7: "Juli", 8: "Agustus",
    9: "September", 10: "Oktober", 11: "November", 12: "Desember",
}

ROMAWI_SEMESTER = {
    1: "I (Satu)", 2: "II (Dua)", 3: "III (Tiga)", 4: "IV (Empat)",
    5: "V (Lima)", 6: "VI (Enam)", 7: "VII (Tujuh)", 8: "VIII (Delapan)",
    9: "IX (Sembilan)", 10: "X (Sepuluh)", 11: "XI (Sebelas)", 12: "XII (Dua Belas)",
}


def format_tanggal_id(d: date | None) -> str:
    if not d:
        return ""
    return f"{d.day} {BULAN_ID[d.month]} {d.year}"


def tanggal_indonesia() -> str:
    now = datetime.now()
    return f"Bandung, {now.day} {BULAN_ID[now.month]} {now.year}"


def tahun_akademik_otomatis() -> str:
    now = datetime.now()
    if now.month >= 8:
        return f"{now.year}/{now.year + 1}"
    return f"{now.year - 1}/{now.year}"


def normalize_lokasi(text: str) -> str:
    return re.sub(r"^(kota|kabupaten)\s+", "", (text or "").strip(), flags=re.IGNORECASE).lower()


# --- Load Semua Kota & Kabupaten di Indonesia (Cached) ---
@st.cache_data(ttl=86400)
def load_lokasi_indonesia() -> list[str]:
    mode_kerja = ["Remote", "Hybrid"]
    fallback_kota = [
        "Kota Bandung", "Kabupaten Bandung", "Kota Cimahi",
        "Kota Bekasi", "Kabupaten Bekasi", "Kota Bogor", "Kabupaten Bogor",
        "Kota Depok", "Kota Tangerang", "Kota Jakarta Pusat",
        "Kota Jakarta Selatan", "Kota Jakarta Barat", "Kota Jakarta Timur",
        "Kota Jakarta Utara", "Kota Yogyakarta", "Kota Semarang",
        "Kota Surabaya", "Kota Malang", "Kota Medan", "Kota Palembang",
        "Kota Makassar", "Kota Denpasar", "Kota Balikpapan",
    ]
    try:
        resp_prov = requests.get(
            "https://www.emsifa.com/api-wilayah-indonesia/api/provinces.json",
            timeout=5,
        )
        resp_prov.raise_for_status()
        provinces = resp_prov.json()

        semua_daerah = []
        for prov in provinces:
            r = requests.get(
                f"https://www.emsifa.com/api-wilayah-indonesia/api/regencies/{prov['id']}.json",
                timeout=5,
            )
            if r.status_code == 200:
                for kab in r.json():
                    semua_daerah.append(kab["name"].title())

        if semua_daerah:
            return mode_kerja + sorted(set(semua_daerah))
    except Exception:
        pass

    return mode_kerja + sorted(set(fallback_kota))


# --- Database Mitra FST UIN SGD (Sumber Relasi Utama) ---
DATA_MITRA = [
    {
        "nama": "PT Telkom Indonesia",
        "tujuan_resmi": "VP Human Capital / Pimpinan PT Telkom Indonesia",
        "alamat_tujuan": "Jl. Japati No. 1, Bandung, Jawa Barat 40133",
        "jurusan": "Teknik Informatika",
        "bidang": "Software Engineering",
        "lokasi": "Kota Bandung",
        "mou_aktif": True,
        "kuota": 5,
        "durasi_bulan": 4,
    },
    {
        "nama": "PT Tokopedia",
        "tujuan_resmi": "Head of Talent Acquisition PT Tokopedia",
        "alamat_tujuan": "Tokopedia Tower, Ciputra World 2, Jakarta Selatan 12940",
        "jurusan": "Teknik Informatika",
        "bidang": "Data Science",
        "lokasi": "Kota Jakarta Selatan",
        "mou_aktif": True,
        "kuota": 3,
        "durasi_bulan": 6,
    },
    {
        "nama": "Bank Mandiri",
        "tujuan_resmi": "Department Head Human Capital Bank Mandiri",
        "alamat_tujuan": "Jl. Jenderal Sudirman Kav. 54-55, Jakarta Selatan 12190",
        "jurusan": "Teknik Informatika",
        "bidang": "UI/UX Designer",
        "lokasi": "Kota Jakarta Selatan",
        "mou_aktif": True,
        "kuota": 4,
        "durasi_bulan": 4,
    },
    {
        "nama": "PT Gojek Indonesia",
        "tujuan_resmi": "VP People Operations PT Gojek Indonesia",
        "alamat_tujuan": "Pasaraya Blok M Gedung B, Jakarta Selatan 12160",
        "jurusan": "Teknik Informatika",
        "bidang": "Mobile Development",
        "lokasi": "Kota Jakarta Selatan",
        "mou_aktif": True,
        "kuota": 2,
        "durasi_bulan": 6,
    },
    {
        "nama": "PT Bio Farma",
        "tujuan_resmi": "Kepala Divisi SDM PT Bio Farma (Persero)",
        "alamat_tujuan": "Jl. Pasteur No. 28, Bandung, Jawa Barat 40161",
        "jurusan": "Biologi",
        "bidang": "Biotechnology & Lab Research",
        "lokasi": "Kota Bandung",
        "mou_aktif": True,
        "kuota": 3,
        "durasi_bulan": 3,
    },
    {
        "nama": "Startup Bandung Kreatif",
        "tujuan_resmi": "Direktur Startup Bandung Kreatif",
        "alamat_tujuan": "Jl. Ganesha No. 10, Bandung, Jawa Barat 40132",
        "jurusan": "Teknik Informatika",
        "bidang": "Information System",
        "lokasi": "Kota Bandung",
        "mou_aktif": True,
        "kuota": 2,
        "durasi_bulan": 3,
    },
    {
        "nama": "PT PLN (Persero) UPDK",
        "tujuan_resmi": "Manager PT PLN (Persero) Unit Pelaksana Pengendalian Pembangkitan",
        "alamat_tujuan": "Jl. Cigereleng No. 133, Bandung, Jawa Barat 40254",
        "jurusan": "Teknik Elektro",
        "bidang": "Power Systems",
        "lokasi": "Kota Bandung",
        "mou_aktif": True,
        "kuota": 4,
        "durasi_bulan": 4,
    },
    {
        "nama": "PT LEN Industri",
        "tujuan_resmi": "VP Human Capital Management PT Len Industri (Persero)",
        "alamat_tujuan": "Jl. Soekarno Hatta No. 442, Bandung, Jawa Barat 40254",
        "jurusan": "Teknik Elektro",
        "bidang": "Embedded Systems & IoT",
        "lokasi": "Kota Bandung",
        "mou_aktif": True,
        "kuota": 3,
        "durasi_bulan": 6,
    },
    {
        "nama": "PT Bekasi Grid & Energi",
        "tujuan_resmi": "Pimpinan PT Bekasi Grid & Energi",
        "alamat_tujuan": "Jl. Jenderal Ahmad Yani, Bekasi Selatan, Kota Bekasi 17141",
        "jurusan": "Teknik Elektro",
        "bidang": "Control & Automation",
        "lokasi": "Kota Bekasi",
        "mou_aktif": True,
        "kuota": 3,
        "durasi_bulan": 4,
    },
    {
        "nama": "BBWS Citarum",
        "tujuan_resmi": "Kepala Balai Besar Wilayah Sungai Citarum",
        "alamat_tujuan": "Jl. Inspeksi Cidurian Sta. 5.600, Bandung, Jawa Barat 40292",
        "jurusan": "Teknik Lingkungan",
        "bidang": "Water & Wastewater Treatment",
        "lokasi": "Kota Bandung",
        "mou_aktif": True,
        "kuota": 3,
        "durasi_bulan": 4,
    },
    {
        "nama": "Balai Penelitian Tanaman Hias",
        "tujuan_resmi": "Kepala Balai Penelitian Tanaman Hias",
        "alamat_tujuan": "Jl. Raya Pacet Ciherang, Pacet, Kabupaten Cianjur 43253",
        "jurusan": "Agroteknologi",
        "bidang": "Agronomy & Crop Management",
        "lokasi": "Kabupaten Cianjur",
        "mou_aktif": True,
        "kuota": 3,
        "durasi_bulan": 3,
    },
    {
        "nama": "PT Kimia Farma Diagnostika",
        "tujuan_resmi": "Direktur Operasional PT Kimia Farma Diagnostika",
        "alamat_tujuan": "Jl. Budi Utomo No. 1, Pasar Baru, Jakarta Pusat 10710",
        "jurusan": "Kimia",
        "bidang": "Analytical Chemistry & QC",
        "lokasi": "Kota Jakarta Pusat",
        "mou_aktif": True,
        "kuota": 2,
        "durasi_bulan": 4,
    },
    {
        "nama": "BRIN Kawasan Bandung",
        "tujuan_resmi": "Koordinator Kawasan Sains dan Teknologi BRIN Bandung",
        "alamat_tujuan": "Jl. Sangkuriang, Dago, Bandung, Jawa Barat 40135",
        "jurusan": "Fisika",
        "bidang": "Instrumentation & Sensors",
        "lokasi": "Kota Bandung",
        "mou_aktif": True,
        "kuota": 2,
        "durasi_bulan": 6,
    },
    {
        "nama": "PT Asuransi Jiwa Sequis",
        "tujuan_resmi": "Head of Human Capital PT Asuransi Jiwa Sequis Life",
        "alamat_tujuan": "Sequis Tower, Jl. Jenderal Sudirman Kav. 71, Jakarta Selatan 12190",
        "jurusan": "Matematika",
        "bidang": "Actuarial & Risk Modeling",
        "lokasi": "Kota Jakarta Selatan",
        "mou_aktif": True,
        "kuota": 2,
        "durasi_bulan": 4,
    },
    {
        "nama": "PT Contoh Lama",
        "tujuan_resmi": "Pimpinan PT Contoh Lama",
        "alamat_tujuan": "Jl. Basuki Rahmat, Surabaya, Jawa Timur",
        "jurusan": "Teknik Informatika",
        "bidang": "Information System",
        "lokasi": "Kota Surabaya",
        "mou_aktif": False,
        "kuota": 0,
        "durasi_bulan": 3,
    },
]
df_mitra = pd.DataFrame(DATA_MITRA)

INTENT_LABELS = [
    "rekomendasi tempat magang",
    "syarat dan kriteria sks ipk magang",
    "cek status mitra perusahaan",
    "buat draf surat pengantar magang",
]
LABEL_TO_CODE = {
    "rekomendasi tempat magang": "rekomendasi_magang",
    "syarat dan kriteria sks ipk magang": "syarat_kriteria",
    "cek status mitra perusahaan": "cek_mitra",
    "buat draf surat pengantar magang": "buat_surat_pengantar",
}


@st.cache_resource
def load_classifier():
    device = 0 if torch.cuda.is_available() else -1
    model_name = "MoritzLaurer/mDeBERTa-v3-base-mnli-xnli"
    return pipeline("zero-shot-classification", model=model_name, device=device), device


def filter_mitra_relasional(
    jurusan: str | None = None,
    bidang: str | None = None,
    lokasi: str | None = None,
    perusahaan: str | None = None,
    hanya_aktif: bool = True,
) -> tuple[pd.DataFrame, list[str]]:
    df = df_mitra.copy()
    if hanya_aktif:
        df = df[df["mou_aktif"]]

    catatan = []
    if perusahaan:
        m_p = df[df["nama"].str.contains(perusahaan, case=False, na=False)]
        if not m_p.empty:
            return m_p, catatan

    if jurusan:
        cand = df[df["jurusan"] == jurusan]
        if not cand.empty:
            df = cand
        else:
            catatan.append(f"Jurusan {jurusan} belum memiliki mitra di filter saat ini.")

    if bidang:
        cand = df[df["bidang"].str.contains(bidang, case=False, na=False)]
        if not cand.empty:
            df = cand
        else:
            catatan.append(f"Bidang {bidang} belum tersedia di mitra terpilih; menampilkan bidang lain di jurusan yang sama.")

    if lokasi and lokasi not in ("Remote", "Hybrid"):
        key_lok = normalize_lokasi(lokasi)
        cand = df[df["lokasi"].apply(lambda x: key_lok in normalize_lokasi(x))]
        if not cand.empty:
            df = cand
        else:
            catatan.append(f"Belum ada mitra di {lokasi} untuk kombinasi ini; menampilkan lokasi alternatif.")

    return df, catatan


def extract_entities(pesan: str, daftar_bidang_aktif: list[str], daftar_lokasi: list[str]) -> dict:
    teks = pesan.lower()
    entities = {"jurusan": None, "bidang": None, "lokasi": None, "perusahaan": None, "sks": None, "ipk": None}

    for jur in JURUSAN_LIST:
        if jur.lower() in teks:
            entities["jurusan"] = jur
            break

    for bidang in daftar_bidang_aktif:
        kata_bidang = [w.lower() for w in re.split(r"[\s/&()-]+", bidang) if len(w) > 2]
        if any(k in teks for k in kata_bidang):
            entities["bidang"] = bidang
            break

    for mode in ["remote", "hybrid"]:
        if mode in teks:
            entities["lokasi"] = mode.capitalize()
            break
    if not entities["lokasi"]:
        for lok in daftar_lokasi:
            if lok in ("Remote", "Hybrid"):
                continue
            nama_inti = normalize_lokasi(lok)
            if len(nama_inti) >= 4 and nama_inti in teks:
                entities["lokasi"] = lok
                break

    for nama in df_mitra["nama"]:
        kata_kunci = nama.replace("PT ", "").lower().split()[0]
        if kata_kunci in teks:
            entities["perusahaan"] = nama
            break

    m_sks = re.search(r"(\d{2,3})\s*sks", teks)
    if m_sks:
        entities["sks"] = int(m_sks.group(1))

    m_ipk = re.search(r"ipk\s*([0-4][\.,]\d{1,2})", teks)
    if m_ipk:
        entities["ipk"] = float(m_ipk.group(1).replace(",", "."))

    return entities


def tool_cek_syarat(sks: int, ipk: float) -> tuple[bool, str]:
    lolos = (sks >= 90) and (ipk >= 2.75)
    if lolos:
        return True, f"Memenuhi syarat FST (SKS: {sks}/90, IPK: {ipk}/2.75)."
    alasan = []
    if sks < 90:
        alasan.append(f"SKS kurang ({sks}/90)")
    if ipk < 2.75:
        alasan.append(f"IPK kurang ({ipk}/2.75)")
    return False, "Belum memenuhi syarat: " + ", ".join(alasan) + "."


def tool_cek_mitra(nama_perusahaan: str) -> str:
    cocok = df_mitra[df_mitra["nama"].str.contains(nama_perusahaan, case=False, na=False)]
    if cocok.empty:
        return f"'{nama_perusahaan}' belum tercatat di database mitra FST."
    r = cocok.iloc[0]
    status = "Aktif" if r["mou_aktif"] else "Tidak Aktif"
    return (
        f"**{r['nama']}** — MoU: {status} | Jurusan: {r['jurusan']} | "
        f"Bidang: {r['bidang']} | Lokasi: {r['lokasi']} | Kuota: {r['kuota']} | Durasi: {r['durasi_bulan']} bln"
    )


def _add_bottom_double_border(paragraph, color: str = "111827"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="double" w:sz="18" w:space="4" w:color="{color}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def _clear_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def build_surat_docx(
    nama: str,
    nim: str,
    prodi: str,
    semester: int,
    mitra: str,
    tujuan_resmi: str,
    alamat_tujuan: str,
    perihal: str,
    nomor_surat: str,
    tanggal_mulai: str,
    tanggal_selesai: str,
    tahun_akademik: str,
    pejabat_ttd: str,
    nama_pejabat: str,
    nip_pejabat: str,
    pakai_bsre: bool = False,
) -> bytes:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(2.1)
        section.right_margin = Cm(2.1)

    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Times New Roman"
    style_normal.font.size = Pt(11)
    style_normal.font.color.rgb = RGBColor(0x11, 0x18, 0x27)

    kop = doc.add_paragraph()
    kop.alignment = WD_ALIGN_PARAGRAPH.CENTER
    kop.paragraph_format.space_after = Pt(4)
    r1 = kop.add_run("KEMENTERIAN AGAMA REPUBLIK INDONESIA\n")
    r1.bold = True
    r1.font.size = Pt(11.5)
    r2 = kop.add_run("UNIVERSITAS ISLAM NEGERI\n")
    r2.bold = True
    r2.font.size = Pt(12.5)
    r3 = kop.add_run("SUNAN GUNUNG DJATI BANDUNG\n")
    r3.bold = True
    r3.font.size = Pt(12.5)
    r4 = kop.add_run("FAKULTAS SAINS DAN TEKNOLOGI\n")
    r4.bold = True
    r4.font.size = Pt(12)
    r5 = kop.add_run(
        "Jalan A.H. Nasution No. 105 Cibiru Bandung 40614 Telp. 022-7800525 "
        "Fax. 022-7803936 website: http://uinsgd.ac.id"
    )
    r5.font.size = Pt(9)
    _add_bottom_double_border(kop)

    meta_tbl = doc.add_table(rows=3, cols=3)
    meta_tbl.autofit = False
    _clear_table_borders(meta_tbl)
    meta_data = [
        ("Nomor", ":", nomor_surat or "B-____/Un.05/III.7/PP.00.9/____/____"),
        ("Lampiran", ":", "-"),
        ("Perihal", ":", perihal or "__________________________"),
    ]
    for i, (k, sep, v) in enumerate(meta_data):
        row = meta_tbl.rows[i]
        row.cells[0].width, row.cells[1].width, row.cells[2].width = Cm(2.2), Cm(0.4), Cm(14.0)
        for j, txt in enumerate([k, sep, v]):
            p = row.cells[j].paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.add_run(txt).font.size = Pt(10.5)

    p_tgl = doc.add_paragraph()
    p_tgl.paragraph_format.space_before = Pt(8)
    p_tgl.paragraph_format.space_after = Pt(6)
    p_tgl.add_run(tanggal_indonesia()).font.size = Pt(10.5)

    p_tujuan = doc.add_paragraph()
    p_tujuan.paragraph_format.space_after = Pt(8)
    p_tujuan.add_run("Kepada Yth.\n").font.size = Pt(10.5)
    p_tujuan.add_run(f"{tujuan_resmi or '__________________________'}\n").font.size = Pt(10.5)
    p_tujuan.add_run(f"{mitra or '__________________________'}\n").font.size = Pt(10.5)
    if alamat_tujuan:
        p_tujuan.add_run(f"{alamat_tujuan}").font.size = Pt(10.5)

    p_salam = doc.add_paragraph("Assalamu'alaikum Wr.Wb")
    p_salam.paragraph_format.space_after = Pt(4)

    p_intro = doc.add_paragraph(
        "Dekan Fakultas Sains dan Teknologi UIN Sunan Gunung Djati Bandung, "
        "dengan ini menerangkan bahwa :"
    )
    p_intro.paragraph_format.space_after = Pt(4)

    id_tbl = doc.add_table(rows=4, cols=2)
    id_tbl.autofit = False
    _clear_table_borders(id_tbl)
    sem_label = ROMAWI_SEMESTER.get(semester, str(semester)) if semester else "____"
    rows_id = [
        ("Nama", f": {nama}"),
        ("NIM", f": {nim}"),
        ("Semester", f": {sem_label}"),
        ("Jurusan", f": {prodi}"),
    ]
    for i, (label, val) in enumerate(rows_id):
        row = id_tbl.rows[i]
        row.cells[0].width, row.cells[1].width = Cm(2.8), Cm(13.8)
        p0 = row.cells[0].paragraphs[0]
        p0.paragraph_format.space_before = Pt(1)
        p0.paragraph_format.space_after = Pt(1)
        p0.add_run(label).font.size = Pt(10.5)

        p1 = row.cells[1].paragraphs[0]
        p1.paragraph_format.space_before = Pt(1)
        p1.paragraph_format.space_after = Pt(1)
        p1.add_run(val).font.size = Pt(10.5)

    if tanggal_mulai and tanggal_selesai:
        tgl_range = f"{tanggal_mulai} s.d. {tanggal_selesai}"
    elif tanggal_mulai or tanggal_selesai:
        tgl_range = tanggal_mulai or tanggal_selesai
    else:
        tgl_range = "____ s.d. ____"

    ta_txt = tahun_akademik or "____/____"
    perihal_txt = (perihal or "kegiatan magang/PKL").lower()

    p_body = doc.add_paragraph(
        f"Adalah mahasiswa aktif pada Fakultas Sains dan Teknologi UIN Sunan Gunung Djati "
        f"Bandung Tahun Akademik {ta_txt}, bermaksud memohon izin untuk mengadakan "
        f"{perihal_txt} di Instansi/Perusahaan yang Bapak/Ibu pimpin, "
        f"yang akan dilaksanakan pada tanggal {tgl_range}. Besar harapan kami, "
        f"Bapak/Ibu dapat memberikan izin kepada mahasiswa kami dalam pelaksanaan kegiatan tersebut."
    )
    p_body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_body.paragraph_format.space_before = Pt(6)
    p_body.paragraph_format.space_after = Pt(4)

    p_close = doc.add_paragraph(
        "Demikian surat ini kami sampaikan, atas perkenan dan kerjasamanya kami ucapkan terimakasih."
    )
    p_close.paragraph_format.space_after = Pt(2)

    p_salam2 = doc.add_paragraph("Wassalamu'alaikum Wr. Wb.")
    p_salam2.paragraph_format.space_after = Pt(8)

    p_ttd = doc.add_paragraph()
    p_ttd.paragraph_format.left_indent = Cm(8.5)
    p_ttd.paragraph_format.space_after = Pt(6)
    p_ttd.add_run("a.n Dekan\n").font.size = Pt(10.5)
    p_ttd.add_run(f"{pejabat_ttd or '__________________________'},\n").font.size = Pt(10.5)
    p_ttd.add_run("\n\n\n")
    r_nama = p_ttd.add_run(f"{nama_pejabat or '__________________________'}\n")
    r_nama.underline = True
    r_nama.font.size = Pt(10.5)
    p_ttd.add_run(f"NIP. {nip_pejabat or '__________________________'}").font.size = Pt(10.5)

    p_temb = doc.add_paragraph()
    p_temb.paragraph_format.space_before = Pt(6)
    p_temb.add_run("Tembusan\n").font.size = Pt(10)
    p_temb.add_run("Dekan Fakultas Sains dan Teknologi UIN Sunan Gunung Djati Bandung;").font.size = Pt(9.5)

    if pakai_bsre:
        p_bsre = doc.add_paragraph()
        p_bsre.paragraph_format.space_before = Pt(10)
        r_b = p_bsre.add_run(
            "Dokumen ini ditandatangani secara elektronik menggunakan Sertifikat Elektronik "
            "yang diterbitkan oleh Balai Sertifikasi Elektronik (BSrE), Badan Siber dan Sandi Negara (BSSN)."
        )
        r_b.font.size = Pt(8.5)
        r_b.font.color.rgb = RGBColor(0x4B, 0x55, 0x63)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# --- Session State ---
for k, default in [
    ("profil_aktif", None),
    ("messages", []),
    ("logs", []),
    ("draf_surat_aktif", None),
    ("sb_prodi", ""),
    ("sb_bidang", ""),
    ("sb_lokasi", ""),
    ("sb_perusahaan", ""),
]:
    if k not in st.session_state:
        st.session_state[k] = default

LOKASI_LIST = load_lokasi_indonesia()
aktif_df = df_mitra[df_mitra["mou_aktif"]]


def _sinkronkan_perusahaan():
    nama_p = st.session_state.sb_perusahaan
    if not nama_p:
        return
    match = df_mitra[df_mitra["nama"] == nama_p]
    if match.empty:
        return
    row_p = match.iloc[0]
    st.session_state.sb_prodi = row_p["jurusan"]
    st.session_state.sb_bidang = row_p["bidang"]
    st.session_state.sb_lokasi = row_p["lokasi"] if row_p["lokasi"] in LOKASI_LIST else ""


def _reset_sidebar():
    st.session_state.profil_aktif = None
    st.session_state.messages = []
    st.session_state.logs = []
    st.session_state.draf_surat_aktif = None
    st.session_state.sb_prodi = ""
    st.session_state.sb_bidang = ""
    st.session_state.sb_lokasi = ""
    st.session_state.sb_perusahaan = ""


# --- Sidebar Profil Mahasiswa ---
with st.sidebar:
    st.header("Profil Mahasiswa")
    nama_mhs = st.text_input("Nama Lengkap", value="")
    nim_mhs = st.text_input("NIM", value="")
    semester_mhs = st.number_input("Semester", min_value=0, max_value=14, value=0, step=1)

    prodi_mhs = st.selectbox("Jurusan / Prodi", [""] + JURUSAN_LIST, key="sb_prodi")

    opsi_bidang = [""] + (BIDANG_PER_JURUSAN.get(prodi_mhs, []) if prodi_mhs else [])
    if st.session_state.sb_bidang not in opsi_bidang:
        st.session_state.sb_bidang = ""
    bidang_pilihan = st.selectbox(
        "Bidang yang Dipilih",
        opsi_bidang,
        key="sb_bidang",
        disabled=not bool(prodi_mhs),
    )

    lokasi_pilihan = st.selectbox(
        "Lokasi Tempat Magang (Kota/Kabupaten)",
        [""] + LOKASI_LIST,
        key="sb_lokasi",
    )

    cand_perusahaan = aktif_df.copy()
    if prodi_mhs:
        c_jur = cand_perusahaan[cand_perusahaan["jurusan"] == prodi_mhs]
        if not c_jur.empty:
            cand_perusahaan = c_jur
    if lokasi_pilihan and lokasi_pilihan not in ("Remote", "Hybrid"):
        key_l = normalize_lokasi(lokasi_pilihan)
        c_lok = cand_perusahaan[cand_perusahaan["lokasi"].apply(lambda x: key_l in normalize_lokasi(x))]
        if not c_lok.empty:
            cand_perusahaan = c_lok

    opsi_perusahaan = [""] + cand_perusahaan["nama"].tolist()
    if st.session_state.sb_perusahaan not in opsi_perusahaan:
        st.session_state.sb_perusahaan = ""
    perusahaan_pilihan = st.selectbox(
        "Perusahaan / Mitra Target (Opsional)",
        opsi_perusahaan,
        key="sb_perusahaan",
    )

    if perusahaan_pilihan:
        st.button(
            "Sinkronkan dari Perusahaan",
            use_container_width=True,
            on_click=_sinkronkan_perusahaan,
        )

    sks_mhs = st.number_input("Total SKS Lulus", min_value=0, max_value=160, value=0, step=1)
    ipk_mhs = st.number_input("IPK Terakhir", min_value=0.0, max_value=4.0, value=0.0, step=0.05)

    col_btn1, col_btn2 = st.columns(2)
    run_profil = col_btn1.button("Jalankan", type="primary", use_container_width=True)
    col_btn2.button("Reset", use_container_width=True, on_click=_reset_sidebar)

    if run_profil:
        if not (nama_mhs.strip() and nim_mhs.strip() and prodi_mhs):
            st.error("Isi Nama Lengkap, NIM, dan Jurusan / Prodi terlebih dahulu.")
        else:
            row_sel = df_mitra[df_mitra["nama"] == perusahaan_pilihan]
            durasi_sel = int(row_sel["durasi_bulan"].iloc[0]) if not row_sel.empty else 4
            st.session_state.profil_aktif = {
                "nama": nama_mhs.strip(),
                "nim": nim_mhs.strip(),
                "semester": int(semester_mhs),
                "prodi": prodi_mhs,
                "bidang": bidang_pilihan,
                "lokasi": lokasi_pilihan,
                "perusahaan": perusahaan_pilihan,
                "durasi": durasi_sel,
                "sks": int(sks_mhs),
                "ipk": float(ipk_mhs),
            }
            st.session_state.draf_surat_aktif = None

classifier, device = load_classifier()
profil = st.session_state.profil_aktif

st.title("Ayo Magang")
st.caption("Dashboard NLP Agent Magang & MBKM FST UIN Sunan Gunung Djati Bandung")

# --- KPI Row ---
c1, c2, c3, c4 = st.columns(4)
if profil and profil["sks"] > 0:
    lolos_syarat, pesan_syarat = tool_cek_syarat(profil["sks"], profil["ipk"])
    status_syarat = "Lolos" if lolos_syarat else "Belum"
else:
    lolos_syarat, pesan_syarat = False, ""
    status_syarat = "Menunggu Run"

c1.metric("Mitra MoU Aktif", len(aktif_df))
c2.metric("Total Kuota Tersedia", int(aktif_df["kuota"].sum()))
c3.metric("Status Syarat", status_syarat)
c4.metric("Runtime Model", "GPU (CUDA)" if device == 0 else "CPU")

tab_agent, tab_mitra, tab_surat = st.tabs(["NLP Agent Chat", "Dashboard Mitra", "Draf Surat Pengantar"])

with tab_agent:
    if not profil:
        st.warning("Isi profil mahasiswa di sidebar lalu klik **Jalankan** untuk memproses data.")
    else:
        ringkas = f"{profil['nama']} ({profil['nim']} - Sem {profil['semester']} - {profil['prodi']})"
        if profil["lokasi"]:
            ringkas += f" | Lokasi: {profil['lokasi']}"
        if profil["perusahaan"]:
            ringkas += f" | Target: {profil['perusahaan']}"
        if profil["sks"] > 0:
            ringkas += f" | {pesan_syarat}"
        st.info(ringkas)

    for msg in st.session_state.messages:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    prompt = st.chat_input("Tanya rekomendasi, cek syarat, status mitra, atau minta draf surat...")
    if prompt:
        st.session_state.messages.append({"role": "user", "content": prompt})
        with st.chat_message("user"):
            st.markdown(prompt)

        t0 = time.time()
        pred = classifier(prompt, candidate_labels=INTENT_LABELS)
        intent_code = LABEL_TO_CODE[pred["labels"][0]]
        skor = float(pred["scores"][0])

        jurusan_aktif = profil["prodi"] if profil else None
        bidang_aktif = profil["bidang"] if profil else ""
        lokasi_aktif = profil["lokasi"] if profil else ""
        perusahaan_aktif = profil["perusahaan"] if profil else ""
        sks_aktif = profil["sks"] if profil else 0
        ipk_aktif = profil["ipk"] if profil else 0.0

        daftar_bidang_ent = BIDANG_PER_JURUSAN.get(jurusan_aktif, sum(BIDANG_PER_JURUSAN.values(), []))
        ent = extract_entities(prompt, daftar_bidang_ent, LOKASI_LIST)

        jur_q = ent["jurusan"] or jurusan_aktif
        bid_q = ent["bidang"] or (bidang_aktif or None)
        lok_q = ent["lokasi"] or (lokasi_aktif or None)
        pers_q = ent["perusahaan"] or (perusahaan_aktif or None)

        if skor < 0.35:
            balasan = "Maaf, maksud pertanyaannya belum cukup jelas. Coba tanyakan rekomendasi magang, syarat SKS/IPK, status mitra, atau draf surat."
            intent_code = "fallback"
        elif intent_code == "rekomendasi_magang":
            rek, catatan = filter_mitra_relasional(
                jurusan=jur_q,
                bidang=bid_q,
                lokasi=lok_q,
                perusahaan=pers_q,
                hanya_aktif=True,
            )
            daftar = "\n".join(
                [
                    f"- **{r['nama']}** ({r['jurusan']} | {r['bidang']} | {r['lokasi']} | Kuota: {r['kuota']} | {r['durasi_bulan']} bln)"
                    for _, r in rek.iterrows()
                ]
            )
            note_txt = ("\n\n> " + " ".join(catatan)) if catatan else ""
            balasan = f"Rekomendasi mitra aktif:\n{daftar}{note_txt}"
        elif intent_code == "syarat_kriteria":
            sks_cek = ent["sks"] if ent["sks"] is not None else sks_aktif
            ipk_cek = ent["ipk"] if ent["ipk"] is not None else ipk_aktif
            if sks_cek <= 0:
                balasan = "Masukkan jumlah SKS dan IPK di sidebar lalu klik **Jalankan**, atau sebutkan langsung di pesan."
            else:
                _, balasan = tool_cek_syarat(sks_cek, ipk_cek)
        elif intent_code == "cek_mitra":
            if not pers_q:
                rek, _ = filter_mitra_relasional(jurusan=jur_q, lokasi=lok_q, hanya_aktif=True)
                pers_q = rek["nama"].iloc[0] if not rek.empty else "PT Tokopedia"
            balasan = tool_cek_mitra(pers_q)
        else:
            if not profil:
                balasan = "Isi profil mahasiswa di sidebar lalu klik **Jalankan** terlebih dahulu untuk membuat draf surat."
            else:
                if not pers_q:
                    rek, _ = filter_mitra_relasional(jurusan=jur_q, bidang=bid_q, lokasi=lok_q, hanya_aktif=True)
                    pers_q = rek["nama"].iloc[0] if not rek.empty else ""
                row_m = df_mitra[df_mitra["nama"] == pers_q] if pers_q else pd.DataFrame()
                tujuan_r = row_m["tujuan_resmi"].iloc[0] if not row_m.empty else ""
                alamat_r = row_m["alamat_tujuan"].iloc[0] if not row_m.empty else ""
                docx_bytes = build_surat_docx(
                    nama=profil["nama"],
                    nim=profil["nim"],
                    prodi=jur_q or profil["prodi"],
                    semester=profil["semester"],
                    mitra=pers_q,
                    tujuan_resmi=tujuan_r,
                    alamat_tujuan=alamat_r,
                    perihal="",
                    nomor_surat="",
                    tanggal_mulai="",
                    tanggal_selesai="",
                    tahun_akademik="",
                    pejabat_ttd="",
                    nama_pejabat="",
                    nip_pejabat="",
                    pakai_bsre=False,
                )
                st.session_state.draf_surat_aktif = {
                    "mitra": pers_q,
                    "tujuan_resmi": tujuan_r,
                    "alamat_tujuan": alamat_r,
                    "perihal": "",
                    "nomor_surat": "",
                    "tgl_mulai": "",
                    "tgl_selesai": "",
                    "ta": "",
                    "pejabat": "",
                    "nama_pejabat": "",
                    "nip_pejabat": "",
                    "bsre": False,
                    "docx": docx_bytes,
                }
                balasan = (
                    "Template draf surat pengantar kosong sudah disiapkan. "
                    "Buka tab **Draf Surat Pengantar** untuk mengisi detail surat dan mengunduh file **.docx**."
                )

        durasi_ms = round((time.time() - t0) * 1000, 1)
        balasan_lengkap = f"{balasan}\n\n`intent: {intent_code}` | `score: {skor:.2f}` | `latency: {durasi_ms} ms`"

        st.session_state.messages.append({"role": "assistant", "content": balasan_lengkap})
        st.session_state.logs.append({
            "pesan": prompt,
            "intent": intent_code,
            "score": round(skor, 3),
            "latency_ms": durasi_ms,
        })
        with st.chat_message("assistant"):
            st.markdown(balasan_lengkap)

    if st.session_state.logs:
        st.subheader("Log Interaksi")
        st.dataframe(pd.DataFrame(st.session_state.logs), use_container_width=True)

with tab_mitra:
    if not profil:
        st.warning("Isi profil mahasiswa di sidebar lalu klik **Jalankan** untuk menampilkan grafik dan rekap mitra.")
    else:
        abaikan_lokasi = st.checkbox("Tampilkan semua lokasi untuk jurusan ini", value=False)
        mitra_tampil, catatan_m = filter_mitra_relasional(
            jurusan=profil["prodi"],
            bidang=None,
            lokasi=None if abaikan_lokasi else (profil["lokasi"] or None),
            perusahaan=None,
            hanya_aktif=False,
        )
        for c in catatan_m:
            st.info(c)

        if mitra_tampil.empty:
            st.warning("Belum ada data mitra yang cocok dengan kombinasi filter ini.")
        else:
            aktif_tampil = mitra_tampil[mitra_tampil["mou_aktif"]]
            mitra_plot = mitra_tampil.assign(
                status_mou=mitra_tampil["mou_aktif"].map({True: "Aktif", False: "Tidak Aktif"})
            )
            col_l, col_r = st.columns(2)
            with col_l:
                if aktif_tampil.empty:
                    st.info("Tidak ada kuota MoU aktif pada filter ini.")
                else:
                    fig_kuota = px.bar(
                        aktif_tampil.groupby(["bidang", "lokasi"], as_index=False)["kuota"].sum(),
                        x="bidang",
                        y="kuota",
                        color="lokasi",
                        title=f"Kuota Aktif per Bidang & Lokasi ({profil['prodi']})",
                    )
                    st.plotly_chart(fig_kuota, use_container_width=True)
            with col_r:
                fig_mou = px.pie(
                    mitra_plot,
                    names="status_mou",
                    title=f"Proporsi Status MoU Mitra ({profil['prodi']})",
                )
                st.plotly_chart(fig_mou, use_container_width=True)
            st.dataframe(mitra_tampil, use_container_width=True)

with tab_surat:
    if not profil:
        st.warning("Isi profil mahasiswa di sidebar lalu klik **Jalankan** terlebih dahulu.")
    else:
        opsi_mitra, _ = filter_mitra_relasional(
            jurusan=profil["prodi"],
            lokasi=profil["lokasi"] or None,
            hanya_aktif=True,
        )
        daftar_mitra_surat = opsi_mitra["nama"].tolist() if not opsi_mitra.empty else aktif_df["nama"].tolist()

        col_s1, col_s2, col_s3 = st.columns(3)
        mitra_pilih = col_s1.selectbox("Pilih Mitra Tujuan", [""] + daftar_mitra_surat, index=0)
        nomor_surat = col_s2.text_input("Nomor Surat", value="")
        perihal_surat = col_s3.text_input("Perihal", value="")

        col_a1, col_a2 = st.columns(2)
        tujuan_resmi = col_a1.text_input("Jabatan Tujuan Surat", value="")
        alamat_tujuan = col_a2.text_input("Alamat Instansi / Perusahaan", value="")

        col_t1, col_t2, col_t3 = st.columns(3)
        tgl_mulai_val = col_t1.date_input("Pilih Tanggal Mulai", value=None, format="DD/MM/YYYY")
        tgl_selesai_val = col_t2.date_input("Pilih Tanggal Selesai", value=None, format="DD/MM/YYYY")
        tahun_ak = col_t3.text_input("Tahun Akademik", value="")

        col_p1, col_p2, col_p3 = st.columns(3)
        pejabat_ttd = col_p1.selectbox(
            "Atas Nama (a.n Dekan)",
            ["", "Wakil Dekan I Bidang Akademik", "Wakil Dekan II", "Wakil Dekan III", "Dekan"],
            index=0,
        )
        nama_pejabat = col_p2.text_input("Nama Pejabat", value="")
        nip_pejabat = col_p3.text_input("NIP Pejabat", value="")
        pakai_bsre = st.checkbox("Sertakan catatan tanda tangan elektronik BSrE / BSSN", value=False)

        tgl_mulai_str = format_tanggal_id(tgl_mulai_val)
        tgl_selesai_str = format_tanggal_id(tgl_selesai_val)

        if st.button("Buat Draf Surat (.docx)", type="primary"):
            if tgl_mulai_val and tgl_selesai_val and tgl_selesai_val < tgl_mulai_val:
                st.error("Tanggal selesai tidak boleh lebih awal dari tanggal mulai.")
            else:
                docx_bytes = build_surat_docx(
                    nama=profil["nama"],
                    nim=profil["nim"],
                    prodi=profil["prodi"],
                    semester=profil["semester"],
                    mitra=mitra_pilih.strip(),
                    tujuan_resmi=tujuan_resmi.strip(),
                    alamat_tujuan=alamat_tujuan.strip(),
                    perihal=perihal_surat.strip(),
                    nomor_surat=nomor_surat.strip(),
                    tanggal_mulai=tgl_mulai_str,
                    tanggal_selesai=tgl_selesai_str,
                    tahun_akademik=tahun_ak.strip(),
                    pejabat_ttd=pejabat_ttd.strip(),
                    nama_pejabat=nama_pejabat.strip(),
                    nip_pejabat=nip_pejabat.strip(),
                    pakai_bsre=pakai_bsre,
                )
                st.session_state.draf_surat_aktif = {
                    "mitra": mitra_pilih.strip(),
                    "tujuan_resmi": tujuan_resmi.strip(),
                    "alamat_tujuan": alamat_tujuan.strip(),
                    "perihal": perihal_surat.strip(),
                    "nomor_surat": nomor_surat.strip(),
                    "tgl_mulai": tgl_mulai_str,
                    "tgl_selesai": tgl_selesai_str,
                    "ta": tahun_ak.strip(),
                    "pejabat": pejabat_ttd.strip(),
                    "nama_pejabat": nama_pejabat.strip(),
                    "nip_pejabat": nip_pejabat.strip(),
                    "bsre": pakai_bsre,
                    "docx": docx_bytes,
                }

        if st.session_state.draf_surat_aktif:
            d = st.session_state.draf_surat_aktif
            sem_txt = ROMAWI_SEMESTER.get(profil["semester"], str(profil["semester"])) if profil["semester"] else "____"
            if d["tgl_mulai"] and d["tgl_selesai"]:
                tgl_range_html = f"{d['tgl_mulai']} s.d. {d['tgl_selesai']}"
            elif d["tgl_mulai"] or d["tgl_selesai"]:
                tgl_range_html = d["tgl_mulai"] or d["tgl_selesai"]
            else:
                tgl_range_html = "____ s.d. ____"

            bsre_html = (
                '<p style="font-size:11px;color:#4b5563;margin-top:16px;">'
                "Dokumen ini ditandatangani secara elektronik menggunakan Sertifikat Elektronik "
                "yang diterbitkan oleh Balai Sertifikasi Elektronik (BSrE), Badan Siber dan Sandi Negara (BSSN)."
                "</p>"
                if d["bsre"]
                else ""
            )
            st.markdown(
                f"""
                <div style="border:1px solid #cbd5e1;padding:28px 36px;border-radius:6px;background:#ffffff;color:#111827;font-family:'Times New Roman',serif;">
                  <div style="text-align:center;border-bottom:3px double #111827;padding-bottom:8px;margin-bottom:14px;">
                    <div style="font-size:12px;font-weight:700;">KEMENTERIAN AGAMA REPUBLIK INDONESIA</div>
                    <div style="font-size:14px;font-weight:700;">UNIVERSITAS ISLAM NEGERI</div>
                    <div style="font-size:14px;font-weight:700;">SUNAN GUNUNG DJATI BANDUNG</div>
                    <div style="font-size:13px;font-weight:700;">FAKULTAS SAINS DAN TEKNOLOGI</div>
                    <div style="font-size:10px;">Jalan A.H. Nasution No. 105 Cibiru Bandung 40614 Telp. 022-7800525 Fax. 022-7803936 website: http://uinsgd.ac.id</div>
                  </div>
                  <table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:10px;">
                    <tr><td style="width:90px;">Nomor</td><td style="width:12px;">:</td><td>{d["nomor_surat"] or "B-____/Un.05/III.7/PP.00.9/____/____"}</td></tr>
                    <tr><td>Lampiran</td><td>:</td><td>-</td></tr>
                    <tr><td>Perihal</td><td>:</td><td>{d["perihal"] or "__________________________"}</td></tr>
                  </table>
                  <div style="font-size:13px;margin-bottom:10px;">{tanggal_indonesia()}</div>
                  <div style="font-size:13px;margin-bottom:12px;">
                    Kepada Yth.<br>
                    {d["tujuan_resmi"] or "__________________________"}<br>
                    {d["mitra"] or "__________________________"}<br>
                    {d["alamat_tujuan"]}
                  </div>
                  <div style="font-size:13px;margin-bottom:6px;">Assalamu'alaikum Wr.Wb</div>
                  <div style="font-size:13px;margin-bottom:6px;">Dekan Fakultas Sains dan Teknologi UIN Sunan Gunung Djati Bandung, dengan ini menerangkan bahwa :</div>
                  <table style="width:100%;border-collapse:collapse;font-size:13px;margin:6px 0 10px 0;">
                    <tr><td style="width:110px;">Nama</td><td>: {profil["nama"]}</td></tr>
                    <tr><td>NIM</td><td>: {profil["nim"]}</td></tr>
                    <tr><td>Semester</td><td>: {sem_txt}</td></tr>
                    <tr><td>Jurusan</td><td>: {profil["prodi"]}</td></tr>
                  </table>
                  <div style="font-size:13px;text-align:justify;margin-bottom:8px;">
                    Adalah mahasiswa aktif pada Fakultas Sains dan Teknologi UIN Sunan Gunung Djati Bandung Tahun Akademik {d["ta"] or "____/____"},
                    bermaksud memohon izin untuk mengadakan {(d["perihal"] or "kegiatan magang/PKL").lower()} di Instansi/Perusahaan yang Bapak/Ibu pimpin,
                    yang akan dilaksanakan pada tanggal {tgl_range_html}. Besar harapan kami,
                    Bapak/Ibu dapat memberikan izin kepada mahasiswa kami dalam pelaksanaan kegiatan tersebut.
                  </div>
                  <div style="font-size:13px;margin-bottom:4px;">Demikian surat ini kami sampaikan, atas perkenan dan kerjasamanya kami ucapkan terimakasih.</div>
                  <div style="font-size:13px;margin-bottom:14px;">Wassalamu'alaikum Wr. Wb.</div>
                  <div style="margin-left:52%;font-size:13px;">
                    <div>a.n Dekan</div>
                    <div>{d["pejabat"] or "__________________________"},</div>
                    <div style="margin:36px 0 6px 0;color:#6b7280;font-style:italic;">[ Ruang Tanda Tangan / E-Sign ]</div>
                    <div><b><u>{d["nama_pejabat"] or "__________________________"}</u></b></div>
                    <div>NIP. {d["nip_pejabat"] or "__________________________"}</div>
                  </div>
                  <div style="margin-top:16px;font-size:12px;">
                    <b>Tembusan</b><br>
                    Dekan Fakultas Sains dan Teknologi UIN Sunan Gunung Djati Bandung;
                  </div>
                  {bsre_html}
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.download_button(
                "Unduh Draf Surat (.docx)",
                data=d["docx"],
                file_name=f"Surat_Pengantar_Magang_{profil['nim']}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )