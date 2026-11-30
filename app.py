# -*- coding: utf-8 -*-
"""
Dashboard Business Intelligence Analytics
Sebaran Profil Peserta Lulusan E-Learning on Grant Management Financed by
World Bank Foreign Loan - Pusdiklat Anggaran dan Perbendaharaan (BPPK, Kemenkeu)

Pertanyaan bisnis (P) dan KPI - satu KPI untuk setiap pertanyaan:
  P1 Berapa jumlah lulusan, provinsi, pulau, dan instansi asal lulusan?            KPI 1 Jumlah lulusan
  P2 Bagaimana tren jumlah lulusan per bulan selama Juli–November 2026?            KPI 2 Rata-rata lulusan per bulan
     (periode pada P2 mengikuti bulan yang ada di data)
  P3 Bagaimana tren jumlah lulusan per bulan untuk setiap provinsi dan instansi?  KPI 3 Provinsi aktif per bulan
  P4 Provinsi dan instansi apa yang termasuk top 5 berdasarkan jumlah lulusan?    KPI 4 Porsi top 5 provinsi
  P5 Berapa kontribusi lulusan untuk setiap jenis kelamin, kelompok usia, dan     KPI 5 Porsi lulusan perempuan
     generasi?

Sumber data : data/processed/lulusan_bersih.csv (data mart 10 kolom), keluaran widget Save Data pada workflow
              Orange workflow_sebaran_profil_lulusan_wb.ows (input: export_39.csv, simpanan CSV dari ekspor KLC2).
              hasil_validasi.csv (Unit 3) tetap disimpan di repositori sebagai bukti, tetapi tidak dibaca dashboard.
Pembaruan   : cukup unggah lulusan_bersih.csv terbaru ke folder data/processed di GitHub; app.py tidak perlu
              diubah. Semua angka, jawaban, pemeriksaan, dan tanggal data ikut diperbarui.
Tanggal data: dibaca otomatis dari tanggal unggahan (commit) terakhir file data/processed/lulusan_bersih.csv
              di GitHub, zona WIB. Bila tidak dapat dibaca, dipakai bulan terakhir pada data. Bulan pada tanggal
              data ditandai belum penuh (*), kecuali tanggal data jatuh pada hari terakhir bulan itu.
Jawaban     : jawaban P1-P5 di bawah setiap pertanyaan dihitung ulang dari data (dan filter) setiap kali
              halaman dimuat.
Referensi   : data/ref/ref_instansi.xlsx dipakai di Orange (Unit 6) dan tidak diunggah. Dasar jenis instansi:
              UU 20/2023 tentang ASN; nama kementerian: Perpres 139/2024 dan 92/2025; nama pemda: Kepmendagri
              300.2.2-2138/2025. data/ref/ref_provinsi.csv (38 provinsi Kepmendagri 300.2.2-2138/2025 beserta
              pulaunya, dan baris "00" untuk NIK tidak valid) dipakai di Orange (Unit 6) dan di dashboard.
Peta        : data/ref/provinsi_indonesia.geojson, batas provinsi yang disederhanakan dari repositori
              cahyadsn/wilayah (lisensi MIT), hanya untuk tampilan; bukan batas wilayah resmi.
Tema        : template Pusdiklat Anggaran dan Perbendaharaan 2026 (biru #0174BE, emas #F0CC53); banner dan ikon
              diambil dari file template (folder assets). Dashboard tetap berjalan bila folder assets dihapus.
Privasi     : nama, NIK, NIP, email, tanggal lahir, dan nomor sertifikat dibuang di Orange (Unit 7) sebelum data
              disimpan; provinsi disimpan sebagai nama provinsi saja. Grafik dan tabel hanya tampil bila hasil
              filter berisi minimal K_MIN lulusan.
Interaksi   : klik provinsi di peta, batang, atau baris matriks untuk memfilter seluruh dashboard; filter juga dapat
              diatur di panel samping; klik legenda grafik garis untuk menyorot satu garis.
Penyusun    : Amanah Khairiyah (Pengembang Teknologi Pembelajaran Ahli Muda), November 2026
"""
import base64
import calendar
import hashlib
import html
import json
import re
import subprocess
import time
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

T0 = time.perf_counter()
BASE = Path(__file__).resolve().parent
F_DATA = BASE / "data" / "processed" / "lulusan_bersih.csv"
F_DATA_REPO = F_DATA.relative_to(BASE).as_posix()        # jalur file data di repositori GitHub
F_PROV = BASE / "data" / "ref" / "ref_provinsi.csv"
F_GEO = BASE / "data" / "ref" / "provinsi_indonesia.geojson"
F_BANNER = BASE / "assets" / "banner_pusdiklat_ap.jpg"
F_IKON = BASE / "assets" / "ikon_instagram.png"
# Tanggal data mengikuti unggahan (commit) terakhir file lulusan_bersih.csv di GitHub. REPO_GITHUB dipakai bila
# alamat repositori tidak dapat dibaca dari salinan git lokal.
REPO_GITHUB = "ririihannah/sebaran-profil-lulusan-elearning-wb"
K_MIN = 5  # ambang minimum lulusan pada hasil filter untuk menampilkan grafik dan tabel
BELUM = "Belum ada tanggal"
TIDAK_DIKETAHUI = "Tidak diketahui (NIK tidak valid)"
PULAU_TAK = "Tidak diketahui"

PERTANYAAN = {
    "P1": "Berapa jumlah lulusan, provinsi, pulau, dan instansi asal lulusan?",
    "P2": "Bagaimana tren jumlah lulusan per bulan selama {periode}?",
    "P3": "Bagaimana tren jumlah lulusan per bulan untuk setiap provinsi dan instansi?",
    "P4": "Provinsi dan instansi apa yang termasuk top 5 berdasarkan jumlah lulusan?",
    "P5": "Berapa kontribusi lulusan untuk setiap jenis kelamin, kelompok usia, dan generasi?",
}

# Palet mengikuti template Pusdiklat AP. Kategorikal: urutan lolos uji buta warna (CVD) untuk pasangan bertetangga;
# ordinal dan sekuensial: satu hue terang -> gelap. Warna dengan kontras < 3:1 selalu disertai label angka atau tabel.
BIRU, BIRU_TUA, BIRU_MUDA = "#0174BE", "#0A3A63", "#DCEAF7"
EMAS, EMAS_TUA = "#F0CC53", "#A67C00"          # emas template untuk pita/aksen; emas tua untuk garis di latar putih
ABU = "#B8C2CC"
KATEGORI = ["#0174BE", "#00B894", "#E07A2E", "#EE7FAC", "#F2A600", "#008A17"]
ORDINAL = ["#86B9E2", "#559DD6", "#2A82C8", "#0B65A9", "#0A4473"]
TEKS, GRID = "#1F2937", "#E5E7EB"
WARNA_TOP5 = KATEGORI[:5]
WARNA_JK = {"Laki-laki": "#00B894", "Perempuan": "#E07A2E"}
KELAS_SEL = ["0", "1–2", "3–5", "6–9", "≥ 10"]
WARNA_SEL = ["#E5E7EB", "#86B9E2", "#4F97D3", "#0B65A9", "#0A3A63"]   # 0 abu-abu; lalu satu hue terang -> gelap

URUT_USIA = ["<= 20", "21-30", "31-40", "41-50", "51-60", "> 60"]
URUT_GEN = ["Gen Z (1997-2012)", "Milenial (1981-1996)", "Gen X (1965-1980)", "Baby Boomer (1946-1964)"]
URUT_JENIS = ["Instansi Pusat", "Pemda Provinsi", "Pemda Kabupaten/Kota", "Pemda (level tidak teridentifikasi)",
              "Non-pemerintah/lainnya", "Tidak teridentifikasi"]
URUT_PULAU = ["Sumatera", "Jawa", "Bali dan Nusa Tenggara", "Kalimantan", "Sulawesi", "Maluku", "Papua", PULAU_TAK]
BULAN = {"01": "Jan", "02": "Feb", "03": "Mar", "04": "Apr", "05": "Mei", "06": "Jun",
         "07": "Jul", "08": "Agu", "09": "Sep", "10": "Okt", "11": "Nov", "12": "Des"}
BULAN_PANJANG = {"01": "Januari", "02": "Februari", "03": "Maret", "04": "April", "05": "Mei", "06": "Juni",
                 "07": "Juli", "08": "Agustus", "09": "September", "10": "Oktober", "11": "November",
                 "12": "Desember"}


# ------------------------------------------------------------------ tanggal data = unggahan terakhir file data
WIB = timezone(timedelta(hours=7))


def _tanggal_wib(teks_iso: str) -> str:
    return datetime.fromisoformat(teks_iso.strip().replace("Z", "+00:00")).astimezone(WIB).date().isoformat()


def _git(*argumen: str) -> str:
    """Jalankan git hanya bila folder aplikasi adalah salinan repositori (ada .git); hasil kosong bila gagal."""
    if not (BASE / ".git").exists():
        return ""
    try:
        hasil = subprocess.run(["git", "-C", str(BASE), *argumen], capture_output=True, text=True, timeout=3)
        return hasil.stdout.strip() if hasil.returncode == 0 else ""
    except Exception:
        return ""


def _repo_github() -> str:
    try:
        teks = (BASE / ".git" / "config").read_text(encoding="utf-8")
        m = re.search(r"github\.com[:/]+([\w.-]+/[\w.-]+?)(?:\.git)?\s*$", teks, re.M)
        if m:
            return m.group(1)
    except OSError:
        pass
    return REPO_GITHUB


def _tanggal_git_lokal():
    """(tanggal WIB, pasti) dari commit terakhir yang mengubah file data pada salinan git lokal.
    pasti=False bila commit itu batas salinan dangkal (shallow clone): git tidak dapat memastikan file data
    benar-benar diubah pada commit itu."""
    keluaran = _git("log", "-1", "--format=%H %cI", "--", F_DATA_REPO)
    if " " not in keluaran:
        return None, False
    sha, iso = keluaran.split(" ", 1)
    try:
        tgl = _tanggal_wib(iso)
    except ValueError:
        return None, False
    jalur = _git("rev-parse", "--git-path", "shallow")
    f_batas = (BASE / jalur) if jalur else None
    batas = set(f_batas.read_text().split()) if f_batas is not None and f_batas.is_file() else set()
    return tgl, sha not in batas


@st.cache_data(ttl=300, show_spinner=False)
def tanggal_unggah(repo: str, kunci: str):
    """Tanggal (WIB) unggahan terakhir file data: dari git lokal, lalu dari GitHub API. None bila gagal."""
    lokal, pasti = _tanggal_git_lokal()
    if lokal and pasti:
        return lokal
    try:
        alamat = (f"https://api.github.com/repos/{repo}/commits?path={urllib.parse.quote(F_DATA_REPO)}"
                  "&per_page=1")
        permintaan = urllib.request.Request(alamat, headers={"User-Agent": "dashboard-lulusan-wb",
                                                             "Accept": "application/vnd.github+json"})
        with urllib.request.urlopen(permintaan, timeout=4) as jawaban:
            isi = json.loads(jawaban.read().decode("utf-8"))
        if isi:
            return _tanggal_wib(isi[0]["commit"]["committer"]["date"])
    except Exception:
        pass
    return lokal      # salinan dangkal tanpa akses API: perkiraan terbaik; None bila tidak ada salinan git


st.set_page_config(page_title="Dashboard Profil Lulusan E-Learning Grant Management WB",
                   page_icon="📊", layout="wide")

st.markdown(f"""<style>
div[data-testid="stMetricValue"] {{font-size: 1.65rem; color: {BIRU_TUA};}}
.catatan {{color:#4B5563; font-size:0.85rem;}}
.tanya {{background:#EEF5FC; color:{BIRU_TUA}; border-left:5px solid {EMAS}; border-radius:6px;
        padding:0.45rem 0.8rem; margin:0.2rem 0 0.7rem 0; font-size:0.95rem;}}
.jawab {{background:#FFFBEB; color:{TEKS}; border-left:5px solid {BIRU}; border-radius:6px;
         padding:0.5rem 0.85rem; margin:-0.35rem 0 0.9rem 0; font-size:0.95rem; line-height:1.55;}}
.jawab b {{color:{BIRU_TUA};}}
.jawab .ket {{display:block; color:#4B5563; font-size:0.84rem; margin-top:0.3rem;}}
.kpi-grid {{display:grid; grid-template-columns:repeat(5, minmax(0, 1fr)); gap:0.75rem; margin-bottom:0.9rem;}}
@media (max-width: 1000px) {{ .kpi-grid {{grid-template-columns:repeat(2, minmax(0, 1fr));}} }}
.kpi-kartu {{border:1px solid #D6E4F2; border-top:4px solid {BIRU}; border-radius:10px; padding:0.65rem 0.85rem;
            background:#FFFFFF;}}
.kpi-label {{font-size:0.86rem; color:#374151; line-height:1.3;}}
.kpi-no {{background:{BIRU}; color:#FFFFFF; border-radius:4px; padding:0.05rem 0.35rem; font-size:0.72rem;
         font-weight:700; margin-right:0.3rem;}}
.kpi-nilai {{font-size:1.8rem; font-weight:700; color:{BIRU_TUA}; line-height:1.25; margin:0.2rem 0 0.15rem 0;}}
.kpi-sub {{font-size:0.8rem; color:#4B5563; line-height:1.35;}}
.banner {{border-radius:10px; padding:1.5rem 1.8rem 1.3rem 1.8rem; background-size:cover;
         background-position:center right; border-bottom:7px solid {EMAS}; margin:0 0 0.8rem 0;}}
.banner-org {{color:{BIRU}; font-weight:700; font-size:0.9rem; letter-spacing:0.02em;}}
.banner-judul {{color:{BIRU_TUA}; font-weight:800; font-size:2.05rem; line-height:1.2; margin:0.25rem 0 0.4rem 0;}}
.banner-sub {{color:#374151; font-size:0.95rem; max-width:62%;}}
.pita {{background:{BIRU}; border-top:7px solid {EMAS}; color:{EMAS}; font-weight:700; font-size:1.2rem;
       display:flex; justify-content:space-between; align-items:center; padding:0.75rem 1.6rem;
       border-radius:0 0 8px 8px; margin-top:0.4rem;}}
.pita img {{height:28px; vertical-align:middle; margin-right:0.4rem;}}
/* teks emas di atas biru = kontras 3,2:1, sehingga dibuat >= 19px tebal (kategori teks besar WCAG, batas 3:1) */
</style>""", unsafe_allow_html=True)


# ------------------------------------------------------------------ data
def versi_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()[:10]


@st.cache_data(show_spinner=False)
def muat(path: str, versi: str) -> pd.DataFrame:
    return pd.read_csv(path, keep_default_na=False, na_values=[""])


@st.cache_data(show_spinner=False)
def muat_teks(path: str, versi: str) -> pd.DataFrame:
    return pd.read_csv(path, dtype=str, keep_default_na=False)


@st.cache_data(show_spinner=False)
def muat_geo(path: str, versi: str) -> dict:
    return json.loads(Path(path).read_text(encoding="utf-8"))


@st.cache_data(show_spinner=False)
def gambar_b64(path: str) -> str:
    p = Path(path)
    return base64.b64encode(p.read_bytes()).decode() if p.exists() else ""


VERSI = versi_file(F_DATA)
df_all = muat(str(F_DATA), VERSI)
ref_prov = muat_teks(str(F_PROV), versi_file(F_PROV))
GEO = muat_geo(str(F_GEO), versi_file(F_GEO))
PULAU = dict(zip(ref_prov["Provinsi"], ref_prov["Pulau"]))
PROV_RESMI = [p for p in ref_prov["Provinsi"] if p != TIDAK_DIKETAHUI]
N_PULAU_RESMI = len([p for p in URUT_PULAU if p != PULAU_TAK])
TITIK = pd.DataFrame([f["properties"] for f in GEO["features"]])          # koordinat ibu kota provinsi
SEMUA_BULAN = sorted(b for b in df_all["Bulan_TTD"].unique() if b != BELUM)
RENTANG_PENUH = (SEMUA_BULAN[0], SEMUA_BULAN[-1])
N_BELUM_ALL = int((df_all["Bulan_TTD"] == BELUM).sum())
MAKS_PROV = int(df_all.loc[df_all["Provinsi"] != TIDAK_DIKETAHUI, "Provinsi"].value_counts().max())
SATU_TAHUN = len({b[:4] for b in SEMUA_BULAN}) == 1

# tanggal data = unggahan (commit) terakhir file lulusan_bersih.csv; bila tidak terbaca, bulan terakhir pada data
_tgl = tanggal_unggah(_repo_github(), _git("rev-parse", "HEAD") + VERSI)
TANGGAL_PASTI = bool(_tgl)
if _tgl:
    TANGGAL_EKSPOR = f"{int(_tgl[8:10])} {BULAN_PANJANG[_tgl[5:7]]} {_tgl[:4]}"
    BULAN_EKSPOR = _tgl[:7]
else:
    BULAN_EKSPOR = SEMUA_BULAN[-1]
    TANGGAL_EKSPOR = f"{BULAN_PANJANG[BULAN_EKSPOR[5:7]]} {BULAN_EKSPOR[:4]}"
# Bulan data belum penuh bila tanggal data jatuh sebelum hari terakhir bulan itu. Data per hari terakhir bulan
# (misalnya 30 November) dihitung sebagai bulan penuh. Bila tanggal tidak terbaca, bulan terakhir dianggap mungkin
# belum lengkap.
AKHIR_BULAN = bool(_tgl) and int(_tgl[8:10]) == calendar.monthrange(int(_tgl[:4]), int(_tgl[5:7]))[1]
BULAN_PARSIAL = None if AKHIR_BULAN else BULAN_EKSPOR


def _batas_geo(geo: dict) -> dict:
    """Kotak batas seluruh provinsi; dipakai agar proyeksi peta pas dengan lebar wadah (responsif)."""
    xs, ys = [], []

    def jalan(c):
        if c and isinstance(c[0], (int, float)):
            xs.append(c[0])
            ys.append(c[1])
        else:
            for d in c:
                jalan(d)
    for f in geo["features"]:
        jalan(f["geometry"]["coordinates"])
    return {"type": "Feature", "properties": {},
            "geometry": {"type": "MultiPoint", "coordinates": [[min(xs), min(ys)], [max(xs), max(ys)]]}}


BATAS_PETA = _batas_geo(GEO)


def fmt_pct(x: float) -> str:
    return f"{x:.1f}".replace(".", ",") + "%"


def fmt_des(x: float) -> str:
    return f"{x:.1f}".replace(".", ",")


def label_bulan(kode: str) -> str:
    if not kode[:4].isdigit():
        return kode
    teks = f"{BULAN[kode[5:7]]} {kode[:4]}"
    return teks + "*" if kode == BULAN_PARSIAL else teks


def periode(bulan: list) -> str:
    if not bulan:
        return "-"
    a, b = bulan[0], bulan[-1]
    if a[:4] == b[:4]:
        return f"{BULAN_PANJANG[a[5:7]]}–{BULAN_PANJANG[b[5:7]]} {b[:4]}"
    return f"{BULAN_PANJANG[a[5:7]]} {a[:4]}–{BULAN_PANJANG[b[5:7]]} {b[:4]}"


def tanya(kode: str):
    teks = PERTANYAAN[kode].replace("{periode}", periode(SEMUA_BULAN))
    st.markdown(f"<div class='tanya'><b>Pertanyaan bisnis {kode}</b> · {teks}</div>",
                unsafe_allow_html=True)


# ------------------------------------------------------------------ filter (panel samping + klik grafik)
FILTER = [  # kunci session_state, kolom data mart, label, urutan tampil
    ("f_prov", "Provinsi", "Provinsi asal", None),
    ("f_pulau", "Pulau", "Pulau", URUT_PULAU),
    ("f_instansi", "Instansi_Induk", "Instansi induk", None),
    ("f_jenis", "Jenis_Instansi", "Jenis instansi", URUT_JENIS),
    ("f_jk", "Jenis_Kelamin", "Jenis kelamin", None),
    ("f_usia", "Kelompok_Usia", "Kelompok usia", URUT_USIA),
    ("f_gen", "Generasi", "Generasi", URUT_GEN),
]


def opsi_kolom(kolom, urutan=None):
    ada = set(df_all[kolom].dropna())
    if urutan:
        return [o for o in urutan if o in ada]
    return sorted(ada, key=lambda x: (x == TIDAK_DIKETAHUI, x))


OPSI = {k: opsi_kolom(kol, ur) for k, kol, _, ur in FILTER}
for _k, *_ in FILTER:
    st.session_state.setdefault(_k, [])


def hapus_filter():
    for k, *_ in FILTER:
        st.session_state[k] = []
    st.session_state["f_bulan"] = RENTANG_PENUH
    st.session_state["f_belum"] = True


def dari_grafik(kunci_grafik: str, kunci_filter: str, kolom: str, params: list):
    """Callback klik grafik (cross-filter): nilai yang diklik menjadi isi filter di panel samping.
    Klik area kosong melepas pilihan, sehingga filter dari grafik itu dikosongkan."""
    def cb():
        state = st.session_state.get(kunci_grafik)
        nilai = []
        for p in params:
            try:
                pilihan = state["selection"][p] or []
            except (KeyError, TypeError):
                pilihan = []
            for d in pilihan:
                v = d.get(kolom) if isinstance(d, dict) else None
                if v is not None and v not in nilai:
                    nilai.append(v)
        if kunci_filter == "f_bulan":
            st.session_state["f_bulan"] = (min(nilai), max(nilai)) if nilai else RENTANG_PENUH
            return
        sah = [v for v in nilai if v in OPSI[kunci_filter]]
        if nilai and not sah:
            return                      # misalnya klik provinsi tanpa lulusan: filter tidak berubah
        st.session_state[kunci_filter] = sah
    return cb


st.sidebar.header("Filter")
st.sidebar.caption("Kosongkan filter untuk menampilkan semua lulusan. Klik provinsi di peta, batang, atau baris "
                   "matriks untuk mengisi filter secara otomatis.")
for _k, _kol, _label, _ in FILTER:
    st.sidebar.multiselect(_label, OPSI[_k], key=_k, placeholder="Semua")
# nilai bawaan diberikan lewat parameter value (bukan Session State) agar penggeser tetap berupa rentang setelah rerun
if len(SEMUA_BULAN) > 1:
    b0, b1 = st.sidebar.select_slider("Rentang bulan sertifikat (TTD)", options=SEMUA_BULAN, key="f_bulan",
                                      value=RENTANG_PENUH, format_func=label_bulan)
else:
    b0, b1 = RENTANG_PENUH
ikut_belum = st.sidebar.checkbox(f"Sertakan lulusan yang sertifikatnya belum bertanggal ({N_BELUM_ALL})",
                                 key="f_belum", value=True,
                                 help="Hanya berlaku bila rentang bulan mencakup semua bulan. Saat rentang bulan "
                                      "dipersempit (misalnya dengan mengklik satu bulan), yang dihitung hanya lulusan "
                                      "bertanggal pada rentang itu.")
rentang_penuh = (b0, b1) == RENTANG_PENUH
st.sidebar.button("Hapus semua filter", on_click=hapus_filter, key="hapus_samping")

mask = pd.Series(True, index=df_all.index)
for _k, _kol, _, _ in FILTER:
    if st.session_state[_k]:
        mask &= df_all[_kol].isin(st.session_state[_k])
bertanggal = df_all["Bulan_TTD"] != BELUM
mask &= (bertanggal & (df_all["Bulan_TTD"] >= b0) & (df_all["Bulan_TTD"] <= b1)) | (~bertanggal & ikut_belum & rentang_penuh)
df = df_all[mask]
n = len(df)
BULAN_AKTIF = [b for b in SEMUA_BULAN if b0 <= b <= b1]
# kunci grafik ikut berubah saat filter berubah, sehingga pilihan klik selalu dimulai dari keadaan kosong
VER = hashlib.md5(json.dumps([st.session_state[k] for k, *_ in FILTER] + [[b0, b1], ikut_belum]).encode()).hexdigest()[:8]
st.sidebar.markdown(f"**{n} dari {len(df_all)} lulusan** sesuai filter.")
st.sidebar.markdown("---")
st.sidebar.caption(f"Sumber: ekspor sertifikat KLC2 ({TANGGAL_EKSPOR}), diolah di Orange Data Mining. "
                   "Data tanpa identitas pribadi.")


def filter_aktif() -> list:
    aktif = []
    for k, _kol, label, _ in FILTER:
        v = st.session_state[k]
        if v:
            aktif.append(f"**{label}**: {', '.join(v[:3])}" + (f" (+{len(v) - 3})" if len(v) > 3 else ""))
    if not rentang_penuh:
        rentang = label_bulan(b0).rstrip('*') + ("" if b0 == b1 else "–" + label_bulan(b1).rstrip('*'))
        aktif.append(f"**Bulan TTD**: {rentang} (hanya lulusan bertanggal)")
    elif not ikut_belum:
        aktif.append("**tanpa** lulusan belum bertanggal")
    return aktif


# ------------------------------------------------------------------ helper data
def hitung(data, kolom, urutan=None):
    t = data[kolom].value_counts().rename_axis(kolom).reset_index(name="Jumlah")
    if urutan:
        t[kolom] = pd.Categorical(t[kolom], [u for u in urutan if u in set(t[kolom])], ordered=True)
        t = t.sort_values(kolom)
    tot = t["Jumlah"].sum()
    t["Persen"] = (t["Jumlah"] / tot * 100).round(1) if tot else 0.0
    t["Label"] = t["Jumlah"].astype(str) + " (" + t["Persen"].map(fmt_pct) + ")"
    return t


def tren(data):
    """Jumlah lulusan per bulan TTD; bulan tanpa lulusan tetap tampil (nilai 0)."""
    dd = data[data["Bulan_TTD"] != BELUM]
    tb = (dd["Bulan_TTD"].value_counts().reindex(BULAN_AKTIF, fill_value=0)
          .rename_axis("Kode").reset_index(name="Jumlah"))
    tb["Bulan"] = tb["Kode"].map(label_bulan)
    tb["Kumulatif"] = tb["Jumlah"].cumsum()
    tot = max(len(data), 1)
    tb["Persen"] = (tb["Jumlah"] / tot * 100).round(1)
    return tb


def peringkat(data, kolom):
    """Peringkat nilai kolom menurut jumlah lulusan; nilai sama diurutkan alfabetis (peringkat kompetisi).
    Untuk instansi, hanya instansi induk bernama jelas; untuk provinsi, tanpa 'Tidak diketahui'.
    Persen dihitung terhadap seluruh lulusan pada filter."""
    tot = max(len(data), 1)
    if kolom == "Instansi_Induk":
        d = data[data["Nama_Instansi_Jelas"] == "Ya"]
        t = (d.groupby(kolom).agg(Jumlah=(kolom, "size"), Jenis_Instansi=("Jenis_Instansi", lambda s: s.mode().iloc[0]))
             .reset_index())
    else:
        d = data[data[kolom] != TIDAK_DIKETAHUI]
        t = d.groupby(kolom).agg(Jumlah=(kolom, "size")).reset_index()
        t["Pulau"] = t[kolom].map(PULAU)
    t = t.sort_values(["Jumlah", kolom], ascending=[False, True]).reset_index(drop=True)
    t.insert(0, "Peringkat", t["Jumlah"].rank(method="min", ascending=False).astype(int))
    t["Persen"] = (t["Jumlah"] / tot * 100).round(1)
    t["Label"] = t["Jumlah"].astype(str) + " (" + t["Persen"].map(fmt_pct) + ")"
    return t


def warna_tetap(kolom, nama):
    """Warna mengikuti entitas: top 5 keseluruhan selalu memakai warna yang sama; entitas lain yang masuk
    top 5 karena filter mendapat warna sisa sesuai urutan peringkat."""
    tetap = {x: WARNA_TOP5[i] for i, x in enumerate(peringkat(df_all, kolom)[kolom].head(5))}
    sisa = [w for w in WARNA_TOP5 if w not in {tetap[x] for x in nama if x in tetap}]
    return {x: tetap[x] if x in tetap else sisa.pop(0) for x in nama}


def kelas_sel(j: int) -> str:
    return "0" if j == 0 else ("1–2" if j <= 2 else ("3–5" if j <= 5 else ("6–9" if j <= 9 else "≥ 10")))


def tabel_provinsi(data):
    """Jumlah lulusan per provinsi asal: 38 provinsi (termasuk yang 0) urut terbanyak, lalu Tidak diketahui."""
    hit = data["Provinsi"].value_counts()
    tot = max(len(data), 1)
    t = pd.DataFrame({"Provinsi": PROV_RESMI})
    t["Jumlah"] = t["Provinsi"].map(hit).fillna(0).astype(int)
    t = t.sort_values(["Jumlah", "Provinsi"], ascending=[False, True])
    if hit.get(TIDAK_DIKETAHUI, 0):
        t = pd.concat([t, pd.DataFrame({"Provinsi": [TIDAK_DIKETAHUI], "Jumlah": [int(hit[TIDAK_DIKETAHUI])]})])
    t["Pulau"] = t["Provinsi"].map(PULAU)
    t["Persen"] = (t["Jumlah"] / tot * 100).round(1)
    t["Label"] = t["Jumlah"].astype(str) + " (" + t["Persen"].map(fmt_pct) + ")"
    return t.reset_index(drop=True)[["Provinsi", "Pulau", "Jumlah", "Persen", "Label"]]


def matriks(data, kolom, baris, nama_jumlah):
    """Matriks kolom (provinsi/instansi) x bulan TTD dalam format panjang, ditambah kolom Belum ada tanggal.
    Dua baris ringkasan di bawah dihitung dari seluruh data pada filter, bukan hanya baris yang ditampilkan:
    total lulusan per bulan dan jumlah provinsi/instansi yang menghasilkan minimal 1 lulusan pada bulan itu."""
    kolom_bulan = BULAN_AKTIF + ([BELUM] if (data["Bulan_TTD"] == BELUM).any() else [])
    ct = pd.crosstab(data[kolom], data["Bulan_TTD"]).reindex(index=baris, columns=kolom_bulan, fill_value=0)
    ct.index.name = kolom
    tot = ct.sum(axis=1)
    p = ct.reset_index().melt(id_vars=kolom, var_name="Kode", value_name="Jumlah")
    p["Bulan"] = p["Kode"].map(label_bulan)
    p["Baris"] = p[kolom] + " (" + p[kolom].map(tot).astype(str) + ")"
    p["Kelas"] = p["Jumlah"].map(kelas_sel)
    # baris ringkasan: total lulusan dan jumlah provinsi/instansi aktif per bulan
    sah = data[data[kolom] != TIDAK_DIKETAHUI]
    total = data["Bulan_TTD"].value_counts().reindex(kolom_bulan, fill_value=0)
    aktif_bln = sah.groupby("Bulan_TTD")[kolom].nunique().reindex(kolom_bulan, fill_value=0)
    lbl_total, lbl_aktif = f"Total lulusan ({int(total.sum())})", f"{nama_jumlah} ({sah[kolom].nunique()})"
    ringkas = pd.DataFrame(
        [{"Baris": lbl_total, "Kode": k, "Jumlah": int(total[k]), "Arti": "Total lulusan pada bulan ini"}
         for k in kolom_bulan]
        + [{"Baris": lbl_aktif, "Kode": k, "Jumlah": int(aktif_bln[k]),
            "Arti": f"{nama_jumlah} yang menghasilkan minimal 1 lulusan"} for k in kolom_bulan])
    ringkas["Bulan"] = ringkas["Kode"].map(label_bulan)
    urut = [f"{b} ({tot[b]})" for b in baris] + [lbl_total, lbl_aktif]
    tabel = ct.rename(columns=label_bulan).assign(Total=tot).reset_index()
    tabel = pd.concat([tabel, pd.DataFrame(
        [{kolom: "Total lulusan", **{label_bulan(k): int(total[k]) for k in kolom_bulan}, "Total": int(total.sum())},
         {kolom: nama_jumlah, **{label_bulan(k): int(aktif_bln[k]) for k in kolom_bulan},
          "Total": int(sah[kolom].nunique())}])], ignore_index=True)
    return p, ringkas, urut, [label_bulan(b) for b in kolom_bulan], tabel


# ------------------------------------------------------------------ helper grafik
def _luminans(hexc: str) -> float:
    rgb = [int(hexc.lstrip("#")[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    lin = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def teks_kontras(latar: str) -> str:
    """Pilih teks putih atau gelap, mana yang kontrasnya lebih tinggi terhadap warna latar."""
    l_bg = _luminans(latar)
    putih = 1.05 / (l_bg + 0.05)
    gelap = (l_bg + 0.05) / (_luminans(TEKS) + 0.05)
    return "#FFFFFF" if putih >= gelap else TEKS


def batang_h(t, kolom, judul_x="Jumlah lulusan", warna=BIRU, urut="-x", tinggi_baris=26, pilih=None):
    if t.empty:
        return None
    t = t.assign(**{kolom: t[kolom].astype(str)})
    sort = urut if urut != "kategori" else list(t[kolom])
    dasar = alt.Chart(t).encode(
        y=alt.Y(f"{kolom}:N", sort=sort, title=None, scale=alt.Scale(paddingInner=0.25),
                axis=alt.Axis(labelLimit=330, labelColor=TEKS)),
        x=alt.X("Jumlah:Q", title=judul_x, scale=alt.Scale(domain=[0, t["Jumlah"].max() * 1.5]),
                axis=alt.Axis(tickMinStep=1, gridColor=GRID)),
        tooltip=[alt.Tooltip(f"{kolom}:N", title="Kategori"), alt.Tooltip("Jumlah:Q"),
                 alt.Tooltip("Persen:Q", title="Persen (%)", format=".1f")])
    batang = dasar.mark_bar(cornerRadiusEnd=4, color=warna, cursor="pointer" if pilih else "default")
    teks = dasar.mark_text(align="left", dx=4, color=TEKS, fontSize=12).encode(text="Label:N")
    if pilih:
        batang = batang.add_params(alt.selection_point(name=pilih, fields=[kolom], on="click"))
        teks = teks.add_params(alt.selection_point(name=pilih + "_t", fields=[kolom], on="click"))
    return (batang + teks).properties(height=alt.Step(tinggi_baris))


def batang_ordinal(t, kolom, urutan, judul, pilih=None):
    t = t.assign(**{kolom: t[kolom].astype(str)})
    dom = [u for u in urutan if u in set(t[kolom])]
    rng = ORDINAL[-len(dom):] if len(dom) <= len(ORDINAL) else ORDINAL
    dasar = alt.Chart(t).encode(
        x=alt.X(f"{kolom}:N", sort=dom, title=judul, scale=alt.Scale(paddingInner=0.35),
                axis=alt.Axis(labelAngle=0, labelColor=TEKS, labelLimit=220)),
        y=alt.Y("Jumlah:Q", title="Jumlah lulusan", scale=alt.Scale(domain=[0, t["Jumlah"].max() * 1.2]),
                axis=alt.Axis(tickMinStep=1, gridColor=GRID)),
        tooltip=[alt.Tooltip(f"{kolom}:N", title="Kategori"), "Jumlah:Q",
                 alt.Tooltip("Persen:Q", title="Persen (%)", format=".1f")])
    b = dasar.mark_bar(cornerRadiusEnd=4, cursor="pointer" if pilih else "default").encode(
        color=alt.Color(f"{kolom}:N", scale=alt.Scale(domain=dom, range=rng), legend=None))
    tx = dasar.mark_text(dy=-8, color=TEKS, fontSize=12).encode(text="Label:N")
    if pilih:
        b = b.add_params(alt.selection_point(name=pilih, fields=[kolom], on="click"))
        tx = tx.add_params(alt.selection_point(name=pilih + "_t", fields=[kolom], on="click"))
    return (b + tx).properties(height=300)


def batang_proporsi(t, kolom, warna: dict, tinggi=70, pilih=None):
    """Satu batang 100% bertumpuk dengan label jumlah (persen) di dalam segmen."""
    if t.empty:
        return None
    t = t.assign(**{kolom: t[kolom].astype(str)}, Kelompok="Lulusan")
    dom = [x for x in warna if x in set(t[kolom])]
    t["Urut"] = t[kolom].map({x: i for i, x in enumerate(dom)})
    t["Warna_teks"] = t[kolom].map(lambda x: teks_kontras(warna[x]))
    seg = alt.Chart(t).mark_bar(size=46, stroke="white", strokeWidth=2,
                                cursor="pointer" if pilih else "default").encode(
        x=alt.X("Jumlah:Q", stack="normalize", title=None, axis=None),
        y=alt.Y("Kelompok:N", title=None, axis=None),
        color=alt.Color(f"{kolom}:N", scale=alt.Scale(domain=dom, range=[warna[x] for x in dom]),
                        legend=alt.Legend(title=None, orient="bottom", labelLimit=420)),
        order=alt.Order("Urut:Q"),
        tooltip=[alt.Tooltip(f"{kolom}:N", title="Kategori"), "Jumlah:Q",
                 alt.Tooltip("Persen:Q", title="Persen (%)", format=".1f")])
    lab = alt.Chart(t).mark_text(fontSize=13, fontWeight="bold").encode(
        x=alt.X("Jumlah:Q", stack="normalize", bandPosition=0.5), y="Kelompok:N",
        detail=f"{kolom}:N", order=alt.Order("Urut:Q"), text="Label:N",
        color=alt.Color("Warna_teks:N", scale=None))
    if pilih:
        seg = seg.add_params(alt.selection_point(name=pilih, fields=[kolom], on="click"))
        lab = lab.add_params(alt.selection_point(name=pilih + "_t", fields=[kolom], on="click"))
    return (seg + lab).properties(height=tinggi)


def peta_provinsi(tp):
    """Peta simbol proporsional: luas lingkaran sebanding dengan jumlah lulusan (cocok untuk data jumlah; peta
    warna/choropleth lebih cocok untuk rasio). Klik provinsi atau lingkaran untuk memfilter dashboard."""
    nilai = tp.set_index("Provinsi")[["Jumlah", "Persen"]].to_dict("index")
    dipilih = set(st.session_state["f_prov"])
    fitur = []
    for f in GEO["features"]:
        p = f["properties"]["Provinsi"]
        v = nilai.get(p, {"Jumlah": 0, "Persen": 0.0})
        fitur.append({"type": "Feature", "geometry": f["geometry"], "Provinsi": p, "Pulau": PULAU.get(p, ""),
                      "Jumlah": int(v["Jumlah"]), "Persen": float(v["Persen"]), "Dipilih": p in dipilih})
    tip = [alt.Tooltip("Provinsi:N"), alt.Tooltip("Pulau:N"), alt.Tooltip("Jumlah:Q", title="Jumlah lulusan"),
           alt.Tooltip("Persen:Q", title="Persen dari lulusan (%)", format=".1f")]
    klik_peta = alt.selection_point(name="klik_peta", fields=["Provinsi"], on="click")
    poligon = alt.Chart(alt.Data(values=fitur)).mark_geoshape(cursor="pointer").encode(
        color=alt.condition("datum.Jumlah > 0", alt.value(BIRU_MUDA), alt.value("#EEEEEE")),
        stroke=alt.condition("datum.Dipilih", alt.value(BIRU_TUA), alt.value("white")),
        strokeWidth=alt.condition("datum.Dipilih", alt.value(2.0), alt.value(0.7)),
        tooltip=tip).add_params(klik_peta)
    titik = TITIK[["Provinsi", "Lintang", "Bujur"]].merge(tp[["Provinsi", "Pulau", "Jumlah", "Persen"]],
                                                          on="Provinsi", how="left")
    titik = titik[titik["Jumlah"].fillna(0) > 0]
    klik_titik = alt.selection_point(name="klik_titik", fields=["Provinsi"], on="click")
    lingkaran = alt.Chart(titik).mark_circle(color=BIRU, opacity=0.85, stroke="white", strokeWidth=1,
                                             cursor="pointer").encode(
        longitude="Bujur:Q", latitude="Lintang:Q",
        size=alt.Size("Jumlah:Q", scale=alt.Scale(domain=[0, MAKS_PROV], range=[0, 1400]),
                      legend=alt.Legend(title="Jumlah lulusan", orient="bottom-left",
                                        values=[v for v in (1, 10, 30) if v <= MAKS_PROV],
                                        labelColor=TEKS, titleColor=TEKS)),
        tooltip=tip).add_params(klik_titik)
    return alt.layer(poligon, lingkaran).project(
        type="mercator", fit=BATAS_PETA, extent={"expr": "[[8, 8], [width - 8, height - 8]]"}).properties(height=380)


def grafik_matriks(p, kolom, urut_baris, x_dom, pilih, ringkas=None):
    ada_ringkas = ringkas is not None and len(ringkas) > 0
    tebal = json.dumps(urut_baris[-2:] if ada_ringkas else [])     # label baris ringkasan dicetak tebal
    rect = alt.Chart(p).mark_rect(stroke="white", strokeWidth=2, cornerRadius=3, cursor="pointer").encode(
        x=alt.X("Bulan:N", sort=x_dom, title=None, axis=alt.Axis(orient="top", labelAngle=0, labelColor=TEKS,
                                                                 labelLimit=160, domain=False, ticks=False)),
        y=alt.Y("Baris:N", sort=urut_baris, title=None, axis=alt.Axis(
            labelLimit=330, labelColor=TEKS, domain=False, ticks=False,
            labelFontWeight=alt.ExprRef(expr=f"indexof({tebal}, datum.value) >= 0 ? 'bold' : 'normal'"))),
        color=alt.Color("Kelas:N", scale=alt.Scale(domain=KELAS_SEL, range=WARNA_SEL),
                        legend=alt.Legend(title="Jumlah lulusan per sel", orient="bottom", direction="horizontal",
                                          labelColor=TEKS, titleColor=TEKS)),
        tooltip=[alt.Tooltip(f"{kolom}:N", title=kolom.replace("_", " ")), "Bulan:N", "Jumlah:Q"]
    ).add_params(alt.selection_point(name=pilih, fields=[kolom], on="click"))
    angka = alt.Chart(p).mark_text(fontSize=12).encode(
        x=alt.X("Bulan:N", sort=x_dom), y=alt.Y("Baris:N", sort=urut_baris), text="Jumlah:Q",
        color=alt.condition(alt.FieldOneOfPredicate(field="Kelas", oneOf=[k for k, w in zip(KELAS_SEL, WARNA_SEL)
                                                                            if teks_kontras(w) == "#FFFFFF"]),
                            alt.value("#FFFFFF"), alt.value(TEKS))
    ).add_params(alt.selection_point(name=pilih + "_t", fields=[kolom], on="click"))
    lapis = [rect, angka]
    if ada_ringkas:
        # baris ringkasan: latar emas muda dan angka tebal, tidak ikut klik-untuk-memfilter
        dasar = alt.Chart(ringkas).encode(x=alt.X("Bulan:N", sort=x_dom), y=alt.Y("Baris:N", sort=urut_baris))
        lapis += [dasar.mark_rect(color="#FBF1CF", stroke="white", strokeWidth=2, cornerRadius=3).encode(
                      tooltip=[alt.Tooltip("Arti:N", title="Baris"), "Bulan:N", "Jumlah:Q"]),
                  dasar.mark_text(fontSize=12, fontWeight="bold", color=TEKS).encode(text="Jumlah:Q")]
    return alt.layer(*lapis).properties(height=alt.Step(26))


def garis_top5(data, kolom, nama, judul_legenda):
    """Grafik garis jumlah lulusan per bulan untuk 5 entitas teratas; klik legenda untuk menyorot."""
    d = data[data[kolom].isin(nama)]
    ct = pd.crosstab(d[kolom], d["Bulan_TTD"]).reindex(index=nama, columns=BULAN_AKTIF, fill_value=0)
    p = ct.rename_axis(kolom).reset_index().melt(id_vars=kolom, var_name="Kode", value_name="Jumlah")
    p["Bulan"] = p["Kode"].map(label_bulan)
    wt = warna_tetap(kolom, nama)
    sorot = alt.selection_point(fields=[kolom], bind="legend")
    dasar = alt.Chart(p).encode(
        x=alt.X("Bulan:N", sort=[label_bulan(b) for b in BULAN_AKTIF], title="Bulan tanggal sertifikat (TTD)",
                axis=alt.Axis(labelAngle=0, labelColor=TEKS)),
        y=alt.Y("Jumlah:Q", title="Jumlah lulusan", scale=alt.Scale(domain=[0, max(p["Jumlah"].max(), 1) * 1.15]),
                axis=alt.Axis(tickMinStep=1, gridColor=GRID)),
        color=alt.Color(f"{kolom}:N", sort=nama, scale=alt.Scale(domain=nama, range=[wt[x] for x in nama]),
                        legend=alt.Legend(title=judul_legenda, orient="bottom", columns=3, labelLimit=300,
                                          symbolStrokeWidth=3)),
        opacity=alt.condition(sorot, alt.value(1.0), alt.value(0.12)),
        tooltip=[alt.Tooltip(f"{kolom}:N", title=judul_legenda), "Bulan:N", "Jumlah:Q"])
    return (dasar.mark_line(strokeWidth=2.5).add_params(sorot)
            + dasar.mark_point(filled=True, size=70, stroke="white", strokeWidth=1.5)).properties(height=300)


def tampil(chart, tabel=None, judul_tabel="Lihat tabel", klik=None):
    """Tampilkan grafik. klik = (nama grafik, kunci filter, kolom, [param]) untuk mengaktifkan klik-untuk-memfilter."""
    if chart is None:
        st.info("Tidak ada data untuk filter ini.")
        return
    if klik:
        nama, kunci_filter, kolom, params = klik
        key = f"{nama}_{VER}"
        st.altair_chart(chart, width="stretch", key=key, on_select=dari_grafik(key, kunci_filter, kolom, params))
    else:
        st.altair_chart(chart, width="stretch")
    if tabel is not None:
        with st.expander(judul_tabel):
            st.dataframe(tabel.drop(columns=["Label"], errors="ignore"), hide_index=True, width="stretch")


# ------------------------------------------------------------------ banner, filter aktif, KPI
JUDUL = "Dashboard Profil Lulusan E-Learning Grant Management (World Bank)"
SUBJUDUL = ("Sebaran Profil Peserta Lulusan E-Learning on Grant Management Financed by World Bank Foreign Loan · "
            f"data lulusan KLC2 per {TANGGAL_EKSPOR}")
_banner = gambar_b64(str(F_BANNER))
if _banner:
    st.markdown(f"""<div class='banner' style="background-image: linear-gradient(90deg, rgba(255,255,255,0.97) 0%,
        rgba(255,255,255,0.90) 48%, rgba(255,255,255,0.35) 100%), url('data:image/jpeg;base64,{_banner}');">
        <div class='banner-org'>PUSDIKLAT ANGGARAN DAN PERBENDAHARAAN · BPPK KEMENTERIAN KEUANGAN</div>
        <div class='banner-judul' role='heading' aria-level='1'>{JUDUL}</div>
        <div class='banner-sub'>{SUBJUDUL}</div></div>""", unsafe_allow_html=True)
else:
    st.title(JUDUL)
    st.markdown(f"**{SUBJUDUL}** · Pusdiklat Anggaran dan Perbendaharaan")
aktif = filter_aktif()
# wadah ini selalu dibuat (juga saat tanpa filter) agar jumlah elemen di atas tab tetap sama;
# bila jumlahnya berubah, tab yang sedang dibuka kembali ke tab pertama setiap kali grafik diklik
area_filter = st.container()
if aktif:
    c1, c2 = area_filter.columns([6, 1], vertical_alignment="center")
    c1.markdown("🔎 Filter aktif: " + " · ".join(aktif) + f" → **{n} lulusan**")
    c2.button("Hapus filter", on_click=hapus_filter, key="hapus_atas")

if n == 0:
    st.warning("Tidak ada lulusan yang sesuai kombinasi filter. Kurangi filter di panel samping atau klik Hapus filter.")
    st.stop()
if n < K_MIN:
    st.warning(f"Hasil filter hanya {n} lulusan, kurang dari {K_MIN}. Grafik dan tabel disembunyikan untuk mencegah "
               "identifikasi ulang. Longgarkan filter atau klik Hapus filter.")
    st.stop()

tb = tren(df)
n_bertanggal = int(tb["Jumlah"].sum())
n_belum = n - n_bertanggal
jelas = df.loc[df["Nama_Instansi_Jelas"] == "Ya", "Instansi_Induk"].value_counts()
tanpa = df.loc[df["Nama_Instansi_Jelas"] != "Ya", "Instansi_Induk"].value_counts()
n_satu = int((jelas == 1).sum())
n_prov = int(df.loc[df["Provinsi"] != TIDAK_DIKETAHUI, "Provinsi"].nunique())
n_tak = int((df["Provinsi"] == TIDAK_DIKETAHUI).sum())
n_pulau = int(df.loc[df["Pulau"] != PULAU_TAK, "Pulau"].nunique())
d_bt = df[df["Bulan_TTD"] != BELUM]
rata_bulan = n_bertanggal / max(len(BULAN_AKTIF), 1)
puncak = tb.loc[tb["Jumlah"].idxmax()] if n_bertanggal else None
prov_aktif = (d_bt[d_bt["Provinsi"] != TIDAK_DIKETAHUI].groupby("Bulan_TTD")["Provinsi"].nunique()
              .reindex(BULAN_AKTIF, fill_value=0))
inst_aktif = (d_bt[d_bt["Nama_Instansi_Jelas"] == "Ya"].groupby("Bulan_TTD")["Instansi_Induk"].nunique()
              .reindex(BULAN_AKTIF, fill_value=0))
rk_prov = peringkat(df, "Provinsi")
rk_inst = peringkat(df, "Instansi_Induk")
porsi_top5_prov = rk_prov["Jumlah"].head(5).sum() / n * 100
porsi_top5_inst = rk_inst["Jumlah"].head(5).sum() / n * 100
porsi_p = (df["Jenis_Kelamin"] == "Perempuan").mean() * 100

KPI = [
    ("KPI 1", "Jumlah lulusan · P1", f"{n}", f"{n_prov} provinsi · {n_pulau} pulau · {len(jelas)} instansi induk",
     "Jumlah baris data mart (satu baris = satu lulusan) per tanggal ekspor, beserta jumlah provinsi asal, pulau, dan "
     "instansi induk bernama jelas. Arah yang diharapkan: naik."),
    ("KPI 2", "Rata-rata lulusan per bulan · P2", fmt_des(rata_bulan),
     f"puncak {puncak['Bulan'].rstrip('*')}: {int(puncak['Jumlah'])} lulusan" if puncak is not None else "-",
     "Lulusan bertanggal ÷ jumlah bulan pada rentang terpilih. "
     + ("Bulan terakhir hanya sampai tanggal data. " if BULAN_PARSIAL in SEMUA_BULAN else "")
     + "Arah yang diharapkan: naik dan stabil."),
    ("KPI 3", "Provinsi aktif per bulan · P3", fmt_des(prov_aktif.mean()) if len(prov_aktif) else "-",
     f"instansi induk aktif {fmt_des(inst_aktif.mean()) if len(inst_aktif) else '-'} per bulan",
     "Rata-rata jumlah provinsi asal (dan instansi induk) yang menghasilkan minimal 1 lulusan dalam sebulan. Arah yang "
     "diharapkan: naik."),
    ("KPI 4", "Porsi top 5 provinsi · P4", fmt_pct(porsi_top5_prov), f"top 5 instansi induk {fmt_pct(porsi_top5_inst)}",
     "Lulusan 5 provinsi (dan 5 instansi induk) teratas ÷ seluruh lulusan; mengukur konsentrasi. Arah yang diharapkan: "
     "turun, artinya sebaran makin merata."),
    ("KPI 5", "Porsi lulusan perempuan · P5", fmt_pct(porsi_p), f"laki-laki {fmt_pct(100 - porsi_p)}",
     "Lulusan perempuan ÷ seluruh lulusan. Kontribusi kelompok usia dan generasi ada di tab P5. Arah yang diharapkan: "
     "mendekati proporsi peserta yang ditargetkan."),
]
st.markdown("<div class='kpi-grid'>" + "".join(
    f"<div class='kpi-kartu' title='{ket}'><div class='kpi-label'><span class='kpi-no'>{no}</span>{label}</div>"
    f"<div class='kpi-nilai'>{nilai}</div><div class='kpi-sub'>{sub}</div></div>"
    for no, label, nilai, sub, ket in KPI) + "</div>", unsafe_allow_html=True)



# ------------------------------------------------------------------ jawaban otomatis P1-P5
# Semua kalimat dihitung dari df (data sesuai filter), jadi ikut berubah saat data baru diunggah atau filter diubah.
def kapital(teks: str) -> str:
    return teks[:1].upper() + teks[1:] if teks else teks


def esc(teks) -> str:
    return html.escape(str(teks))


def gabung(bagian: list) -> str:
    """['a', 'b', 'c'] -> 'a, b, dan c'."""
    bagian = [b for b in bagian if b]
    if len(bagian) <= 2:
        return " dan ".join(bagian)
    return ", ".join(bagian[:-1]) + ", dan " + bagian[-1]


def nama_bulan(kode: str) -> str:
    """Nama bulan untuk kalimat jawaban; tahun ditulis bila data mencakup lebih dari satu tahun."""
    nama = BULAN_PANJANG[kode[5:7]]
    return nama if SATU_TAHUN else f"{nama} {kode[:4]}"


def pct_n(v) -> str:
    return f"{int(v)} ({fmt_pct(v / n * 100)})"


def pola(seri: pd.Series, satuan: str) -> str:
    """Pola deret bulanan (indeks = kode bulan, nilai = jumlah) dalam satu frasa, huruf kecil di awal."""
    kode, nilai = list(seri.index), [int(v) for v in seri.values]
    if len(nilai) == 1:
        return f"tercatat {nilai[0]} {satuan} pada {nama_bulan(kode[0])}"
    if len(set(nilai)) == 1:
        return f"sama setiap bulan, yaitu {nilai[0]} {satuan}"
    tinggi, rendah = max(nilai), min(nilai)
    p0 = nilai.index(tinggi)
    p1 = len(nilai) - 1 - nilai[::-1].index(tinggi)
    puncak = gabung([nama_bulan(k) for k, v in zip(kode, nilai) if v == tinggi])
    naik = all(a <= b for a, b in zip(nilai[:p0], nilai[1:p0 + 1]))
    turun = all(a >= b for a, b in zip(nilai[p1:-1], nilai[p1 + 1:]))
    datar = all(v == tinggi for v in nilai[p0:p1 + 1])
    awal = f"{nilai[0]} {satuan} pada {nama_bulan(kode[0])}"
    ekor = list(zip(kode[p1 + 1:], nilai[p1 + 1:]))          # bulan-bulan sesudah puncak
    # sesudah puncak: sebut setiap bulan bila paling banyak 3 bulan, misalnya "48 pada Oktober dan 32 pada November"
    akhir = (gabung([f"{v} pada {nama_bulan(k)}" for k, v in ekor]) if 0 < len(ekor) <= 3
             else f"{nilai[-1]} pada {nama_bulan(kode[-1])}")
    if naik and turun and datar:
        if p0 == 0:
            return f"turun dari {tinggi} {satuan} pada {puncak} menjadi {akhir}"
        if p1 == len(nilai) - 1:
            return f"naik dari {awal} menjadi {tinggi} pada {puncak}"
        return f"naik dari {awal} menjadi {tinggi} pada {puncak} (puncak), lalu turun menjadi {akhir}"
    lembah = gabung([nama_bulan(k) for k, v in zip(kode, nilai) if v == rendah])
    return f"naik-turun: tertinggi pada {puncak} ({tinggi} {satuan}), terendah pada {lembah} ({rendah})"


def catatan_parsial(kode_b: str) -> str:
    return (f"{nama_bulan(kode_b)} baru tercatat sampai {TANGGAL_EKSPOR}" if TANGGAL_PASTI
            else f"data {nama_bulan(kode_b)} mungkin belum lengkap")


def ringkas_kelompok(seri: pd.Series, urutan: list, label, nama_kel: str) -> str:
    """Kontribusi kelompok: terbanyak, berikutnya, dan paling sedikit (jumlah sama ditangani)."""
    s = seri[seri > 0]
    if s.empty:
        return ""
    urut = sorted(s.items(), key=lambda kv: (-kv[1], urutan.index(kv[0]) if kv[0] in urutan else 99))
    if len(urut) == 1:
        return f"seluruhnya {nama_kel} {label(urut[0][0])}: {pct_n(urut[0][1])}"
    maks = urut[0][1]
    atas = [k for k, v in urut if v == maks]
    sisa = [(k, v) for k, v in urut if v != maks]
    if len(atas) > 1:
        teks = f"{nama_kel} terbanyak {gabung([label(k) for k in atas])}, masing-masing {pct_n(maks)}"
    else:
        teks = f"{nama_kel} terbanyak {label(atas[0])}: {pct_n(maks)}"
    if len(sisa) in (1, 2):
        teks += ", lalu " + gabung([f"{label(k)}: {pct_n(v)}" for k, v in sisa])
    elif len(sisa) > 2:
        teks += f", lalu {label(sisa[0][0])}: {pct_n(sisa[0][1])}; paling sedikit {label(sisa[-1][0])}: {pct_n(sisa[-1][1])}"
    return teks


def jawab(kode: str, isi: str, ket: str = "", awalan: bool = True):
    """Kotak jawaban tepat di bawah pertanyaan. Saat filter aktif, jawaban diawali 'Pada filter ini'."""
    teks = ("Pada filter ini, " + isi) if (aktif and awalan) else kapital(isi)
    st.markdown(f"<div class='jawab'><b>Jawaban {kode}</b> · {teks}"
                + (f"<span class='ket'>{ket}</span>" if ket else "") + "</div>", unsafe_allow_html=True)


def jawaban_p1():
    isi = (f"ada <b>{n} lulusan</b> dari {n_prov} provinsi asal (dari {len(PROV_RESMI)} provinsi), {n_pulau} kelompok "
           f"pulau (dari {N_PULAU_RESMI}), dan {len(jelas)} instansi induk bernama jelas.")

    def baris(label, seri):
        """Satu baris 'Label terbanyak: A x (p%) dan B y (q%).' untuk provinsi, pulau, dan instansi."""
        seri = seri[seri > 0]
        if seri.empty:
            return ""
        if len(seri) == 1:
            return f"<br>{label}: seluruhnya dari {esc(seri.index[0])}, {pct_n(seri.iloc[0])}."
        return f"<br>{label} terbanyak: " + gabung([f"{esc(k)} {pct_n(v)}" for k, v in seri.head(2).items()]) + "."
    isi += baris("Provinsi", rk_prov.set_index("Provinsi")["Jumlah"])
    isi += baris("Pulau", df.loc[df["Pulau"] != PULAU_TAK, "Pulau"].value_counts())
    isi += baris("Instansi", rk_inst.set_index("Instansi_Induk")["Jumlah"])
    jen = df["Jenis_Instansi"].value_counts()
    if len(jen):
        k, v = jen.index[0], int(jen.iloc[0])
        if v == n:
            isi += f" Seluruhnya dari {esc(k).lower()}."
        else:
            isi += f" {'Sebagian besar' if v / n > 0.5 else 'Terbanyak'} dari {esc(k).lower()}: {pct_n(v)}."
    jawab("P1", isi)


def jawaban_p2():
    if n_bertanggal == 0:
        jawab("P2", "belum ada lulusan yang sertifikatnya bertanggal, jadi tren bulanan belum dapat dibaca.")
        return
    seri = tb.set_index("Kode")["Jumlah"]
    kode = list(seri.index)
    ket = ("Bulan diambil dari tanggal tanda tangan (TTD) sertifikat. Tanda tangan bisa dilakukan serentak, jadi "
           "bulan TTD tidak selalu sama dengan bulan selesai belajar.")
    if n_belum:
        ket += (f" {n_belum} lulusan belum punya tanggal sertifikat, jadi tidak masuk grafik bulanan, tetapi tetap "
                "dihitung pada total.")
    if len(kode) == 1:
        awal = "filter bulan hanya memilih" if not rentang_penuh else "data baru mencakup"
        isi = f"{awal} {nama_bulan(kode[0])}: {int(seri.iloc[0])} lulusan"
        isi += (f" ({catatan_parsial(kode[0])})." if kode[0] == BULAN_PARSIAL else ".")
        if not rentang_penuh:
            isi += " Hapus filter bulan untuk melihat tren semua bulan."
        jawab("P2", isi, ket, awalan=False)
        return
    par = kode[-1] if kode[-1] == BULAN_PARSIAL else None
    lengkap = seri.drop(par) if par else seri
    if len(lengkap) == 1:
        isi = f"{nama_bulan(lengkap.index[0])} tercatat {int(lengkap.iloc[0])} lulusan."
    else:
        isi = f"jumlah lulusan per bulan {pola(lengkap, 'lulusan')}."
    if par:
        j = int(seri[par])
        isi += f" {kapital(catatan_parsial(par))} ({j} lulusan)"
        isi += (", dan sudah melampaui bulan-bulan sebelumnya." if j > lengkap.max()
                else ", jadi angkanya masih bisa bertambah.")
    isi += f" Rata-rata <b>{fmt_des(rata_bulan)} lulusan per bulan</b> (KPI 2, garis putus-putus emas)."
    jawab("P2", isi, ket)


def jawaban_p3():
    if n_bertanggal == 0:
        jawab("P3", "belum ada lulusan yang sertifikatnya bertanggal, jadi tren bulanan belum dapat dibaca.")
        return
    kode = list(BULAN_AKTIF)
    par = kode[-1] if len(kode) > 1 and kode[-1] == BULAN_PARSIAL else None
    # dua blok setara, masing-masing satu baris: provinsi asal lalu instansi induk. Setiap blok berisi tren bulanan
    # jumlah entitas yang menghasilkan lulusan, rata-ratanya per bulan, dan entitas terbanyak. Tren dan rata-rata
    # dilewati bila filter hanya berisi satu entitas (nilainya selalu 0 atau 1).
    blok = []
    for seri, satuan, n_ent, rk, kol, nama_rata, kpi in [
            (prov_aktif, "provinsi asal", n_prov, rk_prov, "Provinsi", "provinsi", " (KPI 3)"),
            (inst_aktif, "instansi induk", len(jelas), rk_inst, "Instansi_Induk", "instansi induk", "")]:
        unit = satuan.split()[0]
        kal = []
        if len(kode) > 1 and n_ent > 1:
            lengkap = seri.drop(par) if par else seri
            if len(lengkap) == 1:
                t = f"lulusan bulan {nama_bulan(lengkap.index[0])} berasal dari {int(lengkap.iloc[0])} {satuan}"
            else:
                t = f"jumlah {satuan} yang menghasilkan lulusan {pola(lengkap, unit)}"
            if par:
                t += f"; {catatan_parsial(par)}: {int(seri[par])} {unit}"
            kal.append(t + ".")
            rata = f"{fmt_des(seri.mean())} {nama_rata}"
            kal.append(f"rata-rata {'<b>' + rata + '</b>' if kpi else rata} aktif per bulan{kpi}.")
        if not rk.empty:
            nama, tot = rk.loc[0, kol], int(rk.loc[0, "Jumlah"])
            t = (f"{'salah satu ' if int((rk['Jumlah'] == tot).sum()) > 1 else ''}{satuan} terbanyak adalah "
                 f"{esc(nama)} dengan {tot} lulusan")
            per_bulan = d_bt.loc[d_bt[kol] == nama, "Bulan_TTD"].value_counts().reindex(kode, fill_value=0)
            puncak = [k for k, v in per_bulan.items() if v == per_bulan.max()]
            if len(kode) > 1 and per_bulan.max() >= 2 and len(puncak) <= 2:
                t += f", paling banyak pada {gabung([nama_bulan(k) for k in puncak])} ({int(per_bulan.max())})"
            kal.append(t + ".")
        if kal:
            blok.append(" ".join([kal[0]] + [kapital(k) for k in kal[1:]]))
    if len(kode) == 1:
        awal = "filter bulan hanya memilih" if not rentang_penuh else "data baru mencakup"
        isi = (f"{awal} {nama_bulan(kode[0])}: {int(prov_aktif.iloc[0])} provinsi asal dan "
               f"{int(inst_aktif.iloc[0])} instansi induk menghasilkan lulusan."
               + "".join("<br>" + kapital(b) for b in blok))
        awalan = False
    else:
        isi = (blok[0] + "".join("<br>" + kapital(b) for b in blok[1:])) if blok else ""
        awalan = True
    sel = pd.concat([d_bt[d_bt["Provinsi"] != TIDAK_DIKETAHUI].groupby(["Provinsi", "Bulan_TTD"]).size(),
                     d_bt[d_bt["Nama_Instansi_Jelas"] == "Ya"].groupby(["Instansi_Induk", "Bulan_TTD"]).size()])
    ket = ("Sebagian besar angka bulanan per provinsi atau instansi hanya 1–2 lulusan, jadi naik-turunnya mudah "
           "dipengaruhi satu rombongan peserta. " if len(sel) and (sel <= 2).mean() >= 0.5 else "")
    ket += "Rincian setiap provinsi dan instansi ada pada matriks di bawah."
    jawab("P3", isi, ket, awalan=awalan)


def jawaban_p4():
    bag, ket = [], []
    for rk, kol, label, porsi, kpi in [(rk_prov, "Provinsi", "provinsi asal", porsi_top5_prov, " (nilai KPI 4)"),
                                       (rk_inst, "Instansi_Induk", "instansi induk", porsi_top5_inst, "")]:
        if rk.empty:
            continue
        top = rk.head(5)
        daftar = " · ".join(f"{int(r.Peringkat)}. {esc(getattr(r, kol))} {int(r.Jumlah)} lulusan"
                            for r in top.itertuples())
        judul = f"top 5 {label}" if len(rk) >= 5 else f"hanya ada {len(rk)} {label}"
        subjek = {1: f"{label} ini", 2: f"kedua {label} ini", 3: f"ketiga {label} ini", 4: f"keempat {label} ini",
                  5: f"kelima {label} ini"}[len(top)]
        bag.append(f"{judul}: {daftar}. {kapital(subjek)} menyumbang {int(top['Jumlah'].sum())} dari {n} lulusan, "
                   f"atau <b>{fmt_pct(porsi)}</b>{kpi}.")
        if len(rk) > 5 and rk.loc[4, "Jumlah"] == rk.loc[5, "Jumlah"]:
            k = int((rk["Jumlah"] == rk.loc[4, "Jumlah"]).sum())
            ket.append(f"Peringkat 5 {label} seri: {k} entri sama-sama {int(rk.loc[4, 'Jumlah'])} lulusan; urutan "
                       "ditentukan alfabetis.")
    if not bag:
        return
    jawab("P4", " ".join([bag[0]] + [kapital(b) for b in bag[1:]]), " ".join(ket))


def jawaban_p5():
    jk = df["Jenis_Kelamin"].value_counts()
    if len(jk) == 1:
        isi = f"semua {n} lulusan {esc(jk.index[0]).lower()} (porsi perempuan <b>{fmt_pct(porsi_p)}</b>, KPI 5)."
    else:
        isi = (f"laki-laki {pct_n(jk.get('Laki-laki', 0))} dan perempuan {int(jk.get('Perempuan', 0))} "
               f"(<b>{fmt_pct(porsi_p)}</b>, KPI 5).")
    usia = ringkas_kelompok(df["Kelompok_Usia"].value_counts(), URUT_USIA,
                            lambda k: k.replace("<=", "≤").replace("-", "–") + " tahun", "kelompok usia")
    gen = ringkas_kelompok(df["Generasi"].value_counts(), URUT_GEN, lambda k: k.split(" (")[0], "generasi")
    for bagian in (usia, gen):
        if bagian:
            isi += " " + kapital(bagian) + "."
    jawab("P5", isi)


tab = st.tabs(["P1 Lulusan & asal", "P2 Tren bulanan", "P3 Tren provinsi & instansi", "P4 Top 5",
               "P5 Demografi", "Kualitas data"])

# ------------------------------------------------------------------ P1 Lulusan & asal
with tab[0]:
    tanya("P1")
    jawaban_p1()
    m = st.columns(4)
    m[0].metric("Jumlah lulusan", f"{n}", f"per {TANGGAL_EKSPOR}", delta_color="off", delta_arrow="off")
    m[1].metric("Provinsi asal", f"{n_prov}", f"dari {len(PROV_RESMI)} provinsi", delta_color="off", delta_arrow="off",
                help="Provinsi tempat NIK lulusan pertama kali diterbitkan; bukan domisili atau lokasi kantor."
                     + (f" {n_tak} lulusan dengan NIK tidak valid tidak dihitung." if n_tak else ""))
    m[2].metric("Pulau", f"{n_pulau}", f"dari {N_PULAU_RESMI} kelompok pulau", delta_color="off", delta_arrow="off",
                help="Kelompok pulau besar menurut provinsi: Sumatera, Jawa, Bali dan Nusa Tenggara, Kalimantan, "
                     "Sulawesi, Maluku, dan Papua.")
    m[3].metric("Instansi induk", f"{len(jelas)}", f"{n_satu} baru 1 lulusan ({fmt_pct(n_satu / max(len(jelas), 1) * 100)})",
                delta_color="off", delta_arrow="off",
                help="Instansi induk bernama jelas hasil pembakuan nama instansi (Unit 5) dan pemetaan ke tabel referensi (Unit 6). "
                     f"{len(tanpa)} kelompok tanpa nama instansi ({int(tanpa.sum())} lulusan) dilaporkan terpisah.")

    st.subheader("Sebaran provinsi asal lulusan")
    tp = tabel_provinsi(df)
    kunci_peta = f"g_peta_{VER}"
    st.altair_chart(peta_provinsi(tp), width="stretch", key=kunci_peta,
                    on_select=dari_grafik(kunci_peta, "f_prov", "Provinsi", ["klik_peta", "klik_titik"]))
    c1, c2 = st.columns([3, 2])
    with c1:
        top_prov = tp[(tp["Provinsi"] != TIDAK_DIKETAHUI) & (tp["Jumlah"] > 0)].head(10)
        st.markdown(f"**{min(10, len(top_prov))} provinsi asal terbanyak**")
        tampil(batang_h(top_prov, "Provinsi", urut="kategori", tinggi_baris=26, pilih="klik_prov"),
               klik=("g_prov", "f_prov", "Provinsi", ["klik_prov", "klik_prov_t"]))
    with c2:
        tw = hitung(df[df["Pulau"] != PULAU_TAK], "Pulau", URUT_PULAU)
        tw["Persen"] = (tw["Jumlah"] / n * 100).round(1)
        tw["Label"] = tw["Jumlah"].astype(str) + " (" + tw["Persen"].map(fmt_pct) + ")"
        st.markdown("**Menurut pulau**")
        tampil(batang_h(tw, "Pulau", urut="kategori", tinggi_baris=26, pilih="klik_pulau"),
               klik=("g_pulau", "f_pulau", "Pulau", ["klik_pulau", "klik_pulau_t"]))
    st.markdown("<span class='catatan'>Provinsi abu-abu belum memiliki lulusan pada filter ini. Luas lingkaran "
                "sebanding dengan jumlah lulusan. Batas provinsi disederhanakan dari cahyadsn/wilayah (lisensi MIT) "
                "hanya untuk tampilan, bukan batas wilayah resmi.</span>", unsafe_allow_html=True)
    st.markdown("<span class='catatan'>Provinsi asal adalah provinsi tempat NIK lulusan pertama kali diterbitkan. NIK "
                "tidak berubah saat pemiliknya pindah domisili, jadi peta ini bukan peta domisili atau lokasi kantor. "
                "NIK yang tidak valid (bukan 16 digit) dicatat sebagai Tidak diketahui dan tidak tampil di peta."
                "</span>", unsafe_allow_html=True)
    with st.expander(f"Lihat tabel semua provinsi ({len(PROV_RESMI)})"):
        st.dataframe(tp.drop(columns=["Label"]).rename(columns={"Persen": "Persen (%)"}), hide_index=True,
                     width="stretch")

    st.subheader("Instansi asal lulusan")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Menurut jenis instansi**")
        tj = hitung(df, "Jenis_Instansi", URUT_JENIS)
        tampil(batang_h(tj, "Jenis_Instansi", urut="kategori", tinggi_baris=30, pilih="klik_jenis"),
               klik=("g_jenis", "f_jenis", "Jenis_Instansi", ["klik_jenis", "klik_jenis_t"]))
    with c2:
        st.markdown("**Sebaran instansi induk menurut jumlah lulusan**")
        KELOMPOK_N = [("1 lulusan", 1, 1), ("2 lulusan", 2, 2), ("3–5 lulusan", 3, 5), ("6–10 lulusan", 6, 10),
                      ("> 10 lulusan", 11, 10 ** 6)]
        tsb = pd.DataFrame([(lab, int(((jelas >= lo) & (jelas <= hi)).sum())) for lab, lo, hi in KELOMPOK_N],
                           columns=["Kelompok", "Jumlah"])
        tsb["Persen"] = (tsb["Jumlah"] / max(len(jelas), 1) * 100).round(1)
        tsb["Label"] = tsb["Jumlah"].astype(str) + " (" + tsb["Persen"].map(fmt_pct) + ")"
        tampil(batang_h(tsb, "Kelompok", judul_x="Jumlah instansi induk", urut="kategori", tinggi_baris=30), tsb)
    st.markdown(f"<span class='catatan'>Dari {len(jelas)} instansi induk bernama jelas, {n_satu} "
                f"({fmt_pct(n_satu / max(len(jelas), 1) * 100)}) baru mengirim satu lulusan. Instansi ini sudah mengenal "
                "e-learning, sehingga promosi berikutnya bisa diarahkan untuk menambah peserta dari instansi yang sama. "
                f"{len(tanpa)} kelompok tanpa nama instansi ({int(tanpa.sum())} lulusan) dilaporkan terpisah dan tidak "
                "dihitung sebagai instansi induk.</span>", unsafe_allow_html=True)
    with st.expander(f"Lihat kelompok tanpa nama instansi ({len(tanpa)})"):
        st.dataframe(tanpa.rename_axis("Kelompok").reset_index(name="Lulusan"), hide_index=True, width="stretch")

# ------------------------------------------------------------------ P2 Tren bulanan
with tab[1]:
    tanya("P2")
    jawaban_p2()
    c1, c2 = st.columns([3, 2])
    with c1:
        st.subheader(f"Jumlah lulusan per bulan, {periode(BULAN_AKTIF)}")
        if n_bertanggal:
            urut_bulan = list(tb["Bulan"])
            dasar = alt.Chart(tb).encode(
                x=alt.X("Bulan:N", sort=urut_bulan, title="Bulan tanggal sertifikat (TTD)",
                        axis=alt.Axis(labelAngle=0, labelColor=TEKS), scale=alt.Scale(paddingInner=0.35)),
                y=alt.Y("Jumlah:Q", title="Jumlah lulusan", scale=alt.Scale(domain=[0, tb["Jumlah"].max() * 1.2]),
                        axis=alt.Axis(tickMinStep=1, gridColor=GRID)),
                tooltip=["Bulan:N", "Jumlah:Q", alt.Tooltip("Persen:Q", title="Persen dari lulusan (%)", format=".1f"),
                         "Kumulatif:Q"])
            bar = dasar.mark_bar(cornerRadiusEnd=4, color=BIRU, cursor="pointer").add_params(
                alt.selection_point(name="klik_bulan", fields=["Kode"], on="click"))
            teks = dasar.mark_text(dy=-8, color=TEKS, fontSize=12).encode(text="Jumlah:Q").add_params(
                alt.selection_point(name="klik_bulan_t", fields=["Kode"], on="click"))
            rata = alt.Chart(pd.DataFrame({"y": [rata_bulan]})).mark_rule(color=EMAS_TUA, strokeDash=[5, 4],
                                                                         strokeWidth=2).encode(y="y:Q")
            tampil((bar + teks + rata).properties(height=320), tb[["Bulan", "Jumlah", "Persen", "Kumulatif"]],
                   klik=("g_bulan", "f_bulan", "Kode", ["klik_bulan", "klik_bulan_t"]))
        else:
            st.info("Tidak ada lulusan bertanggal pada filter ini.")
    with c2:
        st.subheader("Akumulasi lulusan bertanggal")
        garis = alt.Chart(tb).mark_line(color=BIRU, strokeWidth=2,
                                        point=alt.OverlayMarkDef(size=70, color=BIRU)).encode(
            x=alt.X("Bulan:N", sort=list(tb["Bulan"]), title="Bulan tanggal sertifikat (TTD)",
                    axis=alt.Axis(labelAngle=0, labelColor=TEKS)),
            y=alt.Y("Kumulatif:Q", title="Jumlah lulusan (kumulatif)", scale=alt.Scale(domain=[0, max(n, 1) * 1.15]),
                    axis=alt.Axis(tickMinStep=1, gridColor=GRID)),
            tooltip=["Bulan:N", alt.Tooltip("Jumlah:Q", title="Lulusan bulan ini"), "Kumulatif:Q"])
        lab = alt.Chart(tb).mark_text(dy=-12, color=TEKS, fontSize=12).encode(
            x=alt.X("Bulan:N", sort=list(tb["Bulan"])), y="Kumulatif:Q", text="Kumulatif:Q")
        garis_total = alt.Chart(pd.DataFrame({"y": [n]})).mark_rule(color=ABU, strokeDash=[4, 4]).encode(y="y:Q")
        teks_total = alt.Chart(pd.DataFrame({"y": [n], "t": [f"Total lulusan: {n} (termasuk {n_belum} belum bertanggal)"]})
                               ).mark_text(align="left", dx=4, dy=-8, color="#475569", fontSize=11).encode(
            y="y:Q", x=alt.value(0), text="t:N")
        st.altair_chart((garis + lab + garis_total + teks_total).properties(height=320), width="stretch")

# ------------------------------------------------------------------ P3 Tren per provinsi & instansi
with tab[2]:
    tanya("P3")
    jawaban_p3()
    if n_bertanggal == 0:
        st.info("Tidak ada lulusan bertanggal pada filter ini.")
    else:
        st.subheader("Matriks provinsi asal × bulan (jumlah lulusan)")
        semua_p = st.toggle(f"Tampilkan semua {len(PROV_RESMI)} provinsi (Kepmendagri), termasuk yang belum punya lulusan",
                            value=True, key="semua_provinsi")
        baris_prov_all = rk_prov["Provinsi"].tolist()
        # provinsi resmi tanpa lulusan pada filter ini: tampil di bawah (bernilai 0), urut alfabetis
        nol_prov = sorted(p for p in PROV_RESMI if p not in set(baris_prov_all))
        baris_prov = baris_prov_all + nol_prov if semua_p else baris_prov_all[:15]
        mp, rp, urut_p, xdom_p, tab_p = matriks(df, "Provinsi", baris_prov, "Jumlah provinsi asal")
        tampil(grafik_matriks(mp, "Provinsi", urut_p, xdom_p, "klik_mprov", rp), tab_p,
               "Lihat tabel provinsi × bulan", klik=("g_mprov", "f_prov", "Provinsi", ["klik_mprov", "klik_mprov_t"]))
        st.caption("Dua baris terbawah (latar emas) dihitung dari semua provinsi pada filter: total lulusan per bulan dan "
                   "jumlah provinsi asal yang menghasilkan minimal 1 lulusan pada bulan itu (dasar KPI 3)."
                   + (f" Belum ada lulusan pada filter ini ({len(nol_prov)} provinsi, baris bernilai 0): "
                      f"{', '.join(nol_prov)}." if semua_p and nol_prov else "")
                   + (f" Ditampilkan 15 provinsi asal dengan lulusan terbanyak dari {len(rk_prov)}; aktifkan sakelar di "
                      "atas untuk melihat semua provinsi." if not semua_p and len(rk_prov) > 15 else ""))
        st.subheader("Tren 5 provinsi asal teratas")
        tampil(garis_top5(df, "Provinsi", baris_prov_all[:5], "Provinsi (urut peringkat)"))

        st.subheader("Matriks instansi induk × bulan (jumlah lulusan)")
        semua = st.toggle(f"Tampilkan semua instansi induk ({len(rk_inst)})", value=False, key="semua_instansi")
        baris_inst = rk_inst["Instansi_Induk"].tolist() if semua else rk_inst["Instansi_Induk"].head(15).tolist()
        mi, ri, urut_i, xdom_i, tab_i = matriks(df[df["Nama_Instansi_Jelas"] == "Ya"], "Instansi_Induk", baris_inst,
                                                "Jumlah instansi induk")
        tampil(grafik_matriks(mi, "Instansi_Induk", urut_i, xdom_i, "klik_minst", ri), tab_i,
               "Lihat tabel instansi induk × bulan",
               klik=("g_minst", "f_instansi", "Instansi_Induk", ["klik_minst", "klik_minst_t"]))
        n_tanpa = int((df["Nama_Instansi_Jelas"] != "Ya").sum())
        st.caption("Dua baris terbawah (latar emas) dihitung dari semua instansi induk bernama jelas pada filter: total "
                   "lulusan per bulan dan jumlah instansi induk yang menghasilkan minimal 1 lulusan pada bulan itu."
                   + (f" {n_tanpa} lulusan yang nama instansinya tidak jelas tidak masuk matriks ini." if n_tanpa else "")
                   + (f" Ditampilkan 15 instansi induk dengan lulusan terbanyak dari {len(rk_inst)}; aktifkan sakelar di "
                      "atas untuk melihat semuanya." if not semua and len(rk_inst) > 15 else ""))
        st.subheader("Tren 5 instansi induk teratas")
        tampil(garis_top5(df, "Instansi_Induk", rk_inst["Instansi_Induk"].head(5).tolist(), "Instansi induk (urut peringkat)"))
        st.markdown("<span class='catatan'>Klik baris matriks untuk memfilter dashboard ke provinsi atau instansi itu; "
                    "klik nama pada legenda grafik garis untuk menyorot satu garis.</span>", unsafe_allow_html=True)

# ------------------------------------------------------------------ P4 Top 5 provinsi & instansi
with tab[3]:
    tanya("P4")
    jawaban_p4()
    c1, c2 = st.columns(2)
    for kol, rk, judul, kunci_f, pilih, kolom in [
            (c1, rk_prov, "Top 5 provinsi asal", "f_prov", "klik_top_prov", "Provinsi"),
            (c2, rk_inst, "Top 5 instansi induk", "f_instansi", "klik_top_inst", "Instansi_Induk")]:
        with kol:
            st.subheader(judul)
            top5 = rk.head(5)
            tampil(batang_h(top5, kolom, urut="kategori", tinggi_baris=44, pilih=pilih),
                   klik=(f"g_{pilih}", kunci_f, kolom, [pilih, pilih + "_t"]))
            n_top = int(top5["Jumlah"].sum())
            tk = pd.DataFrame([("Top 5", n_top), ("Lainnya", n - n_top)], columns=["Bagian", "Jumlah"])
            tk = tk[tk["Jumlah"] > 0].copy()
            tk["Persen"] = (tk["Jumlah"] / n * 100).round(1)
            tk["Label"] = tk["Jumlah"].astype(str) + " (" + tk["Persen"].map(fmt_pct) + ")"
            st.markdown("**Kontribusi top 5 terhadap seluruh lulusan**")
            tampil(batang_proporsi(tk, "Bagian", {"Top 5": BIRU, "Lainnya": ABU}, tinggi=70))
            if len(rk) > 5 and rk.loc[4, "Jumlah"] == rk.loc[5, "Jumlah"]:
                sama = rk.loc[rk["Jumlah"] == rk.loc[4, "Jumlah"], kolom].tolist()
                st.caption(f"Catatan: {len(sama)} entri memiliki jumlah sama ({rk.loc[4, 'Jumlah']} lulusan) pada batas "
                           f"peringkat 5: {', '.join(sama)}. Urutan di antara nilai yang sama ditentukan alfabetis.")
    st.markdown(f"<span class='catatan'>Klik batang untuk memfilter dashboard. Lainnya pada provinsi termasuk {n_tak} "
                f"lulusan dengan NIK tidak valid; Lainnya pada instansi termasuk {int(tanpa.sum())} lulusan tanpa nama "
                "instansi. Instansi induk adalah hasil pembakuan variasi penulisan nama instansi (misalnya unit eselon I, "
                "kanwil, dan PKN STAN digabung ke Kementerian Keuangan).</span>", unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        with st.expander(f"Lihat peringkat semua provinsi ({len(rk_prov)})"):
            st.dataframe(rk_prov.drop(columns=["Label"]).rename(columns={"Persen": "Persen (%)"}), hide_index=True,
                         width="stretch")
    with c2:
        with st.expander(f"Lihat peringkat semua instansi induk ({len(rk_inst)})"):
            st.dataframe(rk_inst.drop(columns=["Label"]).rename(columns={"Instansi_Induk": "Instansi induk",
                                                                         "Jenis_Instansi": "Jenis instansi",
                                                                         "Persen": "Persen (%)"}),
                         hide_index=True, width="stretch")

# ------------------------------------------------------------------ P5 Demografi
with tab[4]:
    tanya("P5")
    jawaban_p5()
    st.subheader("Kontribusi per jenis kelamin")
    tjk = hitung(df, "Jenis_Kelamin", ["Laki-laki", "Perempuan"])
    tampil(batang_proporsi(tjk, "Jenis_Kelamin", WARNA_JK, pilih="klik_jk"), tjk,
           klik=("g_jk", "f_jk", "Jenis_Kelamin", ["klik_jk", "klik_jk_t"]))
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Kontribusi per kelompok usia")
        tu = hitung(df, "Kelompok_Usia", URUT_USIA)
        tampil(batang_ordinal(tu, "Kelompok_Usia", URUT_USIA, "Kelompok usia (tahun)", pilih="klik_usia"), tu,
               klik=("g_usia", "f_usia", "Kelompok_Usia", ["klik_usia", "klik_usia_t"]))
    with c2:
        st.subheader("Kontribusi per generasi")
        tg = hitung(df, "Generasi", URUT_GEN)
        tampil(batang_ordinal(tg, "Generasi", URUT_GEN, "Generasi menurut tahun lahir (klasifikasi BPS, SP2020)",
                              pilih="klik_gen"), tg,
               klik=("g_gen", "f_gen", "Generasi", ["klik_gen", "klik_gen_t"]))
    u = df["Usia"]
    rata_usia = f"{u.mean():.2f}".replace(".", ",")
    st.markdown(f"<span class='catatan'>Klik segmen atau batang untuk memfilter dashboard. Statistik usia: rata-rata "
                f"{rata_usia} · median {u.median():.0f} · modus {int(u.mode().iloc[0])} · min {u.min()} · maks {u.max()} · "
                f"Q1 {u.quantile(.25):.0f} · Q3 {u.quantile(.75):.0f} tahun. Usia dihitung per {TANGGAL_EKSPOR}. "
                "Persentase dihitung terhadap jumlah lulusan pada filter.</span>", unsafe_allow_html=True)

# ------------------------------------------------------------------ Kualitas data
with tab[5]:
    st.subheader("Pemeriksaan otomatis (rekonsiliasi)")
    kolom_mart = ["Jenis_Kelamin", "Usia", "Kelompok_Usia", "Generasi", "Instansi_Induk", "Jenis_Instansi",
                  "Nama_Instansi_Jelas", "Provinsi", "Pulau", "Bulan_TTD"]
    batas = [20, 30, 40, 50, 60]
    kel_hitung = df_all["Usia"].map(lambda x: URUT_USIA[sum(x > b for b in batas)])
    beda_kel = df_all[kel_hitung != df_all["Kelompok_Usia"]]
    tahun_acuan = int(BULAN_EKSPOR[:4])           # Usia dihitung di Orange per tanggal data
    RENTANG_GEN = {"Gen Z (1997-2012)": (1997, 2012), "Milenial (1981-1996)": (1981, 1996),
                   "Gen X (1965-1980)": (1965, 1980), "Baby Boomer (1946-1964)": (1946, 1964)}

    def gen_cocok(usia, gen) -> bool:
        a, b = RENTANG_GEN.get(gen, (0, -1))
        return any(a <= tahun_acuan - usia - k <= b for k in (0, 1))   # tahun lahir = acuan - usia (atau -1)
    beda_gen = df_all[[not gen_cocok(u, g) for u, g in zip(df_all["Usia"], df_all["Generasi"])]]
    n_kosong = int(df_all.reindex(columns=kolom_mart).isna().sum().sum())
    n_salah_inst = int((df_all["Instansi_Induk"].isna() | ~df_all["Jenis_Instansi"].isin(URUT_JENIS)).sum())
    n_salah_tanda = int((~df_all["Nama_Instansi_Jelas"].isin(["Ya", "Tidak"])).sum())
    n_salah_jk = int((~df_all["Jenis_Kelamin"].isin(["Laki-laki", "Perempuan"])).sum())
    luar_usia = df_all.loc[~df_all["Usia"].between(15, 70), "Usia"]
    n_lewat = int(((df_all["Bulan_TTD"] != BELUM) & (df_all["Bulan_TTD"] > BULAN_EKSPOR)).sum())
    n_salah_pulau = int((df_all["Provinsi"].map(PULAU) != df_all["Pulau"]).sum())
    ulang = "Perbaiki di Orange, lalu simpan dan unggah ulang lulusan_bersih.csv."
    hasil = [  # (pemeriksaan, lolos, keterangan bila gagal); semuanya hanya memakai lulusan_bersih.csv
        ("Struktur data mart sesuai rancangan (10 kolom, tanpa kolom identitas)", list(df_all.columns) == kolom_mart,
         "Kolom saat ini: " + ", ".join(map(str, df_all.columns)) + "."),
        ("Tidak ada nilai kosong pada semua kolom data mart", n_kosong == 0, f"{n_kosong} sel kosong. {ulang}"),
        ("Semua lulusan punya instansi induk dan jenis instansi (hasil gabung tabel referensi)", n_salah_inst == 0,
         f"{n_salah_inst} baris tanpa instansi induk atau jenis instansinya di luar daftar. Tambahkan instansi baru di "
         "ref_instansi.xlsx, lalu jalankan ulang Orange."),
        ("Penanda Nama_Instansi_Jelas hanya bernilai Ya atau Tidak", n_salah_tanda == 0,
         f"{n_salah_tanda} baris bernilai selain Ya atau Tidak. {ulang}"),
        ("Jenis_Kelamin hanya bernilai Laki-laki atau Perempuan", n_salah_jk == 0,
         f"{n_salah_jk} baris bernilai lain. {ulang}"),
        ("Usia dalam rentang wajar (15-70 tahun)", luar_usia.empty,
         f"{len(luar_usia)} baris di luar 15–70 tahun"
         + (f", misalnya {luar_usia.iloc[0]} tahun. " if len(luar_usia) else ". ") + ulang),
        ("Kelompok_Usia konsisten dengan Usia", beda_kel.empty,
         (f"{len(beda_kel)} baris tidak cocok, misalnya Usia {beda_kel['Usia'].iloc[0]} tercatat "
          f"{beda_kel['Kelompok_Usia'].iloc[0]}. Samakan tanggal acuan pada rumus Usia dan Kelompok_Usia di Orange "
          "(U5 · Formula (2)), lalu simpan dan unggah ulang lulusan_bersih.csv.") if len(beda_kel) else ""),
        ("Generasi konsisten dengan Usia (tahun lahir masuk rentang generasi)", beda_gen.empty,
         (f"{len(beda_gen)} baris tidak cocok, misalnya Usia {beda_gen['Usia'].iloc[0]} tercatat "
          f"{beda_gen['Generasi'].iloc[0]}. Periksa tahun acuan pada rumus Usia di Orange (U5 · Formula (2)).")
         if len(beda_gen) else ""),
        ("Bulan_TTD tidak melewati bulan ekspor", n_lewat == 0,
         f"{n_lewat} baris bertanggal sesudah {nama_bulan(BULAN_EKSPOR)}."),
        ("Provinsi dan Pulau sesuai tabel ref_provinsi (38 provinsi Kepmendagri, 7 pulau, atau Tidak diketahui)",
         n_salah_pulau == 0, f"{n_salah_pulau} baris tidak cocok dengan ref_provinsi. {ulang}"),
    ]
    lolos = sum(1 for _, ok, _ in hasil if ok)
    st.dataframe(pd.DataFrame([{"Pemeriksaan": a, "Status": "Lolos" if ok else "Gagal"} for a, ok, _ in hasil]),
                 hide_index=True, width="stretch")
    st.markdown(f"**{lolos} dari {len(hasil)} pemeriksaan lolos.**")
    for a, ok, ket in hasil:
        if not ok:
            st.warning(f"**{a}** gagal: {ket}")

    st.subheader("Data rinci (tanpa identitas)")
    st.dataframe(df, hide_index=True, width="stretch", height=280)
    st.download_button("Unduh data sesuai filter (CSV)", df.to_csv(index=False).encode("utf-8"),
                       file_name="profil_lulusan_terfilter.csv", mime="text/csv")

# ------------------------------------------------------------------ footer pemantauan + pita template
ms = (time.perf_counter() - T0) * 1000
st.markdown("---")
st.caption(f"⏱️ Waktu proses halaman: {ms:.0f} ms · 🧾 Versi data: {VERSI} · 📅 Data per {TANGGAL_EKSPOR} · "
           f"🔒 Tanpa data pribadi · Dibuat dengan Orange Data Mining, GitHub, dan Streamlit")
_ikon = gambar_b64(str(F_IKON))
st.markdown(f"""<div class='pita'><span>Pusdiklat Anggaran dan Perbendaharaan</span>
    <span>{f"<img src='data:image/png;base64,{_ikon}' alt='Instagram'>" if _ikon else "Instagram "}@pusdiklatap</span></div>""",
            unsafe_allow_html=True)
