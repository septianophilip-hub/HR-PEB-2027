import base64
import html
import io
import json
import os
import re
import zlib
from datetime import datetime, timedelta, timezone
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
import altair as alt

st.set_page_config(page_title="HR RKA 2027", page_icon="💰", layout="wide")

# =====================================================================
#  KONSTANTA & GAYA
# =====================================================================
TAHAP = ["PR Submit", "Approval", "AP", "Finance", "Paid"]
BULAN_PENDEK = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
NAMA_BULAN = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "mei": 5, "may": 5, "jun": 6, "jul": 7,
              "agu": 8, "aug": 8, "sep": 9, "okt": 10, "oct": 10, "nov": 11, "des": 12, "dec": 12}
ABAIKAN = {"idr", "usd", "description", "total", "no.", "no", "month", "desc", "budget",
           "realization", "remaining", "skk migas", "internal"}

BULAN_PANJANG = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
                 "September", "Oktober", "November", "Desember"]
# Ambang untuk pengingat (bisa diubah sesuai kebutuhan)
VERSI_PARSER = 6            # naikkan angka ini kalau cara baca Excel berubah (membuang data lama di memori)

AMBANG_LEBIH_CEPAT = 1.15    # terpakai > 115% dari jatah ideal sampai bulan acuan
AMBANG_SANGAT_CEPAT = 1.5    # terpakai > 150% dari jatah ideal
AMBANG_LAMBAT = 0.7          # terpakai < 70% dari jatah ideal = belum terealisasi
AMBANG_LONJAKAN = 1.5        # satu bulan > 150% dari jatah bulanan
HARI_TERTAHAN = 30           # pembayaran belum Paid dan tidak bergerak > 30 hari

BG, TXT, GRID = "#0e1a2b", "#cfd9ea", "#1f3350"

# Logo Prima Energy (dipakai untuk PEB dan PENN, disematkan langsung di kode)
LOGO_B64 = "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"
HIJAU, KUNING, MERAH, BIRU = "#2ecc71", "#f5a623", "#ff5c5c", "#3aa0ff"

st.markdown(f"""<style>
.fm-card{{background:{BG};border:1px solid {GRID};border-radius:12px;padding:14px 16px;margin-bottom:12px;color:#e8eef7}}
.fm-top{{display:flex;justify-content:space-between;align-items:baseline;margin-bottom:6px}}
.fm-name{{font-weight:700;font-size:1.02rem;color:#ffffff}}
.fm-line{{font-size:.75rem;color:#8fa3bf}}
.fm-bar{{height:10px;background:#1b2b44;border-radius:6px;overflow:hidden;margin:6px 0 4px 0}}
.fm-fill{{height:100%;border-radius:6px}}
.fm-pct{{font-size:.78rem;color:#8fa3bf;margin-bottom:8px}}
.fm-row{{display:flex;justify-content:space-between;font-size:.88rem;padding:2px 0;color:#b8c7dd}}
.fm-row b{{color:#ffffff}}
.fm-row b.pos{{color:{HIJAU}}}
.fm-row b.neg{{color:{MERAH}}}
.fm-row b.mut{{color:#8fa3bf;font-weight:400}}
.logo-box{{background:#ffffff;border-radius:10px;padding:8px 12px;display:inline-block}}
.logo-box img{{height:56px;display:block}}
.pay-card{{background:{BG};border:1px solid {GRID};border-radius:12px;padding:12px 14px;margin-bottom:12px;color:#e8eef7}}
.pay-head{{display:flex;justify-content:space-between;align-items:baseline;gap:8px}}
.pay-title{{font-weight:700;color:#ffffff;font-size:.98rem}}
.pay-badge{{font-size:.75rem;color:{KUNING};white-space:nowrap}}
.pay-doc{{font-size:.8rem;color:#8fa3bf;margin-top:2px}}
.pay-doc b{{color:#e8eef7}}
.pay-amt{{font-size:.88rem;color:#b8c7dd;margin:6px 0 8px 0}}
.pay-amt b{{color:#ffffff}}
.chips{{display:flex;gap:5px;flex-wrap:wrap}}
.chip{{flex:1;min-width:64px;border-radius:8px;padding:5px 6px;font-size:.7rem;text-align:center}}
.chip small{{display:block;font-size:.68rem}}
.chip.on{{background:#10331f;border:1px solid {HIJAU};color:#bff5d3}}
.chip.on small{{color:#ffffff}}
.chip.off{{background:#16233a;border:1px solid #223756;color:#6f86a6}}
</style>""", unsafe_allow_html=True)


def tanggal_hari_ini_wib():
    """Tanggal hari ini menurut WIB (server Streamlit memakai UTC, jadi dikonversi supaya tidak selisih sehari)."""
    return datetime.now(timezone(timedelta(hours=7))).date()


NAMA_HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]


def usd(x):
    return f"USD {x:,.0f}"


def idr(x):
    return "Rp " + f"{x:,.0f}".replace(",", ".")


def gaya(chart, judul=None, tinggi=320):
    """Beri tampilan gelap ala Football Manager pada grafik."""
    if judul:
        chart = chart.properties(title=judul)
    return (chart.properties(height=tinggi, padding={"left": 12, "top": 12, "right": 12, "bottom": 12})
            .configure(background=BG)
            .configure_axis(labelColor=TXT, titleColor=TXT, gridColor=GRID, domainColor=GRID, tickColor=GRID)
            .configure_legend(labelColor=TXT, titleColor=TXT, orient="bottom")
            .configure_title(color="#ffffff", anchor="start", fontSize=14)
            .configure_view(stroke=None))


# =====================================================================
#  FUNGSI MEMBACA EXCEL
# =====================================================================
def kosong(x):
    try:
        if pd.isna(x):
            return True
    except (TypeError, ValueError):
        pass
    if isinstance(x, str):
        s = x.strip()
        return s == "" or s.startswith("#")
    return False


def angka(x):
    if kosong(x):
        return 0.0
    try:
        v = float(x)
    except (TypeError, ValueError):
        return 0.0
    return 0.0 if pd.isna(v) else v


def teks_dok(x):
    if kosong(x):
        return ""
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return str(x).strip()


def parse_bulan(x):
    if not isinstance(x, str):
        return None
    t = x.strip().lower()
    m = re.search(r"(20\d\d)", t)
    bln = NAMA_BULAN.get(t[:3])
    if m and bln:
        return pd.Timestamp(int(m.group(1)), bln, 1)
    return None


def baca_tanggal(x):
    """Kembalikan (tanggal atau None, teks untuk ditampilkan)."""
    if kosong(x):
        return None, ""
    if isinstance(x, (int, float)):
        return None, str(x)
    t = pd.to_datetime(x, errors="coerce", dayfirst=True)
    if pd.isna(t):
        return None, str(x).strip()
    return t, t.strftime("%d/%m/%Y")


def baca_summary(xls):
    raw = xls.parse("Summary RKA", header=None)
    baris = None
    for i in range(len(raw)):
        if "Expenses" in raw.iloc[i].astype(str).values:
            baris = i
            break
    if baris is None:
        return None
    df = raw.iloc[baris + 1:, :].copy()
    df.columns = raw.iloc[baris].astype(str).values
    df = df.loc[:, ~df.columns.str.startswith("nan")]
    df = df[df["Expenses"].notna()]
    # berhenti di baris TOTAL; catatan di bawahnya tidak ikut dibaca
    total_idx = df.index[df["Expenses"].astype(str).str.strip().str.upper() == "TOTAL"]
    if len(total_idx):
        df = df.loc[: total_idx[0]].iloc[:-1]
    df = df[pd.to_numeric(df["Line"], errors="coerce").notna()]
    df["Realisasi Excel"] = pd.to_numeric(df["Realisasi (USD)"], errors="coerce")
    for k in ["Budget SKK (USD)", "Budget Internal (USD)"]:
        df[k] = pd.to_numeric(df[k], errors="coerce").fillna(0.0)
    return df[["Line", "Expenses", "Budget SKK (USD)", "Budget Internal (USD)", "Realisasi Excel"]].reset_index(drop=True)


def petakan_expense(judul, sheet, daftar):
    for e in daftar:
        if judul.strip().lower() == str(e).strip().lower():
            return e
    for e in daftar:
        if str(e).strip().lower() in sheet.lower():
            return e
    if "welfare" in sheet.lower():
        for e in daftar:
            if str(e).strip().lower() == "asuransi kesehatan":
                return e
    return None


def ambil_link(wb, sheet, baris_idx, kolom_idx):
    """Ambil link dari sel nomor dokumen (hyperlink biasa atau rumus HYPERLINK)."""
    if wb is None or sheet not in wb.sheetnames:
        return ""
    try:
        sel = wb[sheet].cell(row=baris_idx + 1, column=kolom_idx + 1)
        url = ""
        if sel.hyperlink is not None:
            url = sel.hyperlink.target or ""
        if not url and isinstance(sel.value, str) and sel.value.strip().upper().startswith("=HYPERLINK"):
            m = re.search(r'HYPERLINK\(\s*"([^"]+)"', sel.value, re.I)
            if m:
                url = m.group(1)
        return url.strip()
    except Exception:
        return ""


def baca_detail(xls, daftar_expense, wb=None):
    """Cari semua tabel pembayaran (yang punya kolom 'Docs No.') di semua sheet detail."""
    hasil, tak_terpetakan = [], set()
    for sheet in xls.sheet_names:
        if sheet.strip().lower() == "summary rka":
            continue
        g = xls.parse(sheet, header=None)
        n_r, n_c = g.shape
        for r in range(n_r - 1):
            for c in range(n_c):
                v = g.iat[r, c]
                if not (isinstance(v, str) and v.strip().lower().startswith("docs no")):
                    continue
                # kolom "No."
                no_col = None
                for cc in range(c - 1, max(c - 5, -1), -1):
                    t = g.iat[r, cc]
                    if isinstance(t, str) and t.strip().lower() in ("no.", "no"):
                        no_col = cc
                        break
                if no_col is None:
                    no_col = max(c - 2, 0)
                label_cols = list(range(no_col + 1, c))
                if not label_cols:
                    continue
                kepala = g.iat[r, label_cols[0]]
                tipe_bulan = isinstance(kepala, str) and kepala.strip().lower().startswith("month")
                # judul tabel (dicari ke atas)
                judul = ""
                for rr in range(r - 1, max(r - 11, -1), -1):
                    t = g.iat[rr, label_cols[0]]
                    if isinstance(t, str) and t.strip() and t.strip().lower() not in ABAIKAN:
                        judul = t.strip()
                        break
                expense = petakan_expense(judul, sheet, daftar_expense)
                if expense is None:
                    tak_terpetakan.add(f"{judul or '(tanpa judul)'} [{sheet}]")
                    expense = "Belum terpetakan"
                bulan_aktif, bulan_teks, no_aktif = None, "", ""
                for rr in range(r + 2, n_r):
                    no_val = g.iat[rr, no_col]
                    labels = [g.iat[rr, cc] for cc in label_cols]
                    if isinstance(no_val, str) and no_val.strip().lower() in ("no.", "no"):
                        break
                    if any(isinstance(t, str) and t.strip().lower() in ("total", "description")
                           for t in labels + [no_val]):
                        break
                    if tipe_bulan:
                        p = parse_bulan(labels[0])
                        if p is not None:
                            bulan_aktif, bulan_teks = p, str(labels[0]).strip()
                        item = str(labels[-1]).strip() if len(labels) > 1 and not kosong(labels[-1]) else ""
                    else:
                        item = " ".join(str(x).strip() for x in labels if not kosong(x))
                    if not kosong(no_val):
                        no_aktif = teks_dok(no_val)
                    docs = g.iat[rr, c]
                    link_asli = ambil_link(wb, sheet, rr, c)
                    link_web = link_asli if link_asli.lower().startswith(("http://", "https://")) else ""
                    nominal = angka(g.iat[rr, c + 1]) if c + 1 < n_c else 0.0
                    kurs = angka(g.iat[rr, c + 2]) if c + 2 < n_c else 0.0
                    tahap = [g.iat[rr, c + 4 + i] if c + 4 + i < n_c else None for i in range(5)]
                    if not (not kosong(docs) or nominal > 0 or any(not kosong(t) for t in tahap)):
                        continue
                    if kurs > 0:
                        nilai_usd = nominal / kurs
                    else:
                        nilai_usd = angka(g.iat[rr, c + 3]) if c + 3 < n_c else 0.0
                    tgl, teks = [], []
                    for t in tahap:
                        d, s = baca_tanggal(t)
                        tgl.append(d)
                        teks.append(s)
                    terakhir = "Belum diproses"
                    for i in range(4, -1, -1):
                        if teks[i]:
                            terakhir = TAHAP[i]
                            break
                    valid = [d for d in tgl if d is not None]
                    if tipe_bulan and bulan_aktif is not None:
                        periode = bulan_aktif
                    elif valid:
                        periode = min(valid).replace(day=1).normalize()
                    else:
                        periode = pd.NaT
                    if tipe_bulan and bulan_teks:
                        label_bulan = bulan_teks
                    elif valid:
                        label_bulan = BULAN_PENDEK[min(valid).month - 1] + " " + str(min(valid).year)
                    else:
                        label_bulan = "-"
                    baris = {"Expense": expense, "Kategori": judul, "No": no_aktif, "Bulan": label_bulan,
                             "Item": item, "No. Dokumen": teks_dok(docs), "IDR": nominal, "Kurs": kurs,
                             "USD": nilai_usd, "Periode": periode, "Status Terakhir": terakhir,
                             "Tanggal Terakhir": (max(valid) if valid else pd.NaT),
                             "Kurs kosong": nominal > 0 and kurs <= 0,
                             "Link Dokumen": link_web, "Link Lokal": bool(link_asli) and not link_web}
                    for i, nama in enumerate(TAHAP):
                        baris[nama] = teks[i]
                    hasil.append(baris)
    df = pd.DataFrame(hasil)
    if not df.empty:
        df["Periode"] = pd.to_datetime(df["Periode"])
        df["Tanggal Terakhir"] = pd.to_datetime(df["Tanggal Terakhir"])
    return df, sorted(tak_terpetakan)


def deteksi_perusahaan(nama_file, xls):
    """Tebak PEB atau PENN dari nama file, lalu dari teks di bagian atas sheet Summary RKA."""
    def cari(teks):
        t = str(teks).upper()
        if re.search(r"(?<![A-Z])PENN(?![A-Z])", t):
            return "PENN"
        if re.search(r"(?<![A-Z])PEB(?![A-Z])", t) or "BAWEAN" in t:
            return "PEB"
        return ""
    hasil = cari(os.path.basename(str(nama_file)))
    if hasil:
        return hasil
    try:
        atas = xls.parse("Summary RKA", header=None, nrows=6)
        for v in atas.values.flatten():
            if isinstance(v, str):
                hasil = cari(v)
                if hasil:
                    return hasil
    except Exception:
        pass
    return ""


@st.cache_data(show_spinner="Membaca Excel...")
def proses_excel(isi, nama, versi=0):
    """Baca satu file Excel (hasilnya disimpan sementara supaya tidak dibaca ulang)."""
    xls = None
    try:
        xls = pd.ExcelFile(io.BytesIO(isi))
        tebakan = deteksi_perusahaan(nama, xls)
        data = baca_summary(xls)
        if data is None or data.empty:
            return {"error": "Tabel di sheet 'Summary RKA' tidak ditemukan.", "tebakan": tebakan}
        wb, diubah = None, None
        try:
            try:
                wb = load_workbook(io.BytesIO(isi))
                diubah = getattr(wb.properties, "modified", None)
            except Exception:
                wb = None
            trx, tak = baca_detail(xls, data["Expenses"].tolist(), wb)
            peringatan = ""
        except Exception as e:
            trx, tak = pd.DataFrame(), []
            peringatan = f"Detail pembayaran belum bisa dibaca ({e}). Dashboard memakai angka dari sheet Summary RKA."
        return {"error": "", "data": data, "trx": trx, "tak": tak, "peringatan": peringatan, "tebakan": tebakan,
                "diubah": diubah}
    except Exception as e:
        return {"error": f"Gagal membaca file. Pastikan ada sheet bernama 'Summary RKA'. Detail: {e}",
                "tebakan": deteksi_perusahaan(nama, xls)}


def usd_s(x):
    return ("-" if x < 0 else "") + f"USD {abs(x):,.0f}"


def hitung_forecast(budget, per_bulan, usd_tak, m_ref):
    """Prediksi akhir tahun jika pengeluaran berjalan seperti sekarang.
    - rata-rata A = total terpakai sampai bulan acuan / jumlah bulan (bulan tanpa pembayaran ikut dihitung)
    - rata-rata B = rata-rata 3 bulan terakhir (hanya untuk data yang punya tanggal)
    - bulan setelah acuan yang sudah terisi di Excel dianggap sudah pasti, bulan yang masih kosong diisi rata-rata."""
    ytd_bertanggal = sum(per_bulan[:m_ref])
    terpakai_ytd = ytd_bertanggal + usd_tak
    terisi_depan = sum(per_bulan[m_ref:])
    total_terisi = terpakai_ytd + terisi_depan
    rata_a = terpakai_ytd / m_ref
    jendela = per_bulan[max(0, m_ref - 3):m_ref]
    rata_b = (sum(jendela) / len(jendela)) if (ytd_bertanggal > 0 and jendela) else rata_a
    kosong_depan = sum(1 for v in per_bulan[m_ref:] if v == 0)
    return {"terpakai_ytd": terpakai_ytd, "terisi_depan": terisi_depan, "total_terisi": total_terisi,
            "rata_a": rata_a, "rata_b": rata_b, "kosong_depan": kosong_depan,
            "pred_a": total_terisi + rata_a * kosong_depan, "pred_b": total_terisi + rata_b * kosong_depan}


def status_forecast(budget, pred):
    if budget <= 0:
        return "⚪ Budget belum diisi"
    rasio = pred / budget
    if rasio > 1.02:
        return "🔴 Melebihi budget"
    if rasio > 0.95:
        return "🟠 Mepet"
    if rasio < 0.7:
        return "🟡 Serapan rendah"
    return "🟢 Aman"


def susun_bulanan(per_bulan, usd_tak, rata_a, m_ref):
    real, tak, terisi, pred = [0.0] * 12, [0.0] * 12, [0.0] * 12, [0.0] * 12
    for i in range(12):
        if i < m_ref:
            real[i] = per_bulan[i]
            tak[i] = usd_tak / m_ref
        elif per_bulan[i] > 0:
            terisi[i] = per_bulan[i]
        else:
            pred[i] = rata_a
    return real, tak, terisi, pred


def chart_prediksi(real, tak, terisi, pred, jatah, judul, tinggi=340):
    jenis = [("Realisasi", real), ("Belum bertanggal (dibagi rata)", tak),
             ("Sudah terisi di Excel", terisi), ("Prediksi", pred)]
    baris = [{"Bulan": BULAN_PENDEK[i], "Jenis": nama, "USD": v, "Urut": k}
             for k, (nama, nilai) in enumerate(jenis) for i, v in enumerate(nilai) if v > 0]
    if not baris:
        return None
    total_bln = [real[i] + tak[i] + terisi[i] + pred[i] for i in range(12)]
    puncak = max(max(total_bln), jatah) * 1.15
    bar = alt.Chart(pd.DataFrame(baris)).mark_bar().encode(
        x=alt.X("Bulan:N", sort=BULAN_PENDEK, title=None, axis=alt.Axis(labelAngle=0),
                scale=alt.Scale(domain=BULAN_PENDEK)),
        y=alt.Y("USD:Q", title="USD per bulan", stack="zero", scale=alt.Scale(domain=[0, puncak])),
        color=alt.Color("Jenis:N", scale=alt.Scale(domain=[n for n, _ in jenis], range=[BIRU, "#6c8ebf", "#2bb8a7", KUNING]),
                        legend=alt.Legend(title=None, columns=2)),
        order=alt.Order("Urut:Q"),
        tooltip=[alt.Tooltip("Bulan:N"), alt.Tooltip("Jenis:N"), alt.Tooltip("USD:Q", format=",.0f")])
    lapis = bar
    if jatah > 0:
        lapis = lapis + alt.Chart(pd.DataFrame({"y": [jatah]})).mark_rule(
            color=HIJAU, strokeWidth=2, strokeDash=[6, 4]).encode(y="y:Q")
    return gaya(lapis, judul, tinggi)


def analisis_kategori(budget, terpakai, t, per_bulan, tahun, basis, hari_ini, m_acuan=None, ket_acuan=""):
    """Pengingat dan saran berbasis aturan hitungan (bukan AI generatif).
    Membandingkan pemakaian dengan jatah ideal per bulan (budget / 12)."""
    pesan = []
    t = t.copy()
    for kolom, isi_awal in [("Tanggal Terakhir", pd.NaT), ("Status Terakhir", "Belum diproses"),
                            ("No. Dokumen", ""), ("Item", ""), ("No", "")]:
        if kolom not in t.columns:
            t[kolom] = isi_awal

    def tambah(level, judul, isi, saran=""):
        pesan.append((level, judul, isi, saran))

    tak_bertanggal = t[t["Periode"].isna()]
    usd_tak = float(tak_bertanggal["USD"].sum())
    aktif_idx = [i for i, v in enumerate(per_bulan) if v > 0]

    if m_acuan:
        m_ref, ket_ref = m_acuan, ket_acuan or "bulan acuan"
    elif hari_ini.year == tahun:
        m_ref, ket_ref = hari_ini.month, "bulan berjalan"
    elif hari_ini.year > tahun:
        m_ref, ket_ref = 12, "akhir tahun anggaran"
    elif aktif_idx:
        m_ref = max(aktif_idx) + 1
        ket_ref = f"bulan terakhir yang ada pengeluaran (tahun anggaran {tahun} belum berjalan)"
    else:
        m_ref, ket_ref = None, ""
    nama_ref = BULAN_PANJANG[m_ref - 1] if m_ref else ""
    bulan_sisa = (12 - m_ref) if m_ref else 12

    if budget <= 0:
        if terpakai > 0:
            tambah("merah", f"Belum ada budget {basis}",
                   f"Sudah ada pemakaian {usd(terpakai)}, tetapi budget {basis} untuk kategori ini masih kosong atau 0.",
                   "Isi budget di sheet Summary RKA, atau pastikan pembayaran ini memang dibebankan ke sumber budget yang lain.")
        else:
            tambah("info", "Budget belum diisi", f"Budget {basis} untuk kategori ini masih kosong dan belum ada pemakaian.")
        return pesan, ket_ref, nama_ref

    jatah = budget / 12
    persen = terpakai / budget

    # 1. pemakaian total terhadap budget
    if terpakai > budget:
        tambah("merah", "Budget sudah terlampaui",
               f"Terpakai {usd(terpakai)} dari budget {usd(budget)} ({persen:.0%}), lewat {usd(terpakai - budget)}.",
               "Tahan pembayaran baru, ajukan revisi atau tambahan budget, atau minta realokasi dari pos yang masih longgar. "
               "Tinjau juga pembayaran yang belum berstatus Paid.")
    elif persen >= 0.9:
        tambah("merah", "Budget hampir habis",
               f"Terpakai {usd(terpakai)} ({persen:.0%}), sisa tinggal {usd(budget - terpakai)}"
               + (f" untuk {bulan_sisa} bulan lagi." if bulan_sisa else "."),
               "Prioritaskan hanya pembayaran yang wajib dan siapkan usulan tambahan budget sebelum kebutuhan baru muncul.")
    elif persen >= 0.8:
        tambah("kuning", f"Budget sudah terpakai {persen:.0%}",
               f"Terpakai {usd(terpakai)}, sisa {usd(budget - terpakai)}"
               + (f" untuk {bulan_sisa} bulan lagi." if bulan_sisa else "."),
               "Mulai batasi pengeluaran yang tidak mendesak dan pantau tiap bulan.")

    # 2. jalur pemakaian dibanding jatah ideal
    rutin, aktif_ref, per_bulan_ref = False, [], []
    if m_ref:
        per_bulan_ref = per_bulan[:m_ref]
        aktif_ref = [v for v in per_bulan_ref if v > 0]
        rutin = len(aktif_ref) >= 3 and len(aktif_ref) / m_ref >= 0.75
        ideal = jatah * m_ref
        terpakai_ref = sum(per_bulan_ref) + usd_tak
        rasio = terpakai_ref / ideal if ideal > 0 else 0
        if rasio > AMBANG_LEBIH_CEPAT and terpakai <= budget:
            sisa_total = budget - terpakai
            if bulan_sisa and sisa_total > 0:
                saran = (f"Agar tidak melewati budget, rata-rata yang tersisa hanya {usd(sisa_total / bulan_sisa)} per bulan "
                         f"(jatah semula {usd(jatah)}). Tunda atau jadwalkan ulang pembayaran yang tidak mendesak.")
            elif bulan_sisa:
                saran = "Budget sudah habis padahal masih ada bulan berjalan. Ajukan tambahan budget atau realokasi."
            else:
                saran = "Tinjau penyebab kelebihan dan catat sebagai bahan evaluasi untuk RKA berikutnya."
            tambah("merah" if rasio > AMBANG_SANGAT_CEPAT else "kuning", "Pengeluaran lebih cepat dari jatah",
                   f"Sampai {nama_ref} terpakai {usd(terpakai_ref)}, sedangkan jatah ideal sampai bulan itu {usd(ideal)} "
                   f"({m_ref} bulan × {usd(jatah)}). Itu {rasio:.0%} dari jatah, kelebihan {usd(terpakai_ref - ideal)}.", saran)
        elif rasio < AMBANG_LAMBAT:
            tambah("kuning", "Realisasi di bawah jatah",
                   f"Sampai {nama_ref} baru terpakai {usd(terpakai_ref)} ({rasio:.0%} dari jatah ideal {usd(ideal)}). "
                   f"Masih ada {usd(ideal - terpakai_ref)} yang belum terealisasi.",
                   "Cek apakah ada tagihan, kontrak, atau kegiatan yang tertunda. Jadwalkan supaya tidak menumpuk di akhir tahun. "
                   "Kalau memang tidak akan terpakai, pertimbangkan realokasi ke pos lain.")
        else:
            tambah("hijau", "Pemakaian sesuai jalur",
                   f"Sampai {nama_ref} terpakai {usd(terpakai_ref)} ({rasio:.0%} dari jatah ideal {usd(ideal)}).")

    # 3. lonjakan satu bulan
    lonjak = [(i, v) for i, v in enumerate(per_bulan) if v > AMBANG_LONJAKAN * jatah]
    if lonjak:
        lonjak = sorted(lonjak, key=lambda x: x[1], reverse=True)[:3]
        daftar = "; ".join(f"{BULAN_PANJANG[i]} {usd(v)} ({v / jatah:.1f}× jatah)" for i, v in lonjak)
        tambah("kuning", "Ada bulan dengan lonjakan pengeluaran",
               f"Jatah bulanan {usd(jatah)}. Lonjakan: {daftar}.",
               "Cek apakah itu pembayaran tahunan atau sekali bayar. Kalau ya, kurangi jatah bulan-bulan lain. "
               "Kalau bukan, evaluasi penyebabnya.")

    # 4. bulan rutin yang belum ada pembayaran + proyeksi
    if m_ref and rutin:
        kosong = [BULAN_PANJANG[i] for i, v in enumerate(per_bulan_ref) if v == 0]
        if kosong:
            tambah("kuning", "Ada bulan yang belum terealisasi",
                   "Pola pengeluaran kategori ini rutin tiap bulan, tetapi belum ada pembayaran di: " + ", ".join(kosong) + ".",
                   "Pastikan tagihan bulan tersebut sudah diproses. Kalau terlewat, segera ajukan supaya tidak menumpuk di bulan berikutnya.")

    # 4b. prediksi akhir tahun kalau berjalan seperti sekarang
    if m_ref and bulan_sisa:
        fc = hitung_forecast(budget, per_bulan, usd_tak, m_ref)
        if fc["pred_a"] > budget * 1.02:
            tambah("merah" if fc["pred_a"] > budget * 1.15 else "kuning", "Prediksi akhir tahun melewati budget",
                   f"Jika berjalan seperti sekarang (rata-rata {usd(fc['rata_a'])} per bulan), total akhir tahun sekitar "
                   f"{usd(fc['pred_a'])}, melebihi budget {usd(budget)} sebesar {usd(fc['pred_a'] - budget)}.",
                   "Cari penghematan sejak sekarang, tunda pembayaran yang tidak mendesak, atau siapkan usulan tambahan budget lebih awal.")

    # 5. ruang budget ke depan
    if m_ref and bulan_sisa and budget > terpakai:
        tambah("info", "Ruang budget ke depan",
               f"Sisa budget {usd(budget - terpakai)} untuk {bulan_sisa} bulan setelah {nama_ref}, "
               f"rata-rata {usd((budget - terpakai) / bulan_sisa)} per bulan (jatah semula {usd(jatah)}).")

    # 6. pembayaran yang belum Paid / tertahan
    belum = t[t["Status Terakhir"] != "Paid"]
    if len(belum):
        tambah("info", f"{len(belum)} pembayaran belum berstatus Paid",
               f"Nilainya {usd(belum['USD'].sum())}. Biasanya sudah masuk perhitungan terpakai, tetapi kas belum benar-benar keluar.")
        tertahan = belum[belum["Tanggal Terakhir"].notna()].copy()
        if not tertahan.empty:
            tertahan["Hari"] = (pd.Timestamp(hari_ini) - tertahan["Tanggal Terakhir"]).dt.days
            tertahan = tertahan[tertahan["Hari"] > HARI_TERTAHAN].sort_values("Hari", ascending=False)
            if not tertahan.empty:
                daftar = "; ".join(
                    f"{(b['No. Dokumen'] or b['Item'] or 'Pembayaran #' + str(b['No']))} "
                    f"(tahap {b['Status Terakhir']}, {int(b['Hari'])} hari)" for _, b in tertahan.head(3).iterrows())
                tambah("kuning", "Ada pembayaran yang tertahan",
                       f"Tidak ada pergerakan lebih dari {HARI_TERTAHAN} hari dan belum Paid: {daftar}.",
                       "Follow-up ke bagian terkait (approval, AP, atau finance) supaya tidak terlambat dibayar.")

    # 7. kelengkapan data
    if len(tak_bertanggal):
        tambah("info", "Sebagian pembayaran belum punya tanggal",
               f"{len(tak_bertanggal)} pembayaran ({usd(usd_tak)}) belum punya bulan atau tanggal proses, jadi tidak masuk grafik per bulan.",
               "Isi tanggal PR Submit di Excel supaya analisis per bulan lebih akurat.")
    return pesan, ket_ref, nama_ref


def tampilkan_analisis(pesan, ket_ref, tanggal=None):
    urut = {"merah": 0, "kuning": 1, "info": 2, "hijau": 3}
    pesan = sorted(pesan, key=lambda p: urut[p[0]])
    levels = [p[0] for p in pesan]
    if "merah" in levels:
        status = "🔴 Perlu perhatian segera"
    elif "kuning" in levels:
        status = "🟠 Perlu dipantau"
    elif "hijau" in levels:
        status = "🟢 Aman"
    else:
        status = "ℹ️ Informasi"
    st.markdown("#### 🧠 Analisis & Saran")
    st.markdown(f"**Status: {status}**")
    bagian_tgl = f"Per {tanggal:%d/%m/%Y}. " if tanggal else ""
    if ket_ref:
        st.caption(f"{bagian_tgl}Acuan waktu: {ket_ref}. Dihitung dari angka di Excel (jatah ideal per bulan = budget ÷ 12).")
    elif bagian_tgl:
        st.caption(bagian_tgl.strip())
    for level, judul, isi, saran in pesan:
        teks = f"**{judul}**  \n{isi}" + (f"\n\n💡 **Saran:** {saran}" if saran else "")
        if level == "merah":
            st.error(teks)
        elif level == "kuning":
            st.warning(teks)
        elif level == "hijau":
            st.success(teks)
        else:
            st.info(teks)


def kartu_bayar(b, tampil_sub=False, awalan=""):
    bagian = []
    if awalan:
        bagian.append(awalan)
    if tampil_sub and b["Kategori"] and b["Kategori"] != awalan:
        bagian.append(b["Kategori"])
    if b["Item"]:
        bagian.append(b["Item"])
    if b["Bulan"] and b["Bulan"] != "-":
        bagian.append(b["Bulan"])
    judul = " • ".join(bagian) if bagian else "Pembayaran"
    no = f"#{b['No']} " if b["No"] else ""
    dok = f"No. Dokumen: <b>{html.escape(b['No. Dokumen'])}</b>" if b["No. Dokumen"] else "No. Dokumen: belum diisi"
    kurs_txt = f" @ {b['Kurs']:,.0f}".replace(",", ".") if b["Kurs"] > 0 else " (kurs belum diisi)"
    chips = ""
    for nama_tahap in TAHAP:
        isi = b[nama_tahap]
        if isi:
            chips += f'<div class="chip on">{nama_tahap}<small>{html.escape(isi)}</small></div>'
        else:
            chips += f'<div class="chip off">{nama_tahap}<small>-</small></div>'
    status = b["Status Terakhir"]
    badge = "✅ Paid" if status == "Paid" else status
    return (f'<div class="pay-card"><div class="pay-head"><span class="pay-title">{no}{html.escape(judul)}</span>'
            f'<span class="pay-badge">{html.escape(badge)}</span></div>'
            f'<div class="pay-doc">{dok}</div>'
            f'<div class="pay-amt">{idr(b["IDR"])}{kurs_txt} = <b>USD {b["USD"]:,.2f}</b></div>'
            f'<div class="chips">{chips}</div></div>')


def tampilkan_kartu_bayar(b, kunci, tampil_sub=False, awalan=""):
    st.markdown(kartu_bayar(b, tampil_sub, awalan), unsafe_allow_html=True)
    if b.get("Link Dokumen"):
        st.link_button("📄 Buka dokumen", b["Link Dokumen"], key=f"lnk_{kunci}")
    elif b.get("Link Lokal"):
        st.caption("📁 Dokumen ini tertaut ke file di laptop, jadi tidak bisa dibuka dari dashboard. "
                   "Simpan di SharePoint, OneDrive, atau Google Drive lalu tautkan lagi di Excel.")


# Titik wilayah kerja. Koordinat Ande-Ande Lumut dari data lapangan (sekitar 5,47 LU, 105,85 BT).
# Koordinat Bawean adalah perkiraan area Lapangan Camar (Laut Jawa bagian timur, sekitar 90 km dari Surabaya).
# Kalau Anda punya koordinat yang lebih tepat, cukup ubah angka lat dan lon di bawah ini.
WILAYAH_KERJA = [
    {"kode": "PEB", "nama": "WK Bawean", "perusahaan": "PT Prima Energi Bawean (PEB)",
     "lapangan": "Lapangan Camar",
     "lokasi": "Laut Jawa bagian timur, sekitar 90 km dari Surabaya",
     "lat": -6.3, "lon": 113.1},
    {"kode": "PENN", "nama": "WK Ande-Ande Lumut", "perusahaan": "Prima Energy Northwest Natuna (PENN)",
     "lapangan": "Lapangan Ande-Ande Lumut (blok Northwest Natuna)",
     "lokasi": "Laut Natuna Barat, dekat perbatasan Malaysia",
     "lat": 5.4744, "lon": 105.8466},
]


# Peta datar wilayah Indonesia (Natural Earth, sudah disederhanakan dan dimampatkan supaya ringkas).
PETA_B64 = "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"
LAUT, DARAT, MERAH_PIN, AMBER_PIN = "#e6edf5", "#1f4b8f", "#e53935", "#ffb300"
# Bentuk pin (tetesan) dan titik putih di tengahnya, ujung pin tepat di koordinat
BENTUK_PIN = "M0,0 C-0.25,-0.55 -0.82,-0.98 -0.82,-1.52 A0.82,0.82 0 1 1 0.82,-1.52 C0.82,-0.98 0.25,-0.55 0,0 Z"
BENTUK_TITIK = "M-0.3,-1.52 A0.3,0.3 0 1 0 0.3,-1.52 A0.3,0.3 0 1 0 -0.3,-1.52 Z"


def buat_peta(pt_aktif="", lebar=None):
    fitur = json.loads(zlib.decompress(base64.b64decode(PETA_B64)))["features"]
    df = pd.DataFrame(WILAYAH_KERJA)
    df["aktif"] = df["kode"] == pt_aktif
    df["ukuran"] = df["aktif"].apply(lambda a: 1500 if a else 1100)
    df["warna"] = df["aktif"].apply(lambda a: AMBER_PIN if a else MERAH_PIN)
    darat = alt.Chart(alt.Data(values=fitur)).mark_geoshape(fill=DARAT, stroke="#ffffff", strokeWidth=0.6)
    enc = dict(longitude="lon:Q", latitude="lat:Q")
    tip = [alt.Tooltip("nama:N", title="Wilayah kerja"), alt.Tooltip("perusahaan:N", title="Operator"),
           alt.Tooltip("lapangan:N", title="Lapangan"), alt.Tooltip("lokasi:N", title="Lokasi")]
    pin = alt.Chart(df).mark_point(shape=BENTUK_PIN, filled=True, stroke="#ffffff", strokeWidth=1.5, opacity=1).encode(
        size=alt.Size("ukuran:Q", legend=None, scale=None), color=alt.Color("warna:N", scale=None), tooltip=tip, **enc)
    titik = alt.Chart(df).mark_point(shape=BENTUK_TITIK, filled=True, color="#ffffff", opacity=1).encode(
        size=alt.Size("ukuran:Q", legend=None, scale=None), **enc)
    halo = alt.Chart(df).mark_text(fontSize=14, fontWeight="bold", stroke="#ffffff", strokeWidth=4, color="#ffffff",
                                   baseline="middle", align="center", dy=-50).encode(text="nama:N", **enc)
    teks = alt.Chart(df).mark_text(fontSize=14, fontWeight="bold", color="#0e1a2b",
                                   baseline="middle", align="center", dy=-50).encode(text="nama:N", **enc)
    peta = alt.layer(darat, pin, titik, halo, teks).project(
        type="mercator", center=[117.5, -2.5], scale=alt.expr("width*1.05"), translate=alt.expr("[width/2, height/2]"))
    return peta.properties(width=lebar or "container", height=460).configure(background=LAUT).configure_view(stroke=None)


def tampilkan_peta(pt_aktif=""):
    st.markdown("#### 📍 Wilayah Kerja Kami")
    try:
        st.altair_chart(buat_peta(pt_aktif), width="stretch", theme=None)
    except Exception:
        df_cadangan = pd.DataFrame(WILAYAH_KERJA)
        st.map(df_cadangan[["lat", "lon"]], zoom=4)
    if pt_aktif:
        st.caption(f"📍 Pin kuning = perusahaan yang sedang dipilih ({pt_aktif}), pin merah = wilayah kerja lainnya. "
                   "Arahkan kursor ke pin untuk melihat detailnya.")
    else:
        st.caption("📍 Arahkan kursor ke pin untuk melihat detail wilayah kerja.")
    kolom_wk = st.columns(len(WILAYAH_KERJA))
    for kol, wk in zip(kolom_wk, WILAYAH_KERJA):
        garis = KUNING if wk["kode"] == pt_aktif else GRID
        with kol:
            st.markdown(
                f'<div class="fm-card" style="border-color:{garis}"><div class="fm-top"><span class="fm-name">{html.escape(wk["nama"])}</span>'
                f'<span class="fm-line">{html.escape(wk["kode"])}</span></div>'
                f'<div class="fm-row"><span>Operator</span><b>{html.escape(wk["perusahaan"])}</b></div>'
                f'<div class="fm-row"><span>Lapangan</span><b>{html.escape(wk["lapangan"])}</b></div>'
                f'<div class="fm-row"><span>Lokasi</span><b>{html.escape(wk["lokasi"])}</b></div>'
                f'<div class="fm-row"><span>Koordinat (perkiraan)</span><b>{abs(wk["lat"]):.2f}° {"LU" if wk["lat"] >= 0 else "LS"}, {wk["lon"]:.2f}° BT</b></div></div>',
                unsafe_allow_html=True)


# =====================================================================
#  UPLOAD
# =====================================================================
halaman = st.radio("Menu", ["🏠 Home", "💰 Budget"], horizontal=True, key="menu_halaman", label_visibility="collapsed")
HOME = halaman.startswith("🏠")

kepala = st.container()
st.caption("Upload file Excel monitoring Anda. Data hanya dibaca sementara dan tidak disimpan di server.")


def tampilkan_kepala(pt):
    with kepala:
        kiri, kanan = st.columns([4, 1])
        with kiri:
            if HOME:
                st.title("👋 Halo Philip")
                st.subheader("Budget RKA 2027")
            else:
                st.title("👋 Halo Philip" + (f" - {pt}" if pt else ""))
                st.subheader(f"HR {pt} 2027 · RKA Budget Tracker" if pt else "HR 2027 · RKA Budget Tracker")
        with kanan:
            st.markdown(
                f'<div style="display:flex;justify-content:flex-end"><div class="logo-box">'
                f'<img src="data:image/png;base64,{LOGO_B64}" alt="Prima Energy"></div></div>',
                unsafe_allow_html=True)


files = st.file_uploader("Upload file Excel PEB dan PENN (boleh dua sekaligus)", type=["xlsx"],
                         accept_multiple_files=True)
if not files:
    tampilkan_kepala("")
    st.info("Silakan upload file Excel dulu. Anda bisa upload Excel PEB dan PENN sekaligus.")
    if HOME:
        tampilkan_peta("")
    st.stop()

hasil_file = [proses_excel(f.getvalue(), f.name, VERSI_PARSER) for f in files]
tebakan = [h["tebakan"] for h in hasil_file]
terdeteksi = [t for t in tebakan if t]
perlu_cek = ("" in tebakan) or len(set(terdeteksi)) < len(terdeteksi)

OPSI_PT = ["(pilih)", "PEB", "PENN"]
pilihan_file = []
with st.expander("📁 File yang diupload", expanded=perlu_cek):
    st.caption("Perusahaan dibaca otomatis dari nama file atau isi Excel. Ubah di sini kalau salah.")
    for i, (f, h) in enumerate(zip(files, hasil_file)):
        c_nama, c_pt = st.columns([3, 1])
        c_nama.write(f"📄 {f.name}" + (" ⚠️ gagal dibaca" if h["error"] else ""))
        pilihan_file.append(c_pt.selectbox("Perusahaan", OPSI_PT, index=OPSI_PT.index(tebakan[i]) if tebakan[i] in OPSI_PT else 0,
                                           key=f"pt_{i}_{f.name}", label_visibility="collapsed"))

penetapan, duplikat = {}, set()
for i, pt in enumerate(pilihan_file):
    if pt == "(pilih)":
        continue
    if pt in penetapan:
        duplikat.add(pt)
        continue
    penetapan[pt] = i
if duplikat:
    st.warning("Ada lebih dari satu file untuk " + ", ".join(sorted(duplikat)) +
               ". Hanya file pertama yang dipakai. Ubah pilihan di bagian 'File yang diupload'.")
if not penetapan:
    tampilkan_kepala("")
    st.info("Nama perusahaan belum terdeteksi. Buka 'File yang diupload' lalu pilih PEB atau PENN untuk tiap file.")
    if HOME:
        tampilkan_peta("")
    st.stop()

tersedia = [p for p in ["PEB", "PENN"] if p in penetapan]
if len(tersedia) > 1:
    PERUSAHAAN = st.radio("Pilih perusahaan", tersedia, horizontal=True, key="pilih_pt")
else:
    PERUSAHAAN = tersedia[0]

tampilkan_kepala(PERUSAHAAN)
h = hasil_file[penetapan[PERUSAHAAN]]
if h["error"]:
    st.error(h["error"])
    if HOME:
        tampilkan_peta(PERUSAHAAN)
    st.stop()

if HOME:
    st.success(f"Perusahaan yang dipilih: **{PERUSAHAAN}**. Buka menu **💰 Budget** untuk melihat dashboard budgetnya.")
    tampilkan_peta(PERUSAHAAN)
    st.stop()

data, trx, tak_terpetakan = h["data"], h["trx"], h["tak"]
if h["peringatan"]:
    st.warning(h["peringatan"])
if tak_terpetakan:
    st.warning("Tabel berikut belum cocok dengan nama di Summary RKA: " + "; ".join(tak_terpetakan))

# =====================================================================
#  PERHITUNGAN
# =====================================================================
kol_basis, kol_tgl = st.columns([3, 2])
with kol_basis:
    basis = st.radio("Basis budget", ["SKK", "Internal"], horizontal=True)
HARI_INI_WIB = tanggal_hari_ini_wib()
with kol_tgl:
    HARI_INI = st.date_input("📅 Tanggal update (analisis dihitung per tanggal ini)", value=HARI_INI_WIB,
                             format="DD/MM/YYYY")
if not hasattr(HARI_INI, "year"):
    HARI_INI = HARI_INI_WIB
teks_tanggal = f"{NAMA_HARI[HARI_INI.weekday()]}, {HARI_INI.day} {BULAN_PANJANG[HARI_INI.month - 1]} {HARI_INI.year}"
st.caption(f"Analisis dihitung per **{teks_tanggal}**"
           + (" (hari ini, WIB)." if HARI_INI == HARI_INI_WIB else " (tanggal yang Anda pilih, bukan hari ini)."))
diubah_file = h.get("diubah")
if diubah_file:
    tgl_file = diubah_file + timedelta(hours=7)
    st.caption(f"📄 File Excel {PERUSAHAAN} terakhir disimpan: {tgl_file:%d/%m/%Y %H:%M} WIB.")
    selisih_hari = (HARI_INI - tgl_file.date()).days
    if selisih_hari > 14:
        st.warning(f"File Excel ini terakhir disimpan {selisih_hari} hari sebelum tanggal analisis. "
                   "Pastikan datanya sudah diperbarui supaya analisis tidak menyesatkan.")
kolom_budget = "Budget SKK (USD)" if basis == "SKK" else "Budget Internal (USD)"
data["Budget"] = data[kolom_budget]

if trx.empty:
    data["Realisasi"] = data["Realisasi Excel"].fillna(0.0)
else:
    data["Realisasi"] = data["Expenses"].map(trx.groupby("Expense")["USD"].sum()).fillna(0.0)

if data["Budget"].sum() == 0:
    st.warning(f"Budget {basis} di sheet Summary masih 0 semua, jadi persentase tidak bisa dihitung.")

data["Total Terpakai"] = data["Realisasi"]
data["Sisa"] = data["Budget"] - data["Total Terpakai"]
data["Persen"] = (data["Total Terpakai"] / data["Budget"]).where(data["Budget"] > 0, 0.0)
# Realisasi dibebankan ke basis yang dipilih; budget lainnya ditampilkan utuh
if basis == "SKK":
    data["Sisa SKK"] = data["Budget SKK (USD)"] - data["Total Terpakai"]
    data["Sisa Internal"] = data["Budget Internal (USD)"]
else:
    data["Sisa SKK"] = data["Budget SKK (USD)"]
    data["Sisa Internal"] = data["Budget Internal (USD)"] - data["Total Terpakai"]

urutan = data["Expenses"].tolist()

# =====================================================================
#  BAGIAN ATAS: ANGKA BUDGET
# =====================================================================
total_budget = data["Budget"].sum()
total_pakai = data["Total Terpakai"].sum()
total_sisa = total_budget - total_pakai
persen_total = total_pakai / total_budget if total_budget > 0 else 0

c1, c2, c3, c4 = st.columns(4)
c1.metric("Total Budget", usd(total_budget))
c2.metric("Terpakai", usd(total_pakai))
c3.metric("Sisa", usd(total_sisa))
c4.metric("Utilisasi", f"{persen_total:.1%}")
st.progress(min(max(persen_total, 0.0), 1.0))

st.markdown("#### 🔎 Cari dokumen atau pembayaran")
kata = st.text_input("Cari", key=f"cari_{PERUSAHAAN}", label_visibility="collapsed",
                     placeholder="Ketik No. Dokumen, nama item (mis. Pelatihan 1), kategori, bulan, atau status")
if kata.strip():
    if trx.empty:
        st.info("Belum ada data pembayaran yang terbaca dari Excel.")
    else:
        kolom_cari = ["Expense", "Kategori", "Item", "No. Dokumen", "Bulan", "Status Terakhir", "No"]
        teks_baris = trx[kolom_cari].astype(str).agg(" ".join, axis=1).str.lower()
        cocok = pd.Series(True, index=trx.index)
        for kata_kunci in kata.lower().split():
            cocok &= teks_baris.str.contains(kata_kunci, regex=False)
        hasil_cari = trx[cocok]
        if hasil_cari.empty:
            st.info("Tidak ditemukan. Coba kata kunci lain, misalnya sebagian dari nomor dokumen.")
        else:
            batas_tampil = 12
            st.caption(f"Ditemukan {len(hasil_cari)} pembayaran"
                       + (f", ditampilkan {batas_tampil} pertama. Perjelas kata kuncinya untuk mempersempit." if len(hasil_cari) > batas_tampil else "."))
            kolom_cari_ui = st.columns(2)
            for i, (_, b) in enumerate(hasil_cari.head(batas_tampil).iterrows()):
                with kolom_cari_ui[i % 2]:
                    tampilkan_kartu_bayar(b, f"{PERUSAHAAN}_cari_{i}", True, awalan=str(b["Expense"]))

st.divider()

# =====================================================================
#  BAGIAN TENGAH: GRAFIK
# =====================================================================
st.header("📊 Grafik Budget")


def kartu(r):
    p = r["Persen"]
    warna = MERAH if p >= 1 else (KUNING if p >= 0.8 else HIJAU)
    lebar = min(max(p, 0), 1) * 100
    pct_txt = f"{p:.0%} terpakai" if r["Budget"] > 0 else "budget belum diisi"

    def baris_sisa(nama, budget, sisa):
        if budget <= 0 and sisa == 0:
            return f'<div class="fm-row"><span>{nama}</span><b class="mut">belum ada budget</b></div>'
        kelas = "neg" if sisa < 0 else "pos"
        return f'<div class="fm-row"><span>{nama}</span><b class="{kelas}">{usd(sisa)}</b></div>'

    return (f'<div class="fm-card"><div class="fm-top"><span class="fm-name">{html.escape(str(r["Expenses"]))}</span>'
            f'<span class="fm-line">Line {html.escape(str(r["Line"]))}</span></div>'
            f'<div class="fm-bar"><div class="fm-fill" style="width:{lebar:.0f}%;background:{warna}"></div></div>'
            f'<div class="fm-pct">{pct_txt}</div>'
            f'<div class="fm-row"><span>Terpakai</span><b>{usd(r["Total Terpakai"])}</b></div>'
            f'{baris_sisa("Sisa SKK", r["Budget SKK (USD)"], r["Sisa SKK"])}'
            f'{baris_sisa("Sisa Internal", r["Budget Internal (USD)"], r["Sisa Internal"])}</div>')


kolom_kartu = st.columns(4)
for i, (_, r) in enumerate(data.iterrows()):
    with kolom_kartu[i % 4]:
        st.markdown(kartu(r), unsafe_allow_html=True)
st.caption(f"Realisasi dibebankan ke budget {basis} (sesuai pilihan basis di atas). Budget lainnya ditampilkan utuh.")

# --- tahun & deret bulanan keseluruhan
if not trx.empty and trx["Periode"].notna().any():
    tahun = int(trx["Periode"].dropna().dt.year.mode().iloc[0])
else:
    tahun = 2027


def deret_bulanan(df):
    b = pd.DataFrame({"Periode": [pd.Timestamp(tahun, m, 1) for m in range(1, 13)], "Bulan": BULAN_PENDEK})
    if df is not None and not df.empty:
        g = df.dropna(subset=["Periode"]).groupby("Periode")["USD"].sum()
        b["Pengeluaran"] = b["Periode"].map(g).fillna(0.0)
    else:
        b["Pengeluaran"] = 0.0
    return b


g1, g2 = st.columns(2)

with g1:
    ov = data[["Expenses", "Budget", "Total Terpakai", "Sisa", "Persen"]].copy()
    panjang = pd.concat([
        pd.DataFrame({"Expenses": ov["Expenses"], "Jenis": "Terpakai", "Nilai": ov["Total Terpakai"], "Urut": 0}),
        pd.DataFrame({"Expenses": ov["Expenses"], "Jenis": "Sisa", "Nilai": ov["Sisa"].clip(lower=0), "Urut": 1}),
    ])
    batang = alt.Chart(panjang).mark_bar().encode(
        y=alt.Y("Expenses:N", sort=urutan, title=None),
        x=alt.X("Nilai:Q", stack="zero", title="USD"),
        color=alt.Color("Jenis:N", scale=alt.Scale(domain=["Terpakai", "Sisa"], range=[KUNING, BIRU]),
                        legend=alt.Legend(title=None)),
        order=alt.Order("Urut:Q"),
        tooltip=[alt.Tooltip("Expenses:N"), alt.Tooltip("Jenis:N"), alt.Tooltip("Nilai:Q", format=",.0f")])
    ov["Ujung"] = ov[["Budget", "Total Terpakai"]].max(axis=1)
    ov["Label"] = ov.apply(lambda r: f"{r['Persen']:.0%}" if r["Budget"] > 0 else "-", axis=1)
    teks = alt.Chart(ov).mark_text(align="left", dx=5, color=TXT).encode(
        y=alt.Y("Expenses:N", sort=urutan), x="Ujung:Q", text="Label:N")
    st.altair_chart(gaya(batang + teks, f"Budget {basis}: terpakai vs sisa per kategori", 340), width="stretch")

with g2:
    pb = trx.dropna(subset=["Periode"]) if not trx.empty else pd.DataFrame()
    if not pb.empty:
        pb = pb[pb["Periode"].dt.year == tahun].copy()
    if not pb.empty:
        pb["Bulan"] = pb["Periode"].dt.month.map(lambda m: BULAN_PENDEK[m - 1])
        agg = pb.groupby(["Bulan", "Expense"], as_index=False)["USD"].sum()
        agg = agg[agg["USD"] > 0]
        total_bln = deret_bulanan(trx)
        aktif = total_bln[total_bln["Pengeluaran"] > 0]
        rata_all = float(aktif["Pengeluaran"].mean()) if len(aktif) else 0.0
        jatah_all = total_budget / 12 if total_budget > 0 else 0.0
        batang_bln = alt.Chart(agg).mark_bar().encode(
            x=alt.X("Bulan:N", sort=BULAN_PENDEK, title=None, axis=alt.Axis(labelAngle=0),
                    scale=alt.Scale(domain=BULAN_PENDEK)),
            y=alt.Y("USD:Q", title="USD per bulan", stack="zero",
                    scale=alt.Scale(domain=[0, max(total_bln["Pengeluaran"].max(), rata_all, jatah_all) * 1.1])),
            color=alt.Color("Expense:N", scale=alt.Scale(domain=urutan, scheme="tableau10"),
                            legend=alt.Legend(title=None, columns=4)),
            tooltip=[alt.Tooltip("Bulan:N"), alt.Tooltip("Expense:N", title="Kategori"),
                     alt.Tooltip("USD:Q", format=",.0f")])
        lapis_all = batang_bln
        if rata_all > 0:
            lapis_all = lapis_all + alt.Chart(pd.DataFrame({"y": [rata_all]})).mark_rule(
                color=KUNING, strokeWidth=2).encode(y="y:Q")
        if jatah_all > 0:
            lapis_all = lapis_all + alt.Chart(pd.DataFrame({"y": [jatah_all]})).mark_rule(
                color=HIJAU, strokeWidth=2, strokeDash=[6, 4]).encode(y="y:Q")
        st.altair_chart(gaya(lapis_all, "Pengeluaran per bulan (semua kategori)", 340), width="stretch")
        st.caption(f"Garis kuning = rata-rata per bulan ({usd(rata_all)}). "
                   f"Garis hijau putus-putus = jatah per bulan, budget {basis} ÷ 12 ({usd(jatah_all)}).")
    else:
        st.info("Grafik pengeluaran per bulan akan muncul setelah ada pembayaran yang punya tanggal atau bulan di Excel.")

if not trx.empty:
    tanpa_bulan = int(trx["Periode"].isna().sum())
    if tanpa_bulan:
        st.caption(f"⚠️ {tanpa_bulan} pembayaran belum punya bulan/tanggal proses, jadi belum masuk grafik bulanan "
                   "(isi tanggal PR Submit di Excel).")

st.divider()
st.header("🔮 Prediksi Akhir Tahun")
st.markdown("**Kalau pengeluaran berjalan seperti sekarang, bagaimana kondisi keuangan di akhir tahun?**")
hari_ini = HARI_INI
pilih_acuan = st.selectbox("Data Excel ini realisasi sampai bulan", ["Otomatis (bulan berjalan)"] + BULAN_PANJANG,
                           key=f"acuan_{PERUSAHAAN}",
                           help="Bulan setelah ini dianggap belum terjadi. Pembayaran yang sudah terisi di bulan itu "
                                "dianggap rencana pasti, bulan yang masih kosong diisi rata-rata.")
st.caption(f"Pilihan Otomatis mengikuti tanggal update ({HARI_INI:%d/%m/%Y}).")
if pilih_acuan.startswith("Otomatis"):
    if hari_ini.year == tahun:
        M_ACUAN, KET_ACUAN = hari_ini.month, "bulan berjalan"
    elif hari_ini.year > tahun:
        M_ACUAN, KET_ACUAN = 12, "akhir tahun anggaran"
    else:
        M_ACUAN, KET_ACUAN = None, ""
else:
    M_ACUAN, KET_ACUAN = BULAN_PANJANG.index(pilih_acuan) + 1, "bulan acuan yang Anda pilih"
PESAN_ACUAN = (f"Tahun anggaran {tahun} belum berjalan, jadi bulan acuannya belum bisa ditentukan otomatis. "
               "Pilih bulan di kotak di atas untuk melihat prediksi (misalnya anggap data Excel ini realisasi sampai Maret).")

if M_ACUAN is None:
    st.info(PESAN_ACUAN)
elif trx.empty:
    st.info("Belum ada data pembayaran yang terbaca dari Excel, jadi prediksi belum bisa dihitung.")
else:
    nama_acuan = BULAN_PANJANG[M_ACUAN - 1]
    baris_fc = []
    ag_real, ag_tak, ag_terisi, ag_pred = [0.0] * 12, [0.0] * 12, [0.0] * 12, [0.0] * 12
    for _, rk in data.iterrows():
        t_k = trx[trx["Expense"] == rk["Expenses"]]
        pb_k = deret_bulanan(t_k)["Pengeluaran"].tolist()
        ut_k = float(t_k[t_k["Periode"].isna()]["USD"].sum())
        fc = hitung_forecast(rk["Budget"], pb_k, ut_k, M_ACUAN)
        for lst, nilai in zip((ag_real, ag_tak, ag_terisi, ag_pred), susun_bulanan(pb_k, ut_k, fc["rata_a"], M_ACUAN)):
            for i in range(12):
                lst[i] += nilai[i]
        baris_fc.append({"nama": rk["Expenses"], "budget": rk["Budget"], **fc})
    fk = pd.DataFrame(baris_fc)
    tot_budget = fk["budget"].sum()
    tot_pred_a, tot_pred_b = fk["pred_a"].sum(), fk["pred_b"].sum()
    tot_rata = fk["rata_a"].sum()
    tot_terisi = fk["total_terisi"].sum()

    f1, f2, f3, f4 = st.columns(4)
    f1.metric("Prediksi total akhir tahun", usd(tot_pred_a))
    f2.metric(f"Budget {basis}", usd(tot_budget))
    f3.metric("Sisa / (Defisit) akhir tahun", usd_s(tot_budget - tot_pred_a) if tot_budget > 0 else "-")
    f4.metric(f"Rata-rata per bulan (sampai {nama_acuan})", usd(tot_rata))

    if tot_budget <= 0:
        st.warning(f"Budget {basis} masih 0, jadi kondisi akhir tahun belum bisa dinilai.")
    else:
        rasio_t = tot_pred_a / tot_budget
        berisiko = fk[(fk["budget"] > 0) & (fk["pred_a"] > fk["budget"] * 1.02)].copy()
        berisiko["lebih"] = berisiko["pred_a"] - berisiko["budget"]
        berisiko = berisiko.sort_values("lebih", ascending=False)
        daftar = ", ".join(f"{b['nama']} ({usd(b['lebih'])})" for _, b in berisiko.head(4).iterrows())
        ringkas = (f"Total akhir tahun diperkirakan **{usd(tot_pred_a)}** dari budget {usd(tot_budget)} ({rasio_t:.0%}), "
                   f"dengan rata-rata {usd(tot_rata)} per bulan.")
        if tot_pred_a > tot_budget * 1.02:
            st.error(f"**Diperkirakan defisit {usd(tot_pred_a - tot_budget)} di akhir tahun.** {ringkas}"
                     + (f"\n\n💡 **Saran:** Kategori yang paling berisiko melebihi budget: {daftar}. Tahan atau jadwalkan ulang "
                        "pembayaran yang tidak mendesak, dan siapkan usulan tambahan budget atau realokasi lebih awal." if daftar else ""))
        elif rasio_t > 0.95:
            st.warning(f"**Budget akan mepet di akhir tahun.** {ringkas}"
                       + (f"\n\n💡 **Saran:** Pantau terus, terutama {daftar}." if daftar else ""))
        elif rasio_t < 0.7:
            st.info(f"**Serapan budget rendah.** {ringkas} Diperkirakan sisa {usd(tot_budget - tot_pred_a)} tidak terpakai."
                    f"\n\n💡 **Saran:** Cek apakah ada kegiatan atau tagihan yang tertunda, atau pertimbangkan realokasi ke pos yang kekurangan.")
        else:
            st.success(f"**Kondisi akhir tahun diperkirakan aman.** {ringkas} Sisa sekitar {usd(tot_budget - tot_pred_a)}."
                       + (f"\n\n💡 **Catatan:** Tetap pantau {daftar}." if daftar else ""))
        if abs(tot_pred_b - tot_pred_a) > 0.02 * tot_budget:
            st.caption(f"Jika mengikuti tren 3 bulan terakhir, prediksi total menjadi {usd(tot_pred_b)} "
                       f"({'defisit' if tot_pred_b > tot_budget else 'sisa'} {usd(abs(tot_budget - tot_pred_b))}).")

    jatah_t = tot_budget / 12 if tot_budget > 0 else 0.0
    gambar = chart_prediksi(ag_real, ag_tak, ag_terisi, ag_pred, jatah_t, "Pengeluaran per bulan: realisasi dan prediksi (semua kategori)", 340)
    if gambar is not None:
        st.altair_chart(gambar, width="stretch")
        st.caption("Garis hijau putus-putus = jatah per bulan (budget ÷ 12).")

    st.markdown("##### Prediksi per kategori")
    tabel_fc = fk.copy()
    tabel_fc["urut"] = tabel_fc.apply(lambda x: x["pred_a"] / x["budget"] if x["budget"] > 0 else -1, axis=1)
    tabel_fc = tabel_fc.sort_values("urut", ascending=False)
    st.dataframe(pd.DataFrame({
        "Kategori": tabel_fc["nama"],
        "Budget": tabel_fc["budget"].apply(usd),
        "Terisi di Excel": tabel_fc["total_terisi"].apply(usd),
        "Rata-rata per bulan": tabel_fc["rata_a"].apply(usd),
        "Prediksi akhir tahun": tabel_fc["pred_a"].apply(usd),
        "Sisa / (Defisit)": tabel_fc.apply(lambda x: usd_s(x["budget"] - x["pred_a"]) if x["budget"] > 0 else "-", axis=1),
        "Status": tabel_fc.apply(lambda x: status_forecast(x["budget"], x["pred_a"]), axis=1),
    }), hide_index=True, width="stretch")
    st.caption(f"Cara hitung: rata-rata per bulan = total terpakai sampai {nama_acuan} dibagi {M_ACUAN} bulan "
               "(bulan tanpa pembayaran ikut dihitung, jadi cocok juga untuk pengeluaran tidak bulanan seperti Training dan Orsosbud). "
               "Bulan setelahnya yang masih kosong diisi rata-rata itu, sedangkan yang sudah terisi di Excel dianggap pasti. "
               "Pembayaran yang belum bertanggal dianggap sudah terjadi sampai bulan acuan. "
               "Ini perkiraan kasar dengan asumsi pola berlanjut. Pembayaran besar sekali bayar di masa depan tidak ikut terprediksi.")

st.divider()

# =====================================================================
#  BAGIAN BAWAH: DETAIL PER KATEGORI
# =====================================================================
st.header("📋 Detail per Kategori")


def no_line(x):
    try:
        return str(int(float(x)))
    except (TypeError, ValueError):
        return str(x)


pilihan = [f"{no_line(r['Line'])} - {r['Expenses']}" for _, r in data.iterrows()]
pilih = st.selectbox("Pilih kategori", pilihan, key=f"kategori_{PERUSAHAAN}")
r = data.iloc[pilihan.index(pilih)]
nama = r["Expenses"]

t = trx[trx["Expense"] == nama].copy() if not trx.empty else pd.DataFrame()
sudah_paid = t.loc[t["Paid"] != "", "USD"].sum() if not t.empty else 0.0


def nilai_budget(x):
    return usd(x) if x > 0 else "Belum diisi"


st.markdown(f"### {pilih}")
d1, d2, d3, d4, d5 = st.columns(5)
d1.metric("Budget SKK", nilai_budget(r["Budget SKK (USD)"]))
d2.metric("Budget Internal", nilai_budget(r["Budget Internal (USD)"]))
d3.metric("Sudah keluar", usd(r["Total Terpakai"]))
d4.metric("Sisa SKK", usd(r["Sisa SKK"]))
d5.metric("Sisa Internal", usd(r["Sisa Internal"]) if (r["Budget Internal (USD)"] > 0 or r["Sisa Internal"] != 0) else "Belum diisi")
if r["Budget"] > 0:
    st.progress(min(max(r["Persen"], 0.0), 1.0))
    st.caption(f"{r['Persen']:.1%} dari budget {basis} sudah terpakai. "
               f"Dari total yang keluar, {usd(sudah_paid)} sudah berstatus Paid.")

if t.empty:
    st.info("Belum ada pembayaran yang terisi untuk kategori ini di Excel.")
else:
    bln = deret_bulanan(t)
    aktif_k = bln[bln["Pengeluaran"] > 0]
    rata = aktif_k["Pengeluaran"].mean() if len(aktif_k) else 0.0
    jatah = r["Budget"] / 12 if r["Budget"] > 0 else 0.0

    m1, m2, m3, m4 = st.columns(4)
    m1.metric(f"Total ({len(t)} pembayaran)", usd(t["USD"].sum()))
    m2.metric("Rata-rata per bulan", usd(rata) if len(aktif_k) else "-")
    if len(aktif_k):
        puncak = aktif_k.loc[aktif_k["Pengeluaran"].idxmax()]
        m3.metric("Bulan tertinggi", f"{puncak['Bulan']} ({usd(puncak['Pengeluaran'])})")
    else:
        m3.metric("Bulan tertinggi", "-")
    if len(aktif_k) >= 2:
        selisih = aktif_k["Pengeluaran"].iloc[-1] - aktif_k["Pengeluaran"].iloc[-2]
        arah = "naik" if selisih > 0 else ("turun" if selisih < 0 else "stabil")
        m4.metric(f"Tren ({aktif_k['Bulan'].iloc[-1]} vs {aktif_k['Bulan'].iloc[-2]})",
                  arah.capitalize(), f"{selisih:+,.0f} USD", delta_color="inverse")
    else:
        m4.metric("Tren", "-", help="Butuh minimal 2 bulan yang ada pengeluaran")

    tak = t[t["Periode"].isna()].reset_index(drop=True)
    if len(aktif_k):
        bln["Label"] = bln["Pengeluaran"].apply(lambda v: f"{v:,.0f}" if v > 0 else "")
        x_bln = alt.X("Bulan:N", sort=BULAN_PENDEK, title=None, axis=alt.Axis(labelAngle=0))
        puncak_y = max(bln["Pengeluaran"].max(), rata, jatah) * 1.15
        bar = alt.Chart(bln).mark_bar(color=BIRU, cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
            x=x_bln,
            y=alt.Y("Pengeluaran:Q", title="USD per bulan", scale=alt.Scale(domain=[0, puncak_y])),
            tooltip=[alt.Tooltip("Bulan:N"), alt.Tooltip("Pengeluaran:Q", format=",.0f")])
        angka_bar = alt.Chart(bln).mark_text(dy=-8, color=TXT, fontSize=11).encode(
            x=x_bln, y="Pengeluaran:Q", text="Label:N")
        nama_rata, nama_jatah = "Rata-rata per bulan", "Jatah per bulan (budget ÷ 12)"
        garis_df = pd.DataFrame({"Garis": [nama_rata, nama_jatah], "Nilai": [rata, jatah]})
        garis_df = garis_df[garis_df["Nilai"] > 0]
        garis = alt.Chart(garis_df).mark_rule(strokeWidth=2).encode(
            y="Nilai:Q",
            color=alt.Color("Garis:N", scale=alt.Scale(domain=[nama_rata, nama_jatah], range=[KUNING, HIJAU]),
                            legend=alt.Legend(title=None)),
            strokeDash=alt.StrokeDash("Garis:N", scale=alt.Scale(domain=[nama_rata, nama_jatah],
                                                                 range=[[1, 0], [6, 4]]), legend=None))
        st.altair_chart(gaya(bar + angka_bar + garis, f"{nama}: pengeluaran per bulan", 340), width="stretch")

    if not tak.empty:
        # pembayaran yang belum punya bulan/tanggal ditampilkan per pembayaran
        def label_bayar(i, b):
            dasar = b["Item"] or b["Kategori"] or b["No. Dokumen"] or "Pembayaran"
            dasar = dasar if len(dasar) <= 22 else dasar[:21] + "…"
            return (f"#{b['No']} " if b["No"] else f"{i + 1}. ") + dasar

        tak["Label"] = [label_bayar(i, b) for i, b in tak.iterrows()]
        tak["Label"] = tak["Label"] + tak.groupby("Label").cumcount().map(lambda n: "" if n == 0 else f" ({n + 1})")
        tak["Teks"] = tak["USD"].apply(lambda v: f"{v:,.0f}")
        urut_label = tak["Label"].tolist()
        rata_p = float(tak["USD"].mean())
        x_p = alt.X("Label:N", sort=urut_label, title=None, axis=alt.Axis(labelAngle=-40, labelLimit=150))
        bar_p = alt.Chart(tak).mark_bar(color=BIRU, cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
            x=x_p,
            y=alt.Y("USD:Q", title="USD per pembayaran", scale=alt.Scale(domain=[0, max(tak["USD"].max(), rata_p) * 1.18])),
            tooltip=[alt.Tooltip("Label:N", title="Pembayaran"), alt.Tooltip("USD:Q", format=",.2f")])
        teks_p = alt.Chart(tak).mark_text(dy=-8, color=TXT, fontSize=11).encode(x=x_p, y="USD:Q", text="Teks:N")
        garis_p = alt.Chart(pd.DataFrame({"y": [rata_p]})).mark_rule(color=KUNING, strokeWidth=2).encode(y="y:Q")
        judul_p = (f"{nama}: pengeluaran per pembayaran" if not len(aktif_k)
                   else f"{nama}: pembayaran yang belum punya tanggal")
        st.altair_chart(gaya(bar_p + teks_p + garis_p, judul_p, 340), width="stretch")
        st.caption("Garis kuning = rata-rata per pembayaran. Pembayaran ini belum punya bulan atau tanggal proses, "
                   "jadi ditampilkan per pembayaran. Isi tanggal PR Submit di Excel supaya muncul di grafik per bulan.")

    # --- prediksi akhir tahun per kategori
    st.markdown("#### 🔮 Prediksi akhir tahun")
    if M_ACUAN is None:
        st.info(PESAN_ACUAN)
    else:
        pb_k = bln["Pengeluaran"].tolist()
        ut_k = float(t[t["Periode"].isna()]["USD"].sum())
        fc = hitung_forecast(r["Budget"], pb_k, ut_k, M_ACUAN)
        n_ytd = int((t["Periode"].isna() | (t["Periode"].dt.month <= M_ACUAN)).sum())
        rata_bayar = fc["terpakai_ytd"] / n_ytd if n_ytd else 0.0
        frek = n_ytd / M_ACUAN
        p1, p2, p3, p4 = st.columns(4)
        p1.metric(f"Rata-rata per bulan (sampai {BULAN_PANJANG[M_ACUAN - 1]})", usd(fc["rata_a"]),
                  help="Total terpakai dibagi jumlah bulan berjalan. Bulan tanpa pembayaran ikut dihitung.")
        p2.metric("Prediksi akhir tahun", usd(fc["pred_a"]))
        p3.metric("Sisa / (Defisit) akhir tahun", usd_s(r["Budget"] - fc["pred_a"]) if r["Budget"] > 0 else "Budget belum diisi")
        p4.metric("Rata-rata per pembayaran", usd(rata_bayar))
        st.markdown(f"**{status_forecast(r['Budget'], fc['pred_a'])}**")
        st.caption(f"Frekuensi {frek:.1f} pembayaran per bulan. Kalau berlanjut, kira-kira {frek * fc['kosong_depan']:.0f} "
                   "pembayaran lagi sampai akhir tahun.")
        if r["Budget"] > 0 and abs(fc["pred_b"] - fc["pred_a"]) > 0.02 * r["Budget"]:
            st.caption(f"Jika mengikuti tren 3 bulan terakhir ({usd(fc['rata_b'])} per bulan), prediksi menjadi {usd(fc['pred_b'])}.")
        gambar_k = chart_prediksi(*susun_bulanan(pb_k, ut_k, fc["rata_a"], M_ACUAN), jatah,
                                  f"{nama}: realisasi dan prediksi per bulan", 320)
        if gambar_k is not None:
            st.altair_chart(gambar_k, width="stretch")

    # --- analisis & saran
    pesan, ket_ref, _ = analisis_kategori(r["Budget"], r["Total Terpakai"], t, bln["Pengeluaran"].tolist(),
                                          tahun, basis, HARI_INI, M_ACUAN, KET_ACUAN)
    tampilkan_analisis(pesan, ket_ref, HARI_INI)

    # --- rincian pembayaran (kartu siap presentasi)
    st.markdown("#### Rincian setiap pembayaran")
    banyak_sub = t["Kategori"].nunique() > 1

    kolom_bayar = st.columns(2)
    for i, (_, b) in enumerate(t.iterrows()):
        with kolom_bayar[i % 2]:
            tampilkan_kartu_bayar(b, f"{PERUSAHAAN}_kat_{nama}_{i}", banyak_sub)
    st.caption(f"Total: {idr(t['IDR'].sum())}  •  {usd(t['USD'].sum())}  •  {len(t)} pembayaran")
    if t["Kurs kosong"].any():
        st.warning(f"{int(t['Kurs kosong'].sum())} pembayaran punya nominal IDR tetapi Kurs masih kosong, "
                   "sehingga nilai USD-nya dihitung 0.")

    with st.expander("Lihat sebagai tabel"):
        tampil = t.copy()
        tampil["IDR"] = tampil["IDR"].apply(idr)
        tampil["Kurs"] = tampil["Kurs"].apply(lambda x: f"{x:,.0f}".replace(",", ".") if x > 0 else "-")
        tampil["USD"] = tampil["USD"].apply(lambda x: f"{x:,.2f}")
        kolom_tampil = ["No", "Kategori", "Bulan", "Item", "No. Dokumen", "IDR", "Kurs", "USD"] + TAHAP + ["Status Terakhir"]
        if not banyak_sub:
            kolom_tampil.remove("Kategori")
        if (tampil["Item"] == "").all():
            kolom_tampil.remove("Item")
        konfigurasi = {}
        if "Link Dokumen" in tampil.columns and tampil["Link Dokumen"].astype(bool).any():
            kolom_tampil.append("Link Dokumen")
            konfigurasi["Link Dokumen"] = st.column_config.LinkColumn("Dokumen", display_text="Buka")
        st.dataframe(tampil[kolom_tampil], hide_index=True, width="stretch", column_config=konfigurasi)

# =====================================================================
#  CEK KONSISTENSI
# =====================================================================
st.divider()
with st.expander("🔎 Cek konsistensi dengan sheet Summary RKA"):
    cek = data[["Expenses", "Realisasi Excel", "Realisasi"]].copy()

    def catatan(r):
        if pd.isna(r["Realisasi Excel"]):
            return "Summary Excel error (#DIV/0!). Dashboard menghitung sendiri dari rincian."
        if abs(r["Realisasi Excel"] - r["Realisasi"]) > 1:
            return "Ada selisih, mohon dicek."
        return "Sama"

    cek["Catatan"] = cek.apply(catatan, axis=1)
    cek = cek.rename(columns={"Realisasi Excel": "Realisasi di Summary (USD)", "Realisasi": "Realisasi di Dashboard (USD)"})
    st.dataframe(cek, hide_index=True, width="stretch")
