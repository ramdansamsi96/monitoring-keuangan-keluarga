from datetime import date, datetime, timedelta, timezone
import html
from io import BytesIO
from pathlib import Path
import random
import re
import string
from urllib.parse import unquote
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from PIL import Image, ImageOps
import plotly.express as px
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import streamlit as st
from supabase import Client, create_client

KATEGORI_LIST = [
    "Belanja Kebutuhan Dapur",
    "Makanan",
    "Tagihan",
    "Pendidikan Anak",
    "Transportasi",
    "BBM",
    "Perabot Rumah",
    "Kesehatan",
    "Hutang Orang Lain",
    "Sodakoh",
    "Gaji",
    "Kompensasi",
    "THR",
    "Insentif",
]

SUB_TAGIHAN = [
    "Listrik",
    "Wifi",
    "Kuota",
    "Pajak Kendaraan",
    "Tagihan Lainnya",
]

ANGGOTA_DEFAULT = ["Suami", "Istri", "Keluarga"]
DEFAULT_PIN_SALDO_AWAL = "1234"
DEFAULT_KODE_HAPUS_RIWAYAT = "969696"
BUCKET_BUKTI = "Bukti Transaksi"

# Konfigurasi auto-bersih "1 masuk, 1 keluar" di balik layar
AUTO_BERSIH_AKTIF = True
MAX_FOTO_BUKTI_SIMPAN = 1500
PERKIRAAN_UKURAN_FOTO_KB = 250
TARGET_KAPASITAS_MB = 500


def now_wib() -> datetime:
    try:
        return datetime.now(ZoneInfo("Asia/Jakarta"))
    except ZoneInfoNotFoundError:
        return datetime.now(timezone(timedelta(hours=7)))


def today_wib() -> date:
    return now_wib().date()


def get_pin_saldo_awal() -> str:
    try:
        return str(st.secrets["auth"]["pin_saldo_awal"])
    except Exception:
        return DEFAULT_PIN_SALDO_AWAL


def get_kode_hapus_riwayat() -> str:
    try:
        return str(st.secrets["auth"]["kode_hapus_riwayat"])
    except Exception:
        return DEFAULT_KODE_HAPUS_RIWAYAT


@st.cache_resource
def get_supabase() -> Client:
    url = st.secrets["supabase"]["url"]
    key = st.secrets["supabase"]["key"]
    return create_client(url, key)


def generate_kode_id(existing_codes: set[str] | None = None) -> str:
    existing = existing_codes or set()
    huruf = string.ascii_uppercase
    for _ in range(500):
        kode = "".join(random.choices(huruf, k=3))
        if kode not in existing:
            return kode
    # Fallback 4 huruf jika kombinasi 3 huruf hampir penuh
    for _ in range(500):
        kode = "".join(random.choices(huruf, k=4))
        if kode not in existing:
            return kode
    return "".join(random.choices(huruf, k=5))


def format_ribuan_ketik(teks_input: str) -> str:
    digits = re.sub(r"\D", "", teks_input or "")
    if not digits:
        return ""
    return f"{int(digits):,}".replace(",", ".")


def parse_nominal_ketik(teks_input: str) -> float:
    digits = re.sub(r"\D", "", teks_input or "")
    if not digits:
        return 0.0
    return float(int(digits))


def get_saldo_awal(sb: Client) -> float:
    res = (
        sb.table("pengaturan")
        .select("nilai")
        .eq("kunci", "saldo_awal")
        .execute()
    )
    if res.data:
        try:
            return float(res.data[0]["nilai"])
        except (ValueError, TypeError):
            return 0.0
    return 0.0


def set_saldo_awal(sb: Client, nominal: float):
    sb.table("pengaturan").upsert(
        {"kunci": "saldo_awal", "nilai": str(float(nominal))},
        on_conflict="kunci",
    ).execute()


def ekstrak_path_storage(bukti_url: str, bucket_name: str = BUCKET_BUKTI) -> str:
    if not bukti_url:
        return ""
    # Decode %20 (spasi) dan karakter URL-encoded lainnya sebelum mencocokkan nama bucket
    url_decoded = unquote(str(bukti_url)).split("?", 1)[0]
    marker = f"/{bucket_name}/"
    if marker in url_decoded:
        return url_decoded.split(marker, 1)[1].lstrip("/")
    return ""


def hapus_file_storage_aman(
    sb: Client, paths: list[str], bucket_name: str = BUCKET_BUKTI
):
    paths_bersih = [p for p in paths if p]
    if not paths_bersih:
        return
    # Hapus per batch 100 file agar tidak melebihi batas request
    for i in range(0, len(paths_bersih), 100):
        sb.storage.from_(bucket_name).remove(paths_bersih[i : i + 100])


def bersihkan_otomatis_dari_terlama(
    sb: Client,
    df_all: pd.DataFrame,
    kuota_slot_baru: int = 1,
    bucket_name: str = BUCKET_BUKTI,
) -> int:
    """Menghapus paling banyak 1 foto terlama (1 masuk, 1 keluar) saat kuota penuh."""
    if (
        not AUTO_BERSIH_AKTIF
        or df_all.empty
        or "bukti_url" not in df_all.columns
    ):
        return 0

    df_berfoto = df_all[df_all["bukti_url"].astype(str).str.strip() != ""].copy()
    if df_berfoto.empty:
        return 0

    max_foto_by_mb = max(
        1, int((TARGET_KAPASITAS_MB * 1024) / max(1, PERKIRAAN_UKURAN_FOTO_KB))
    )
    batas_maks = min(MAX_FOTO_BUKTI_SIMPAN, max_foto_by_mb)
    batas_setelah_masuk = max(0, batas_maks - max(1, kuota_slot_baru))

    if len(df_berfoto) <= batas_setelah_masuk:
        return 0

    sort_cols = ["tanggal"] + (["id"] if "id" in df_berfoto.columns else [])
    df_terlama = df_berfoto.sort_values(sort_cols, ascending=True).head(1)

    target_rows: list[tuple[str, pd.Series]] = []
    paths_hapus: list[str] = []
    for _, row in df_terlama.iterrows():
        path_file = ekstrak_path_storage(str(row.get("bukti_url", "")), bucket_name)
        if path_file:
            paths_hapus.append(path_file)
            target_rows.append((path_file, row))

    if not paths_hapus:
        return 0

    # Hapus file dari Storage lebih dulu; jika gagal, referensi di DB tetap utuh
    hapus_file_storage_aman(sb, paths_hapus, bucket_name)

    for _, row in target_rows:
        if "kode_id" in row and str(row["kode_id"]).strip():
            sb.table("transaksi").update({"bukti_url": None}).eq(
                "kode_id", str(row["kode_id"]).strip().upper()
            ).execute()
        elif "id" in row and pd.notna(row["id"]):
            sb.table("transaksi").update({"bukti_url": None}).eq(
                "id", int(row["id"])
            ).execute()

    return len(paths_hapus)


def upload_bukti_foto(
    sb: Client, uploaded_file, tgl: date, df_all: pd.DataFrame | None = None
) -> tuple[str, int]:
    jumlah_dibersihkan = 0
    if df_all is not None and not df_all.empty:
        try:
            jumlah_dibersihkan = bersihkan_otomatis_dari_terlama(
                sb, df_all, kuota_slot_baru=1
            )
        except Exception:
            jumlah_dibersihkan = 0

    img = Image.open(uploaded_file)
    # Perbaiki orientasi foto kamera HP berdasarkan EXIF
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "P", "LA"):
        img = img.convert("RGB")
    max_sisi = 1280
    if max(img.size) > max_sisi:
        img.thumbnail((max_sisi, max_sisi))

    buf = BytesIO()
    img.save(buf, format="JPEG", quality=80, optimize=True)
    img_bytes = buf.getvalue()

    stamp = now_wib().strftime("%Y%m%d_%H%M%S_%f")
    nama_file = f"{tgl.year}/{tgl.month:02d}/bukti_{tgl.isoformat()}_{stamp}.jpg"

    sb.storage.from_(BUCKET_BUKTI).upload(
        path=nama_file,
        file=img_bytes,
        file_options={"content-type": "image/jpeg", "upsert": "false"},
    )
    return (
        sb.storage.from_(BUCKET_BUKTI).get_public_url(nama_file),
        jumlah_dibersihkan,
    )


def tambah_transaksi(
    sb: Client,
    kode_id: str,
    tanggal: date,
    jenis: str,
    kategori: str,
    sub_item: str,
    nominal: float,
    pencatat: str,
    catatan: str,
    bukti_url: str = "",
):
    sb.table("transaksi").insert({
        "kode_id": kode_id.strip().upper(),
        "tanggal": tanggal.isoformat(),
        "jenis": jenis,
        "kategori": kategori,
        "sub_item": sub_item.strip(),
        "nominal": float(nominal),
        "pencatat": pencatat.strip(),
        "catatan": catatan.strip(),
        "bukti_url": bukti_url.strip() if bukti_url else None,
        "created_at": now_wib().isoformat(timespec="seconds"),
    }).execute()


def hapus_transaksi_by_kode(sb: Client, kode_id: str) -> bool:
    kode_clean = kode_id.strip().upper()
    if not kode_clean:
        return False

    res = (
        sb.table("transaksi")
        .select("id, kode_id, bukti_url")
        .eq("kode_id", kode_clean)
        .execute()
    )
    rows = res.data or []
    if not rows:
        return False

    paths_hapus = [
        ekstrak_path_storage(str(r.get("bukti_url") or ""))
        for r in rows
        if r.get("bukti_url")
    ]
    try:
        hapus_file_storage_aman(sb, paths_hapus)
    except Exception:
        pass

    sb.table("transaksi").delete().eq("kode_id", kode_clean).execute()
    return True


def hapus_semua_transaksi(sb: Client, df_all: pd.DataFrame):
    if not df_all.empty and "bukti_url" in df_all.columns:
        paths_hapus = [
            ekstrak_path_storage(str(u))
            for u in df_all["bukti_url"].tolist()
            if str(u).strip()
        ]
        try:
            hapus_file_storage_aman(sb, paths_hapus)
        except Exception:
            pass

    sb.table("transaksi").delete().neq("id", 0).execute()


def load_data(sb: Client) -> pd.DataFrame:
    # Pagination agar data > 1.000 baris tetap termuat semua
    rows: list[dict] = []
    page_size = 1000
    offset = 0
    while True:
        res = (
            sb.table("transaksi")
            .select("*")
            .order("tanggal", desc=True)
            .order("id", desc=True)
            .range(offset, offset + page_size - 1)
            .execute()
        )
        batch = res.data or []
        rows.extend(batch)
        if len(batch) < page_size:
            break
        offset += page_size

    if not rows:
        return pd.DataFrame(
            columns=[
                "id",
                "kode_id",
                "tanggal",
                "jenis",
                "kategori",
                "sub_item",
                "nominal",
                "pencatat",
                "catatan",
                "bukti_url",
                "created_at",
            ]
        )

    df = pd.DataFrame(rows)
    for col in ("kode_id", "sub_item", "catatan", "bukti_url", "pencatat", "kategori", "jenis"):
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str)

    df["nominal"] = pd.to_numeric(df["nominal"], errors="coerce").fillna(0.0)
    df["dt"] = pd.to_datetime(df["tanggal"], errors="coerce")
    # Normalkan tanggal ke format YYYY-MM-DD agar filter harian akurat
    df["tanggal"] = df["dt"].dt.strftime("%Y-%m-%d").fillna(df["tanggal"].astype(str))
    df["tahun"] = df["dt"].dt.year
    df["bulan"] = df["dt"].dt.to_period("M").astype(str)
    return df


def filter_periode(
    df: pd.DataFrame, mode_waktu: str, ref_date: date
) -> pd.DataFrame:
    if df.empty:
        return df
    if mode_waktu == "Harian":
        return df[df["tanggal"] == ref_date.isoformat()]
    if mode_waktu == "Bulanan":
        target_bln = f"{ref_date.year:04d}-{ref_date.month:02d}"
        return df[df["bulan"] == target_bln]
    if mode_waktu == "Tahunan":
        return df[df["tahun"] == ref_date.year]
    return df


def hitung_saldo_berjalan(
    df_all: pd.DataFrame, saldo_awal: float
) -> pd.DataFrame:
    if df_all.empty:
        return df_all
    df_chron = df_all.sort_values(["tanggal", "id"], ascending=[True, True]).copy()
    delta = df_chron.apply(
        lambda r: r["nominal"] if r["jenis"] == "Pemasukan" else -r["nominal"],
        axis=1,
    )
    df_chron["saldo_setelah"] = saldo_awal + delta.cumsum()
    return df_chron.sort_values(["tanggal", "id"], ascending=[False, False])


def format_rp(nilai: float) -> str:
    neg = "-" if nilai < 0 else ""
    return f"{neg}Rp {abs(nilai):,.0f}".replace(",", ".")


def buat_excel(
    df_filtered: pd.DataFrame,
    saldo_awal: float,
    saldo_total_terkini: float,
    mode_waktu: str = "Periode",
    ref_date: date | None = None,
) -> bytes:
    output = BytesIO()
    tgl_label = ref_date.strftime("%d %B %Y") if ref_date else "-"

    font_judul = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, italic=True, color="333333")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10, bold=False, color="111111")
    font_total = Font(name="Calibri", size=10, bold=True, color="111111")

    fill_judul = PatternFill("solid", fgColor="1F4E78")
    fill_hdr = PatternFill("solid", fgColor="2C3E50")
    fill_zebra = PatternFill("solid", fgColor="F5F8FB")
    fill_total = PatternFill("solid", fgColor="E2EBF3")

    thin = Side(border_style="thin", color="CCCCCC")
    med_top = Side(border_style="thin", color="2C3E50")
    double_bot = Side(border_style="double", color="1F4E78")

    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(left=thin, right=thin, top=med_top, bottom=double_bot)

    fmt_rp = '"Rp "#,##0;-"Rp "#,##0;"Rp "0'

    def auto_fit(ws, min_w=12, max_w=42, start_row=4):
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row_idx in range(start_row, ws.max_row + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is None:
                    continue
                txt = (
                    f"Rp {val:,.0f}"
                    if isinstance(val, (int, float))
                    else str(val)
                )
                for line in txt.splitlines():
                    if len(line) > max_len:
                        max_len = len(line)
            ws.column_dimensions[col_letter].width = max(
                min_w, min(max_len + 4, max_w)
            )

    def tulis_sheet_tabel(
        ws,
        judul_sheet: str,
        headers: list[str],
        rows_data: list[list],
        rp_cols: set[int],
        center_cols: set[int] | None = None,
        total_row: list | None = None,
    ):
        center_cols = center_cols or set()
        n_cols = len(headers)

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        c_title = ws.cell(row=1, column=1, value=judul_sheet)
        c_title.font = font_judul
        c_title.fill = fill_judul
        c_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 26

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
        c_sub = ws.cell(
            row=2,
            column=1,
            value=(
                f"Periode: {mode_waktu} ({tgl_label})  |  Dicetak:"
                f" {now_wib().strftime('%d/%m/%Y %H:%M')}"
            ),
        )
        c_sub.font = font_sub
        c_sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 18

        hdr_row = 4
        ws.row_dimensions[hdr_row].height = 22
        for idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=hdr_row, column=idx, value=h_text)
            cell.font = font_hdr
            cell.fill = fill_hdr
            cell.border = border_cell
            cell.alignment = Alignment(
                horizontal=(
                    "center" if idx in center_cols or idx in rp_cols else "left"
                ),
                vertical="center",
                wrap_text=True,
            )

        curr_row = hdr_row + 1
        if not rows_data:
            ws.merge_cells(
                start_row=curr_row,
                start_column=1,
                end_row=curr_row,
                end_column=n_cols,
            )
            empty_cell = ws.cell(
                row=curr_row, column=1, value="Tidak ada data pada periode ini."
            )
            empty_cell.font = font_sub
            empty_cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[curr_row].height = 20
            curr_row += 1
        else:
            for r_i, r_vals in enumerate(rows_data):
                ws.row_dimensions[curr_row].height = 20
                row_fill = fill_zebra if r_i % 2 == 1 else PatternFill(fill_type=None)
                for c_i, val in enumerate(r_vals, start=1):
                    cell = ws.cell(row=curr_row, column=c_i, value=val)
                    cell.font = font_data
                    cell.border = border_cell
                    if r_i % 2 == 1:
                        cell.fill = row_fill
                    if c_i in rp_cols:
                        cell.number_format = fmt_rp
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif c_i in center_cols:
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        cell.alignment = Alignment(
                            horizontal="left", vertical="center", wrap_text=True
                        )
                curr_row += 1

        if total_row is not None:
            ws.row_dimensions[curr_row].height = 22
            for c_i, val in enumerate(total_row, start=1):
                cell = ws.cell(row=curr_row, column=c_i, value=val)
                cell.font = font_total
                cell.fill = fill_total
                cell.border = border_total
                if c_i in rp_cols:
                    cell.number_format = fmt_rp
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_i in center_cols:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        ws.freeze_panes = f"A{hdr_row + 1}"
        auto_fit(ws, start_row=hdr_row)

    total_masuk_p = (
        float(df_filtered[df_filtered["jenis"] == "Pemasukan"]["nominal"].sum())
        if not df_filtered.empty
        else 0.0
    )
    total_keluar_p = (
        float(df_filtered[df_filtered["jenis"] == "Pengeluaran"]["nominal"].sum())
        if not df_filtered.empty
        else 0.0
    )
    selisih_p = total_masuk_p - total_keluar_p

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        wb = writer.book

        ws_ringkas = wb.create_sheet(title="Ringkasan")
        ringkas_rows = [
            ["Saldo Awal / Dasar", float(saldo_awal)],
            ["Total Pemasukan (Periode)", total_masuk_p],
            ["Total Pengeluaran (Periode)", total_keluar_p],
            ["Selisih Periode (Masuk - Keluar)", selisih_p],
        ]
        tulis_sheet_tabel(
            ws_ringkas,
            "RINGKASAN KEUANGAN DaVa Family",
            ["Keterangan", "Nominal"],
            ringkas_rows,
            rp_cols={2},
            total_row=["Saldo Terkini (Seluruh Data)", float(saldo_total_terkini)],
        )

        ws_riwayat = wb.create_sheet(title="Riwayat_Periode")
        riwayat_rows = []
        if not df_filtered.empty:
            for _, r in df_filtered.iterrows():
                kode_tampil = (
                    str(r["kode_id"])
                    if str(r.get("kode_id", "")).strip()
                    else str(r["id"])
                )
                riwayat_rows.append([
                    kode_tampil,
                    str(r["tanggal"]),
                    str(r["jenis"]),
                    str(r["kategori"]),
                    str(r["sub_item"]),
                    float(r["nominal"]),
                    str(r["pencatat"]),
                    str(r["catatan"]),
                    str(r.get("bukti_url", "")),
                ])
        tulis_sheet_tabel(
            ws_riwayat,
            "RIWAYAT TRANSAKSI PERIODE",
            [
                "ID",
                "Tanggal",
                "Jenis",
                "Kategori",
                "Sub-Item",
                "Nominal",
                "Pencatat",
                "Catatan Detail",
                "Link Bukti Foto",
            ],
            riwayat_rows,
            rp_cols={6},
            center_cols={1, 2, 3},
            total_row=[
                "",
                "",
                "",
                "",
                "Selisih Bersih",
                selisih_p,
                "",
                "",
                "",
            ],
        )

        ws_rekap = wb.create_sheet(title="Rekap_Kategori")
        rekap_rows = []
        if not df_filtered.empty:
            grp_kat = (
                df_filtered.groupby(
                    ["jenis", "kategori", "sub_item"], as_index=False
                )["nominal"]
                .sum()
                .sort_values(["jenis", "nominal"], ascending=[True, False])
            )
            for _, r in grp_kat.iterrows():
                rekap_rows.append([
                    str(r["jenis"]),
                    str(r["kategori"]),
                    str(r["sub_item"]),
                    float(r["nominal"]),
                ])
        tulis_sheet_tabel(
            ws_rekap,
            "REKAPITULASI PER KATEGORI & SUB-ITEM",
            ["Jenis", "Kategori", "Sub-Item", "Total Nominal"],
            rekap_rows,
            rp_cols={4},
            center_cols={1},
            total_row=["", "", "Selisih Bersih (Masuk - Keluar)", selisih_p],
        )

        ws_orang = wb.create_sheet(title="Rekap_Pencatat")
        orang_rows = []
        if not df_filtered.empty:
            grp_org = (
                df_filtered.groupby(["pencatat", "jenis"], as_index=False)[
                    "nominal"
                ]
                .sum()
                .sort_values(["jenis", "nominal"], ascending=[True, False])
            )
            for _, r in grp_org.iterrows():
                orang_rows.append([
                    str(r["pencatat"]),
                    str(r["jenis"]),
                    float(r["nominal"]),
                ])
        tulis_sheet_tabel(
            ws_orang,
            "REKAPITULASI PER PENCATAT",
            ["Pencatat", "Jenis", "Total Nominal"],
            orang_rows,
            rp_cols={3},
            center_cols={2},
            total_row=["", "Selisih Bersih (Masuk - Keluar)", selisih_p],
        )

        if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
            wb.remove(wb["Sheet"])

    return output.getvalue()


def buat_pdf(
    df_filtered: pd.DataFrame,
    mode_waktu: str,
    ref_date: date,
    saldo_awal: float,
    saldo_total_terkini: float,
) -> bytes:
    def esc(val) -> str:
        return html.escape(str(val if val is not None else ""))

    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=14 * mm,
        rightMargin=14 * mm,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
    )
    styles = getSampleStyleSheet()
    style_title = ParagraphStyle(
        "JudulLaporan",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=14,
        spaceAfter=4,
    )
    style_sub = ParagraphStyle(
        "SubLaporan",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9,
        textColor=colors.HexColor("#444444"),
        spaceAfter=10,
    )
    style_cell = ParagraphStyle(
        "SelTabel", parent=styles["Normal"], fontName="Helvetica", fontSize=8
    )
    style_hdr = ParagraphStyle(
        "HeaderTabel",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=8,
        textColor=colors.white,
    )

    total_masuk = (
        float(df_filtered[df_filtered["jenis"] == "Pemasukan"]["nominal"].sum())
        if not df_filtered.empty
        else 0.0
    )
    total_keluar = (
        float(df_filtered[df_filtered["jenis"] == "Pengeluaran"]["nominal"].sum())
        if not df_filtered.empty
        else 0.0
    )

    elemen = [
        Paragraph("LAPORAN KEUANGAN DaVa Family", style_title),
        Paragraph(
            f"Periode: {esc(mode_waktu)} ({esc(ref_date.strftime('%d %B %Y'))})"
            f" | Dicetak: {esc(now_wib().strftime('%d/%m/%Y %H:%M'))}",
            style_sub,
        ),
    ]

    tabel_ringkas = Table(
        [
            [
                Paragraph("Saldo Awal", style_hdr),
                Paragraph("Pemasukan Periode", style_hdr),
                Paragraph("Pengeluaran Periode", style_hdr),
                Paragraph("Saldo Terkini Total", style_hdr),
            ],
            [
                Paragraph(esc(format_rp(saldo_awal)), style_cell),
                Paragraph(esc(format_rp(total_masuk)), style_cell),
                Paragraph(esc(format_rp(total_keluar)), style_cell),
                Paragraph(esc(format_rp(saldo_total_terkini)), style_cell),
            ],
        ],
        colWidths=[45 * mm, 45 * mm, 45 * mm, 47 * mm],
    )
    tabel_ringkas.setStyle(
        TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
            ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F2F6FA")),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("PADDING", (0, 0), (-1, -1), 5),
        ])
    )
    elemen.extend([tabel_ringkas, Spacer(1, 10)])

    data_rows = [[
        Paragraph("Tanggal", style_hdr),
        Paragraph("Jenis", style_hdr),
        Paragraph("Kategori & Sub-Item", style_hdr),
        Paragraph("Nominal", style_hdr),
        Paragraph("Pencatat", style_hdr),
        Paragraph("Catatan Detail", style_hdr),
    ]]

    if df_filtered.empty:
        data_rows.append([
            Paragraph("-", style_cell),
            Paragraph("-", style_cell),
            Paragraph("Tidak ada transaksi", style_cell),
            Paragraph("Rp 0", style_cell),
            Paragraph("-", style_cell),
            Paragraph("-", style_cell),
        ])
    else:
        for _, r in df_filtered.iterrows():
            kat_gabung = (
                f"{r['kategori']} ({r['sub_item']})"
                if r["sub_item"]
                else r["kategori"]
            )
            catatan_pdf = str(r["catatan"])
            if r.get("bukti_url"):
                catatan_pdf = (
                    f"{catatan_pdf} [Ada Bukti Foto]".strip()
                    if catatan_pdf
                    else "[Ada Bukti Foto]"
                )
            data_rows.append([
                Paragraph(esc(r["tanggal"]), style_cell),
                Paragraph(esc(r["jenis"]), style_cell),
                Paragraph(esc(kat_gabung), style_cell),
                Paragraph(esc(format_rp(float(r["nominal"]))), style_cell),
                Paragraph(esc(r["pencatat"]), style_cell),
                Paragraph(esc(catatan_pdf), style_cell),
            ])

    tabel_tx = Table(
        data_rows,
        colWidths=[22 * mm, 22 * mm, 44 * mm, 28 * mm, 22 * mm, 44 * mm],
        repeatRows=1,
    )
    tabel_tx.setStyle(
        TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2C3E50")),
            (
                "ROWBACKGROUNDS",
                (0, 1),
                (-1, -1),
                [colors.white, colors.HexColor("#F9F9F9")],
            ),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("PADDING", (0, 0), (-1, -1), 4),
        ])
    )
    elemen.append(tabel_tx)

    doc.build(elemen)
    return buf.getvalue()


icon_path = Path(__file__).parent / "icon.png"
page_icon_val = str(icon_path) if icon_path.exists() else "💰"

st.set_page_config(
    page_title="MONITORING KEUANGAN DaVa Family V 1.0.0",
    page_icon=page_icon_val,
    layout="wide",
)

# Sembunyikan tombol Share/GitHub/Fork di pojok kanan atas tanpa menghilangkan tombol buka sidebar (>)
st.markdown(
    """
    <style>
        [data-testid="stToolbarActions"],
        [data-testid="stHeaderActionElements"],
        .stAppDeployButton,
        #MainMenu {
            display: none !important;
        }
        [data-testid="stSidebarCollapsedControl"] {
            display: flex !important;
            visibility: visible !important;
        }
        .preview-rp-box {
            margin-top: 4px;
            padding: 6px 10px;
            border-radius: 6px;
            background-color: rgba(31, 78, 120, 0.14);
            border-left: 3px solid #4ea8de;
            font-size: 0.92rem;
            font-weight: 600;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

try:
    sb = get_supabase()
except Exception as e:
    st.error(
        f"Gagal membaca konfigurasi Supabase dari .streamlit/secrets.toml: {e}"
    )
    st.stop()

st.title("💰 MONITORING KEUANGAN DaVa Family V 1.0.0")

# Tampilkan notifikasi sukses/peringatan yang tersimpan sebelum rerun
if flash_ok := st.session_state.pop("flash_success", None):
    st.success(flash_ok)
if flash_warn := st.session_state.pop("flash_warning", None):
    st.warning(flash_warn)

try:
    df_all = load_data(sb)
    saldo_awal_db = get_saldo_awal(sb)
except Exception as e:
    st.error(
        "Gagal terhubung ke database Supabase. Cek URL/Key di secrets.toml dan"
        f" pastikan tabel sudah dibuat: {e}"
    )
    st.stop()

total_masuk_all = (
    float(df_all[df_all["jenis"] == "Pemasukan"]["nominal"].sum())
    if not df_all.empty
    else 0.0
)
total_keluar_all = (
    float(df_all[df_all["jenis"] == "Pengeluaran"]["nominal"].sum())
    if not df_all.empty
    else 0.0
)
saldo_terkini_total = saldo_awal_db + total_masuk_all - total_keluar_all

if "saldo_terbuka" not in st.session_state:
    st.session_state.saldo_terbuka = False
if "hapus_riwayat_terbuka" not in st.session_state:
    st.session_state.hapus_riwayat_terbuka = False

# Reset widget input sebelum widget dirender agar tidak terkena error mutasi state
if st.session_state.pop("reset_nominal_flag", False) or (
    "widget_nominal_rp" not in st.session_state
):
    st.session_state.widget_nominal_rp = ""

if st.session_state.pop("init_saldo_flag", False) or (
    "widget_saldo_rp" not in st.session_state
):
    st.session_state.widget_saldo_rp = format_ribuan_ketik(str(int(saldo_awal_db)))


def on_nominal_change():
    st.session_state.widget_nominal_rp = format_ribuan_ketik(
        st.session_state.get("widget_nominal_rp", "")
    )


def on_saldo_change():
    st.session_state.widget_saldo_rp = format_ribuan_ketik(
        st.session_state.get("widget_saldo_rp", "")
    )


# --- Sidebar: Saldo Awal Terkunci PIN & Pengaturan Pencatat Baru ---
st.sidebar.header("Saldo & Pengaturan")
st.sidebar.metric("Saldo Awal Tersimpan", format_rp(saldo_awal_db))
st.sidebar.metric("Saldo Terkini (Total)", format_rp(saldo_terkini_total))

if not st.session_state.saldo_terbuka:
    with st.sidebar.expander("Buka Kunci Ubah Saldo Awal"):
        pin_input = st.text_input(
            "Masukkan PIN", type="password", key="input_pin_saldo"
        )
        if st.button("Buka Kunci Saldo"):
            if pin_input == get_pin_saldo_awal():
                st.session_state.saldo_terbuka = True
                st.session_state.init_saldo_flag = True
                st.rerun()
            else:
                st.error("PIN salah.")
else:
    st.sidebar.success("Kunci edit saldo awal terbuka.")
    st.sidebar.text_input(
        "Saldo Awal / Saldo Dasar (Rp)",
        key="widget_saldo_rp",
        on_change=on_saldo_change,
        placeholder="Contoh: 9.000.000",
    )
    saldo_input_baru = parse_nominal_ketik(
        st.session_state.get("widget_saldo_rp", "")
    )
    st.sidebar.markdown(
        f'<div class="preview-rp-box">Saldo Awal: {format_rp(saldo_input_baru)}</div>',
        unsafe_allow_html=True,
    )
    col_s1, col_s2 = st.sidebar.columns(2)
    with col_s1:
        if st.button("Update Saldo"):
            set_saldo_awal(sb, saldo_input_baru)
            st.session_state.saldo_terbuka = False
            st.session_state.flash_success = (
                f"Saldo awal diperbarui menjadi {format_rp(saldo_input_baru)} di Cloud!"
            )
            st.rerun()
    with col_s2:
        if st.button("Kunci Lagi"):
            st.session_state.saldo_terbuka = False
            st.rerun()

st.sidebar.divider()
pencatat_baru = st.sidebar.text_input(
    "Tambah nama pencatat baru", placeholder="Contoh: Kakak / Adik"
)

# --- Bilah Ringkasan & Filter Utama (Langsung Terlihat di HP maupun Laptop) ---
daftar_pencatat = sorted(
    set(
        ANGGOTA_DEFAULT
        + (
            [p for p in df_all["pencatat"].dropna().unique().tolist() if str(p).strip()]
            if not df_all.empty
            else []
        )
    )
)

with st.container(border=True):
    f1, f2, f3, f4 = st.columns([1.2, 1.1, 1.1, 1.2])
    with f1:
        st.metric("Saldo Terkini (Total)", format_rp(saldo_terkini_total))
    with f2:
        mode_waktu = st.selectbox(
            "Rentang Waktu", ["Harian", "Bulanan", "Tahunan", "Semua"]
        )
    with f3:
        ref_date = st.date_input("Tanggal Acuan", value=today_wib())
    with f4:
        pencatat_aktif = st.selectbox("Siapa yang Mencatat?", daftar_pencatat)

    if pencatat_baru.strip():
        pencatat_aktif = pencatat_baru.strip()

df_periode = filter_periode(df_all, mode_waktu, ref_date)

# --- Menu Utama ---
menu = st.radio(
    "Menu",
    [
        "1. Catat Baru",
        "2. Dasbor & Grafik",
        "3. Riwayat",
        "4. Rekapan & Export",
    ],
    horizontal=True,
)

# ================= 1. CATAT BARU =================
if menu == "1. Catat Baru":
    st.subheader("Catat Pemasukan / Pengeluaran Baru")

    col_pre1, col_pre2, col_pre3 = st.columns(3)
    with col_pre1:
        jenis_input = st.selectbox("Jenis", ["Pengeluaran", "Pemasukan"])
    with col_pre2:
        kategori_input = st.selectbox("Kategori", KATEGORI_LIST)
    with col_pre3:
        if kategori_input == "Tagihan":
            sub_pilihan = st.selectbox("Jenis Tagihan", SUB_TAGIHAN)
            sub_item_input = (
                st.text_input(
                    "Detail Tagihan Lainnya", placeholder="Contoh: PDAM / BPJS"
                )
                if sub_pilihan == "Tagihan Lainnya"
                else sub_pilihan
            )
        else:
            sub_item_input = st.text_input(
                "Sub-Item / Rincian Singkat (Opsional)",
                placeholder="Contoh: Beras 5kg / Solar / SPP",
            )

    col1, col2 = st.columns(2)
    with col1:
        tgl_input = st.date_input("Tanggal", value=ref_date)
        st.text_input(
            "Nominal (Rp)",
            key="widget_nominal_rp",
            on_change=on_nominal_change,
            placeholder="Contoh: 9.000.000",
            help=(
                "Ketik angka (misal 9000000) lalu tekan Enter / tap di luar kotak"
                " agar otomatis tampil titik ribuan: 9.000.000."
            ),
        )
        nominal_input = parse_nominal_ketik(
            st.session_state.get("widget_nominal_rp", "")
        )
        st.markdown(
            f'<div class="preview-rp-box">Nominal: {format_rp(nominal_input)}</div>',
            unsafe_allow_html=True,
        )
    with col2:
        pencatat_input = st.text_input("Dicatat oleh", value=pencatat_aktif)
        catatan_input = st.text_area(
            "Catatan Detail",
            height=80,
            placeholder=(
                "Tulis rincian item, toko/tempat, atau keperluan secara detail..."
            ),
        )

    bukti_file = st.file_uploader(
        "Upload Foto Bukti Transaksi (Opsional — Nota / Struk / Barang)",
        type=["jpg", "jpeg", "png", "webp"],
        help=(
            "Pilih foto dari galeri/kamera HP atau file gambar di laptop agar bisa"
            " dicek kembali."
        ),
    )
    if bukti_file is not None:
        st.image(
            bukti_file,
            caption="Pratinjau Foto Bukti Transaksi",
            use_container_width=True,
        )

    if st.button("Simpan Transaksi", type="primary"):
        if nominal_input <= 0:
            st.error("Nominal harus lebih dari 0.")
        elif not pencatat_input.strip():
            st.error("Nama pencatat tidak boleh kosong.")
        else:
            url_bukti = ""
            terhapus_otomatis = 0
            if bukti_file is not None:
                try:
                    with st.spinner("Menyiapkan ruang & mengunggah foto bukti..."):
                        url_bukti, terhapus_otomatis = upload_bukti_foto(
                            sb, bukti_file, tgl_input, df_all=df_all
                        )
                except Exception as e:
                    st.error(
                        "Gagal mengunggah foto bukti. Pastikan bucket"
                        f" '{BUCKET_BUKTI}' sudah dibuat di Supabase Storage: {e}"
                    )
                    st.stop()

            kode_terpakai = (
                set(df_all["kode_id"].astype(str).str.upper().tolist())
                if not df_all.empty
                else set()
            )
            kode_baru = generate_kode_id(kode_terpakai)

            tambah_transaksi(
                sb,
                kode_baru,
                tgl_input,
                jenis_input,
                kategori_input,
                sub_item_input,
                nominal_input,
                pencatat_input,
                catatan_input,
                bukti_url=url_bukti,
            )
            st.session_state.reset_nominal_flag = True
            perubahan = (
                f"+{format_rp(nominal_input)}"
                if jenis_input == "Pemasukan"
                else f"-{format_rp(nominal_input)}"
            )
            info_bersih = (
                f" ({terhapus_otomatis} foto terlama digantikan otomatis di balik"
                " layar)"
                if terhapus_otomatis > 0
                else ""
            )
            st.session_state.flash_success = (
                f"Tersimpan ke Cloud [ID: {kode_baru}] ({perubahan}) —"
                f" {kategori_input}"
                f" {f'[{sub_item_input}]' if sub_item_input else ''} oleh"
                f" {pencatat_input}.{info_bersih}"
            )
            st.rerun()

# ================= 2. DASBOR & GRAFIK =================
elif menu == "2. Dasbor & Grafik":
    st.subheader(
        f"Dasbor Keuangan — {mode_waktu} ({ref_date.strftime('%d %B %Y')})"
    )

    masuk_periode = (
        float(df_periode[df_periode["jenis"] == "Pemasukan"]["nominal"].sum())
        if not df_periode.empty
        else 0.0
    )
    keluar_periode = (
        float(df_periode[df_periode["jenis"] == "Pengeluaran"]["nominal"].sum())
        if not df_periode.empty
        else 0.0
    )
    selisih_periode = masuk_periode - keluar_periode

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Saldo Terkini (Total)", format_rp(saldo_terkini_total))
    k2.metric("Pemasukan Periode", format_rp(masuk_periode))
    k3.metric("Pengeluaran Periode", format_rp(keluar_periode))
    k4.metric("Selisih Periode", format_rp(selisih_periode))

    df_keluar = (
        df_periode[df_periode["jenis"] == "Pengeluaran"]
        if not df_periode.empty
        else pd.DataFrame()
    )

    st.markdown("### Grafik Pengeluaran Terbesar (Apa & Siapa)")
    if df_keluar.empty:
        st.info("Belum ada data pengeluaran pada rentang waktu yang dipilih.")
    else:
        g1, g2 = st.columns(2)
        with g1:
            by_kat = (
                df_keluar.groupby("kategori", as_index=False)["nominal"]
                .sum()
                .sort_values("nominal", ascending=False)
            )
            fig_kat = px.bar(
                by_kat,
                x="kategori",
                y="nominal",
                title="Pengeluaran Terbesar per Kategori",
                text_auto=".2s",
            )
            fig_kat.update_layout(
                xaxis_title="", yaxis_title="Nominal (Rp)", xaxis_tickangle=-25
            )
            st.plotly_chart(fig_kat, use_container_width=True)

        with g2:
            by_orang = (
                df_keluar.groupby("pencatat", as_index=False)["nominal"]
                .sum()
                .sort_values("nominal", ascending=False)
            )
            fig_orang = px.pie(
                by_orang,
                names="pencatat",
                values="nominal",
                title="Porsi Pengeluaran per Pencatat",
                hole=0.4,
            )
            st.plotly_chart(fig_orang, use_container_width=True)

        st.markdown("### Rincian Item & Sub-Item Pengeluaran")
        rekap_item = (
            df_keluar.groupby(["kategori", "sub_item", "pencatat"], as_index=False)
            .agg(total_rp=("nominal", "sum"), frekuensi=("id", "count"))
            .sort_values("total_rp", ascending=False)
        )
        st.dataframe(rekap_item, use_container_width=True, hide_index=True)

# ================= 3. RIWAYAT =================
elif menu == "3. Riwayat":
    st.subheader("Riwayat Transaksi & Pergerakan Saldo")
    df_with_saldo = hitung_saldo_berjalan(df_all, saldo_awal_db)
    df_view_base = filter_periode(df_with_saldo, mode_waktu, ref_date)

    if df_view_base.empty:
        st.info("Tidak ada transaksi pada periode ini.")
    else:
        c_f1, c_f2, c_f3 = st.columns(3)
        with c_f1:
            opsi_orang = sorted(df_view_base["pencatat"].unique())
            filter_orang = st.multiselect(
                "Filter Pencatat", opsi_orang, default=opsi_orang
            )
        with c_f2:
            filter_jenis = st.multiselect(
                "Filter Jenis",
                ["Pemasukan", "Pengeluaran"],
                default=["Pemasukan", "Pengeluaran"],
            )
        with c_f3:
            opsi_kat = sorted(df_view_base["kategori"].unique())
            filter_kat = st.multiselect(
                "Filter Kategori", opsi_kat, default=opsi_kat
            )

        df_view = df_view_base[
            df_view_base["pencatat"].isin(filter_orang)
            & df_view_base["jenis"].isin(filter_jenis)
            & df_view_base["kategori"].isin(filter_kat)
        ][[
            "id",
            "kode_id",
            "tanggal",
            "jenis",
            "kategori",
            "sub_item",
            "nominal",
            "saldo_setelah",
            "pencatat",
            "catatan",
            "bukti_url",
        ]].copy()

        df_view["id_tampil"] = df_view.apply(
            lambda r: (
                str(r["kode_id"]).strip()
                if str(r.get("kode_id", "")).strip()
                else str(r["id"])
            ),
            axis=1,
        )
        df_view["nominal_fmt"] = df_view["nominal"].apply(format_rp)
        df_view["saldo_setelah_fmt"] = df_view["saldo_setelah"].apply(format_rp)
        df_view["bukti_status"] = df_view["bukti_url"].apply(
            lambda u: "Ada Foto" if str(u).strip() else "-"
        )

        st.dataframe(
            df_view[[
                "id_tampil",
                "tanggal",
                "jenis",
                "kategori",
                "sub_item",
                "nominal_fmt",
                "saldo_setelah_fmt",
                "pencatat",
                "catatan",
                "bukti_status",
            ]].rename(
                columns={
                    "id_tampil": "id",
                    "nominal_fmt": "nominal",
                    "saldo_setelah_fmt": "saldo_setelah",
                    "bukti_status": "bukti_foto",
                }
            ),
            use_container_width=True,
            hide_index=True,
        )

        df_ada_bukti = df_view[df_view["bukti_url"].str.strip() != ""]
        with st.expander(
            f"Lihat Foto Bukti Transaksi ({len(df_ada_bukti)} transaksi berfoto)"
        ):
            if df_ada_bukti.empty:
                st.info(
                    "Belum ada foto bukti transaksi pada data riwayat yang tampil."
                )
            else:
                opsi_bukti = {
                    f"[{r['id_tampil']}] — {r['tanggal']} | {r['kategori']}"
                    f" ({format_rp(float(r['nominal']))}) oleh {r['pencatat']}": str(
                        r["bukti_url"]
                    )
                    for _, r in df_ada_bukti.iterrows()
                }
                pilihan_label = st.selectbox(
                    "Pilih Transaksi untuk Cek Bukti", list(opsi_bukti.keys())
                )
                url_terpilih = opsi_bukti[pilihan_label]
                st.image(
                    url_terpilih, caption=pilihan_label, use_container_width=True
                )
                st.link_button("Buka Foto Ukuran Penuh", url=url_terpilih)

    with st.expander("Hapus Riwayat Transaksi (Terkunci Kode)"):
        if not st.session_state.hapus_riwayat_terbuka:
            kode_hapus = st.text_input(
                "Masukkan Kode Akses Hapus", type="password", key="input_kode_hapus"
            )
            if st.button("Buka Menu Hapus Riwayat"):
                if kode_hapus == get_kode_hapus_riwayat():
                    st.session_state.hapus_riwayat_terbuka = True
                    st.rerun()
                else:
                    st.error("Kode akses salah.")
        else:
            st.success("Menu hapus riwayat terbuka.")
            kode_id_hapus = st.text_input(
                "Masukkan ID 3 huruf transaksi yang ingin dihapus",
                placeholder="Contoh: KXM",
            )
            col_h1, col_h2 = st.columns(2)
            with col_h1:
                if st.button("Hapus ID Tersebut"):
                    if not kode_id_hapus.strip():
                        st.error("Masukkan kode ID terlebih dahulu.")
                    else:
                        berhasil = hapus_transaksi_by_kode(sb, kode_id_hapus)
                        if berhasil:
                            st.session_state.hapus_riwayat_terbuka = False
                            st.session_state.flash_success = (
                                f"Transaksi ID {kode_id_hapus.strip().upper()}"
                                " (beserta fotonya jika ada) dihapus dari Cloud."
                            )
                            st.rerun()
                        else:
                            st.error(
                                f"Transaksi dengan ID"
                                f" '{kode_id_hapus.strip().upper()}' tidak ditemukan."
                            )
            with col_h2:
                if st.button("Kunci Menu Hapus"):
                    st.session_state.hapus_riwayat_terbuka = False
                    st.rerun()

            st.divider()
            st.warning(
                "Menghapus semua riwayat akan mengosongkan seluruh data transaksi"
                " beserta foto bukti di Cloud."
            )
            yakin_hapus_semua = st.checkbox(
                "Saya yakin ingin menghapus SEMUA riwayat transaksi"
            )
            if st.button("Hapus Semua Riwayat", type="primary"):
                if not yakin_hapus_semua:
                    st.error("Centang dulu kotak konfirmasi di atas.")
                else:
                    hapus_semua_transaksi(sb, df_all)
                    st.session_state.hapus_riwayat_terbuka = False
                    st.session_state.flash_success = (
                        "Semua riwayat transaksi & foto bukti berhasil dihapus dari Cloud."
                    )
                    st.rerun()

# ================= 4. REKAPAN & EXPORT =================
elif menu == "4. Rekapan & Export":
    st.subheader("Rekapan & Export ke Excel / PDF")
    if df_periode.empty:
        st.info("Belum ada data untuk direkap pada periode ini.")
    else:
        col_r1, col_r2 = st.columns(2)
        with col_r1:
            st.markdown("**Rekap per Kategori & Sub-Item**")
            r_kat = (
                df_periode.groupby(
                    ["jenis", "kategori", "sub_item"], as_index=False
                )["nominal"]
                .sum()
                .sort_values("nominal", ascending=False)
            )
            st.dataframe(r_kat, use_container_width=True, hide_index=True)
        with col_r2:
            st.markdown("**Rekap per Pencatat**")
            r_org = (
                df_periode.groupby(["pencatat", "jenis"], as_index=False)[
                    "nominal"
                ]
                .sum()
                .sort_values("nominal", ascending=False)
            )
            st.dataframe(r_org, use_container_width=True, hide_index=True)

    col_ex1, col_ex2 = st.columns(2)
    with col_ex1:
        excel_bytes = buat_excel(
            df_periode,
            saldo_awal_db,
            saldo_terkini_total,
            mode_waktu=mode_waktu,
            ref_date=ref_date,
        )
        st.download_button(
            label="📥 Download Rekapan Excel (.xlsx)",
            data=excel_bytes,
            file_name=(
                f"rekapan_keuangan_{mode_waktu.lower()}_{ref_date.isoformat()}.xlsx"
            ),
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            type="primary",
            use_container_width=True,
        )
    with col_ex2:
        pdf_bytes = buat_pdf(
            df_periode, mode_waktu, ref_date, saldo_awal_db, saldo_terkini_total
        )
        st.download_button(
            label="📄 Download Laporan PDF (.pdf)",
            data=pdf_bytes,
            file_name=(
                f"laporan_keuangan_{mode_waktu.lower()}_{ref_date.isoformat()}.pdf"
            ),
            mime="application/pdf",
            use_container_width=True,
        )
