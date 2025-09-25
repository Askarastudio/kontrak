# kontrak/services/document_service.py
from __future__ import annotations

from pathlib import Path
from datetime import timedelta, date
from typing import Any, Iterable, Tuple

from django.conf import settings
from docxtpl import DocxTemplate

from ..models import (
    BAST as BASTModel,
    BAPenyelesaian as BAPModel,
    BABobot as BOPModel,
    BAPembayaran as BYRModel,
)

# ============ RUANG LINGKUP AI (dengan fallback aman) ============
def _fallback_ruang_lingkup(items: Iterable[Any], jenis: str) -> str:
    rows = []
    for i, it in enumerate(_iter_items(items), start=1):
        nama = (getattr(it, "uraian", None) or getattr(it, "nama", "") or "").strip()
        if not nama:
            continue
        rows.append(f"{i}. {nama}")
        if len(rows) >= 10:
            break
    judul = {"BARANG":"Barang","KONSTRUKSI":"Pekerjaan Konstruksi","JASA":"Jasa Lainnya"}.get((jenis or "").upper(), "Pekerjaan")
    return ("Ruang lingkup {judul} meliputi:\n" + "\n".join(rows)) if rows else f"Ruang lingkup {judul} sesuai spesifikasi teknis pada lampiran."

try:
    from .ai import generate_ruang_lingkup_ai as _ai_generate
    def ruang_lingkup_ai(items, jenis: str) -> str:
        try:
            return _ai_generate(items, jenis=jenis)
        except Exception:
            return _fallback_ruang_lingkup(items, jenis)
except Exception:
    def ruang_lingkup_ai(items, jenis: str) -> str:
        return _fallback_ruang_lingkup(items, jenis)


# =========================
# UTIL FORMAT & WAKTU
# =========================
BULAN_ID = ["","Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"]
HARI_ID  = ["Senin","Selasa","Rabu","Kamis","Jumat","Sabtu","Minggu"]
ROMAWI   = {1:"I",2:"II",3:"III",4:"IV",5:"V",6:"VI",7:"VII",8:"VIII",9:"IX",10:"X",11:"XI",12:"XII"}

def rupiah(n) -> str:
    try: n = int(n or 0)
    except Exception: n = 0
    return f"{n:,}".replace(",", ".")

def tanggal_indo(d: date | None) -> str:
    if not d: return ""
    return f"{d.day} {BULAN_ID[d.month]} {d.year}"

def nama_hari_id(d: date | None) -> str:
    return HARI_ID[d.weekday()] if d else ""

def bulan_romawi(d: date | None) -> str:
    return ROMAWI.get(d.month, "") if d else ""

# ---- Terbilang (ID) ----
_ANGKA = ["","Satu","Dua","Tiga","Empat","Lima","Enam","Tujuh","Delapan","Sembilan","Sepuluh","Sebelas"]
def _terbilang(n: int) -> str:
    n = int(n)
    if n < 12: return _ANGKA[n]
    if n < 20: return _terbilang(n-10) + " Belas"
    if n < 100: return _terbilang(n//10) + " Puluh" + (" " + _terbilang(n%10) if n%10 else "")
    if n < 200: return "Seratus" + (" " + _terbilang(n-100) if n>100 else "")
    if n < 1000: return _terbilang(n//100) + " Ratus" + (" " + _terbilang(n%100) if n%100 else "")
    if n < 2000: return "Seribu" + (" " + _terbilang(n-1000) if n>1000 else "")
    if n < 1_000_000: return _terbilang(n//1000) + " Ribu" + (" " + _terbilang(n%1000) if n%1000 else "")
    if n < 1_000_000_000: return _terbilang(n//1_000_000) + " Juta" + (" " + _terbilang(n%1_000_000) if n%1_000_000 else "")
    if n < 1_000_000_000_000: return _terbilang(n//1_000_000_000) + " Miliar" + (" " + _terbilang(n%1_000_000_000) if n%1_000_000_000 else "")
    return _terbilang(n//1_000_000_000_000) + " Triliun" + (" " + _terbilang(n%1_000_000_000_000) if n%1_000_000_000_000 else "")

def terbilang_angka(n) -> str:
    return _terbilang(int(n or 0)).strip()

def terbilang_uang(n) -> str:
    return (terbilang_angka(n) + " Rupiah").strip()

# 🔁 alias kompat nama lama
def terbilang(n) -> str:
    """alias lama → tulis angka (tanpa 'Rupiah')."""
    return terbilang_angka(n)

def hitung_tanggal_akhir(start_date, lama_hari: int):
    lama = int(lama_hari or 0)
    if not start_date:
        return None, 0
    if lama <= 1:
        end_date = start_date
        jml = 1
    else:
        end_date = start_date + timedelta(days=lama-1)
        jml = (end_date - start_date).days + 1
    return end_date, jml


# =========================
# LOKASI FILE
# =========================
def _tpl_dir() -> Path:
    return Path(settings.MEDIA_ROOT) / "templates_word"

def _out_dir() -> Path:
    d = Path(settings.MEDIA_ROOT) / "output"
    d.mkdir(parents=True, exist_ok=True)
    return d

def _ensure_docx(path: Path) -> Path:
    if not path.exists():
        raise FileNotFoundError(f"Template tidak ditemukan: {path}")
    if path.suffix.lower() != ".docx":
        raise ValueError(f"Template harus .docx (bukan {path.suffix}).")
    return path

def render_docx(template_path: Path | str, context: dict, out_path: Path | str) -> str:
    tpl_path = Path(template_path)
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    _ensure_docx(tpl_path)
    tpl = DocxTemplate(tpl_path)
    tpl.render(context)
    tpl.save(out_path)
    return str(out_path)

def render_to_output(tpl_path: Path | str, ctx: dict, filename: str) -> str:
    return render_docx(tpl_path, ctx, _out_dir() / filename)


# =========================
# TEMPLATE PICKERS
# =========================
def template_kontrak(jenis: str) -> Path:
    jenis = (jenis or "").upper()
    base = _tpl_dir()
    if jenis == "BARANG":
        p = base / "Surat_Perjanjian_Pengadaan_Barang.docx"
    elif jenis == "KONSTRUKSI":
        p = base / "Surat_Perjanjian_Pengadaan_Jasa_Konstruksi.docx"
    else:
        p = base / "Surat_Perjanjian_Jasa_Lainnya.docx"
    return _ensure_docx(p)

def template_bast_serah_terima() -> Path:   # STP
    return _ensure_docx(_tpl_dir() / "Tamplate_BAST.docx")

def template_bast() -> Path:  # alias lama
    return template_bast_serah_terima()

def template_ba_penyelesaian() -> Path:     # PHP
    return _ensure_docx(_tpl_dir() / "Tamplate_BA_Penyelesaian.docx")

def template_ba_bobot() -> Path:            # BOP
    return _ensure_docx(_tpl_dir() / "Template_BA_Bobot_Pekerjaan.docx")

def template_ba_pembayaran() -> Path:       # BYR
    return _ensure_docx(_tpl_dir() / "Tempalate_BA_Pembayaran.docx")


# =========================
# HELPERS CONTEXT
# =========================
def _kode_kegiatan(p):
    keg, sub = getattr(p, "kegiatan", None), getattr(p, "sub_kegiatan", None)
    return {
        "kegiatan": getattr(keg, "kode", "") or getattr(p, "kode_kegiatan", "") or "",
        "nama_kegiatan": getattr(keg, "nama", "") or "",
        "subkegiatan": getattr(sub, "kode", "") or getattr(p, "kode_subkegiatan", "") or "",
        "nama_subkegiatan": getattr(sub, "nama", "") or "",
        "ask": getattr(p, "ask_manual", "") or getattr(p, "ask", "") or "",
        "kode_rekening": getattr(p, "kode_rekening", "") or "",
        "nomor_ekatalog": getattr(p, "no_paket_ekatalog", "") or getattr(p, "no_paket_e_katalog", "") or "",
    }

def _ident_vendor(v):
    return {
        "nama_penyedia": getattr(v, "direktur", "") or "",
        "jabatan_penyedia": "Direktur",
        "perusahaan_penyedia": getattr(v, "nama_pt", "") or getattr(v, "nama", "") or "",
        "alamat_penyedia": getattr(v, "alamat", "") or "",
        "npwp_penyedia": getattr(v, "npwp", "") or "",
        "bank_penyedia": getattr(v, "bank", "") or "",
        "kode_rekening_penyedia": getattr(v, "norek", "") or "",
    }

def _iter_items(src) -> Iterable[Any]:
    if src is None:
        return []
    if hasattr(src, "all"):
        try:
            qs = src.all()
        except Exception:
            qs = src
        if hasattr(qs, "order_by"):
            try: return qs.order_by("id")
            except Exception: return qs
        return qs
    return src

def _build_rows_from_items(src) -> Tuple[list[dict], int]:
    rows, total_sum = [], 0
    for i, it in enumerate(_iter_items(src), start=1):
        qty = float(getattr(it, "qty", 0) or 0)
        harga_satuan = int(getattr(it, "harga_satuan", None) or getattr(it, "harga", 0) or 0)
        total = int(getattr(it, "total", 0) or round(qty * harga_satuan))
        total_sum += total
        rows.append({
            "no": i,
            "uraian": (getattr(it, "uraian", None) or getattr(it, "nama", "") or "").strip(),
            "spesifikasi": (getattr(it, "deskripsi", None) or getattr(it, "spesifikasi", "") or "").strip(),
            "volume": qty,
            "satuan": getattr(it, "sat", None) or getattr(it, "satuan", "") or "",
            "harga": rupiah(harga_satuan),
            "total": rupiah(total),
        })
    return rows, total_sum

def _kode_jenis_from_kontrak(kontrak) -> str:
    j = (getattr(kontrak, "jenis_kontrak", "") or "").upper().replace(" ", "")
    if j in ("KONSTRUKSI", "KON", "JK"):
        return "KON"
    if j in ("JASALAINNYA", "JASA", "JS", "JL"):
        return "JS"
    return "BR"

# =========================
# CONTEXT SURAT PERJANJIAN (3 jenis)
# =========================
def ctx_surat_perjanjian_jasa_lainnya(kontrak):
    p, v = kontrak.paket, kontrak.vendor
    t_end, jml_hari = hitung_tanggal_akhir(kontrak.tanggal, kontrak.masa_pelaksanaan_hari)
    rows, total_sum = _build_rows_from_items(kontrak.items)
    keg, sub = getattr(p, "kegiatan", None), getattr(p, "sub_kegiatan", None)
    kode_keg = getattr(keg, "kode", "") or getattr(p, "kode_kegiatan", "") or ""
    kode_sub = getattr(sub, "kode", "") or getattr(p, "kode_subkegiatan", "") or ""

    return {
        "paket_pekerjaan": getattr(p, "nama", "") or getattr(p, "nama_paket", ""),
        "nomor_paket": kontrak.nomor,
        "tanggal_paket": tanggal_indo(kontrak.tanggal),
        "surat_pesanan_ekatalog": getattr(p, "no_paket_ekatalog", "") or getattr(p, "no_paket_e_katalog", ""),

        "nama_penyedia": getattr(v, "direktur", "") or "",
        "perusahaan_penyedia": getattr(v, "nama_pt", "") or getattr(v, "nama", "") or "",
        "jabatan_penyedia": "Direktur",
        "alamat_penyedia": getattr(v, "alamat", "") or "",

        "no_akta_notaris": getattr(v, "akta_nomor", "") or "",
        "tgl_akta_notaris": tanggal_indo(getattr(v, "akta_tanggal", None)),
        "nama_notaris_penyedia": getattr(v, "akta_notaris", "") or "",

        "nilai_kontrak": rupiah(getattr(kontrak, "nilai_kontrak", None) or total_sum),
        "terbilang_nilai_kontrak": terbilang_uang(getattr(kontrak, "nilai_kontrak", None) or total_sum),

        "kode_kegiatan": kode_keg,
        "kode_subkegiatan": kode_sub,
        "ask": getattr(p, "ask_manual", "") or getattr(p, "ask", "") or "",
        "kode_rekening": getattr(p, "kode_rekening", "") or "",

        "rekening_bank_penyedia": " ".join([x for x in [getattr(v, "bank", ""), getattr(v, "norek", "")] if x]),

        "tanggal_akhir_pekerjaan": tanggal_indo(t_end),
        "jml_tanggal_akhir_pekerjaan": f"{jml_hari} ({terbilang_angka(jml_hari)})",

        "ruang_lingkup_ai": ruang_lingkup_ai(kontrak.items, jenis="JASA"),

        "row": rows,
        "sum": {"total": rupiah(total_sum)},
    }

def ctx_surat_perjanjian_barang(kontrak):
    p, v = kontrak.paket, kontrak.vendor
    rows, total_sum = _build_rows_from_items(kontrak.items)
    keg, sub = getattr(p, "kegiatan", None), getattr(p, "sub_kegiatan", None)
    kode_keg = getattr(keg, "kode", "") or getattr(p, "kode_kegiatan", "") or ""
    kode_sub = getattr(sub, "kode", "") or getattr(p, "kode_subkegiatan", "") or ""
    t_end, jml_hari = hitung_tanggal_akhir(kontrak.tanggal, kontrak.masa_pelaksanaan_hari)

    return {
        "paket_pekerjaan": getattr(p, "nama", "") or getattr(p, "nama_paket", ""),
        "nomor_paket": kontrak.nomor,
        "tanggal_paket": tanggal_indo(kontrak.tanggal),
        "surat_pesanan_ekatalog": getattr(p, "no_paket_ekatalog", "") or getattr(p, "no_paket_e_katalog", ""),

        "nama_penyedia": getattr(v, "direktur", "") or "",
        "perusahaan_penyedia": getattr(v, "nama_pt", "") or getattr(v, "nama", "") or "",
        "jabatan_penyedia": "Direktur",
        "alamat_penyedia": getattr(v, "alamat", "") or "",

        "no_akta_notaris": getattr(v, "akta_nomor", "") or "",
        "tgl_akta_notaris": tanggal_indo(getattr(v, "akta_tanggal", None)),
        "nama_notaris_penyedia": getattr(v, "akta_notaris", "") or "",

        "nilai_kontrak": rupiah(getattr(kontrak, "nilai_kontrak", None) or total_sum),
        "terbilang_nilai_kontrak": terbilang_uang(getattr(kontrak, "nilai_kontrak", None) or total_sum),

        "kode_kegiatan": kode_keg,
        "kode_subkegiatan": kode_sub,
        "ask": getattr(p, "ask_manual", "") or getattr(p, "ask", "") or "",
        "kode_rekening": getattr(p, "kode_rekening", "") or "",

        "rekening_bank_penyedia": " ".join([x for x in [getattr(v, "bank", ""), getattr(v, "norek", "")] if x]),

        "tanggal_akhir_pekerjaan": tanggal_indo(t_end),
        "jml_tanggal_akhir_pekerjaan": f"{jml_hari} ({terbilang_angka(jml_hari)})",

        "ruang_lingkup_ai": ruang_lingkup_ai(kontrak.items, jenis="BARANG"),

        "row": rows,
        "sum": {"total": rupiah(total_sum)},
    }

def ctx_surat_perjanjian_konstruksi(kontrak):
    p, v = kontrak.paket, kontrak.vendor
    rows, total_sum = _build_rows_from_items(kontrak.items)
    for r in rows:
        r.setdefault("satuan", r.get("satuan", "") or "")
    keg, sub = getattr(p, "kegiatan", None), getattr(p, "sub_kegiatan", None)
    kode_keg = getattr(keg, "kode", "") or getattr(p, "kode_kegiatan", "") or ""
    kode_sub = getattr(sub, "kode", "") or getattr(p, "kode_subkegiatan", "") or ""
    t_end, jml_hari = hitung_tanggal_akhir(kontrak.tanggal, kontrak.masa_pelaksanaan_hari)

    return {
        "paket_pekerjaan": getattr(p, "nama", "") or getattr(p, "nama_paket", ""),
        "nomor_paket": kontrak.nomor,
        "tanggal_paket": tanggal_indo(kontrak.tanggal),
        "surat_pesanan_ekatalog": getattr(p, "no_paket_ekatalog", "") or getattr(p, "no_paket_e_katalog", ""),

        "nama_penyedia": getattr(v, "direktur", "") or "",
        "perusahaan_penyedia": getattr(v, "nama_pt", "") or getattr(v, "nama", "") or "",
        "jabatan_penyedia": "Direktur",
        "alamat_penyedia": getattr(v, "alamat", "") or "",

        "no_akta_notaris": getattr(v, "akta_nomor", "") or "",
        "tgl_akta_notaris": tanggal_indo(getattr(v, "akta_tanggal", None)),
        "nama_notaris_penyedia": getattr(v, "akta_notaris", "") or "",

        "nilai_kontrak": rupiah(getattr(kontrak, "nilai_kontrak", None) or total_sum),
        "terbilang_nilai_kontrak": terbilang_uang(getattr(kontrak, "nilai_kontrak", None) or total_sum),

        "kode_kegiatan": kode_keg,
        "kode_subkegiatan": kode_sub,
        "ask": getattr(p, "ask_manual", "") or getattr(p, "ask", "") or "",
        "kode_rekening": getattr(p, "kode_rekening", "") or "",

        "rekening_bank_penyedia": " ".join([x for x in [getattr(v, "bank", ""), getattr(v, "norek", "")] if x]),

        "tanggal_akhir_pekerjaan": tanggal_indo(t_end),
        "jml_tanggal_akhir_pekerjaan": f"{jml_hari} ({terbilang_angka(jml_hari)})",

        "ruang_lingkup_ai": ruang_lingkup_ai(kontrak.items, jenis="KONSTRUKSI"),

        "row": rows,
        "sum": {"total": rupiah(total_sum)},
    }


# =========================
# CONTEXT 4 BERITA ACARA (STP / PHP / BOP / BYR)
# =========================
def _rows_and_total(kontrak):
    return _build_rows_from_items(kontrak.items)
def ctx_ba_serah_terima(k, **kwargs):
    """STP — Tamplate_BAST.docx"""
    p, v = k.paket, k.vendor
    obj = BASTModel.objects.filter(kontrak=k).order_by("-id").first()
    d = (obj.tanggal if obj else k.tanggal)
    rows, total_sum = _rows_and_total(k)
    ctx = {
        "no_bastp": obj.nomor if obj else "",
        "bulan_pembuatan_romawi": bulan_romawi(d),
        "tahun": d.year if d else (k.tanggal.year if k.tanggal else ""),
        "kode_jenis": _kode_jenis_from_kontrak(k),   # <-- TAMBAH INI
        **_kode_kegiatan(p),
        "paket_pekerjaan": getattr(p, "nama", "") or "",
        "nomor_paket": k.nomor,
        "tanggal_paket": tanggal_indo(k.tanggal),
        **_ident_vendor(v),
        "nama_hari": nama_hari_id(d),
        "terbilang_tanggal": terbilang_angka(d.day) if d else "",
        "terbilang_bulan": terbilang_angka(d.month) if d else "",
        "terbilang_tahun": terbilang_angka(d.year) if d else "",
        "tanggal_bastp": tanggal_indo(d),
        "nilai_kontrak": rupiah(getattr(k, "nilai_kontrak", 0)),
        "row": rows, "sum": {"total": rupiah(total_sum)},
    }
    return _apply_override_ba(ctx, "STP", **kwargs)

def ctx_ba_penyelesaian(k, **kwargs):
    """PHP — Tamplate_BA_Penyelesaian.docx"""
    p, v = k.paket, k.vendor
    obj = BAPModel.objects.filter(kontrak=k).order_by("-id").first()
    ref_stp = BASTModel.objects.filter(kontrak=k).order_by("-id").first()
    d = (obj.tanggal if obj else k.tanggal)
    rows, total_sum = _rows_and_total(k)
    ctx = {
        "no_baphp": obj.nomor if obj else "",
        "no_bastp": ref_stp.nomor if ref_stp else "",
        "bulan_pembuatan_romawi": bulan_romawi(d),
        "tahun": d.year if d else (k.tanggal.year if k.tanggal else ""),
        "kode_jenis": _kode_jenis_from_kontrak(k),   # <-- TAMBAH INI
        **_kode_kegiatan(p),
        "paket_pekerjaan": getattr(p, "nama", "") or "",
        "nomor_paket": k.nomor,
        "tanggal_paket": tanggal_indo(k.tanggal),
        "tanggal_bastp": tanggal_indo(getattr(ref_stp, "tanggal", None)),
        **_ident_vendor(v),
        "nama_hari": nama_hari_id(d),
        "terbilang_tanggal": terbilang_angka(d.day) if d else "",
        "terbilang_bulan": terbilang_angka(d.month) if d else "",
        "terbilang_tahun": terbilang_angka(d.year) if d else "",
        "tanggal_ba": tanggal_indo(d),
        "row": rows, "sum": {"total": rupiah(total_sum)},
    }
    return _apply_override_ba(ctx, "PHP", **kwargs)

def ctx_ba_bobot(k, **kwargs):
    """BOP — Template_BA_Bobot_Pekerjaan.docx"""
    p, v = k.paket, k.vendor
    obj = BOPModel.objects.filter(kontrak=k).order_by("-id").first()
    d = (obj.tanggal if obj else k.tanggal)
    bt = getattr(obj, "bobot_total", 100)
    by = getattr(obj, "bobot_penyelesaian", 0)
    bp = getattr(obj, "bobot_prestasi", 0)
    ctx = {
        "no_babp": obj.nomor if obj else "",
        "bulan_pembuatan_romawi": bulan_romawi(d),
        "tahun": d.year if d else (k.tanggal.year if k.tanggal else ""),
        "tanggal_ba": tanggal_indo(d),
        "kode_jenis": _kode_jenis_from_kontrak(k),   # <-- TAMBAH INI
        **_kode_kegiatan(p),
        "paket_pekerjaan": getattr(p, "nama", "") or "",
        "nomor_paket": k.nomor,
        "tanggal_paket": tanggal_indo(k.tanggal),
        "nilai_kontrak": rupiah(k.nilai_kontrak or 0),
        **_ident_vendor(v),
        "nama_hari": nama_hari_id(d),
        "terbilang_tanggal": terbilang_angka(d.day) if d else "",
        "terbilang_bulan": terbilang_angka(d.month) if d else "",
        "terbilang_tahun": terbilang_angka(d.year) if d else "",
        "bobot_pekerjaan": f"{bt}%",
        "bobot_penyelesaian": f"{by}%",
        "bobot_prestasi": f"{bp}%",
    }
    return _apply_override_ba(ctx, "BOP", **kwargs)

def ctx_ba_pembayaran(k, **kwargs):
    """BYR — Tempalate_BA_Pembayaran.docx"""
    p, v = k.paket, k.vendor
    obj = BYRModel.objects.filter(kontrak=k).order_by("-id").first()
    d = (obj.tanggal if obj else k.tanggal)
    ctx = {
        "no_bap": obj.nomor if obj else "",
        "bulan_pembuatan_romawi": bulan_romawi(d),
        "tahun": d.year if d else (k.tanggal.year if k.tanggal else ""),
        "tanggal_ba": tanggal_indo(d),
        "kode_jenis": _kode_jenis_from_kontrak(k),   # <-- TAMBAH INI
        **_kode_kegiatan(p),
        "paket_pekerjaan": getattr(p, "nama", "") or "",
        "nomor_paket": k.nomor,
        "tanggal_paket": tanggal_indo(k.tanggal),
        "nilai_kontrak": rupiah(k.nilai_kontrak or 0),
        "nilai_bayar": rupiah(getattr(obj, "nilai_bayar", 0) or 0),
        "persentase_bayar": getattr(obj, "persentase", 100),
        **_ident_vendor(v),
    }
    return _apply_override_ba(ctx, "BYR", **kwargs)


# ========= Override helper (untuk kompat argumen lama di exporter) =========
def _apply_override_ba(ctx: dict, jenis: str, **kw) -> dict:
    nomor = kw.get("nomor") or kw.get("no")
    tanggal = kw.get("tanggal")
    if tanggal and hasattr(tanggal, "strftime"):
        tgl_str = tanggal_indo(tanggal)
    else:
        tgl_str = tanggal

    if jenis == "STP":
        if nomor: ctx["no_bastp"] = nomor
        if tgl_str: ctx["tanggal_bastp"] = tgl_str
    elif jenis == "PHP":
        if nomor: ctx["no_baphp"] = nomor
        if tgl_str: ctx["tanggal_ba"] = tgl_str
    elif jenis == "BOP":
        if nomor: ctx["no_babp"] = nomor
        if tgl_str: ctx["tanggal_ba"] = tgl_str
        # bobot-bobot (opsional)
        for k in ("bobot_total","bobot_penyelesaian","bobot_prestasi"):
            if kw.get(k) is not None:
                key_map = {"bobot_total":"bobot_pekerjaan","bobot_penyelesaian":"bobot_penyelesaian","bobot_prestasi":"bobot_prestasi"}
                ctx[key_map[k]] = f"{int(kw[k])}%"
    elif jenis == "BYR":
        if nomor: ctx["no_bap"] = nomor
        if tgl_str: ctx["tanggal_ba"] = tgl_str
        if kw.get("persentase") is not None:
            ctx["persentase_bayar"] = int(kw["persentase"])
        if kw.get("nilai_bayar") is not None:
            ctx["nilai_bayar"] = rupiah(int(kw["nilai_bayar"]))
    return ctx


# =========================
# EXPORTERS (SIMPAN DI media/output)  — fleksibel **kwargs
# =========================
def export_perjanjian(kontrak, jenis: str, with_ssuk: bool = False, **kwargs) -> str:
    jenis_norm = (jenis or "JASALAINNYA").upper()
    tpl = template_kontrak(jenis_norm)
    if jenis_norm == "BARANG":
        ctx = ctx_surat_perjanjian_barang(kontrak)
        filename = f"KONTRAK_BARANG_{kontrak.pk}.docx"
    elif jenis_norm == "KONSTRUKSI":
        ctx = ctx_surat_perjanjian_konstruksi(kontrak)
        filename = f"KONTRAK_KONSTRUKSI_{kontrak.pk}.docx"
    else:
        ctx = ctx_surat_perjanjian_jasa_lainnya(kontrak)
        filename = f"KONTRAK_JASA_{kontrak.pk}.docx"
    return render_to_output(tpl, ctx, filename)

def export_ba_serah_terima(kontrak, **kwargs) -> str:   # STP
    tpl = template_bast_serah_terima()
    ctx = ctx_ba_serah_terima(kontrak)
    ctx = _apply_override_ba(ctx, "STP", **kwargs)
    return render_to_output(tpl, ctx, f"BA_STP_{kontrak.pk}.docx")

# Alias lama
def export_bast(kontrak, **kwargs) -> str:
    return export_ba_serah_terima(kontrak, **kwargs)

def export_ba_penyelesaian(kontrak, **kwargs) -> str:   # PHP
    tpl = template_ba_penyelesaian()
    ctx = ctx_ba_penyelesaian(kontrak)
    ctx = _apply_override_ba(ctx, "PHP", **kwargs)
    return render_to_output(tpl, ctx, f"BA_PHP_{kontrak.pk}.docx")

def export_ba_bobot(kontrak, **kwargs) -> str:          # BOP
    tpl = template_ba_bobot()
    ctx = ctx_ba_bobot(kontrak)
    ctx = _apply_override_ba(ctx, "BOP", **kwargs)
    return render_to_output(tpl, ctx, f"BA_BOP_{kontrak.pk}.docx")

def export_ba_pembayaran(kontrak, **kwargs) -> str:     # BYR
    tpl = template_ba_pembayaran()
    ctx = ctx_ba_pembayaran(kontrak)
    ctx = _apply_override_ba(ctx, "BYR", **kwargs)
    return render_to_output(tpl, ctx, f"BA_BYR_{kontrak.pk}.docx")

# Kompat nama yang dipakai views baru
def export_ba_bobot_doc(kontrak, **kwargs) -> str:
    return export_ba_bobot(kontrak, **kwargs)

def export_ba_pembayaran_doc(kontrak, **kwargs) -> str:
    return export_ba_pembayaran(kontrak, **kwargs)

# Kompat context lama
def ctx_bast(k):
    return ctx_ba_serah_terima(k)
