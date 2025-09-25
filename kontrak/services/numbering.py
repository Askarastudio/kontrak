from datetime import date
from django.db.models.functions import ExtractMonth, ExtractYear
from ..models import BAST, BAPenyelesaian, BABobot, BAPembayaran

# Tag:
# STP (BAST), PHP (BA Penyelesaian), BOP (Bobot), BYR (Pembayaran)

ROMAWI = ["","I","II","III","IV","V","VI","VII","VIII","IX","X","XI","XII"]

def bulan_romawi(m: int) -> str:
    return ROMAWI[m] if 1 <= m <= 12 else ""

def _month_year(qs, d: date, field="tanggal"):
    return qs.annotate(_m=ExtractMonth(field), _y=ExtractYear(field)).filter(_m=d.month, _y=d.year)

def _count_this_month(tag: str, d: date) -> int:
    tag = tag.upper()
    model_map = {"STP": BAST, "PHP": BAPenyelesaian, "BOP": BABobot, "BYR": BAPembayaran}
    Model = model_map[tag]
    return _month_year(Model.objects, d).count()

def suggest_seq_number(tag: str, d: date) -> str:
    """
    Return 'NN' (01..99) per bulan & tag dokumen.
    """
    n = _count_this_month(tag, d) + 1
    return f"{n:02d}"

PREFIX_MAP = {
    "STP": "BA.STP",
    "PHP": "BA.PHP",
    "BOP": "BA.BP",
    "BYR": "BA.P",
}

def format_nomor(seq2: int, tag: str, kode_jenis: str, tgl: date) -> str:
    """
    Bentuk nomor final contoh: 03/BA.PHP-JK/PPK/IX/2025
    - seq2      : 1..99
    - tag       : STP|PHP|BOP|BYR
    - kode_jenis: BK|JK|JL
    """
    rom = bulan_romawi(tgl.month)
    return f"{seq2:02d}/{PREFIX_MAP[tag]}-{kode_jenis}/PPK/{rom}/{tgl.year}"
