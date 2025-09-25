import requests
from urllib.parse import urlencode
from django.conf import settings

BASE = settings.VENDOR_API_BASE.rstrip("/")

def api_list_vendors(q: str = "", cursor: int | None = None, limit: int = 50) -> dict:
    """
    Panggil https://portal.asr-digital.com/api/vendors.php?q=...&cursor=...&limit=...
    Return JSON: {"data":[...], "next_cursor": int|null}
    """
    params = {"limit": limit}
    if q:
        params["q"] = q
    if cursor:
        params["cursor"] = cursor
    url = f"{BASE}/vendors.php?{urlencode(params)}"
    r = requests.get(url, timeout=20)
    r.raise_for_status()
    return r.json()

def api_get_vendor(vendor_id: int) -> dict:
    """
    Panggil https://portal.asr-digital.com/api/vendor.php?id=<id>
    Return JSON vendor tunggal.
    """
    
    url = f"{BASE}/vendor.php?{urlencode({'id': vendor_id})}"
    r = requests.get(url, timeout=20)
    r.raise_for_status()
    return r.json()


def api_get_vendor_doc(vendor_id: int, nama_dokumen: str = "AKTA"):
    """Ambil baris dokumen dari tabel vendor_documents."""
    url = f"{BASE}/vendor_documents.php"
    r = requests.get(url, params={"vendor_id": vendor_id, "nama_dokumen": nama_dokumen}, timeout=15)
    r.raise_for_status()
    data = r.json()
    rows = data.get("data", data)  # fleksibel: array langsung atau {data:[...]}
    best = None
    for row in rows or []:
        if str(row.get("nama_dokumen", "")).upper() == "AKTA":
            if (row.get("status") or "").lower() == "valid":
                best = row; break
            best = best or row
    if not best:
        return {}
    return {
        "nomor":   best.get("nomor_dokumen", "") or "",
        "tanggal": best.get("tanggal_terbit") or best.get("tgl_terbit") or "",
        "notaris": best.get("notaris", "") or "",
    }