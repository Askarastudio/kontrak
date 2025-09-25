from django import template

register = template.Library()

def _to_int(value):
    try:
        # buang koma/spasi kalau ada pemisah ribuan dari Excel
        s = str(value).replace(",", "").replace(" ", "")
        return int(float(s))
    except Exception:
        return 0

def _thousands(n: int) -> str:
    # 1_234_567 -> "1.234.567"
    return f"{n:,}".replace(",", ".")

@register.filter(name="idr")
def idr(value, prefix=False):
    """
    70000000  -> "70.000.000"
    70000000|idr:"prefix" -> "Rp 70.000.000"
    """
    n = _to_int(value)
    out = _thousands(n)
    return f"Rp {out}" if str(prefix).lower() in ("true", "1", "prefix", "rp") else out

@register.filter(name="idr_paren")
def idr_paren(value, prefix=False):
    """
    70000000 -> "(70.000.000)"
    70000000|idr_paren:"rp" -> "(Rp 70.000.000)"
    """
    inside = idr(value, prefix)
    return f"({inside})"
