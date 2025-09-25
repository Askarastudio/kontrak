# kontrak/services/ai.py
import os, math
from openai import OpenAI
import re

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
OPENAI_MODEL   = os.getenv("OPENAI_MODEL", "gpt-4o-mini")

_client = None
def _client_ok():
    global _client
    if not OPENAI_API_KEY:
        return None
    if _client is None:
        _client = OpenAI(api_key=OPENAI_API_KEY)
    return _client

def _clean_ai_text(text: str, style: str = "dash") -> str:
    """
    Rapikan hasil AI untuk dimasukkan ke DOCX:
    - Hilangkan markdown (** __ * ` #).
    - Normalisasi bullet/penomoran jadi seragam.
    - Rapatkan spasi berlebih supaya tidak melebar saat justify di Word.
    style: "dash" -> "- ...", "number" -> "1. ..."
    """
    if not text:
        return "- Sesuai spesifikasi teknis pada Lampiran."

    # Buang markdown umum (bold/italic/code/header)
    text = re.sub(r"[*_`#]+", "", text)

    lines = []
    for ln in text.splitlines():
        ln = (ln or "").strip()
        if not ln:
            continue
        # Buang bullet/nomor di depan (•, -, —, angka.)
        ln = re.sub(r"^[-–—•●\u2022]\s*", "", ln)
        ln = re.sub(r"^\d+\s*[\.\)]\s*", "", ln)

        # Rapikan spasi berlebih (hindari melebar di Word)
        ln = re.sub(r"\s{2,}", " ", ln)

        # Pastikan diakhiri titik
        ln = ln.rstrip()
        if not ln.endswith("."):
            ln += "."

        lines.append(ln)

    # Hilangkan duplikat baris sambil mempertahankan urutan
    seen, uniq = set(), []
    for ln in lines:
        if ln not in seen:
            seen.add(ln); uniq.append(ln)

    if not uniq:
        return "- Sesuai spesifikasi teknis pada Lampiran."

    if style == "number":
        return "\n".join(f"{i+1}. {ln}" for i, ln in enumerate(uniq))
    return "\n".join(f"- {ln}" for ln in uniq)

def _pack_items(items, max_items=15, max_chars=1500):
    """Ringkas daftar item agar prompt tidak kebanyakan token."""
    lines = []
    for it in items.order_by("id")[:max_items]:
        u = ((getattr(it, "uraian", None) or getattr(it, "nama", "") or "").strip())
        s = ((getattr(it, "deskripsi", None) or getattr(it, "spesifikasi", "") or "").strip())
        q = getattr(it, "qty", None)
        sat = getattr(it, "sat", None) or getattr(it, "satuan", None)
        parts = [u]
        if s: parts.append(s)
        if q: parts.append(f"Qty {q:g}{(' ' + str(sat)) if sat else ''}")
        line = " - " + " — ".join([p for p in parts if p])
        lines.append(line)
        if sum(len(x) for x in lines) > max_chars:
            break
    return "\n".join(lines) if lines else "-"

_PROMPT_SYS = (
    "Anda asisten pengadaan pemerintah. Tulis ruang lingkup pekerjaan yang jelas, "
    "formal, dan spesifik sesuai Perpres/LKPP. Gunakan bullet list. "
    "Gabungkan item yang serupa, jelaskan fungsi, output/hasil, dan lingkup pemasangan/instalasi. "
    "Hindari istilah promosi dan jangan menyebut harga."
)

def generate_ruang_lingkup_ai(items_qs, jenis: str = "BARANG", style: str = "dash"):
    """
    Kembalikan teks ruang lingkup terstruktur berdasar item kontrak.
    style: "dash" (default) atau "number".
    """
    packed = _pack_items(items_qs)

    def _fallback():
        bullets = []
        for ln in packed.splitlines():
            ln = ln.strip(" -")
            if not ln:
                continue
            bullets.append(f"Penyediaan dan/atau pemasangan {ln}.")
        return _clean_ai_text("\n".join(bullets), style=style)

    # Jika tidak ada client/API key → fallback lokal
    if not _client_ok():
        return _fallback()

    user_prompt = f"""
Jenis kontrak: {jenis}.
Buatkan RUANG LINGKUP PEKERJAAN (6–12 butir) berdasarkan daftar item berikut:
{packed}

Kriteria:
- Jelaskan scope tiap butir (penyediaan/instalasi/konfigurasi/pengujian/commissioning/serah terima/dokumentasi).
- Jika Konstruksi: cantumkan persiapan, arsitektural/struktural/MEP bila relevan, K3, pengamanan area kerja, pembersihan akhir.
- Jika Barang/Jasa Lainnya: sertakan pengiriman, pemasangan, uji fungsi, pelatihan operator singkat bila relevan, masa garansi (tanpa menyebut lamanya).
- Gunakan Bahasa Indonesia baku.
- Jangan gunakan markdown, penebalan, atau format khusus; cukup teks polos.
"""

    try:
        resp = _client.chat.completions.create(
            model=OPENAI_MODEL,
            messages=[
                {"role": "system", "content": _PROMPT_SYS},
                {"role": "user", "content": user_prompt},
            ],
            temperature=0.3,
            max_tokens=500,
        )
        text = (resp.choices[0].message.content or "").strip()
        return _clean_ai_text(text, style=style) or "- Sesuai spesifikasi teknis pada Lampiran."
    except Exception:
        return _fallback()