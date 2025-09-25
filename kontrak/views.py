# kontrak/views.py
from __future__ import annotations

import io, os, csv
from decimal import Decimal
from datetime import datetime, date

from django.db.models import Sum, OuterRef, Subquery
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.http import (
    FileResponse, JsonResponse, HttpResponseBadRequest
)
from django.shortcuts import render, redirect, get_object_or_404
from django.views.decorators.http import require_POST, require_http_methods
from django.utils.timezone import now
from django.core.files import File
# kontrak/models.py  (tambahkan import ini)

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment

from .models import (
    MasterPaket, RABItemRef, Vendor,
    Kontrak, KontrakItem, LampiranKontrak, KontrakStatus,
    BAST, BAPenyelesaian, BABobot, BAPembayaran,
)

# ==== Services ====
from .services.vendor_api import api_list_vendors, api_get_vendor, api_get_vendor_doc
from .services.document_service import (
    # utils
    rupiah, bulan_romawi, tanggal_indo, terbilang,
    # kontrak exporters
    export_perjanjian,
    # BA exporters
    export_ba_serah_terima, export_ba_penyelesaian,
    export_ba_bobot_doc, export_ba_pembayaran_doc,
    # BA contexts (untuk preview)
    ctx_ba_serah_terima, ctx_ba_penyelesaian, ctx_ba_bobot, ctx_ba_pembayaran,
)
from .services.numbering import suggest_seq_number, format_nomor


# =============== Helpers ===============
def _parse_date(s: str | None):
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except Exception:
            pass
    return None

def _to_float(val):
    try:
        return float(str(val).replace(".", "").replace(",", ".").strip())
    except Exception:
        return 0.0

def _to_int(val):
    try:
        return int(float(str(val).replace(".", "").replace(",", "").strip()))
    except Exception:
        return 0

def _jenis_kode(kontrak: Kontrak) -> str:
    # BK (Barang), JK (Jasa Konstruksi), JL (Jasa Lainnya)
    j = (kontrak.jenis_kontrak or "BARANG").upper()
    return {"BARANG": "BK", "KONSTRUKSI": "JK", "JASALAINNYA": "JL"}.get(j, "BK")


# =============== Dashboard ===============
@login_required
def dashboard(request):
    ctx = {
        "jml_kontrak": Kontrak.objects.count(),
        "nilai_total": Kontrak.objects.aggregate(s=Sum("nilai_kontrak"))["s"] or 0,
    }
    return render(request, "dashboard.html", ctx)


# =============== MASTER PAKET (DB lama: read-only) ===============
@login_required
def paket_list(request):
    q = (request.GET.get("q") or "").strip()
    base = MasterPaket.objects.select_related("kegiatan", "sub_kegiatan")
    if q:
        base = base.filter(nama__icontains=q)

    last_kontrak = Kontrak.objects.filter(paket_id=OuterRef("pk")).order_by("-id")
    rows = base.annotate(
        kontrak_id=Subquery(last_kontrak.values("id")[:1]),
        kontrak_status=Subquery(last_kontrak.values("status")[:1]),
    ).order_by("nama")
    return render(request, "kontrak/paket_list.html", {"rows": rows, "q": q})


# =============== BUAT KONTRAK DARI PAKET ===============
@login_required
@require_http_methods(["GET", "POST"])
def kontrak_buat_dari_paket(request, paket_id):
    paket = get_object_or_404(MasterPaket, pk=paket_id)
    existing = Kontrak.objects.filter(paket_id=paket.id).order_by("-id").first()

    if request.method == "GET" and existing:
        messages.info(request, "Kontrak untuk paket ini sudah ada.")
        return redirect("kontrak_detail", existing.id)

    if request.method == "POST":
        if existing:
            return redirect("kontrak_detail", existing.id)

        vendor_id = (request.POST.get("vendor_id") or "").strip()
        nomor = (request.POST.get("nomor") or "").strip()
        tanggal_str = (request.POST.get("tanggal") or "").strip()
        masa_pelaksanaan = int(request.POST.get("masa_pelaksanaan_hari") or 0)
        masa_pemeliharaan = int(request.POST.get("masa_pemeliharaan_hari") or 0)

        if not vendor_id:
            messages.error(request, "Silakan pilih Vendor terlebih dahulu.")
            return redirect(request.path)

        tgl = _parse_date(tanggal_str)
        if not tgl:
            messages.error(request, "Tanggal wajib format YYYY-MM-DD.")
            return redirect(request.path)

        if not nomor:
            messages.error(request, "Nomor kontrak wajib diisi.")
            return redirect(request.path)

        if (paket.tipe or "").upper() == "KONSTRUKSI":
            jenis_kontrak = "KONSTRUKSI"
        elif (paket.tipe or "").upper() == "JASA_LAINNYA":
            jenis_kontrak = "JASALAINNYA"
        else:
            jenis_kontrak = "BARANG"

        k = Kontrak.objects.create(
            paket=paket,
            vendor_id=int(vendor_id),
            nomor=nomor,
            tanggal=tgl,
            jenis_kontrak=jenis_kontrak,
            nilai_kontrak=int(paket.hps or 0),
            masa_pelaksanaan_hari=masa_pelaksanaan,
            masa_pemeliharaan_hari=masa_pemeliharaan,
            status=KontrakStatus.PROSES,
        )

        # Import item RAB dari DB lama (jika ada)
        items = RABItemRef.objects.filter(paket_id=paket.id).order_by("urut", "id")
        for s in items:
            KontrakItem.objects.create(
                kontrak=k,
                uraian=s.uraian,
                deskripsi=s.spesifikasi or "",
                qty=s.volume or 0,
                sat=s.satuan or "",
                harga_satuan=0,
                total=0,
            )

        messages.success(request, "Kontrak dibuat & item RAB terimpor.")
        return redirect("kontrak_detail", k.id)

    ctx = {"paket": paket, "today": date.today().strftime("%Y-%m-%d")}
    return render(request, "kontrak/kontrak_buat.html", ctx)


# =============== DETAIL KONTRAK (AdminLTE) ===============
@login_required
def kontrak_detail(request, pk):
    k = get_object_or_404(
        Kontrak.objects.select_related("paket", "vendor", "paket__kegiatan", "paket__sub_kegiatan")
                       .prefetch_related("items"),
        pk=pk
    )
    return render(request, "kontrak/kontrak_detail.html", {"k": k})


# =============== Upload Lampiran Kontrak ===============
@login_required
def kontrak_upload_lampiran(request, pk):
    k = get_object_or_404(Kontrak, pk=pk)
    if request.method == "POST" and "file" in request.FILES:
        LampiranKontrak.objects.create(
            kontrak=k,
            nama=request.POST.get("nama") or request.FILES["file"].name,
            jenis=request.POST.get("jenis") or LampiranKontrak.Jenis.LAIN,
            file=request.FILES["file"],
        )
        messages.success(request, "Lampiran diunggah.")
    return redirect("kontrak_detail", pk=k.id)


# =============== Tandai Selesai ===============
@login_required
@require_http_methods(["GET", "POST"])
def kontrak_mark_selesai(request, pk):
    """
    Tandai kontrak selesai (BAST). Kompatibel dengan method model mark_selesai()
    jika tersedia; kalau tidak, set field standar secara defensif.
    """
    k = get_object_or_404(Kontrak, pk=pk)

    # Jika model punya method mark_selesai(), gunakan itu
    if hasattr(k, "mark_selesai") and callable(getattr(k, "mark_selesai")):
        try:
            k.mark_selesai()          # prefer method tanpa argumen
        except TypeError:
            k.mark_selesai(None)      # fallback bila method menerima tanggal
    else:
        # Fallback manual jika method tidak ada
        from django.utils import timezone
        ts = timezone.now()
        # status
        try:
            from .models import KontrakStatus
            k.status = KontrakStatus.SELESAI
        except Exception:
            k.status = "SELESAI"
        # cap waktu opsional
        if hasattr(k, "bast_at"):
            k.bast_at = ts
        if hasattr(k, "tanggal_bast"):
            k.tanggal_bast = ts.date()
        k.save()

    messages.success(request, "Kontrak berhasil ditandai selesai.")
    return redirect("kontrak_detail", pk=pk)


# =============== Generate Surat Perjanjian (Word) ===============
@login_required
def generate_kontrak(request, pk):
    k = get_object_or_404(
        Kontrak.objects.select_related("paket","vendor","paket__kegiatan","paket__sub_kegiatan").prefetch_related("items"),
        pk=pk
    )
    jenis = (k.jenis_kontrak or "").upper()
    path = export_perjanjian(k, jenis=jenis, with_ssuk=True)
    return FileResponse(open(path, "rb"), as_attachment=True, filename=os.path.basename(path))


# =============== Export/Import Spek Teknis ===============
@login_required
def export_spek_xlsx(request, pk):
    k = get_object_or_404(Kontrak.objects.prefetch_related("items"), pk=pk)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "SpekTeknis"
    headers = ["No", "Uraian", "Spesifikasi", "Qty", "Sat"]; ws.append(headers)
    for i in range(1, 6):
        ws.cell(1, i).font = Font(bold=True); ws.cell(1, i).alignment = Alignment(horizontal="center")
    for i, it in enumerate(k.items.all().order_by("id"), start=1):
        ws.append([i, it.uraian or "", (it.deskripsi or "").strip(), float(it.qty or 0), it.sat or ""])
    for i, w in enumerate([6, 45, 55, 12, 10], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return FileResponse(buf, as_attachment=True, filename=f"Spek_{k.nomor}.xlsx")

@login_required
def import_spek_xlsx(request, pk):
    k = get_object_or_404(Kontrak, pk=pk)
    f = request.FILES.get("file")
    if not f:
        return HttpResponseBadRequest("File tidak ditemukan.")

    rows = []
    if f.name.lower().endswith(".csv"):
        text = f.read().decode("utf-8", errors="ignore")
        for r in csv.DictReader(io.StringIO(text)):
            rows.append(r)
    else:
        wb = openpyxl.load_workbook(f); ws = wb.active
        hdr = [str(c.value).strip().lower() if c.value else "" for c in ws[1]]

        def idx(name, alt=None):
            return hdr.index(name) if name in hdr else (hdr.index(alt) if alt and alt in hdr else None)

        c_u, c_s, c_q, c_sat = idx("uraian"), idx("spesifikasi"), idx("qty","volume"), idx("sat","satuan")
        if c_u is None:
            return HttpResponseBadRequest("Kolom 'Uraian' wajib ada.")

        for r in range(2, ws.max_row+1):
            rows.append({
                "uraian": ws.cell(r, c_u+1).value,
                "spesifikasi": ws.cell(r, c_s+1).value if c_s is not None else "",
                "qty": ws.cell(r, c_q+1).value if c_q is not None else 0,
                "sat": ws.cell(r, c_sat+1).value if c_sat is not None else "",
            })

    k.items.all().delete()
    for r in rows:
        KontrakItem.objects.create(
            kontrak=k,
            uraian=(r.get("uraian") or "").strip(),
            deskripsi=(r.get("spesifikasi") or ""),
            qty=float(r.get("qty") or 0),
            sat=(r.get("sat") or ""),
            harga_satuan=0, total=0,
        )
    messages.success(request, f"Spek Teknis terimpor: {len(rows)} baris.")
    return redirect("kontrak_detail", pk=k.id)


# =============== Export/Import RAB (Excel) ===============
@login_required
def export_rab_xlsx(request, pk):
    k = get_object_or_404(Kontrak.objects.prefetch_related("items"), pk=pk)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "RAB"
    headers = ["No", "Uraian", "Spesifikasi", "Qty", "Sat", "Harga Satuan", "Total"]; ws.append(headers)
    for i in range(1, 8):
        ws.cell(1, i).font = Font(bold=True); ws.cell(1, i).alignment = Alignment(horizontal="center")
    for i, it in enumerate(k.items.all().order_by("id"), start=1):
        ws.append([i, it.uraian or "", (it.deskripsi or "").strip(), float(it.qty or 0), it.sat or "", it.harga_satuan or 0, None])
        r = ws.max_row; ws[f"G{r}"] = f"=ROUND(D{r}*F{r},0)"
    for i, w in enumerate([6, 42, 52, 10, 8, 18, 18], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return FileResponse(buf, as_attachment=True, filename=f"RAB_{k.nomor}.xlsx")

@login_required
def import_rab_xlsx(request, pk):
    k = get_object_or_404(Kontrak.objects.prefetch_related("items"), pk=pk)
    f = request.FILES.get("file")
    if not f:
        return HttpResponseBadRequest("File tidak ditemukan.")

    wb = openpyxl.load_workbook(f, data_only=True); ws = wb.active
    hdr = [str(c.value).strip().lower() if c.value else "" for c in ws[1]]

    def col(*names):
        for nm in names:
            nm = nm.lower()
            if nm in hdr:
                return hdr.index(nm) + 1
        return None

    c_u   = col("uraian")
    c_s   = col("spesifikasi","deskripsi")
    c_q   = col("qty","volume","jumlah")
    c_sat = col("sat","satuan")
    c_h   = col("harga satuan","harga_satuan","harga")
    if not (c_u and c_q and c_h):
        return HttpResponseBadRequest("Header minimal: Uraian, Qty, Harga Satuan.")

    rows = []
    for r in range(2, ws.max_row + 1):
        if all((ws.cell(r, c).value in (None, "")) for c in [c_u, c_q, c_h]):
            continue
        qty   = _to_float(ws.cell(r, c_q).value)
        harga = int(round(_to_float(ws.cell(r, c_h).value)))
        rows.append({
            "uraian": (ws.cell(r, c_u).value or "").strip(),
            "deskripsi": ((ws.cell(r, c_s).value if c_s else "") or "").strip(),
            "qty": qty, "sat": (ws.cell(r, c_sat).value if c_sat else "") or "",
            "harga_satuan": harga, "total": int(round(qty * harga)),
        })

    items_qs = k.items.all().order_by("id")
    if not items_qs.exists():
        KontrakItem.objects.bulk_create([KontrakItem(kontrak=k, **r) for r in rows])
    else:
        items = list(items_qs)
        for i, r in enumerate(rows):
            if i < len(items):
                it = items[i]
                it.uraian = r["uraian"]; it.deskripsi = r["deskripsi"]
                it.qty = r["qty"]; it.sat = r["sat"]
                it.harga_satuan = r["harga_satuan"]; it.total = r["total"]
                it.save(update_fields=["uraian","deskripsi","qty","sat","harga_satuan","total"])
            else:
                KontrakItem.objects.create(kontrak=k, **r)

    k.nilai_kontrak = k.items.aggregate(s=Sum("total"))["s"] or 0
    k.save(update_fields=["nilai_kontrak"])

    try:
        f.seek(0)
        LampiranKontrak.objects.create(
            kontrak=k, nama=f"RAB Lampiran {k.nomor}",
            jenis=LampiranKontrak.Jenis.RAB, file=f,
        )
    except Exception:
        pass

    messages.success(request, f"RAB terimpor. Nilai kontrak: {k.nilai_kontrak:,}")
    return redirect("kontrak_detail", pk=k.id)


# =============== Inline Edit Item (AJAX auto-save) ===============
@require_POST
@login_required
def kontrak_item_update(request, item_id):
    it = get_object_or_404(KontrakItem.objects.select_related("kontrak"), pk=item_id)
    qty   = _to_float(request.POST.get("qty"))
    harga = _to_int(request.POST.get("harga"))
    it.qty = Decimal(str(qty))
    it.harga_satuan = harga
    it.total = int(round(qty * harga))
    it.save(update_fields=["qty","harga_satuan","total"])

    k = it.kontrak
    k.nilai_kontrak = k.items.aggregate(s=Sum("total"))["s"] or 0
    k.save(update_fields=["nilai_kontrak"])
    return JsonResponse({"ok": True, "row_total": it.total, "kontrak_total": k.nilai_kontrak})


# =============== Halaman BA (input nomor/tanggal & auto-number) ===============
@login_required
@require_http_methods(["GET","POST"])
def bast_detail(request, pk):
    k = get_object_or_404(
        Kontrak.objects.select_related("paket","vendor","paket__kegiatan","paket__sub_kegiatan").prefetch_related("items"),
        pk=pk
    )
    bast = BAST.objects.filter(kontrak=k).order_by("-id").first() or BAST(kontrak=k, tanggal=k.tanggal)
    pshp = BAPenyelesaian.objects.filter(kontrak=k).order_by("-id").first() or BAPenyelesaian(kontrak=k, tanggal=k.tanggal)
    bop  = BABobot.objects.filter(kontrak=k).order_by("-id").first() or BABobot(kontrak=k, tanggal=k.tanggal, bobot_total=100, bobot_penyelesaian=100, bobot_prestasi=100)
    byr  = BAPembayaran.objects.filter(kontrak=k).order_by("-id").first() or BAPembayaran(kontrak=k, tanggal=k.tanggal, persentase=100, nilai_bayar=0)

    kode = _jenis_kode(k)

    if request.method == "POST":
        auto = (request.POST.get("auto_number") == "1")

        # STP
        t = _parse_date(request.POST.get("tanggal_stp")) or bast.tanggal or now().date()
        bast.tanggal = t
        if auto or not (request.POST.get("no_stp") or "").strip():
            seq = suggest_seq_number("STP", t)
            try: seq = int(seq)
            except: seq = int(str(seq).lstrip("0") or "1")
            bast.nomor = format_nomor(seq, "STP", kode, t)
        else:
            bast.nomor = request.POST.get("no_stp")
        bast.save()

        # PHP
        t = _parse_date(request.POST.get("tanggal_php")) or pshp.tanggal or now().date()
        pshp.tanggal = t
        if auto or not (request.POST.get("no_php") or "").strip():
            seq = suggest_seq_number("PHP", t)
            try: seq = int(seq)
            except: seq = int(str(seq).lstrip("0") or "1")
            pshp.nomor = format_nomor(seq, "PHP", kode, t)
        else:
            pshp.nomor = request.POST.get("no_php")
        pshp.save()

        # BOP (khusus konstruksi)
        t = _parse_date(request.POST.get("tanggal_bop")) or bop.tanggal or now().date()
        bop.tanggal = t
        if auto or not (request.POST.get("no_bop") or "").strip():
            seq = suggest_seq_number("BOP", t)
            try: seq = int(seq)
            except: seq = int(str(seq).lstrip("0") or "1")
            bop.nomor = format_nomor(seq, "BOP", kode, t)
        else:
            bop.nomor = request.POST.get("no_bop")
        try:
            bop.bobot_total = int(request.POST.get("bobot_total") or bop.bobot_total)
            bop.bobot_penyelesaian = int(request.POST.get("bobot_penyelesaian") or bop.bobot_penyelesaian)
            bop.bobot_prestasi = int(request.POST.get("bobot_prestasi") or bop.bobot_prestasi)
        except Exception:
            pass
        if (k.jenis_kontrak or "").upper() == "KONSTRUKSI":
            bop.save()

        # BYR
        t = _parse_date(request.POST.get("tanggal_byr")) or byr.tanggal or now().date()
        byr.tanggal = t
        if auto or not (request.POST.get("no_byr") or "").strip():
            seq = suggest_seq_number("BYR", t)
            try: seq = int(seq)
            except: seq = int(str(seq).lstrip("0") or "1")
            byr.nomor = format_nomor(seq, "BYR", kode, t)
        else:
            byr.nomor = request.POST.get("no_byr")
        try:
            byr.persentase = int(request.POST.get("persentase") or byr.persentase)
            byr.nilai_bayar = _to_int(request.POST.get("nilai_bayar") or byr.nilai_bayar)
        except Exception:
            pass
        byr.save()

        messages.success(request, "Pengaturan BA tersimpan.")
        return redirect("bast_detail", pk=k.id)

    # GET: preview context (opsional untuk debug template Word)
    ctx = {
        "k": k, "bast": bast, "pshp": pshp, "bop": bop, "byr": byr,
        "ctx_stp": ctx_ba_serah_terima(k, nomor=bast.nomor, tanggal=bast.tanggal),
        "ctx_php": ctx_ba_penyelesaian(k, nomor=pshp.nomor, tanggal=pshp.tanggal),
        "ctx_bop": ctx_ba_bobot(k, nomor=bop.nomor, tanggal=bop.tanggal,
                                bobot_total=bop.bobot_total, bobot_penyelesaian=bop.bobot_penyelesaian, bobot_prestasi=bop.bobot_prestasi),
        "ctx_byr": ctx_ba_pembayaran(k, nomor=byr.nomor, tanggal=byr.tanggal,
                                     persentase=byr.persentase, nilai_bayar=byr.nilai_bayar),
    }
    return render(request, "kontrak/bast_detail.html", ctx)


# =============== Download BA (auto-generate + simpan FileField) ===============
@login_required
def download_ba_serah_terima(request, pk):
    k = get_object_or_404(Kontrak, pk=pk)
    path = export_ba_serah_terima(k, nomor=(BAST.objects.filter(kontrak=k).order_by("-id").first() or BAST(kontrak=k)).nomor)
    obj = BAST.objects.filter(kontrak=k).order_by("-id").first()
    if obj and os.path.exists(path):
        with open(path, "rb") as f:
            obj.file_bast.save(os.path.basename(path), File(f), save=True)
    return FileResponse(open(path, "rb"), as_attachment=True, filename=os.path.basename(path))

@login_required
def download_ba_penyelesaian(request, pk):
    k = get_object_or_404(Kontrak, pk=pk)
    path = export_ba_penyelesaian(k, nomor=(BAPenyelesaian.objects.filter(kontrak=k).order_by("-id").first() or BAPenyelesaian(kontrak=k)).nomor)
    obj = BAPenyelesaian.objects.filter(kontrak=k).order_by("-id").first()
    if obj and os.path.exists(path):
        with open(path, "rb") as f:
            obj.file_ba.save(os.path.basename(path), File(f), save=True)
    return FileResponse(open(path, "rb"), as_attachment=True, filename=os.path.basename(path))

@login_required
def download_ba_bobot(request, pk):
    k = get_object_or_404(Kontrak, pk=pk)
    if (k.jenis_kontrak or "").upper() != "KONSTRUKSI":
        messages.warning(request, "BA Bobot hanya untuk kontrak Konstruksi.")
        return redirect("bast_detail", pk=k.id)
    obj_def = BABobot.objects.filter(kontrak=k).order_by("-id").first() or BABobot(kontrak=k)
    path = export_ba_bobot_doc(
        k, nomor=obj_def.nomor, tanggal=obj_def.tanggal,
        bobot_total=getattr(obj_def, "bobot_total", 100),
        bobot_penyelesaian=getattr(obj_def, "bobot_penyelesaian", 100),
        bobot_prestasi=getattr(obj_def, "bobot_prestasi", 100),
    )
    obj = BABobot.objects.filter(kontrak=k).order_by("-id").first()
    if obj and os.path.exists(path):
        with open(path, "rb") as f:
            obj.file_ba.save(os.path.basename(path), File(f), save=True)
    return FileResponse(open(path, "rb"), as_attachment=True, filename=os.path.basename(path))

@login_required
def download_ba_pembayaran(request, pk):
    k = get_object_or_404(Kontrak, pk=pk)
    obj_def = BAPembayaran.objects.filter(kontrak=k).order_by("-id").first() or BAPembayaran(kontrak=k)
    path = export_ba_pembayaran_doc(
        k, nomor=obj_def.nomor, tanggal=obj_def.tanggal,
        persentase=getattr(obj_def, "persentase", 100),
        nilai_bayar=getattr(obj_def, "nilai_bayar", 0),
    )
    obj = BAPembayaran.objects.filter(kontrak=k).order_by("-id").first()
    if obj and os.path.exists(path):
        with open(path, "rb") as f:
            obj.file_ba.save(os.path.basename(path), File(f), save=True)
    return FileResponse(open(path, "rb"), as_attachment=True, filename=os.path.basename(path))


# =============== API Vendor (realtime + cache lokal) ===============
@login_required
@require_http_methods(["GET"])
@login_required
def vendor_search_api(request):
    q = request.GET.get("q", "")
    cursor = request.GET.get("cursor")
    try:
        cursor = int(cursor) if cursor else None
    except (TypeError, ValueError):
        cursor = None
    # >>> pure proxy: kembalikan apa adanya supaya field nama_perusahaan/alamat_dll tetap ada
    data = api_list_vendors(q=q, cursor=cursor, limit=20)
    return JsonResponse(data)

@login_required
@require_http_methods(["GET"])
def vendor_detail_api(request, vendor_id: int = None):
    """
    GET /api/vendor/<id>/    (jika urls pakai path param)
    atau GET /api/vendor/detail/?id=123
    """
    vid = vendor_id or request.GET.get("id")
    if not vid:
        return JsonResponse({"ok": False, "error": "id vendor wajib."}, status=400)
    try:
        v = api_get_vendor(vid) or {}
        data = {
            "id": v.get("id") or v.get("vendor_id") or v.get("ID"),
            "nama": v.get("nama") or v.get("name"),
            "npwp": v.get("npwp") or v.get("npwp_nomor"),
            "alamat": v.get("alamat") or v.get("address"),
            "telepon": v.get("telepon") or v.get("phone"),
            "email": v.get("email"),
            "direktur": v.get("direktur") or v.get("pimpinan"),
        }
        return JsonResponse({"ok": True, "data": data})
    except Exception as e:
        return JsonResponse({"ok": False, "error": str(e)}, status=500)

@login_required
@require_http_methods(["GET"])
def vendor_documents_api(request, vendor_id: int = None):
    """
    GET /api/vendor/<id>/documents/
    atau GET /api/vendor/documents/?id=123
    Catatan: endpoint sumber `vendor_documents.php` tanpa argumen `jenis`.
    """
    vid = vendor_id or request.GET.get("id")
    if not vid:
        return JsonResponse({"ok": False, "error": "id vendor wajib."}, status=400)
    try:
        docs = api_get_vendor_doc(vid) or []
        norm = []
        for d in (docs if isinstance(docs, (list, tuple)) else [docs]):
            norm.append({
                "jenis": d.get("jenis") or d.get("type") or "",
                "nomor": d.get("nomor") or d.get("number") or "",
                "tanggal": d.get("tanggal") or d.get("date") or "",
                "keterangan": d.get("keterangan") or d.get("desc") or "",
                "file_url": d.get("file_url") or d.get("url") or "",
            })
        return JsonResponse({"ok": True, "data": norm})
    except Exception as e:
        return JsonResponse({"ok": False, "error": str(e)}, status=500)

# ---- Alias nama lama, bila urls masih memanggil ini:
vendor_get_api  = vendor_detail_api
vendor_docs_api = vendor_documents_api
vendor_akta_api = vendor_documents_api  # jika pernah khusus AKTA, tetap arahkan ke documents


@login_required
@require_http_methods(["GET"])
@login_required
def vendor_pick_and_cache(request):
    vid = request.GET.get("id")
    if not vid:
        return HttpResponseBadRequest("id required")
    vid = int(vid)

    # Detail vendor dari API (tetap bentuk lama)
    row = api_get_vendor(vid) or {}

    # --- Ambil dokumen AKTA dengan fallback signature & bentuk data ---
    def _ambil_akta(vendor_id: int):
        try:
            return api_get_vendor_doc(vendor_id, jenis="AKTA")
        except TypeError:
            pass
        try:
            return api_get_vendor_doc(vendor_id, "AKTA")
        except TypeError:
            pass
        try:
            return api_get_vendor_doc(vendor_id)
        except Exception:
            return None

    def _ekstrak_akta(raw):
        if not raw:
            return {}
        if isinstance(raw, dict):
            return {
                "nomor":   raw.get("nomor") or raw.get("no_akta") or raw.get("no") or "",
                "tanggal": raw.get("tanggal") or raw.get("tgl") or "",
                "notaris": raw.get("notaris") or raw.get("nama_notaris") or "",
            }
        if isinstance(raw, (list, tuple)):
            kandidat = None
            for x in raw:
                tipe = (str(x.get("jenis") or x.get("type") or "")).lower()
                nama = (str(x.get("nama") or "")).lower()
                if "akta" in tipe or "akta" in nama:
                    kandidat = x; break
            x = kandidat or (raw[0] if raw else {})
            return _ekstrak_akta(x)
        if isinstance(raw, str):
            s = raw.strip()
            return {"nomor": s, "tanggal": "", "notaris": ""}
        return {}

    raw_doc = _ambil_akta(vid)
    doc = _ekstrak_akta(raw_doc)

    # Simpan/merge ke tabel Vendor lokal (menggunakan field yang ada)
    fields = {f.name for f in Vendor._meta.get_fields() if hasattr(f, "attname")}
    defaults = {}
    if "nama_pt" in fields: defaults["nama_pt"] = row.get("nama_perusahaan", "") or row.get("nama_pt", "") or row.get("nama", "") or ""
    if "nama"    in fields: defaults["nama"]    = row.get("nama_perusahaan", "") or row.get("nama_pt", "") or row.get("nama", "") or ""
    if "direktur" in fields: defaults["direktur"] = row.get("nama_direktur", "") or row.get("direktur", "") or row.get("pimpinan", "") or ""
    if "alamat"  in fields: defaults["alamat"]  = row.get("alamat", "") or row.get("alamat_perusahaan", "") or row.get("address", "") or ""
    if "npwp"    in fields: defaults["npwp"]    = row.get("npwp", "") or row.get("npwp_nomor", "") or ""
    if "norek"   in fields: defaults["norek"]   = row.get("rekening_perusahaan", "") or row.get("norek", "") or ""
    if "akta_nomor"   in fields: defaults["akta_nomor"]   = doc.get("nomor", "") or ""
    if "akta_notaris" in fields: defaults["akta_notaris"] = doc.get("notaris", "") or ""
    if "akta_tanggal" in fields:
        from datetime import datetime
        t = doc.get("tanggal") or ""
        d = None
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                d = datetime.strptime(str(t), fmt).date(); break
            except Exception:
                pass
        if d: defaults["akta_tanggal"] = d

    # Gunakan remote_id untuk konsistensi unik
    lookup = {}
    if "remote_id" in fields:
        lookup["remote_id"] = row.get("id")
    elif "npwp" in fields and row.get("npwp"):
        lookup["npwp"] = row.get("npwp")
    else:
        # fallback: nama_pt/nama
        nm = row.get("nama_perusahaan") or row.get("nama_pt") or row.get("nama")
        if nm and "nama_pt" in fields:
            lookup["nama_pt"] = nm
        elif nm and "nama" in fields:
            lookup["nama"] = nm

    if lookup:
        obj, _ = Vendor.objects.update_or_create(defaults=defaults, **lookup)
    else:
        obj = Vendor.objects.create(**defaults)

    display_nama = getattr(obj, "nama_pt", None) or getattr(obj, "nama", "") or (row.get("nama_perusahaan") or "")

    # >>> kembalikan nama dengan beberapa alias agar JS lama tidak "undefined"
    return JsonResponse({
        "ok": True,
        "vendor_id": obj.id,
        "nama_pt": display_nama,
        "nama_perusahaan": display_nama,
        "nama": display_nama,
        "npwp": getattr(obj, "npwp", "") or row.get("npwp", ""),
        "alamat": getattr(obj, "alamat", "") or row.get("alamat", ""),
    })
# =============== ALIAS KOMPAT: URL lama ===============
@login_required
def download_bast(request, pk):
    """Alias lama untuk BAST (STP)."""
    return download_ba_serah_terima(request, pk)

@login_required
def download_ba(request, pk):
    """Alias generik ke BA Penyelesaian (PHP) bila URL lama masih dipakai."""
    return download_ba_penyelesaian(request, pk)

