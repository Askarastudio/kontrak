from django.db import models
from django.utils import timezone
# ====== TABEL LAMA (READ-ONLY) ======
class KegiatanRef(models.Model):
    id   = models.AutoField(primary_key=True)
    kode = models.CharField(max_length=50)
    nama = models.CharField(max_length=255)
    class Meta:
        managed = False
        db_table = "master_kegiatan"   # <-- sesuaikan bila beda
    def __str__(self): return f"{self.kode} - {self.nama}"

class SubKegiatanRef(models.Model):
    id   = models.AutoField(primary_key=True)
    kegiatan = models.ForeignKey(
        KegiatanRef, on_delete=models.DO_NOTHING,
        related_name="+", db_column="kegiatan_id", db_constraint=False
    )
    kode = models.CharField(max_length=50)
    nama = models.CharField(max_length=255)
    class Meta:
        managed = False
        db_table = "master_subkegiatananggaran"   # <-- sesuaikan bila beda
    def __str__(self): return f"{self.kegiatan.kode}.{self.kode} - {self.nama}"

# ====== TABEL LAMA dari proyek Persiapan (READ-ONLY) ======
class MasterPaket(models.Model):
    id = models.AutoField(primary_key=True)
    kode = models.CharField(max_length=64)                  # ada di model lama
    nama = models.CharField(max_length=255)                 # << bukan nama_paket
    tahun = models.IntegerField()
    tipe = models.CharField(max_length=20)                  # BARANG/KONSTRUKSI/JASA_LAINNYA
    hps = models.BigIntegerField(null=True, blank=True, default=0)
    lokasi = models.CharField(max_length=255, null=True, blank=True, default="")
    no_paket_ekatalog = models.CharField(max_length=120, null=True, blank=True, default="")
    ask_manual = models.CharField(max_length=255)
    kode_rekening = models.CharField(max_length=255)

    kegiatan = models.ForeignKey(
        "KegiatanRef", on_delete=models.DO_NOTHING,
        null=True, blank=True, related_name="+",
        db_column="kegiatan_id", db_constraint=False
    )
    sub_kegiatan = models.ForeignKey(
        "SubKegiatanRef", on_delete=models.DO_NOTHING,
        null=True, blank=True, related_name="+",
        db_column="sub_kegiatan_id", db_constraint=False
    )

    class Meta:
        managed = False
        db_table = "master_paket"

    # biar enak dipakai di template / generator
    @property
    def kode_kegiatan(self):
        return self.kegiatan.kode if self.kegiatan_id else ""
    @property
    def kode_subkegiatan(self):
        return self.sub_kegiatan.kode if self.sub_kegiatan_id else ""

class RABItemRef(models.Model):
    # referensi ke item spek/RAB pada app Persiapan
    id = models.AutoField(primary_key=True)
    paket_id = models.IntegerField()
    urut = models.IntegerField(default=0)
    uraian = models.CharField(max_length=255)
    spesifikasi = models.TextField(null=True, blank=True, default="")
    volume = models.DecimalField(max_digits=12, decimal_places=2)
    satuan = models.CharField(max_length=50, null=True, blank=True, default="")
    merk = models.CharField(max_length=100, null=True, blank=True, default="")
    keterangan = models.CharField(max_length=255, null=True, blank=True, default="")

    class Meta:
        managed = False
        db_table = "master_rabitem"                         # app master + model RABItem => master_rabitem

class SpekTekItem(models.Model):
    id = models.AutoField(primary_key=True)
    paket_id = models.IntegerField()
    uraian = models.TextField()
    deskripsi = models.TextField(null=True, blank=True)
    vol = models.DecimalField(max_digits=14, decimal_places=2)
    sat = models.CharField(max_length=32)
    harga_sat = models.BigIntegerField(default=0)
    total = models.BigIntegerField(default=0)

    class Meta:
        managed = False
        db_table = "spektek_item"  # sesuaikan dengan tabel aslinya

# ====== TABEL BARU E-KONTRAK ======
class Vendor(models.Model):
    nama_pt  = models.CharField(max_length=255)
    direktur = models.CharField(max_length=255)
    alamat   = models.TextField()
    npwp     = models.CharField(max_length=64)
    bank     = models.CharField(max_length=64, blank=True)
    norek    = models.CharField(max_length=64, blank=True)
    # sinkron API
    remote_id = models.IntegerField(null=True, blank=True, unique=True)
    updated_remote_at = models.DateTimeField(null=True, blank=True)

    # --- baru: data akta ---
    akta_nomor   = models.CharField(max_length=255, blank=True, default="")
    akta_tanggal = models.DateField(null=True, blank=True)
    akta_notaris = models.CharField(max_length=255, blank=True, default="")
    def __str__(self): return self.nama_pt

class KontrakStatus(models.TextChoices):
    DRAFT   = "DRAFT",   "Draft"
    PROSES  = "PROSES",  "Proses"
    SELESAI = "SELESAI", "Selesai"

class Kontrak(models.Model):
    JENIS = (("BARANG","Barang"), ("KONSTRUKSI","Konstruksi"), ("JASALAINNYA","Jasa Lainnya"))
    paket = models.ForeignKey(MasterPaket, on_delete=models.PROTECT)
    vendor = models.ForeignKey(Vendor, on_delete=models.PROTECT)
    nomor = models.CharField(max_length=128)
    tanggal = models.DateField()
    jenis_kontrak = models.CharField(max_length=20, choices=JENIS)
    nilai_kontrak = models.BigIntegerField(default=0)
    masa_pelaksanaan_hari = models.IntegerField(default=0)
    masa_pemeliharaan_hari = models.IntegerField(default=0)
    file_surat_perjanjian = models.FileField(upload_to="output/", blank=True)
    status = models.CharField(max_length=10, choices=KontrakStatus.choices, default=KontrakStatus.PROSES)
    bast_at = models.DateTimeField(null=True, blank=True)

    def __str__(self):
        # penting: 'paket.nama', bukan 'nama_paket'
        return f"{self.nomor} - {self.paket.nama}"

    def mark_selesai(self, tanggal=None):
    # set status
        try:
            from .models import KontrakStatus
            self.status = KontrakStatus.SELESAI
        except Exception:
            self.status = "SELESAI"

        now = timezone.now()
        tgl = tanggal or getattr(self, "tanggal", None) or now.date()

        if hasattr(self, "bast_at"):
            self.bast_at = now
        if hasattr(self, "tanggal_bast"):
            self.tanggal_bast = tgl

        fields = ["status"]
        if hasattr(self, "bast_at"): fields.append("bast_at")
        if hasattr(self, "tanggal_bast"): fields.append("tanggal_bast")
        self.save(update_fields=fields)

class KontrakItem(models.Model):
    kontrak = models.ForeignKey(Kontrak, on_delete=models.CASCADE, related_name="items")
    uraian = models.TextField()
    deskripsi = models.TextField(blank=True)
    qty = models.DecimalField(max_digits=14, decimal_places=2)
    sat = models.CharField(max_length=32)
    harga_satuan = models.BigIntegerField()
    total = models.BigIntegerField()

# 👉 KITA PERTAHANKAN model punyamu ini, dan PERLUAS dengan 'jenis' + 'uploaded_at'
class LampiranKontrak(models.Model):
    class Jenis(models.TextChoices):
        RAB = "RAB", "RAB Lampiran"
        LAMPIRAN = "LAMPIRAN", "Lampiran Kontrak"
        SPEK = "SPEK", "Spek Teknis"
        LAIN = "LAIN", "Lainnya"
    kontrak = models.ForeignKey(Kontrak, on_delete=models.CASCADE, related_name="lampiran")
    nama = models.CharField(max_length=255)                 # dipakai di UI
    jenis = models.CharField(max_length=20, choices=Jenis.choices, default=Jenis.LAIN)
    file = models.FileField(upload_to="lampiran/")
    uploaded_at = models.DateTimeField(auto_now_add=True)

class BAST(models.Model):
    kontrak = models.ForeignKey(Kontrak, on_delete=models.CASCADE)
    nomor = models.CharField(max_length=128, blank=True, default="")
    tanggal = models.DateField()
    file_bast = models.FileField(upload_to="output/", blank=True)

class BAPembayaran(models.Model):
    kontrak = models.ForeignKey(Kontrak, on_delete=models.CASCADE)
    nomor = models.CharField(max_length=128, blank=True, default="")
    tanggal = models.DateField()
    persentase = models.IntegerField(default=100)
    nilai_bayar = models.BigIntegerField(default=0)
    file_ba = models.FileField(upload_to="output/", blank=True)

class BABobot(models.Model):
    kontrak = models.ForeignKey(Kontrak, on_delete=models.CASCADE)
    nomor = models.CharField(max_length=128, blank=True, default="")
    tanggal = models.DateField()
    bobot_total = models.IntegerField(default=100)
    bobot_penyelesaian = models.IntegerField(default=0)
    bobot_prestasi = models.IntegerField(default=0)
    file_ba = models.FileField(upload_to="output/", blank=True)

class BAPenyelesaian(models.Model):
    kontrak = models.ForeignKey(Kontrak, on_delete=models.CASCADE)
    nomor = models.CharField(max_length=128, blank=True, default="")
    tanggal = models.DateField()
    file_ba = models.FileField(upload_to="output/", blank=True)