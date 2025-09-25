from django.urls import path
from . import views

urlpatterns = [
    path("", views.dashboard, name="dashboard"),
    path("paket/", views.paket_list, name="paket_list"),

    # Buat & Detail Kontrak
    path("kontrak/buat/<int:paket_id>/", views.kontrak_buat_dari_paket, name="kontrak_buat"),
    path("kontrak/<int:pk>/", views.kontrak_detail, name="kontrak_detail"),
    path("kontrak/<int:pk>/upload/", views.kontrak_upload_lampiran, name="kontrak_upload"),
    path("kontrak/<int:pk>/mark-selesai/", views.kontrak_mark_selesai, name="kontrak_mark_selesai"),


    # Generate Dokumen (Word)
    path("kontrak/<int:pk>/generate/kontrak/", views.generate_kontrak, name="generate_kontrak"),

    # Halaman BA (form nomor/tanggal)
    path("kontrak/<int:pk>/bast/", views.bast_detail, name="bast_detail"),

    # Download BA (lengkap + kompat)
    path("kontrak/<int:pk>/download/ba-stp/", views.download_ba_serah_terima, name="download_ba_serah_terima"),  # <- FIX penting
    path("kontrak/<int:pk>/download/bast/", views.download_bast, name="download_bast"),  # alias lama ke STP
    path("kontrak/<int:pk>/download/ba-php/", views.download_ba_penyelesaian, name="download_ba_penyelesaian"),
    path("kontrak/<int:pk>/download/ba-pembayaran/", views.download_ba_pembayaran, name="download_ba_pembayaran"),
    path("kontrak/<int:pk>/download/ba-bobot/", views.download_ba_bobot, name="download_ba_bobot"),
    # (opsional) alias generik lama jika pernah dipakai:
    path("kontrak/<int:pk>/download/ba/", views.download_ba, name="download_ba"),

    # Spek Teknis (tanpa harga)
    path("kontrak/<int:pk>/export/spek/", views.export_spek_xlsx, name="export_spek"),
    path("kontrak/<int:pk>/import/spek/", views.import_spek_xlsx, name="import_spek"),
    # alias nama lain (kompat kalau ada yang pakai *_xlsx)
    path("kontrak/<int:pk>/export/spek/", views.export_spek_xlsx, name="export_spek_xlsx"),
    path("kontrak/<int:pk>/import/spek/", views.import_spek_xlsx, name="import_spek_xlsx"),

    # RAB Lampiran (Excel)
    path("kontrak/<int:pk>/export/rab/", views.export_rab_xlsx, name="export_rab"),
    path("kontrak/<int:pk>/import/rab/", views.import_rab_xlsx, name="import_rab"),
    # alias nama lain (kompat *_xlsx)
    path("kontrak/<int:pk>/export/rab/", views.export_rab_xlsx, name="export_rab_xlsx"),
    path("kontrak/<int:pk>/import/rab/", views.import_rab_xlsx, name="import_rab_xlsx"),

    # Inline edit item (AJAX)
    path("kontrak/item/<int:item_id>/update/", views.kontrak_item_update, name="kontrak_item_update"),

    # Realtime Vendor API (hosting PHP)
    path("api/vendor/search/", views.vendor_search_api, name="vendor_search_api"),
    path("api/vendor/pick/", views.vendor_pick_and_cache, name="vendor_pick_and_cache"),
    # (opsional) endpoint detail/documents bila dipakai di tempat lain:
    path("api/vendor/<int:vendor_id>/", views.vendor_detail_api, name="vendor_detail_api"),
    path("api/vendor/documents/", views.vendor_documents_api, name="vendor_documents_api"),
    path("api/vendor/<int:vendor_id>/documents/", views.vendor_documents_api, name="vendor_documents_api_byid"),
]
