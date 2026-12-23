
Penjadwalan otomatis harian: Berjalan setiap pukul 08:00:00 WIB.

Klasifikasi status & warna:

ONLINE (hijau): gap 0s – 120s (<= 2 menit)

GAP (abu-abu): gap > 120s – 600s

OFFLINE (merah): gap > 600s (> 10 menit) atau tidak ada data

Format kolom: Tanggal, Jam cek, Nama device, Last telemetry, Status, Lama gap, Tindakan (kosong), Catatan (kosong).

Upsert Google Drive: Jika file DD-MM-YYYY.xlsx sudah ada di DRIVE_FOLDER_ID, file akan di-update; jika belum ada, akan dibuat baru.

Struktur Folder

.
├── [daily_status_drive.py](auto-ttc-daily-report.py)
├── requirements.txt
├── credentials.json        # OAuth 2.0 Client Secret dari Google Cloud
├── token.json              # Auto-generated setelah login OAuth pertama
└── README.md


Instalasi

Install dependensi:

pip install requests openpyxl google-api-python-client google-auth-httplib2 google-auth-oauthlib

Lalu jalankan:

pip install -r requirements.txt


Jalankan sebagai service harian (menunggu jadwal 08:30:00 WIB):

python daily_status_drive.py
