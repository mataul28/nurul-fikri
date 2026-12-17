# Bimbingan dan Konsultasi Belajar Nurul Fikri

Aplikasi lokal Python Flask untuk macOS dan Windows. Fitur utama:
- Database siswa SQLite lokal.
- Impor Excel dengan deteksi header pada 15 baris awal.
- Buat antrean pengiriman WhatsApp untuk satu atau beberapa siswa.
- Penerima terpisah: siswa dan orang tua/pembayaran.
- Setiap penerima menjadi item antrean tersendiri.
- Buka WhatsApp melalui WA.me satu per satu.
- Tandai sudah dikirim setelah admin menekan Kirim di WhatsApp.
- Progres antrean dan riwayat antrean.
- Identitas nama pengguna dan cabang tanpa login.

## Jalankan di macOS
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python app.py
```

## Jalankan di Windows PowerShell
```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python app.py
```
Buka http://127.0.0.1:5000

Database tersimpan di `nurul_fikri.db` pada folder aplikasi. Backup dengan menyalin file tersebut saat aplikasi berhenti.

## Distribusi
Untuk pengguna akhir tanpa Python, buat build terpisah pada masing-masing OS menggunakan PyInstaller:
```bash
pip install pyinstaller
pyinstaller --onefile app.py
```
Untuk versi produksi, perlu penyesuaian bundling file HTML/template dan pengujian pada Mac dan Windows. WA.me tetap memerlukan admin mengirim pesan secara manual; tombol tandai adalah konfirmasi manual, bukan receipt dari WhatsApp.
