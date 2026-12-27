# Mini Hackathon — RPA Challenge (Python + Playwright + RapidOCR)

Challenge RPA:

1. **Challenge 1 — The Automation Challenge** (`https://www.theautomationchallenge.com/`)
2. **Challenge 2 — OCR Challenge** (`https://rpachallengeocr.azurewebsites.net/`)

---

## Hasil Eksekusi (Screenshot Skor & Waktu)

### 1. Automation Challenge — 100% (350/350 fields) dalam 98.765 detik
![Hasil Challenge 1](screenshots/challenge1_result.png)

### 2. OCR Challenge — Lulus dalam 13.582 detik
![Hasil Challenge 2](screenshots/challenge2_result.png)

---

## Struktur File

- `challenge1_automation.py` — Script automation pengisian 50 baris form dinamis Bubble.io dari file Excel.
- `challenge2_ocr.py` — Script pembacaan tabel multi-halaman, filter `Due Date <= Today`, unduh invoice, ekstraksi data dengan **RapidOCR**, pembuatan CSV sesuai `example.csv`, dan upload otomatis.
- `requirements.txt` — Daftar dependency Python.
- `data/` — Lokasi penyimpanan file Excel, `example.csv`, dan gambar invoice yang diunduh otomatis.
- `output/` — Lokasi penyimpanan file CSV hasil ekstraksi (`challenge2_submission.csv`) serta screenshot hasil akhir (`challenge1_result.png`, `challenge2_result.png`).
- `browser_profile/` — Penyimpanan sesi browser Challenge 1 agar cukup login 1 kali saja.

---

## Cara Menjalankan

Buka terminal (PowerShell / CMD) di folder `c:\xampp2\htdocs\miniHekaton`:

### 1. Menjalankan Challenge 1 (The Automation Challenge)

```powershell
python challenge1_automation.py
```

**Alur kerja otomatis:**
1. Membuka browser Chromium terlihat (`headless=False`) ke `https://www.theautomationchallenge.com/`.
2. Mengunduh file Excel resmi secara otomatis ke `data/challenge1_data.xlsx` (atau kamu bisa memakai file Excel tertentu dengan `python challenge1_automation.py --excel path_file.xlsx`).
3. Karena website mewajibkan akun untuk memulai ronde, pada pemakaian pertama script akan memintamu **Sign Up / Login** langsung di jendela browser yang terbuka lalu menekan **ENTER** di terminal. Sesi login tersimpan di `browser_profile/` sehingga run berikutnya langsung jalan.
4. Mengisi seluruh **50 baris × 7 kolom** (`Company Name`, `Address`, `EIN`, `Sector`, `Automation Tool`, `Annual Saving`, `Date`) secara dinamis walaupun posisi, ukuran, selector, dan letak label berubah di setiap klik `Submit`.
5. **Penanganan popup reCAPTCHA:** Jika sewaktu-waktu muncul popup CAPTCHA acak dari challenge, script otomatis berhenti sejenak dan memberi notifikasi di terminal agar kamu mengkliknya langsung di jendela browser, lalu tekan **ENTER** untuk melanjutkan sisa baris.
6. Menyimpan screenshot skor akhir ke `output/challenge1_result.png` dan membiarkan browser tetap terbuka sampai kamu menekan **ENTER**.

**Opsi tambahan:**
```powershell
# Tambah jeda 150ms per baris jika ingin lebih mudah direkam (screen record)
python challenge1_automation.py --delay 150
```

---

### 2. Menjalankan Challenge 2 (OCR Challenge)

```powershell
python challenge2_ocr.py
```

**Alur kerja otomatis**
1. Membuka `https://rpachallengeocr.azurewebsites.net/` di browser terlihat.
2. Mengunduh `/invoices/example.csv` untuk memastikan header CSV persis `ID,DueDate,InvoiceNo,InvoiceDate,CompanyName,TotalDue`.
3. Mengklik tombol **START** dan membaca waktu server langsung dari HTTP response `/seed` agar filter tanggal bebas masalah perbedaan zona waktu.
4. Membaca seluruh baris tabel di semua halaman pagination (`Next`) sambil menjaga urutan asli tabel.
5. Memfilter hanya invoice dengan **`Due Date <= Today`**.
6. Mengunduh gambar invoice dan mengekstrak data menggunakan **RapidOCR (ONNX Runtime)** untuk kedua variasi layout vendor (**Sit Amet Corp.** dan **Aenean LLC**):
   - Konversi tanggal otomatis (`MMM D, YYYY` maupun `YYYY-MM-DD`) menjadi **`DD-MM-YYYY`**.
   - Format `TotalDue` menjadi 2 desimal tanpa simbol mata uang/koma ribuan (mis. `17310.00`), dilengkapi verifikasi silang matematis `Subtotal + Tax = Total`.
7. Menyimpan hasil ke `output/challenge2_submission.csv` dan langsung mengunggahnya ke tombol **SUBMIT** di halaman terakhir.
8. Menyimpan screenshot skor akhir ke `output/challenge2_result.png`.
