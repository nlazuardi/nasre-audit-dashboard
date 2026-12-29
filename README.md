# Monitoring Audit Nasre

Dashboard baca-saja untuk Audit Pendahuluan Investigasi Atas Pengelolaan Bisnis Reasuransi pada Nasre. Ringkasan menampilkan rata-rata pemenuhan, distribusi status dan kepatuhan SLA. Pending menampilkan daftar tindak lanjut dan menyediakan ekspor XLSX sesuai filter. Detail Permintaan menampilkan isi lengkap tiap permintaan, termasuk yang sudah selesai. Dashboard dan unduhan hanya memakai kolom Excel A–M beserta empat kolom SLA. File sumber tidak berubah.

## Jalankan di Windows

Dari folder proyek:

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py
```

Jika folder proyek ada di Downloads, mode lokal membaca `Monitoring Permintaan Data (1).xlsx` di folder induknya tanpa secrets. Untuk lokasi lain, salin template `.streamlit/secrets.example.toml` ke `.streamlit/secrets.toml`, lalu isi `[excel].path`. Gunakan slash `/` pada path Windows di TOML. Sheet default `Sheet1`; tab sampel BRINS tidak dimuat. Subtotal tidak dihitung sebagai permintaan karena tidak memiliki nomor permintaan.

## Hubungkan Excel SharePoint

Gunakan salah satu mode berikut pada `[excel]` di `.streamlit/secrets.toml`.

| Kondisi | Pengaturan |
|---|---|
| URL HTTPS dapat mengunduh XLSX langsung tanpa login atau prompt | `mode = "direct"` dan tempel URL pada `url` |
| URL privat atau meminta login Microsoft | `mode = "graph"`; isi `tenant_id`, `client_id`, `client_secret`, serta URL kanonis file `.xlsx` pada `url` |
| URL privat berupa tautan berbagi yang tidak memuat path file `.xlsx` | Mode Graph; minta `drive_id` dan `item_id` pada admin. `url` boleh kosong jika kedua ID diisi |
| File XLSX sendiri memiliki password untuk dibuka | Tambah `password` pada mode apa pun |

`password` **bukan** password akun Microsoft, password tautan berbagi, atau password proteksi edit worksheet. Password tautan berbagi tidak didukung; gunakan akses Graph untuk file privat. Untuk menghindari pemberian izin seluruh tenant, minta admin Entra mendaftarkan aplikasi, memberikan application permission `Sites.Selected` dengan admin consent, lalu memberikan role `read` pada site yang memuat file. Gunakan secret value aplikasi, bukan secret ID. Jika perlu, minta admin memberikan `site_id` atau langsung `drive_id` dan `item_id`.

## Aturan perhitungan

- SLA awal: 5 hari kerja, sementara. Ubah `[sla].days`, `unit` (`workdays` atau `calendar`), `holidays` (tanggal `YYYY-MM-DD`), dan `provisional` sesuai keputusan tim. Libur nasional tidak ditambahkan otomatis.
- Tanggal permintaan adalah hari 0. `Selesai` memakai tanggal pemenuhan; status lain memakai tanggal hari ini di Asia/Jakarta, walau sudah ada tanggal pemenuhan parsial. Selesai pada tanggal tenggat masih tepat waktu.
- Persentase pemenuhan adalah rata-rata nilai valid, dengan bobot sama per permintaan. Persentase distribusi status menggunakan jumlah permintaan sebagai penyebut. Kepatuhan SLA menggunakan jumlah permintaan berstatus Selesai sebagai penyebut dan menampilkan yang tanggalnya belum layak dihitung secara terpisah.
- `PIC Divisi` tidak diisi otomatis. Filter menyebut sel kosong `Belum ditetapkan`; ekspor mempertahankan sel kosong. Status Excel yang kosong atau tidak dikenali ikut ke Pending untuk diperiksa.
- Data dimuat ulang saat tombol ditekan atau saat rerun berikutnya setelah cache 5 menit habis. Tidak ada perubahan yang ditulis ke SharePoint.

## Deploy

1. Masukkan file kode/config ke repository privat yang disetujui organisasi. Jangan unggah workbook, secrets, atau ekspor. `.gitignore` mengecualikannya.
2. Di Streamlit Community Cloud, jika diizinkan organisasi, buat app dari repository itu dan pilih `app.py`. Pilih Python 3.12. Salin isi secrets (mode `direct`/`graph`) ke **Advanced settings → Secrets**. Alternatif: gunakan host internal lewat `python -m streamlit run app.py` dan simpan secrets di host tersebut.
3. **Pastikan akses aplikasi dibatasi** ke tim audit sebelum menghubungkan data nyata. Repo privat dan izin SharePoint tidak dengan sendirinya mengatur siapa yang boleh melihat dashboard. Aplikasi tidak menerapkan login sendiri. Gunakan pembatasan viewer yang disetujui organisasi atau host internal di balik SSO. Jangan membuat tautan SharePoint publik untuk menyalakan dashboard.
"# nasre-audit-dashboard" 
