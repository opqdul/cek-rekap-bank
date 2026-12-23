# Cek Rekap Bank

Aplikasi desktop Windows untuk memeriksa dan merapikan file Excel rekap mutasi bank (Mandiri, BRI, BNI, dan BCA).

Dibuat supaya file rekap bulanan yang barisnya patah, ada baris kosong, kolomnya bergeser, atau susah di-Sort karena merge cell bisa langsung dibereskan tanpa edit manual satu per satu.

## Fitur

- Deteksi dan gabung baris keterangan yang terpotong ke baris atas, lalu hapus baris sisanya.
- Hapus baris kosong di tengah tabel transaksi.
- Deteksi dan luruskan baris data yang kolomnya bergeser ke posisi standar masing-masing bank.
- Peringatan cek manual kalau ada selisih saldo berjalan (kemungkinan ada transaksi terlewat).
- Opsi lepas merge cell di baris transaksi dan rapikan lebar kolom agar sheet Mandiri, BRI, dan BNI bisa di-Sort dan Filter di Excel (aktif secara default).
- File asli tidak pernah ditimpa, hasil selalu disimpan sebagai file baru (`*_RAPI.xlsx`).
- Cek update otomatis dari GitHub Releases.

## Cara Pakai

1. Unduh `CekRekapBank.exe` versi terbaru dari halaman [Releases](https://github.com/opqdul/cek-rekap-bank/releases).
2. Jalankan `CekRekapBank.exe` (tidak perlu install .NET atau aplikasi tambahan).
3. Klik **Buka...** atau seret file `.xlsx` ke jendela aplikasi.
4. Periksa daftar temuan, lalu klik **Perbaiki & Simpan File Baru...**.

## Kebutuhan Sistem

- Windows 10 (64-bit) atau Windows 11 (64-bit).

## Build dari Source

Membutuhkan .NET 8 SDK di Windows:

```powershell
dotnet build -c Release
```

Untuk membuat single-file portable `.exe`:

```powershell
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:DebugType=none -p:DebugSymbols=false -o publish
```

## Privasi

Semua pemeriksaan dan perbaikan file Excel berjalan 100% lokal di komputer. Tidak ada isi file yang dikirim ke internet. Koneksi internet hanya dipakai untuk mengecek apakah ada rilis versi baru di GitHub.
