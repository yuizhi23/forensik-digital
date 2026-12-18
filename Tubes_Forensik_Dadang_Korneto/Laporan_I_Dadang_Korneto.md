# Laporan I — Catatan Simulasi Aktivitas User

- **Kelompok:** Dadang Korneto (IF-47-GAB01)
- **Aplikasi Komunikasi:** Discord (`com.discord`)
- **Perangkat Uji:** Android Emulator `Pixel_8` (`sdk_gphone64_arm64`, Android 17)
- **Tanggal Simulasi:** 2026-12-18 (WIB / UTC+7)

## A. Aktivitas Discord
| Waktu (WIB) | Aktivitas | Detail |
|---|---|---|
| 11:36:17 | Install Aplikasi | Install `com.discord` (v358015) via Google Play Store |
| 11:40:27 – 11:47:42 | Login & Setup Akun | Login akun Discord `yk` (status: Online), pembuatan server |
| 11:48:30 – 11:51:07 | Aktivitas Discord | Sesi aktif Discord (lihat screenshot `discord_screen.png`) |

## B. Aktivitas SMS (`com.google.android.apps.messaging`)
| Waktu (WIB) | Arah / Aksi | Nomor | Isi / Keterangan |
|---|---|---|---|
| 2026-12-18 11:36:01 | Inbox (Masuk) | `081234567890` | Tes masuk SMS simulasi forensik 1 |
| 2026-12-18 11:47:22 | Inbox (Masuk) | `081200000001` | Halo Yuki, jadi kumpul tugas forensik jam 2? |
| 2026-12-18 11:47:24 | Inbox (Masuk) | `081200000002` | Jangan lupa bawa kabel data buat akuisisi. |
| 2026-12-18 11:48:58 | Sent (Keluar) | `081200000001` | Siap, aku lagi siapin emulator Discord buat tubes. |
| 2026-12-18 11:49:11 | Sent (Keluar) | `081200000002` | Oke aman, kabel sama laptop sudah siap. |
| 11:50:15 | Delete SMS | `081200000003` | Menghapus SMS `_id=4` (`Pesan rahasia: kode akses lab 404 (akan dihapus).`) |
| 11:50:20 | Archive SMS | `081234567890` | Mengarsipkan thread SMS `_id=1` melalui Google Messages |

## C. Aktivitas Telepon (`com.google.android.dialer`)
| Waktu (WIB) | Tipe Panggilan | Nomor | Durasi |
|---|---|---|---|
| 2026-12-18 11:47:46 | 0 | `081200000001` | 11 detik |
| 2026-12-18 11:47:55 | 0 | `081200000002` | 2 detik |
| 2026-12-18 11:48:08 | 0 | `081200000004` | 0 detik |
| 11:49:15 | Outgoing Cancelled | `081200000003` | Panggilan keluar dibatalkan sebelum diangkat |