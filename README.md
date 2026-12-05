# ArsipVault Enterprise (v4 — Audited & Mobile PDF Canvas Fix)

## Perbaikan Utama di v4
1. **Fix PDF Preview di HP Android:** Mengganti `<iframe>` (yang diblokir/menjadi tombol "Buka" di Chrome Android) dengan renderer **PDF.js Canvas** bawaan lengkap dengan tombol halaman (`Hal 1 / N`) dan Zoom (`- / +`), plus fallback ekstraksi teks saat offline.
2. **Anti-Hang & Anti-Crash:** Menghapus `String.fromCharCode.apply()` pada scanner PDF (diganti native `TextDecoder('latin1')`), menambahkan timeout 1.5 detik pada `DecompressionStream`, serta `yieldToMain()` pada backup/restore.
3. **Anti-Memory Leak & Race Condition:** Pembersihan `pdfDoc.destroy()`, pembatalan `pdfRenderTask.cancel()`, `URL.revokeObjectURL()`, dan `previewRunId` guard.
4. **Kompatibel `content://` & `file://`:** Menonaktifkan worker eksternal pada protokol lokal agar tidak terkena `SecurityError` di HP Android, serta fallback memori aman jika `IndexedDB` dibatasi.
