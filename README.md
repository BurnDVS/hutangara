# HutangAra

PWA kecil untuk merekod bayaran hutang peribadi. Data disimpan dalam Google Sheets, bukan dalam repo ini.

- App: https://burndvs.github.io/hutangara/
- Frontend: `index.html`, `sw.js`, `manifest.webmanifest`
- Backend: `backend/Code.gs` (Google Apps Script)

## Script Properties

| Nama | Kegunaan |
|---|---|
| `SPREADSHEET_ID` | Diisi oleh `setupHutangAra` |
| `TOTAL_CENTS` | Hutang asal dalam sen. **Wajib** |
| `OWNER_EMAIL` | Akaun yang boleh merekod bayaran |
| `VIEWER_EMAIL` | Akaun semakan sahaja |
| `VIEWER_NAME` | Nama dalam e-mel notifikasi (pilihan) |
| `RECEIPT_FOLDER_ID` | Folder private bukti pindahan (pilihan) |
| `GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET` | Google Sign-In |

Jangan masukkan nilai sebenar dalam repo ini.

## Kemas kini

1. Untuk frontend, naikkan versi `CACHE` dalam `sw.js` pada commit yang sama.
2. Untuk backend, tetapkan Script Properties dahulu, salin `Code.gs`, dan jalankan `testHutangAra`.
3. Edit deployment sedia ada, pilih versi baharu dan isi Description. URL `/exec` mesti kekal.
