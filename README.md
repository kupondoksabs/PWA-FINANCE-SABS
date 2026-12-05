# SABS Finance - versi HP (PWA + APK)

Letakkan `index.html` (salinan dari Apps Script) di root repo ini. Backend tetap Apps Script + Google Sheet.

1. Tempel isi `apps-script/doPost.gs` ke bawah Code.gs, lalu deploy versi baru (Execute as: Me, Access: Anyone).
2. Isi `API_URL` di `pwa/config.js` dengan URL Web App (/exec).
3. Push ke branch `main`. Dua workflow berjalan otomatis:
   - Deploy Pages: aplikasi bisa dibuka & di-"Install" dari Chrome (Settings > Pages > Source: GitHub Actions).
   - Build APK: unduh `SABS-Finance-APK` di tab Actions > run terbaru > Artifacts (zip berisi app-debug.apk).
