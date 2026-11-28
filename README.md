# Projek Transkrip Darul Hikmah

Fail: `index.html` (frontend, terus boleh di-host) · `Code.gs` (backend Apps Script).

## 1. Google Sheets
1. Cipta Google Sheet baharu, namakan tab **`Tasks`**.
2. Baris 1 (header, tepat): `ID | Agent | Remark | YouTube_URL | GDoc_URL | Status | Updated_At`
3. `ID` boleh dibiarkan kosong jika tambah terus dalam Sheet — backend akan isi ID unik automatik. Jangan ubah ID sedia ada.
4. `Status`: kosong (= PENDING), `WORKING`, `DONE`, `UNSUCCESSFUL`.

## 2. Google Apps Script
1. Dalam Sheet: **Extensions → Apps Script**, padam kod lalai, tampal `Code.gs`, Save.
2. **Deploy → New deployment → Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
3. Benarkan (Authorize) akses, salin **Web app URL** (`https://script.google.com/macros/s/.../exec`).
4. Setiap kali ubah `Code.gs`: **Deploy → Manage deployments → Edit → Version: New version** (URL kekal sama).

## 3. Sambung frontend
Dalam `index.html`, cari `const API_URL = '';` dan tampal URL Web App. Jika kosong, app berjalan dalam **mod DEMO** (mock data, disimpan dalam localStorage).

## 4. GitHub Pages
1. Cipta repo baharu, upload `index.html` (dan `README.md`) ke root.
2. **Settings → Pages → Source: Deploy from a branch → `main` / `(root)`** → Save.
3. Laman tersedia di `https://<username>.github.io/<repo>/` dalam 1–2 minit.

## Nota keselamatan
Kata laluan `0608` berada dalam kod sumber (fail statik) — sesiapa yang buka "View Source" boleh melihatnya. Ia cukup untuk menghalang klik tidak sengaja, bukan untuk perlindungan sebenar. `Code.gs` juga menyemak kunci yang sama untuk `addTask`.
