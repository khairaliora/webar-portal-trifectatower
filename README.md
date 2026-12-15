# WebAR Struktur Lt. 1 · Trifecta Tower

Model 3D dan AR struktur beton bertulang Lt. 1: kolom, balok, pelat, shear wall, sloof dan pondasi. Model dari Revit melalui Blender.

| File | Fungsi |
|---|---|
| `index.html` | Viewer 3D dan tombol AR di lantai atau meja |
| `ar-marker.html` | AR dengan marker HIRO |
| `marker.html` | Marker untuk dicetak atau ditampilkan di layar |
| `config.js` | Pengaturan: nama model, ukuran, nama lapisan |
| `hiro.png`, `patt.hiro`, `camera_para.dat` | File pendukung marker |
| `struktur-rata-elevasi0.glb` | Model mulai elevasi ±0,00 (tanpa pondasi dan sloof) |
| `struktur-rata-pondasi.glb` | Model lengkap dengan pondasi |

## Mengunggah dengan Git

Buat dulu repository kosong bernama `portal-trifecta-kelompok3` (Public) di GitHub, lalu buka terminal di folder ini:

```bash
git init -b main
git add .
git commit -m "WebAR portal dari Blender"
git remote add origin https://github.com/khairaliora/portal-trifecta-kelompok3.git
git push -u origin main
```

Aktifkan halaman: **Settings → Pages → Deploy from a branch → main → / (root) → Save**.
Alamatnya: `https://khairaliora.github.io/portal-trifecta-kelompok3/`

## Memperbarui model

Ganti `struktur-rata-elevasi0.glb` dan `struktur-rata-pondasi.glb` dengan versi baru, lalu:

```bash
git add . && git commit -m "update model" && git push
```

## Mencoba di laptop

```bash
python -m http.server 8000
```

Buka `http://localhost:8000`. AR di HP tetap membutuhkan HTTPS, jadi pakai alamat GitHub Pages.
