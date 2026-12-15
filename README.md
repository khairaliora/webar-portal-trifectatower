# WebAR Portal K1 – B1A – K1 · Trifecta Tower

Model 3D dan AR portal beton bertulang (2 kolom K1 + 1 balok B1A, As A Grid 1–2). Model dibuat di Blender dan diekspor sebagai `portal.glb`.

| File | Fungsi |
|---|---|
| `index.html` | Viewer 3D dan tombol AR di lantai atau meja |
| `ar-marker.html` | AR dengan marker HIRO |
| `marker.html` | Marker untuk dicetak atau ditampilkan di layar |
| `config.js` | Pengaturan: nama model, ukuran, nama lapisan |
| `hiro.png`, `patt.hiro`, `camera_para.dat` | File pendukung marker |
| `portal-elevasi0.glb` | Model mulai elevasi ±0,00 (tanpa pondasi) |
| `portal.glb` | Model lengkap dengan pondasi |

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

Ganti `portal-elevasi0.glb` dan `portal.glb` dengan versi baru, lalu:

```bash
git add . && git commit -m "update model" && git push
```

## Mencoba di laptop

```bash
python -m http.server 8000
```

Buka `http://localhost:8000`. AR di HP tetap membutuhkan HTTPS, jadi pakai alamat GitHub Pages.
