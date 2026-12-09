#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generate_webar.py — Generator WebAR "1 Balok + 2 Kolom" Trifecta Tower
=======================================================================
Membaca data struktur dari Excel (sheet '2B-DATA STRUKTUR'), lalu membuat paket
GitHub Pages di folder `docs/`:

    docs/index.html      → viewer 3D interaktif + tombol "Lihat di Ruangan Anda"
                           (AR permukaan/markerless: Android = WebXR / Scene Viewer,
                            iPhone = Quick Look) memakai <model-viewer>
    docs/ar-marker.html  → AR berbasis marker (AR.js + A-Frame, marker HIRO)
    docs/marker.html     → halaman marker HIRO siap cetak / tampil di layar lain
    docs/portal_A1-A2.glb→ model 3D (beton transparan + tulangan + label + dimensi)
    docs/data.json       → data yang dibaca dari Excel (untuk dicek)
    docs/.nojekyll       → agar GitHub Pages menyajikan file apa adanya

Proyeksi: Kolom K1 di As A-1 & As A-2, Balok B1 (tipe B1A, bentang 9 m) di As A
antara Grid 1–2, tingkat Lt.1 (±0,00 s.d. +4,00 m).

Kebutuhan: Python 3.8+, openpyxl, Pillow, numpy   →  pip install openpyxl pillow numpy
Pemakaian:
    python generate_webar.py --excel "KEL. 3 - TRIFECTA TOWER - EKREK UTS - REVISI TULANGAN MC.xlsx"
    python generate_webar.py --excel file.xlsx --out docs --scale 0.05
"""
import argparse
import io
import json
import math
import os
import struct
import sys
import urllib.request

import numpy as np
from PIL import Image, ImageDraw, ImageFont

# ---------------------------------------------------------------------------
# 0. NILAI CADANGAN (dipakai hanya bila Excel/sel tidak ditemukan) — sama dengan
#    isi sheet 2B-DATA STRUKTUR pada file revisi.
# ---------------------------------------------------------------------------
FALLBACK = {
    "fy": 420, "fc": 35, "cover": 40, "H": 4000,
    "kolom": {"b": 700, "db": 25, "ns": 4, "nt": 12, "dh": 16, "k": 4, "hb": 650,
              "lu": 3350, "lo": 700, "sLo": 100, "sL": 150, "ls": 850},
    "balok": {"bw": 350, "h": 650, "L": 9000, "c1": 700, "ln": 8300, "db": 25, "ds": 13,
              "nTT": 7, "nB": 4, "nTL": 2, "nS": 2, "dS": 13, "kT": 3, "sT": 100, "sL": 150,
              "Lt": 2100, "lsT": 1100, "lsB": 850, "Le": 2800},
}

GRID = {"as_baris": "A", "kolom_kiri": "A-1", "kolom_kanan": "A-2", "grid_1": "1", "grid_2": "2"}


# ---------------------------------------------------------------------------
# 1. BACA EXCEL
# ---------------------------------------------------------------------------
def read_excel(path):
    """Ambil data K1 (kolom D tabel B.2) dan B1A (kolom D tabel B.1) dari sheet 2B-DATA STRUKTUR."""
    data = json.loads(json.dumps(FALLBACK))
    src = {"file": None, "sheet": None, "fallback_keys": []}
    if not path or not os.path.exists(path):
        print("[!] Excel tidak ditemukan → memakai nilai cadangan (sama dengan 2B-DATA STRUKTUR).")
        src["fallback_keys"] = ["SEMUA"]
        return data, src
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sh = None
    for name in wb.sheetnames:
        if name.strip().upper().startswith("2B-DATA STRUKTUR"):
            sh = wb[name]
    if sh is None:
        print("[!] Sheet '2B-DATA STRUKTUR' tidak ada → memakai nilai cadangan.")
        src["fallback_keys"] = ["SEMUA"]
        return data, src
    rows = [tuple(r) for r in sh.iter_rows(min_row=1, max_row=sh.max_row, max_col=6, values_only=True)]

    def section(title_start):
        """Kembalikan dict label→nilai kolom D..F untuk tabel yang judulnya diawali title_start."""
        out, on = {}, False
        for r in rows:
            a = str(r[0]) if r[0] is not None else ""
            if a.startswith(title_start):
                on = True
                continue
            if on and a[:2] in ("B.", "C.", "D.", "E.") and not a.startswith(title_start):
                break
            if on and r[1]:
                out[str(r[1]).strip()] = r[3:6]
        return out

    def pick(sec, label_start, col=0, key=None, group=None):
        for lab, vals in sec.items():
            if lab.startswith(label_start):
                v = vals[col]
                if isinstance(v, (int, float)):
                    return v
        src["fallback_keys"].append("%s.%s" % (group, key))
        return None

    par = section("A. PARAMETER UMUM")
    bal = section("B.1 DATA DESAIN BALOK")
    kol = section("B.2 DATA DESAIN KOLOM")
    mapping_par = {"fy": "Kuat leleh tulangan", "fc": "Kuat tekan beton", "cover": "Selimut beton balok & kolom",
                   "H": "Tinggi tingkat"}
    for k, lab in mapping_par.items():
        v = pick(par, lab, 0, k, "param")
        if v is not None:
            data[k] = v
    mk = {"b": "Dimensi kolom", "db": "Diameter tulangan longitudinal", "ns": "Jumlah batang per sisi",
          "nt": "Jumlah total tulangan", "dh": "Diameter hoop", "k": "Jumlah kaki per arah",
          "hb": "Tinggi balok di joint", "lu": "Tinggi bersih kolom", "lo": "Zona sendi plastis",
          "sLo": "Spasi hoop zona lo", "sL": "Spasi hoop zona lapangan", "ls": "Panjang lewatan"}
    for k, lab in mk.items():
        v = pick(kol, lab, 0, k, "kolom")          # kolom D = K1
        if v is not None:
            data["kolom"][k] = v
    mb = {"bw": "Lebar balok", "h": "Tinggi balok", "L": "Bentang as-as", "c1": "Lebar kolom tumpuan",
          "ln": "Bentang bersih", "db": "Diameter tulangan utama", "ds": "Diameter sengkang",
          "nTT": "Jumlah tulangan atas TUMPUAN", "nB": "Jumlah tulangan bawah", "nTL": "Jumlah tulangan atas LAPANGAN",
          "nS": "Tulangan pinggang", "dS": "Diameter tulangan pinggang", "kT": "Jumlah kaki sengkang TUMPUAN",
          "sT": "Spasi sengkang TUMPUAN", "sL": "Spasi sengkang LAPANGAN", "Lt": "Panjang zona tumpuan",
          "lsT": "Lewatan kelas B tulangan atas", "lsB": "Lewatan kelas B tulangan bawah", "Le": "Panjang tul. atas tambahan"}
    for k, lab in mb.items():
        v = pick(bal, lab, 0, k, "balok")          # kolom D = B1A
        if v is not None:
            data["balok"][k] = v
    src["file"] = os.path.basename(path)
    src["sheet"] = sh.title
    if src["fallback_keys"]:
        print("[!] Nilai cadangan dipakai untuk:", ", ".join(src["fallback_keys"]))
    return data, src


# ---------------------------------------------------------------------------
# 2. GEOMETRI (satuan mm, sumbu: X = sepanjang As A, Y = atas, Z = tegak lurus As A)
# ---------------------------------------------------------------------------
class Mesh:
    def __init__(self):
        self.pos, self.nor, self.uv, self.idx = [], [], [], []

    def _add(self, P, Nn, UV, I):
        base = len(self.pos)
        self.pos.extend(P); self.nor.extend(Nn); self.uv.extend(UV)
        self.idx.extend([i + base for i in I])

    def box(self, x0, y0, z0, x1, y1, z1):
        faces = [((1, 0, 0), [(x1, y0, z0), (x1, y1, z0), (x1, y1, z1), (x1, y0, z1)]),
                 ((-1, 0, 0), [(x0, y0, z1), (x0, y1, z1), (x0, y1, z0), (x0, y0, z0)]),
                 ((0, 1, 0), [(x0, y1, z0), (x0, y1, z1), (x1, y1, z1), (x1, y1, z0)]),
                 ((0, -1, 0), [(x0, y0, z1), (x0, y0, z0), (x1, y0, z0), (x1, y0, z1)]),
                 ((0, 0, 1), [(x1, y0, z1), (x1, y1, z1), (x0, y1, z1), (x0, y0, z1)]),
                 ((0, 0, -1), [(x0, y0, z0), (x0, y1, z0), (x1, y1, z0), (x1, y0, z0)])]
        for n, q in faces:
            self._add(q, [n] * 4, [(0, 0), (0, 1), (1, 1), (1, 0)], [0, 1, 2, 0, 2, 3])

    def cyl(self, p0, p1, r, sides=10, extend=0.0):
        p0, p1 = np.array(p0, float), np.array(p1, float)
        d = p1 - p0
        L = np.linalg.norm(d)
        if L < 1e-6:
            return
        d /= L
        p0, p1 = p0 - d * extend, p1 + d * extend
        a = np.array([0, 1, 0]) if abs(d[1]) < 0.9 else np.array([1, 0, 0])
        u = np.cross(d, a); u /= np.linalg.norm(u)
        v = np.cross(d, u)
        P, Nn, UV, I = [], [], [], []
        for i in range(sides):
            t = 2 * math.pi * i / sides
            n = math.cos(t) * u + math.sin(t) * v
            P += [tuple(p0 + r * n), tuple(p1 + r * n)]
            Nn += [tuple(n), tuple(n)]
            UV += [(i / sides, 0), (i / sides, 1)]
        for i in range(sides):
            j = (i + 1) % sides
            I += [2 * i, 2 * j, 2 * i + 1, 2 * j, 2 * j + 1, 2 * i + 1]
        self._add(P, Nn, UV, I)

    def polyline(self, pts, r, closed=False):
        n = len(pts)
        for i in range(n if closed else n - 1):
            self.cyl(pts[i], pts[(i + 1) % n], r, extend=r)

    def quad(self, cx, cy, cz, w, h):
        """Bidang label menghadap +Z (dua sisi lewat material doubleSided)."""
        x0, x1, y0, y1 = cx - w / 2, cx + w / 2, cy - h / 2, cy + h / 2
        self._add([(x0, y0, cz), (x1, y0, cz), (x1, y1, cz), (x0, y1, cz)], [(0, 0, 1)] * 4,
                  [(0, 1), (1, 1), (1, 0), (0, 0)], [0, 1, 2, 0, 2, 3])


def zone_positions(start, end, rule):
    """Posisi sengkang dari start ke end; rule(pos) → spasi pada posisi tsb."""
    out, p = [], start
    while p <= end + 1e-6:
        out.append(p)
        p += rule(p)
    return out


def build_model(D):
    K, B = D["kolom"], D["balok"]
    c, H = D["cover"], D["H"]
    L = B["L"]
    b = K["b"]; hb = b / 2
    m = {k: Mesh() for k in ("beton", "utama", "sengkang", "dimensi")}

    # --- Beton: 2 kolom (As A-1 di x=0, As A-2 di x=L) + 1 balok di antara muka kolom
    for xc in (0, L):
        m["beton"].box(xc - hb, 0, -hb, xc + hb, H, hb)
    bw, hbm = B["bw"], B["h"]
    m["beton"].box(hb, H - hbm, -bw / 2, L - hb, H, bw / 2)

    # --- Kolom K1: tulangan longitudinal + hoop + crosstie
    dbk, dh, ns, kk = K["db"], K["dh"], int(K["ns"]), int(K["k"])
    o = c + dh + dbk / 2                     # jarak muka → as tulangan
    coords = [-hb + o + i * (b - 2 * o) / (ns - 1) for i in range(ns)]
    a = hb - c - dh / 2                      # setengah sisi hoop (as)
    lo, lu, sLo, sL = K["lo"], K["lu"], K["sLo"], K["sL"]
    hoop_y = zone_positions(50, H - 50, lambda y: sLo if (y < lo or y > lu - lo) else sL)
    inner = coords[1:-1]
    n_cross = max(0, kk - 2)
    cross_lines = inner[:n_cross] if n_cross <= len(inner) else inner
    for xc in (0, L):
        for xi in coords:
            for zi in coords:
                if xi in (coords[0], coords[-1]) or zi in (coords[0], coords[-1]):
                    m["utama"].cyl((xc + xi, 0, zi), (xc + xi, H, zi), dbk / 2)
        for y in hoop_y:
            m["sengkang"].polyline([(xc - a, y, -a), (xc + a, y, -a), (xc + a, y, a), (xc - a, y, a)], dh / 2, closed=True)
            for t in cross_lines:
                m["sengkang"].cyl((xc + t, y + dh, -a), (xc + t, y + dh, a), dh / 2)   # crosstie arah Z
                m["sengkang"].cyl((xc - a, y - dh, t), (xc + a, y - dh, t), dh / 2)   # crosstie arah X

    # --- Balok B1A
    dbb, ds = B["db"], B["ds"]
    yt1 = H - (c + ds + dbb / 2)
    yt2 = yt1 - (dbb + 25)
    yb = H - hbm + (c + ds + dbb / 2)
    zmax = bw / 2 - (c + ds + dbb / 2)
    per_layer = int((bw - 2 * (c + ds) + 25) // (dbb + 25))
    nTT, nTL, nB = int(B["nTT"]), int(B["nTL"]), int(B["nB"])
    lay1 = min(nTT, per_layer); lay2 = nTT - lay1
    zs = lambda n: [0.0] if n == 1 else [-zmax + i * 2 * zmax / (n - 1) for i in range(n)]
    x_hook = -hb + c + dh + dbk + dbb / 2      # ujung tulangan balok di kolom tepi A-1 (dalam tulangan kolom)
    x_end = L + hb - c                         # menembus kolom dalam A-2 (berlanjut ke bentang berikut)
    hook = 12 * dbb
    Le = B["Le"]
    z1 = zs(lay1)
    cont = [z1[0], z1[-1]][:nTL] if nTL >= 2 else [z1[0]]
    for z in z1:
        if z in cont:   # tulangan atas menerus: kait 90° ke bawah di kolom tepi
            m["utama"].polyline([(x_hook, yt1 - hook, z), (x_hook, yt1, z), (x_end, yt1, z)], dbb / 2)
        else:           # tulangan atas tambahan tumpuan (ln/3 dari muka kolom) di kedua ujung
            m["utama"].polyline([(x_hook, yt1 - hook, z), (x_hook, yt1, z), (hb + Le, yt1, z)], dbb / 2)
            m["utama"].cyl((L - hb - Le, yt1, z), (x_end, yt1, z), dbb / 2)
    for z in zs(lay2) if lay2 else []:
        m["utama"].polyline([(x_hook, yt2 - hook, z), (x_hook, yt2, z), (hb + Le, yt2, z)], dbb / 2)
        m["utama"].cyl((L - hb - Le, yt2, z), (x_end, yt2, z), dbb / 2)
    for z in zs(nB):    # tulangan bawah menerus: kait 90° ke atas di kolom tepi
        m["utama"].polyline([(x_hook, yb + hook, z), (x_hook, yb, z), (x_end, yb, z)], dbb / 2)
    if int(B["nS"]) > 0:  # tulangan pinggang
        zsb = bw / 2 - (c + ds + B["dS"] / 2)
        for z in (-zsb, zsb)[: int(B["nS"])]:
            m["utama"].cyl((x_hook, H - hbm / 2, z), (x_end, H - hbm / 2, z), B["dS"] / 2)
    # sengkang balok
    az = bw / 2 - c - ds / 2
    y0s, y1s = H - hbm + c + ds / 2, H - c - ds / 2
    Lt, sT, sLb = B["Lt"], B["sT"], B["sL"]
    xs = zone_positions(hb + 50, L - hb - 50, lambda x: sT if (x - hb < Lt or (L - hb) - x < Lt) else sLb)
    for x in xs:
        m["sengkang"].polyline([(x, y0s, -az), (x, y1s, -az), (x, y1s, az), (x, y0s, az)], ds / 2, closed=True)
        if int(B["kT"]) > 2 and (x - hb < Lt or (L - hb) - x < Lt):
            m["sengkang"].cyl((x + ds, y0s, 0), (x + ds, y1s, 0), ds / 2)

    # --- Dimensi & grid (garis tipis)
    r = 12
    zf = hb + 900
    m["dimensi"].cyl((0, 0, zf), (L, 0, zf), r)                      # dimensi bentang as-as
    for x in (0, L):
        m["dimensi"].cyl((x, -150, zf), (x, 150, zf), r)
        m["dimensi"].cyl((x, 0, -hb - 1400), (x, 0, zf + 400), r * 0.6)  # as grid 1 & 2
    m["dimensi"].cyl((-1600, 0, 0), (L + 1600, 0, 0), r * 0.6)           # as A
    xd = -hb - 700
    m["dimensi"].cyl((xd, 0, hb), (xd, H, hb), r)                    # dimensi tinggi
    for y in (0, H):
        m["dimensi"].cyl((xd - 150, y, hb), (xd + 150, y, hb), r)
    return m, dict(x_hook=x_hook, hoop_count=len(hoop_y), beam_stirrups=len(xs), lay1=lay1, lay2=lay2, zf=zf, xd=xd)


# ---------------------------------------------------------------------------
# 3. LABEL (teks → tekstur PNG)
# ---------------------------------------------------------------------------
def load_font(size, bold=False):
    names = (["DejaVuSans-Bold.ttf", "arialbd.ttf", "Arial Bold.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
              "C:/Windows/Fonts/arialbd.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"] if bold else
             ["DejaVuSans.ttf", "arial.ttf", "Arial.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf",
              "C:/Windows/Fonts/arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"])
    for n in names:
        try:
            return ImageFont.truetype(n, size), True
        except OSError:
            continue
    try:
        return ImageFont.load_default(size=size), False
    except TypeError:
        return ImageFont.load_default(), False


def label_png(title, lines, accent=(220, 60, 30)):
    ft, ok = load_font(44, True)
    fb, _ = load_font(34)
    fix = (lambda s: s) if ok else (lambda s: s.replace("×", "x").replace("–", "-").replace("·", "|").replace("Ø", "D"))
    title, lines = fix(title), [fix(s) for s in lines]
    tmp = ImageDraw.Draw(Image.new("RGBA", (10, 10)))
    w = max([tmp.textlength(title, font=ft)] + [tmp.textlength(s, font=fb) for s in lines]) + 70
    h = 40 + 56 + 46 * len(lines) + 20
    W, Hh = int(2 ** math.ceil(math.log2(w))), int(2 ** math.ceil(math.log2(h)))  # ukuran pangkat 2
    img = Image.new("RGBA", (W, Hh), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((0, 0, w, h), radius=26, fill=(255, 255, 255, 235), outline=(26, 26, 46, 255), width=4)
    d.rounded_rectangle((0, 0, 16, h), radius=8, fill=accent + (255,))
    d.text((36, 30), title, font=ft, fill=(26, 26, 46, 255))
    for i, s in enumerate(lines):
        d.text((36, 30 + 58 + 46 * i), s, font=fb, fill=(40, 40, 40, 255))
    buf = io.BytesIO(); img.save(buf, "PNG")
    return buf.getvalue(), w / W, h / Hh, w, h


def bubble_png(text):
    ft, _ = load_font(120, True)
    img = Image.new("RGBA", (256, 256), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse((8, 8, 248, 248), fill=(255, 255, 255, 240), outline=(26, 26, 46, 255), width=10)
    tw = d.textlength(text, font=ft)
    d.text(((256 - tw) / 2, 58), text, font=ft, fill=(26, 26, 46, 255))
    buf = io.BytesIO(); img.save(buf, "PNG")
    return buf.getvalue(), 1.0, 1.0, 256, 256


# ---------------------------------------------------------------------------
# 4. PENULIS GLB (glTF 2.0 biner) — tanpa pustaka tambahan
# ---------------------------------------------------------------------------
class GLB:
    def __init__(self):
        self.bin = bytearray()
        self.j = {"asset": {"version": "2.0", "generator": "generate_webar.py (Trifecta Tower)"},
                  "scene": 0, "scenes": [{"nodes": []}], "nodes": [], "meshes": [], "materials": [],
                  "accessors": [], "bufferViews": [], "buffers": [], "images": [], "textures": [], "samplers": []}

    def _view(self, data, target=None):
        while len(self.bin) % 4:
            self.bin.append(0)
        v = {"buffer": 0, "byteOffset": len(self.bin), "byteLength": len(data)}
        if target:
            v["target"] = target
        self.bin.extend(data)
        self.j["bufferViews"].append(v)
        return len(self.j["bufferViews"]) - 1

    def _acc(self, arr, typ, comp, target, minmax=False):
        view = self._view(arr.tobytes(), target)
        a = {"bufferView": view, "componentType": comp, "count": int(arr.shape[0]), "type": typ}
        if minmax:
            a["min"] = arr.min(axis=0).tolist(); a["max"] = arr.max(axis=0).tolist()
        self.j["accessors"].append(a)
        return len(self.j["accessors"]) - 1

    def material(self, name, rgba, metal=0.1, rough=0.6, blend=False, double=False, texture=None, emissive=None):
        mat = {"name": name, "pbrMetallicRoughness": {"baseColorFactor": list(rgba), "metallicFactor": metal,
                                                     "roughnessFactor": rough}, "doubleSided": double}
        if blend:
            mat["alphaMode"] = "BLEND"
        if texture is not None:
            mat["pbrMetallicRoughness"]["baseColorTexture"] = {"index": texture}
        if emissive:
            mat["emissiveFactor"] = list(emissive)
        self.j["materials"].append(mat)
        return len(self.j["materials"]) - 1

    def texture(self, png):
        if not self.j["samplers"]:
            self.j["samplers"].append({"magFilter": 9729, "minFilter": 9987, "wrapS": 33071, "wrapT": 33071})
        view = self._view(png)
        self.j["images"].append({"bufferView": view, "mimeType": "image/png"})
        self.j["textures"].append({"sampler": 0, "source": len(self.j["images"]) - 1})
        return len(self.j["textures"]) - 1

    def mesh(self, name, mesh, mat, scale, offset, uv=False):
        P = (np.array(mesh.pos, np.float32) + np.array(offset, np.float32)) * np.float32(scale)
        Nn = np.array(mesh.nor, np.float32)
        I = np.array(mesh.idx, np.uint32)
        attrs = {"POSITION": self._acc(P, "VEC3", 5126, 34962, True), "NORMAL": self._acc(Nn, "VEC3", 5126, 34962)}
        if uv:
            attrs["TEXCOORD_0"] = self._acc(np.array(mesh.uv, np.float32), "VEC2", 5126, 34962)
        ind = self._acc(I, "SCALAR", 5125, 34963)
        self.j["meshes"].append({"name": name, "primitives": [{"attributes": attrs, "indices": ind, "material": mat}]})
        self.j["nodes"].append({"name": name, "mesh": len(self.j["meshes"]) - 1})
        self.j["scenes"][0]["nodes"].append(len(self.j["nodes"]) - 1)

    def save(self, path):
        for k in ("images", "textures", "samplers"):
            if not self.j[k]:
                del self.j[k]
        while len(self.bin) % 4:
            self.bin.append(0)
        self.j["buffers"] = [{"byteLength": len(self.bin)}]
        js = json.dumps(self.j, separators=(",", ":")).encode("utf-8")
        js += b" " * ((4 - len(js) % 4) % 4)
        total = 12 + 8 + len(js) + 8 + len(self.bin)
        with open(path, "wb") as f:
            f.write(struct.pack("<III", 0x46546C67, 2, total))
            f.write(struct.pack("<II", len(js), 0x4E4F534A)); f.write(js)
            f.write(struct.pack("<II", len(self.bin), 0x004E4942)); f.write(bytes(self.bin))


def fmt_m(mm):
    return ("%.2f" % (mm / 1000)).replace(".", ",") + " m"


def build_glb(D, path, scale):
    K, B = D["kolom"], D["balok"]
    H, L = D["H"], B["L"]
    meshes, info = build_model(D)
    g = GLB()
    mats = {
        "beton": g.material("Beton", (0.80, 0.82, 0.86, 0.20), 0.0, 0.9, blend=True, double=True),
        "utama": g.material("Tulangan_Utama", (0.93, 0.33, 0.14, 1.0), 0.4, 0.45),
        "sengkang": g.material("Sengkang", (0.12, 0.42, 0.95, 1.0), 0.4, 0.45),
        "dimensi": g.material("Dimensi", (0.10, 0.10, 0.18, 1.0), 0.0, 0.8),
    }
    # pusatkan model: tengah X & Z di 0, lantai (Y) di 0
    offset = (-L / 2, 0, 0)
    for k, msh in meshes.items():
        g.mesh(k, msh, mats[k], scale / 1000.0, offset)

    zl = K["b"] / 2 + 60                           # bidang label sedikit di depan muka kolom
    labels = [
        ("Label_K1_A1", "K1 · As A-1", ["%d×%d mm · H = %s" % (K["b"], K["b"], fmt_m(H)),
                                         "%d D%d (%d/sisi) · cover %d" % (K["nt"], K["db"], K["ns"], D["cover"]),
                                         "Hoop D%d-%d (lo %d) / D%d-%d" % (K["dh"], K["sLo"], K["lo"], K["dh"], K["sL"])],
         (0, H + 950), (220, 60, 30)),
        ("Label_K1_A2", "K1 · As A-2", ["%d×%d mm · H = %s" % (K["b"], K["b"], fmt_m(H)),
                                         "%d D%d · %d kaki/arah" % (K["nt"], K["db"], K["k"]),
                                         "Hoop D%d-%d / D%d-%d" % (K["dh"], K["sLo"], K["dh"], K["sL"])],
         (L, H + 950), (220, 60, 30)),
        ("Label_B1A", "B1 (B1A) · As A, Grid 1–2", [
            "%d×%d mm · L = %s (as-as), ln = %s" % (B["bw"], B["h"], fmt_m(L), fmt_m(B["ln"])),
            "Tumpuan: atas %dD%d / bawah %dD%d" % (B["nTT"], B["db"], B["nB"], B["db"]),
            "Lapangan: atas %dD%d / bawah %dD%d · pinggang %dD%d" % (B["nTL"], B["db"], B["nB"], B["db"], B["nS"], B["dS"]),
            "Sengkang D%d-%d (%d kaki, %d mm) / D%d-%d" % (B["ds"], B["sT"], B["kT"], B["Lt"], B["ds"], B["sL"])],
         (L / 2, H + 1150), (30, 90, 220)),
        ("Label_Bentang", "Bentang As 1 – As 2", ["%s" % fmt_m(L)], (L / 2, 420), (26, 26, 46)),
        ("Label_Tinggi", "Tinggi tingkat", ["H = %s" % fmt_m(H)], (-K["b"] / 2 - 1500, H / 2), (26, 26, 46)),
        ("Label_Mutu", "Mutu bahan", ["Beton f'c %g MPa" % D["fc"], "Baja fy %g MPa (BjTS)" % D["fy"]],
         (L / 2, H - 1700), (90, 90, 90)),
    ]
    for name, title, lines, (cx, cy), acc in labels:
        png, fu, fv, wpx, hpx = label_png(title, lines, acc)
        tex = g.texture(png)
        mat = g.material(name, (1, 1, 1, 1), 0.0, 1.0, blend=True, double=True, texture=tex, emissive=(0.35, 0.35, 0.35))
        wmm = 2.6 * wpx            # 1 px ≈ 2,6 mm pada skala nyata
        hmm = 2.6 * hpx
        q = Mesh(); q.quad(cx, cy, zl if "Label_K1" not in name else zl, wmm, hmm)
        q.uv = [(0, fv), (fu, fv), (fu, 0), (0, 0)]
        g.mesh(name, q, mat, scale / 1000.0, offset, uv=True)
    for name, text, (cx, cy, cz) in [("Label_Grid_1", "1", (0, 0, -K["b"] / 2 - 1700)),
                                     ("Label_Grid_2", "2", (L, 0, -K["b"] / 2 - 1700)),
                                     ("Label_Grid_A", "A", (-1900, 0, 0))]:
        png, fu, fv, wpx, hpx = bubble_png(text)
        tex = g.texture(png)
        mat = g.material(name, (1, 1, 1, 1), 0.0, 1.0, blend=True, double=True, texture=tex, emissive=(0.35, 0.35, 0.35))
        q = Mesh(); q.quad(cx, cy + 350, cz, 600, 600)
        q.uv = [(0, 1), (1, 1), (1, 0), (0, 0)]
        g.mesh(name, q, mat, scale / 1000.0, offset, uv=True)
    g.save(path)
    width_m = (L + 2 * 1900) * scale / 1000.0
    return info, width_m


# ---------------------------------------------------------------------------
# 5. HALAMAN WEB
# ---------------------------------------------------------------------------
HIRO_URLS = ["https://raw.githubusercontent.com/AR-js-org/AR.js/master/data/images/hiro.png",
             "https://cdn.jsdelivr.net/gh/AR-js-org/AR.js@master/data/images/hiro.png"]

INDEX_HTML = r"""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>WebAR Portal K1–B1–K1 · As A (1–2) · Trifecta Tower</title>
<script type="module" src="https://cdn.jsdelivr.net/npm/@google/model-viewer@3.5.0/dist/model-viewer.min.js"></script>
<style>
  :root{--ink:#1a1a2e;--red:#e0532a;--blue:#1f6bf2;--grey:#9aa0a6;--bg:#f2f3f5}
  *{box-sizing:border-box} body{margin:0;font-family:-apple-system,Segoe UI,Roboto,Arial,sans-serif;background:var(--bg);color:var(--ink)}
  .stage{position:relative;height:62vh;min-height:380px}
  model-viewer{width:100%;height:100%;background:linear-gradient(#eef0f3,#e3e6ea);--poster-color:transparent}
  .title{position:absolute;left:14px;top:14px;background:var(--ink);color:#fff;border-radius:18px;padding:10px 16px;z-index:5;max-width:75%}
  .title b{font-size:17px;display:block} .title span{font-size:12.5px;opacity:.85}
  .reset{position:absolute;right:14px;top:14px;width:46px;height:46px;border-radius:14px;border:0;background:#fff;font-size:20px;z-index:5;box-shadow:0 2px 8px #0002}
  .chips{position:absolute;left:12px;top:84px;display:flex;gap:8px;flex-wrap:wrap;z-index:5}
  .chip{border:0;border-radius:999px;background:#fff;padding:8px 13px;font-size:13.5px;font-weight:600;box-shadow:0 1px 5px #0002;cursor:pointer}
  .chip i{display:inline-block;width:11px;height:11px;border-radius:50%;margin-right:6px;vertical-align:-1px}
  .chip.off{opacity:.4;text-decoration:line-through}
  .sheet{background:#fff;border-radius:22px 22px 0 0;margin-top:-18px;position:relative;padding:18px 16px 28px;box-shadow:0 -4px 16px #0001}
  .hd{display:flex;gap:12px;align-items:center;margin-bottom:12px}
  .badge{background:var(--ink);color:#fff;border-radius:14px;padding:12px 12px;font-weight:800;font-size:16px}
  .hd h2{margin:0;font-size:19px} .hd p{margin:2px 0 0;color:#555;font-size:13.5px}
  .grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin:10px 0}
  .card{border:1px solid #e3e3e3;border-radius:14px;padding:11px 12px}
  .card small{letter-spacing:.06em;color:#666;font-size:11px;text-transform:uppercase}
  .card b{display:block;font-size:17px;margin-top:3px} .card span{font-size:12.5px;color:#555}
  .card.r{border-left:5px solid var(--red)} .card.bl{border-left:5px solid var(--blue)}
  .btn{display:flex;align-items:center;justify-content:center;gap:10px;width:100%;border-radius:14px;padding:15px;font-size:16.5px;font-weight:700;border:0;margin-top:10px;cursor:pointer;text-decoration:none}
  .btn.dark{background:var(--ink);color:#fff} .btn.light{background:#fff;color:var(--ink);border:1.5px solid #d6d6d6}
  .note{font-size:12.5px;color:#666;margin-top:10px;line-height:1.5}
  table{width:100%;border-collapse:collapse;font-size:12.5px;margin-top:8px} td,th{border-bottom:1px solid #eee;padding:6px 4px;text-align:left;vertical-align:top}
  details summary{cursor:pointer;font-weight:700;margin-top:14px}
  #msg{display:none;background:#fff4e5;border:1px solid #ffd59e;border-radius:12px;padding:10px;font-size:13px;margin-top:10px}
  button[slot=ar-button]{display:none}
</style>
</head>
<body>
<div class="stage">
  <model-viewer id="mv" src="__GLB__" alt="Portal 2 kolom K1 + balok B1A As A grid 1-2"
      ar ar-modes="webxr scene-viewer quick-look" ar-scale="auto" ar-placement="floor"
      camera-controls touch-action="pan-y" shadow-intensity="0.6" exposure="1.05"
      camera-orbit="25deg 72deg auto" interaction-prompt="auto">
    <button slot="ar-button"></button>
  </model-viewer>
  <div class="title"><b>Portal K1 – B1 – K1 · As A (1–2)</b><span>Visualisasi 3D &amp; AR Beton Bertulang · Trifecta Tower</span></div>
  <button class="reset" title="Reset kamera" onclick="resetCam()">⟲</button>
  <div class="chips">
    <button class="chip" data-g="Beton"><i style="background:var(--grey)"></i>Beton</button>
    <button class="chip" data-g="Tulangan_Utama"><i style="background:var(--red)"></i>Tulangan Utama</button>
    <button class="chip" data-g="Sengkang"><i style="background:var(--blue)"></i>Sengkang</button>
    <button class="chip" data-g="Label"><i style="background:#fff;border:2px solid var(--ink)"></i>Label</button>
  </div>
</div>
<div class="sheet">
  <div class="hd"><div class="badge">A1–A2</div>
    <div><h2>K1 (As A-1 &amp; A-2) + B1A (As A, Grid 1–2)</h2><p>Lt.1 · ±0,00 s.d. +__HM__ · data: __SRC__</p></div></div>
  <div class="grid">
    <div class="card"><small>Mutu beton</small><b>f'c __FC__ MPa</b></div>
    <div class="card"><small>Mutu baja</small><b>fy __FY__ MPa</b><span>BjTS __FY__ (ulir)</span></div>
    <div class="card r"><small>Kolom K1 __KB__×__KB__</small><b>__KNT__-D__KDB__</b><span>As = __KAS__ mm² · ρ = __KRHO__%</span></div>
    <div class="card bl"><small>Hoop kolom</small><b>D__KDH__-__KSLO__/__KSL__</b><span>zona lo __KLO__ mm / lapangan</span></div>
    <div class="card r"><small>Balok B1A __BBW__×__BH__</small><b>__BNTT__D__BDB__ / __BNB__D__BDB__</b><span>tumpuan atas / bawah · lap. __BNTL__D__BDB__ / __BNB__D__BDB__</span></div>
    <div class="card bl"><small>Sengkang balok</small><b>D__BDS__-__BST__/__BSL__</b><span>__BKT__ kaki sepanjang __BLT__ mm / lapangan</span></div>
  </div>
  <button class="btn dark" onclick="startAR()">&#x2B22; Lihat di Ruangan Anda (AR)</button>
  <a class="btn light" href="ar-marker.html">&#x1F4F7; Mode Marker (AR.js · marker HIRO)</a>
  <a class="btn light" href="marker.html">&#x1F5A8; Buka / cetak marker HIRO</a>
  <div id="msg"></div>
  <details><summary>Lihat detail lengkap</summary>
    <table>
      <tr><th>Item</th><th>Nilai (dari Excel)</th></tr>
      __ROWS__
    </table>
  </details>
</div>
<script>
const mv = document.getElementById('mv');
const state = {Beton:true, Tulangan_Utama:true, Sengkang:true, Label:true};
const base = {};
mv.addEventListener('load', () => {
  for (const m of mv.model.materials) base[m.name] = m.pbrMetallicRoughness.baseColorFactor.slice();
});
function setGroup(g, on){
  for (const m of mv.model.materials){
    const hit = (g === 'Label') ? (m.name.startsWith('Label') || m.name === 'Dimensi') : m.name === g;
    if (!hit) continue;
    const c = base[m.name].slice();
    if (!on){ m.setAlphaMode('BLEND'); c[3] = 0; }
    else if (m.name !== 'Beton' && !m.name.startsWith('Label')) m.setAlphaMode('OPAQUE');
    m.pbrMetallicRoughness.setBaseColorFactor(c);
  }
}
document.querySelectorAll('.chip').forEach(b => b.onclick = () => {
  const g = b.dataset.g; state[g] = !state[g]; b.classList.toggle('off', !state[g]); setGroup(g, state[g]);
});
function resetCam(){ mv.cameraOrbit = '25deg 72deg auto'; mv.cameraTarget = 'auto auto auto'; mv.fieldOfView = 'auto'; }
function startAR(){
  const msg = document.getElementById('msg');
  if (mv.canActivateAR){ mv.activateAR(); return; }
  msg.style.display = 'block';
  msg.innerHTML = 'AR permukaan belum didukung di perangkat/browser ini (umumnya laptop). Buka halaman ini di HP: <b>Android → Chrome</b> (ARCore/Google Play Services for AR) atau <b>iPhone → Safari</b>. Alternatif: <a href="ar-marker.html">Mode Marker</a>.';
}
mv.addEventListener('ar-status', e => {
  if (e.detail.status === 'failed'){ const m = document.getElementById('msg'); m.style.display='block'; m.textContent='Sesi AR gagal dimulai. Pastikan izin kamera diberikan dan halaman dibuka lewat HTTPS (GitHub Pages).'; }
});
</script>
</body>
</html>
"""

MARKER_AR_HTML = r"""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>AR Marker HIRO · Portal K1–B1–K1 As A (1–2)</title>
<script src="https://aframe.io/releases/1.4.2/aframe.min.js"></script>
<script src="https://cdn.jsdelivr.net/gh/AR-js-org/AR.js@3.4.5/aframe/build/aframe-ar.js"></script>
<style>
  body{margin:0;overflow:hidden;font-family:-apple-system,Segoe UI,Roboto,Arial,sans-serif}
  #hud{position:fixed;left:10px;right:10px;top:10px;z-index:10;background:#1a1a2ee6;color:#fff;border-radius:14px;padding:10px 14px;font-size:14px}
  #hud b{display:block;font-size:15.5px} #hud a{color:#9cc3ff}
  #ctl{position:fixed;left:10px;right:10px;bottom:70px;z-index:10;display:flex;gap:8px;justify-content:center;flex-wrap:wrap}
  #ctl button{border:0;border-radius:999px;padding:10px 14px;font-weight:700;font-size:14px;background:#fff;color:#1a1a2e;box-shadow:0 2px 8px #0004}
  #ctl button.on{background:#1a1a2e;color:#fff}
  #found{position:fixed;bottom:16px;left:50%;transform:translateX(-50%);z-index:10;background:#fff;color:#1a1a2e;border-radius:999px;padding:9px 16px;font-weight:700;font-size:14px;box-shadow:0 2px 10px #0004}
</style>
</head>
<body>
<div id="hud"><b>Portal K1 – B1A – K1 · As A, Grid 1–2</b>
  Arahkan kamera ke <b style="display:inline">marker HIRO</b> (<a href="marker.html">buka marker</a>) dari jarak 30–60 cm. Pilih posisi marker di tombol bawah, lalu lihat dari samping/serong. · <a href="index.html">Kembali ke 3D</a></div>
<div id="ctl">
  <button id="bTegak" class="on">Marker di layar (tegak)</button>
  <button id="bDatar">Marker di meja (datar)</button>
  <button id="bMin">−</button><button id="bPlus">+</button>
</div>
<div id="found">Mencari marker HIRO…</div>
<a-scene embedded vr-mode-ui="enabled: false" renderer="logarithmicDepthBuffer: true; antialias: true; alpha: true"
         arjs="sourceType: webcam; debugUIEnabled: false; trackingMethod: best; patternRatio: 0.5">
  <a-assets><a-asset-item id="portal" src="__GLB__"></a-asset-item></a-assets>
  <a-marker preset="hiro" smooth="true" smoothCount="8" smoothTolerance="0.01" smoothThreshold="5" emitevents="true" id="mk">
    <a-entity id="holder" position="0 0 0" rotation="-90 0 0">
      <a-entity id="model" gltf-model="#portal" scale="__S__ __S__ __S__" position="0 0 0"></a-entity>
    </a-entity>
  </a-marker>
  <a-entity camera></a-entity>
</a-scene>
<script>
  const mk = document.getElementById('mk'), f = document.getElementById('found');
  mk.addEventListener('markerFound', () => { f.textContent = 'Marker terdeteksi ✓'; f.style.background = '#d8f5dd'; });
  mk.addEventListener('markerLost', () => { f.textContent = 'Mencari marker HIRO…'; f.style.background = '#fff'; });
  // Model: lebar __W__ m pada skala dasar; tinggi __HH__ m. 1 satuan = lebar marker.
  const S0 = __S__, HH = __HH__;
  let k = 1, mode = 'tegak';
  const holder = document.getElementById('holder'), model = document.getElementById('model');
  function apply(){
    const s = S0 * k, h = HH * s;
    model.setAttribute('scale', s + ' ' + s + ' ' + s);
    if (mode === 'tegak'){   // marker di layar tegak: kolom berdiri searah atas-layar
      holder.setAttribute('rotation', '-90 0 0'); holder.setAttribute('position', '0 0 ' + (h / 2));
    } else {                 // marker datar di meja: kolom berdiri ke atas
      holder.setAttribute('rotation', '0 0 0'); holder.setAttribute('position', '0 0 0');
    }
    document.getElementById('bTegak').classList.toggle('on', mode === 'tegak');
    document.getElementById('bDatar').classList.toggle('on', mode === 'datar');
  }
  document.getElementById('bTegak').onclick = () => { mode = 'tegak'; apply(); };
  document.getElementById('bDatar').onclick = () => { mode = 'datar'; apply(); };
  document.getElementById('bPlus').onclick = () => { k *= 1.25; apply(); };
  document.getElementById('bMin').onclick = () => { k /= 1.25; apply(); };
  document.querySelector('a-scene').addEventListener('loaded', apply);
  setTimeout(() => {
    if (!document.querySelector('video')) document.getElementById('hud').innerHTML +=
      '<br><b style="color:#ffb3b3">Kamera tidak aktif.</b> Izinkan akses kamera & buka lewat HTTPS. <a href="index.html">Pakai viewer 3D</a>.';
  }, 6000);
</script>
</body>
</html>
"""

MARKER_PAGE_HTML = r"""<!DOCTYPE html>
<html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Marker HIRO · WebAR Trifecta Tower</title>
<style>body{font-family:-apple-system,Segoe UI,Roboto,Arial,sans-serif;text-align:center;margin:0;padding:24px;background:#fff;color:#1a1a2e}
img{width:min(80vw,420px);height:auto;image-rendering:pixelated;margin:18px auto;display:block}
p{max-width:560px;margin:8px auto;line-height:1.5;font-size:15px} a{color:#1f6bf2}
@media print{.np{display:none} img{width:12cm}}</style></head>
<body>
<h2>Marker HIRO — Portal K1–B1A–K1 (As A, Grid 1–2)</h2>
<img src="__HIRO__" alt="Marker HIRO">
<p class="np">Cetak di kertas putih (lebar marker hitam 10–15 cm, jangan diperkecil/terpotong) <b>atau</b> tampilkan halaman ini di layar laptop/HP lain dengan kecerahan penuh. Pastikan bingkai putih di sekeliling kotak hitam ikut terlihat.</p>
<p class="np">Lalu buka <a href="ar-marker.html">ar-marker.html</a> di HP dan arahkan kamera ke marker.</p>
<p class="np"><button onclick="print()">Cetak marker</button></p>
</body></html>
"""


def fill(tpl, mp):
    for k, v in mp.items():
        tpl = tpl.replace(k, str(v))
    return tpl


def try_download(urls, dst):
    for u in urls:
        try:
            with urllib.request.urlopen(u, timeout=10) as r:
                data = r.read()
            if data[:8] == b"\x89PNG\r\n\x1a\n":
                open(dst, "wb").write(data)
                return True
        except Exception:
            continue
    return False


def main():
    ap = argparse.ArgumentParser(description="Generator WebAR portal K1–B1A–K1 (As A, Grid 1–2) dari Excel Trifecta Tower")
    ap.add_argument("--excel", default="KEL. 3 - TRIFECTA TOWER - EKREK UTS - REVISI TULANGAN MC.xlsx")
    ap.add_argument("--out", default="docs")
    ap.add_argument("--scale", type=float, default=0.05, help="skala model AR (0.05 = 1:20; 1.0 = ukuran nyata)")
    args = ap.parse_args()

    D, src = read_excel(args.excel)
    K, B = D["kolom"], D["balok"]
    os.makedirs(args.out, exist_ok=True)
    glb_name = "portal_A1-A2.glb"
    info, width_m = build_glb(D, os.path.join(args.out, glb_name), args.scale)
    open(os.path.join(args.out, ".nojekyll"), "w").close()

    As_k = K["nt"] * math.pi * K["db"] ** 2 / 4
    rows = [
        ("Proyeksi As", "Kolom K1 di As A-1 & As A-2; Balok B1 (tipe B1A) di As A antara Grid 1–2; Lt.1"),
        ("Tinggi tingkat H", "%d mm" % D["H"]), ("Selimut beton", "%d mm (ke sengkang)" % D["cover"]),
        ("K1 penampang", "%d × %d mm" % (K["b"], K["b"])),
        ("K1 tulangan utama", "%d D%d (%d per sisi), As = %.0f mm², ρ = %.2f%%" % (K["nt"], K["db"], K["ns"], As_k, 100 * As_k / K["b"] ** 2)),
        ("K1 hoop/crosstie", "D%d-%d sepanjang lo = %d mm (atas & bawah, joint, lewatan) / D%d-%d lapangan; %d kaki per arah" % (K["dh"], K["sLo"], K["lo"], K["dh"], K["sL"], K["k"])),
        ("K1 lewatan", "ls = %d mm di ½ tinggi tengah (lu = %d mm)" % (K["ls"], K["lu"])),
        ("B1A penampang", "%d × %d mm, L = %d mm (as-as), ln = %d mm" % (B["bw"], B["h"], B["L"], B["ln"])),
        ("B1A tumpuan", "atas %d D%d (%d lapis 1 + %d lapis 2) / bawah %d D%d" % (B["nTT"], B["db"], info["lay1"], info["lay2"], B["nB"], B["db"])),
        ("B1A lapangan", "atas %d D%d / bawah %d D%d; pinggang %d D%d" % (B["nTL"], B["db"], B["nB"], B["db"], B["nS"], B["dS"])),
        ("B1A tul. tambahan atas", "%d mm dari muka kolom (ln/3)" % B["Le"]),
        ("B1A sengkang", "D%d-%d (%d kaki) sepanjang %d mm dari muka kolom / D%d-%d lapangan" % (B["ds"], B["sT"], B["kT"], B["Lt"], B["ds"], B["sL"])),
        ("B1A sambungan", "ls atas %d mm, ls bawah %d mm; kait 90° (12d) ke kolom tepi As A-1" % (B["lsT"], B["lsB"])),
        ("Jumlah sengkang dimodelkan", "%d hoop per kolom, %d sengkang balok" % (info["hoop_count"], info["beam_stirrups"])),
    ]
    rows_html = "\n      ".join("<tr><td>%s</td><td>%s</td></tr>" % r for r in rows)
    mp = {"__GLB__": glb_name, "__HM__": fmt_m(D["H"]), "__SRC__": (src["file"] or "nilai cadangan") + (" › " + src["sheet"] if src["sheet"] else ""),
          "__FC__": "%g" % D["fc"], "__FY__": "%g" % D["fy"], "__KB__": K["b"], "__KNT__": K["nt"], "__KDB__": K["db"],
          "__KAS__": "{:,.0f}".format(As_k).replace(",", "."), "__KRHO__": ("%.2f" % (100 * As_k / K["b"] ** 2)).replace(".", ","),
          "__KDH__": K["dh"], "__KSLO__": K["sLo"], "__KSL__": K["sL"], "__KLO__": K["lo"],
          "__BBW__": B["bw"], "__BH__": B["h"], "__BNTT__": B["nTT"], "__BNB__": B["nB"], "__BNTL__": B["nTL"], "__BDB__": B["db"],
          "__BDS__": B["ds"], "__BST__": B["sT"], "__BSL__": B["sL"], "__BKT__": B["kT"], "__BLT__": B["Lt"], "__ROWS__": rows_html}
    open(os.path.join(args.out, "index.html"), "w", encoding="utf-8").write(fill(INDEX_HTML, mp))

    marker_scale = round(1.6 / width_m, 3)   # lebar model ≈ 1,6 × lebar marker (bisa diubah dengan tombol +/−)
    height_m = D["H"] * args.scale / 1000.0
    open(os.path.join(args.out, "ar-marker.html"), "w", encoding="utf-8").write(
        fill(MARKER_AR_HTML, {"__GLB__": glb_name, "__S__": marker_scale, "__HH__": round(height_m, 4),
                              "__W__": round(width_m, 3)}))
    hiro_local = os.path.join(args.out, "hiro.png")
    hiro_src = "hiro.png" if try_download(HIRO_URLS, hiro_local) else HIRO_URLS[0]
    open(os.path.join(args.out, "marker.html"), "w", encoding="utf-8").write(fill(MARKER_PAGE_HTML, {"__HIRO__": hiro_src}))

    json.dump({"proyeksi": {"kolom": ["As A-1", "As A-2"], "balok": "As A, Grid 1–2 (B1 tipe B1A)", "lantai": "Lt.1 (±0,00 – +4,00 m)"},
               "sumber": src, "data": D, "model": {"scale": args.scale, "lebar_model_m": round(width_m, 3), **info}},
              open(os.path.join(args.out, "data.json"), "w", encoding="utf-8"), indent=2, ensure_ascii=False)

    print("✓ Selesai → folder '%s'" % args.out)
    print("  Sumber data :", src["file"] or "nilai cadangan", "/", src["sheet"])
    print("  K1  : %d×%d, %dD%d, hoop D%d-%d/%d" % (K["b"], K["b"], K["nt"], K["db"], K["dh"], K["sLo"], K["sL"]))
    print("  B1A : %d×%d, L=%d, tump %dD%d/%dD%d, sengkang D%d-%d/%d" % (B["bw"], B["h"], B["L"], B["nTT"], B["db"], B["nB"], B["db"], B["ds"], B["sT"], B["sL"]))
    print("  Model GLB: lebar ±%.2f m pada skala %g; marker HIRO: %s" % (width_m, args.scale, "lokal (hiro.png)" if hiro_src == "hiro.png" else "tautan online"))


if __name__ == "__main__":
    sys.exit(main())
