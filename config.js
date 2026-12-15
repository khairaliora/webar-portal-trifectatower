// PENGATURAN WEBAR: cukup ubah file ini, HTML tidak perlu disentuh.
window.CONFIG = {
  // Nama file model. Huruf besar/kecil harus sama persis dengan file di GitHub.
  // MODEL = mulai elevasi ±0,00 (tanpa pondasi dan sloof). MODEL_PONDASI = lengkap dengan pondasi dan sloof.
  MODEL: "struktur-rata-elevasi0.glb",
  MODEL_PONDASI: "struktur-rata-pondasi.glb",

  // Panjang sisi terpanjang model saat mode "Maket" di AR (meter). 0.7 = 70 cm, muat di meja.
  PANJANG_MAKET_M: 0.7,

  // Biarkan null bila skala Blender sudah benar (ukuran tampil di halaman web).
  // Bila salah satuan (mis. terbaca 9900 m), isi panjang asli sisi terpanjang model, mis. 9.9
  PANJANG_ASLI_M: null,

  // Ukuran model di atas marker HIRO: 2.4 = 2,4 kali lebar marker.
  UKURAN_DI_MARKER: 2.4,

  // Ganti nama tombol lapisan (opsional). Kiri = nama material di Blender, kanan = nama tampil.
  // Beberapa material dengan nama tampil yang sama akan digabung menjadi satu tombol.
  NAMA_LAPISAN: {
    // "Material.001": "Beton",
    // "Material.002": "Tulangan Utama",
    // "Material.003": "Sengkang",
  },

  // Lapisan yang langsung transparan saat dibuka (dicocokkan dengan sebagian nama).
  AWAL_TRANSPARAN: ["beton", "concrete"],
  TINGKAT_TRANSPARAN: 0.25,
};
