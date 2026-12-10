// URL /exec dari Apps Script "Dhiascent Stok API".
window.DHIA_CONFIG = {
  // Gambar produk sebenar (pilihan): 'id-produk': 'icons/produk/nama-fail.jpg'
  PHOTOS: {
      "roses-11ml": "icons/produk/roses-11ml.jpg",
      "black-sweet-11ml": "icons/produk/black-sweet-11ml.jpg",
      "amour-luxe-11ml": "icons/produk/amour-luxe-11ml.jpg",
      "iron-monarch-11ml": "icons/produk/iron-monarch-11ml.jpg",
      "golden-majesty-11ml": "icons/produk/golden-majesty-11ml.jpg",
      "roses-3ml": "icons/produk/roses-3ml.jpg",
      "black-sweet-3ml": "icons/produk/black-sweet-3ml.jpg",
      "amour-luxe-3ml": "icons/produk/amour-luxe-3ml.jpg",
      "iron-monarch-3ml": "icons/produk/iron-monarch-3ml.jpg",
      "golden-majesty-3ml": "icons/produk/golden-majesty-3ml.jpg",
      "kasturi-kijang-kk": "icons/produk/kasturi-kijang-kk.jpg",
      "air-freshener": "icons/produk/air-freshener.jpg",
      "getaran-aura-ga": "icons/produk/getaran-aura-ga.jpg",
      "sabun-segak": "icons/produk/sabun-segak.jpg",
      "set-sinaran": "icons/produk/set-sinaran.jpg"
  },
  // Senarai platform untuk Masuk balik (return) — boleh tambah/ubah
  PLATFORMS: ['Shopee', 'TikTok Shop', 'Lazada', 'Website', 'WhatsApp / Agen', 'Lain-lain'],
  // Hari cuti mingguan pasukan (0=Ahad … 5=Jumaat, 6=Sabtu) — tiada tugasan SOP pada hari ini
  OFF_DAYS: [5],
  API_URL: 'https://script.google.com/macros/s/AKfycbzl7PR2XOfEqdde-q5OKPMXQygsfsimr1A57gCOIPbuuPWo7ZNEPihll4oUyonl8Dk4/exec'
};
