const KETEMU_CONFIG = Object.freeze({
  APP_NAME: "KETEMU",
  TAGLINE_PRIMARY: "Barang Hilang? Saatnya KETEMU.",
  TAGLINE_SECONDARY: "Setiap Barang Punya Kesempatan untuk Kembali.",
  VERSION: "1.0.0",

  /**
   * GANTI URL INI setelah melakukan Deploy -> New Deployment -> Web App di Google Apps Script.
   * Execute as: Me | Who has access: Anyone
   */
  API_BASE_URL: "https://script.google.com/macros/s/AKfycbwrOQvXxFY4P74Y-alq7tXD1dlZ2UhPrknUqglyUIv6BGeuIrIslNO9suZ4unvN6mki/exec",

  // Pengaturan Sesi & Keamanan
  SESSION_STORAGE_KEY: "ketemu_session_token",
  USER_CACHE_KEY: "ketemu_user_profile",
  MAX_UPLOAD_SIZE_MB: 3,
  ALLOWED_IMAGE_TYPES: ["image/jpeg", "image/png", "image/webp"],

  // Pengaturan Peta Default (DKI Jakarta - Monas Center)
 MAP_DEFAULT: {
  CENTER: [-6.2088, 106.8456],
  ZOOM: 11,
  TILE_URL: "https://mt{s}.google.com/vt/lyrs=m&x={x}&y={y}&z={z}",
  ATTRIBUTION: "&copy; Google Maps"
},
CITIES: [
    "Jakarta Pusat",
    "Jakarta Selatan",
    "Jakarta Barat",
    "Jakarta Timur",
    "Jakarta Utara",
    "Kabupaten Administrasi Kepulauan Seribu"
  ],
  // Wilayah Peluncuran Awal (Arsitektur multi-provinsi siap ekspansi)
  REGIONS: {
    "DKI Jakarta": [
      { id: "REG-JKT-PUS", name: "Jakarta Pusat", lat: -6.186486, lng: 106.834091 },
      { id: "REG-JKT-UTR", name: "Jakarta Utara", lat: -6.138414, lng: 106.863956 },
      { id: "REG-JKT-BRT", name: "Jakarta Barat", lat: -6.167431, lng: 106.763724 },
      { id: "REG-JKT-SLT", name: "Jakarta Selatan", lat: -6.261493, lng: 106.810600 },
      { id: "REG-JKT-TMR", name: "Jakarta Timur", lat: -6.225014, lng: 106.900447 },
      { id: "REG-JKT-KPS", name: "Kabupaten Administrasi Kepulauan Seribu", lat: -5.798527, lng: 106.498119 }
    ]
  },

  // Kategori Barang Resmi KETEMU
  CATEGORIES: [
    { id: "CAT-01", name: "Dompet dan uang", icon: "fa-wallet" },
    { id: "CAT-02", name: "Smartphone", icon: "fa-mobile-screen-button" },
    { id: "CAT-03", name: "Laptop dan elektronik", icon: "fa-laptop" },
    { id: "CAT-04", name: "Tas dan koper", icon: "fa-briefcase" },
    { id: "CAT-05", name: "Kartu identitas", icon: "fa-id-card" },
    { id: "CAT-06", name: "Dokumen", icon: "fa-file-lines" },
    { id: "CAT-07", name: "Kunci kendaraan", icon: "fa-key" },
    { id: "CAT-08", name: "Perhiasan", icon: "fa-gem" },
    { id: "CAT-09", name: "Aksesori", icon: "fa-glasses" },
    { id: "CAT-10", name: "Pakaian", icon: "fa-shirt" },
    { id: "CAT-11", name: "Barang lainnya", icon: "fa-box-open" }
  ],

  // Bobot Algoritma Smart Match (Transparan)
  SMART_MATCH_WEIGHTS: {
    CATEGORY: 30,
    COLOR: 20,
    BRAND: 15,
    LOCATION: 20,
    DATE: 10,
    DESCRIPTION: 5
  }
});