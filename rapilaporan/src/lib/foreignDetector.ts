import { isLatinAcademicTermForEnglishDoc } from "./aiAnalyzerTypes";

export interface ForeignSpan {
  start: number;
  end: number;
  term: string;
  kind: "word" | "phrase" | "sentence";
}

export interface HybridForeignOptions {
  aiAuthoritative?: boolean;
  supplementCuratedTerms?: boolean;
  aiProperNouns?: string[];
  aiItalicTerms?: string[];
  aiExcludeTerms?: string[];
}

interface TextRange {
  start: number;
  end: number;
}

const INDONESIAN_STOPWORDS = new Set([
  "yang", "dan", "di", "ke", "dari", "pada", "untuk", "dengan", "adalah",
  "ini", "itu", "dalam", "tersebut", "sebagai", "oleh", "atau", "akan",
  "dapat", "tidak", "karena", "sehingga", "telah", "merupakan", "berdasarkan",
  "antara", "serta", "terhadap", "melalui", "secara", "yaitu", "yakni",
  "bahwa", "jika", "apabila", "saat", "sedang", "sudah", "belum", "harus",
  "bisa", "masih", "hanya", "juga", "agar", "supaya", "sedangkan", "namun",
  "tetapi", "ketika", "bila", "bagi", "atas", "tentang", "sampai", "hingga",
  "lebih", "kurang", "sangat", "paling", "semua", "setiap", "para", "kita",
  "kami", "mereka", "saya", "anda", "bagian", "bab", "tabel", "gambar",
  "penelitian", "sistem", "laporan", "hasil", "metode", "analisis",
  "pengamatan", "kegiatan", "perusahaan", "aplikasi", "penggunaan", "masalah",
  "tujuan", "kesimpulan", "saran", "pembahasan", "latar", "belakang",
]);

const ENGLISH_STOPWORDS = new Set([
  "the", "of", "and", "to", "in", "is", "are", "was", "were", "am", "be",
  "been", "being", "that", "this", "these", "those", "for", "with", "from",
  "by", "on", "at", "an", "a", "have", "has", "had", "do", "does", "did",
  "will", "would", "shall", "should", "can", "could", "may", "might", "must",
  "not", "no", "which", "who", "whom", "whose", "where", "when", "while",
  "why", "how", "if", "unless", "because", "although", "though", "since",
  "until", "between", "among", "through", "about", "against", "into",
  "during", "before", "after", "above", "below", "under", "over", "its",
  "their", "our", "your", "his", "her", "they", "them", "we", "you", "as",
  "than", "or", "but", "nor", "so", "yet", "only", "also", "very", "more",
  "most", "such", "each", "every", "both", "all", "any", "some", "other",
  "another", "same", "different", "across", "along", "around", "within",
  "without", "toward", "towards", "upon", "via", "besides", "beyond",
  "despite", "except", "inside", "outside", "regarding", "throughout",
  "underneath", "whereas", "whether", "using", "based", "however",
  "therefore", "moreover", "study", "research", "results", "discussion",
  "conclusion", "introduction", "table", "figure",
]);

// Kata khas bahasa Indonesia (tidak bertabrakan dengan kata bahasa Inggris umum)
const ID_ONLY_WORDS = new Set([
  ...INDONESIAN_STOPWORDS,
  "dia", "ia", "beliau", "sini", "situ", "sana", "mana", "siapa", "apa",
  "mengapa", "kenapa", "bagaimana", "kapan", "berapa", "bukan", "jangan",
  "pernah", "lagi", "baru", "lama", "dulu", "nanti", "sekarang", "kemarin",
  "besok", "lusa", "pagi", "siang", "sore", "malam", "hari", "minggu",
  "bulan", "tahun", "abad", "zaman", "jam", "menit", "detik", "waktu",
  "masa", "kala", "sewaktu", "selama", "sebelum", "sesudah", "setelah",
  "sejak", "mulai", "akhir", "awal", "tengah", "bawah", "depan", "samping",
  "luar", "kiri", "kanan", "utara", "selatan", "timur", "barat", "pusat",
  "utama", "pokok", "inti", "dasar", "asal", "maksud", "makna", "arti",
  "guna", "manfaat", "faedah", "dampak", "akibat", "sebab", "alasan",
  "syarat", "aturan", "kaidah", "hukum", "norma", "nilai", "bobot", "kadar",
  "mutu", "taraf", "tingkat", "derajat", "jenjang", "tahap", "langkah",
  "cara", "jalan", "jalur", "arah", "pola", "corak", "bentuk", "wujud",
  "rupa", "jenis", "macam", "ragam", "sifat", "ciri", "watak", "sikap",
  "perilaku", "tindakan", "usaha", "kerja", "tugas", "fungsi", "peran",
  "wajib", "hak", "wewenang", "tanggung", "jawab", "kendala", "hambatan",
  "tantangan", "peluang", "potensi", "sumber", "daya", "bahan", "alat",
  "sarana", "prasarana", "wadah", "tempat", "ruang", "wilayah", "daerah",
  "kota", "desa", "negeri", "negara", "bangsa", "rakyat", "warga",
  "masyarakat", "umat", "kaum", "pihak", "kalangan", "golongan", "kelompok",
  "anggota", "ketua", "wakil", "pimpinan", "pegawai", "karyawan", "pekerja",
  "buruh", "petani", "pedagang", "guru", "dosen", "murid", "siswa",
  "mahasiswa", "penulis", "penyusun", "peneliti", "penguji", "pembimbing",
  "pendidik", "pelajar", "anak", "orang", "manusia", "pria", "wanita",
  "lelaki", "perempuan", "ayah", "ibu", "kakak", "adik", "keluarga",
  "teman", "rekan", "mitra", "sahabat", "lawan", "musuh", "tamu", "wajah",
  "mata", "tangan", "kaki", "kepala", "tubuh", "badan", "jiwa", "hati",
  "otak", "akal", "pikiran", "ilmu", "pengetahuan", "wawasan", "pengalaman",
  "keterampilan", "keahlian", "kemampuan", "bakat", "minat", "hobi", "karya",
  "cipta", "karsa", "rasa", "kata", "kalimat", "paragraf", "subbab",
  "judul", "daftar", "isi", "grafik", "bagan", "peta", "lampiran",
  "catatan", "surat", "berkas", "naskah", "buku", "kitab", "kamus",
  "majalah", "koran", "berita", "kabar", "pesan", "suara", "bunyi", "warna",
  "cahaya", "sinar", "api", "air", "tanah", "batu", "kayu", "besi", "emas",
  "perak", "uang", "harta", "biaya", "harga", "tarif", "pajak", "utang",
  "piutang", "laba", "rugi", "untung", "omzet", "gaji", "upah", "hadiah",
  "bantuan", "dana", "kas", "toko", "warung", "pasar", "gedung", "kantor",
  "pabrik", "rumah", "sekolah", "kampus", "asrama", "masjid", "gereja",
  "jembatan", "pelabuhan", "bandara", "stasiun", "terminal", "mobil",
  "kereta", "kapal", "pesawat", "sepeda", "truk", "mesin", "listrik",
  "energi", "panas", "dingin", "suhu", "iklim", "cuaca", "hujan", "angin",
  "awan", "langit", "bumi", "matahari", "bintang", "gunung", "laut",
  "sungai", "danau", "hutan", "pohon", "daun", "bunga", "buah", "akar",
  "benih", "hewan", "ikan", "burung", "makanan", "minuman", "obat",
  "penyakit", "sehat", "sakit", "kuat", "lemah", "cepat", "lambat", "tepat",
  "akurat", "benar", "salah", "betul", "keliru", "baik", "bagus", "indah",
  "cantik", "elok", "rapi", "bersih", "kotor", "terang", "gelap", "jelas",
  "kabur", "nyata", "maya", "asli", "palsu", "resmi", "liar", "sah", "batal",
  "wajar", "aneh", "unik", "khas", "umum", "khusus", "penting", "perlu",
  "butuh", "sunah", "bebas", "terikat", "mudah", "gampang", "sulit", "susah",
  "sukar", "berat", "ringan", "panjang", "pendek", "lebar", "sempit", "luas",
  "tinggi", "rendah", "dangkal", "jauh", "dekat", "penuh", "kosong", "padat",
  "cair", "keras", "lunak", "kasar", "halus", "tajam", "tumpul", "lurus",
  "bengkok", "miring", "tegak", "datar", "bulat", "lingkar", "kotak", "sudut",
  "sisi", "tepi", "ujung", "pangkal", "banyak", "sedikit", "cukup", "amat",
  "terlalu", "agak", "hampir", "nyaris", "pasti", "tentu", "mungkin",
  "barangkali", "kira", "duga", "taksir", "hitung", "ukur", "banding",
  "selisih", "jumlah", "rata", "persen", "porsi", "kali", "ulang", "ganti",
  "ubah", "tukar", "tambah", "bagi", "buat", "bikin", "laku", "pakai",
  "ambil", "beri", "kasih", "terima", "simpan", "taruh", "letak", "tulis",
  "baca", "lihat", "tonton", "dengar", "ucap", "bilang", "tanya", "minta",
  "cari", "temu", "peroleh", "raih", "capai", "pilih", "putus", "selesai",
  "tuntas", "henti", "gerak", "lari", "masuk", "keluar", "naik", "turun",
  "datang", "pergi", "tiba", "pulang", "kembali", "kirim", "antar", "bawa",
  "angkut", "pindah", "geser", "angkat", "tarik", "dorong", "buka", "tutup",
  "kunci", "pasang", "lepas", "sambung", "gabung", "pisah", "potong",
  "susun", "atur", "tata", "rancang", "bangun", "kembang", "olah", "kelola",
  "pelihara", "rawat", "jaga", "lindung", "awasi", "pantau", "kendali",
  "cegah", "atasi", "benahi", "sempurna", "hapus", "buang", "hilang",
  "muncul", "timbul", "tumbuh", "hidup", "mati", "ingat", "lupa", "tahu",
  "kenal", "paham", "mengerti", "sadar", "yakin", "percaya", "ragu",
  "takut", "berani", "senang", "suka", "gemar", "benci", "marah", "sedih",
  "haru", "bangga", "malu", "puas", "kecewa", "harap", "ingin", "mau",
  "hendak", "mampu", "boleh", "sanggup", "siap", "sedia", "ada", "tiada",
  "milik", "punya", "ikut", "turut", "bantu", "tolong", "dukung", "ajar",
  "didik", "latih", "bina", "arahkan", "pimpin", "perintah", "larang",
  "izin", "setuju", "tolak", "kritik", "puji", "uji", "coba", "periksa",
  "teliti", "amati", "kaji", "bahas", "ulas", "kupas", "simpul", "ringkas",
  "papar", "sajikan", "tampil", "tunjuk", "bukti", "selaras", "sesuai",
  "cocok", "layak", "patut", "pantas", "hal", "lain", "selain", "kecuali",
  "tanpa", "termasuk", "berupa", "seperti", "bagai", "misalnya", "contohnya",
  "artinya", "maksudnya", "walaupun", "meskipun", "melainkan", "berikut",
  "sekitar", "merasa", "berjalan", "berlangsung", "berbagai", "beberapa",
  "masing", "terlebih", "sering", "kadang", "jarang", "selalu", "senantiasa",
  "terus", "sambil", "seraya", "demi", "guna", "lantaran", "sebab",
  "akibat", "berkat", "melakukan", "menggunakan", "membuat", "memberikan",
  "menunjukkan", "menjelaskan", "mendapatkan", "menghasilkan", "membantu",
  "memiliki", "terjadi", "dilakukan", "digunakan", "dibuat", "diberikan",
  "diperoleh", "terdapat", "bertujuan", "berperan", "berfungsi", "bersifat",
  "berbasis", "terintegrasi", "diterapkan", "menerapkan", "pengembangan",
  "perancangan", "implementasi", "evaluasi", "pengujian", "penerapan",
  "pelaksanaan", "penyusunan", "pengelolaan", "pembuatan", "permasalahan",
  "penyelesaian", "peningkatan", "penurunan", "perubahan", "perbedaan",
  "persamaan", "hubungan", "keterkaitan", "ketersediaan", "keberhasilan",
  "kegagalan", "kelebihan", "kekurangan", "keamanan", "kenyamanan",
  "kepuasan", "kecepatan", "ketepatan", "efisiensi", "efektivitas",
  "kualitas", "kuantitas", "validitas", "reliabilitas", "konsistensi",
  "fleksibilitas", "kapabilitas", "kompatibilitas", "skalabilitas",
  "aktivitas", "produktivitas", "kreativitas", "inovasi", "teknologi",
  "informasi", "komunikasi", "komputer", "jaringan", "rekayasa",
  "perangkat", "lunak", "keras", "algoritma", "logika", "sintaks",
  "matriks", "indeks", "teks", "konteks", "kompleks", "eksplorasi",
  "eksperimen", "eksternal", "ekstrem", "ekonomi", "ekspor", "impor",
  "kuesioner", "responden", "sampel", "populasi", "variabel", "hipotesis",
  "signifikan", "konsisten", "relevan", "spesifik", "otomatis", "dinamis",
  "statis", "positif", "negatif", "alternatif", "perspektif", "objektif",
  "subjektif", "kolektif", "kreatif", "inovatif", "produktif", "interaktif",
  "responsif", "kuantitatif", "kualitatif", "prosedur", "mekanisme",
  "instruksi", "regulasi", "kebijakan", "strategi", "organisasi",
  "manajemen", "risiko", "krisis", "solusi", "kontribusi", "literatur",
  "referensi", "abstrak", "artikel", "jurnal", "portofolio", "profil",
  "kalender", "katalog", "diskon", "saldo", "kredit", "investasi", "kuota",
  "kapasitas", "durasi", "periode", "frekuensi", "intensitas", "densitas",
  "mobilitas", "stabilitas", "akurasi", "presisi", "latensi", "resolusi",
  "skrip", "kode", "protokol", "sinyal", "kompilasi", "konfigurasi",
  "instalasi", "integrasi", "migrasi", "sinkronisasi", "eksekusi",
  "operasi", "identifikasi", "verifikasi", "validasi", "konfirmasi",
  "klasifikasi", "kategori", "simulasi", "observasi", "wawancara", "studi",
  "kasus", "modul", "tahap", "fitur", "ikon", "tombol", "kolom", "baris",
  "halaman", "revisi", "versi", "skema", "tema", "isu", "tren", "klien",
  "staf", "tim", "poin", "skor", "grup", "aset", "paket", "tiket", "koin",
  "survei", "riset", "proyek", "praktik", "teori", "subjek", "objek",
  "publik", "privat", "netral", "simultan", "parsial", "vertikal",
  "linear", "eksponensial", "statistika", "finansial", "fiskal", "komersial",
  "industri", "komunitas", "karier", "instansi", "nasional", "internasional",
  "sektoral", "garansi", "inspeksi", "dokumen", "departemen", "elemen",
  "instrumen", "komitmen", "argumen", "segmen", "fragmen", "konsumen",
  "parlemen", "suplemen", "koordinasi", "koordinator", "kooperatif",
  "koperasi", "doktor", "rektor", "aktor", "faktor", "indikator",
  "kandidat", "mandat", "standar", "berkas", "dokter", "perawat", "pasien",
  "januari", "februari", "maret", "april", "mei", "juni", "juli", "agustus",
  "september", "oktober", "november", "desember", "senin", "selasa", "rabu",
  "kamis", "jumat", "sabtu", "nol", "satu", "dua", "tiga", "empat", "lima",
  "enam", "tujuh", "delapan", "sembilan", "sepuluh", "seratus", "seribu",
  "sejuta", "miliar", "triliun", "allah", "muhammad", "assalamualaikum",
  "wassalamualaikum", "warahmatullahi", "wabarakatuh", "alhamdulillah",
  "bismillah", "insyaallah", "shalawat", "sholawat", "rasulullah",
  "subhanahu", "taala", "aamiin", "amin", "salam", "syukur", "rahmat",
  "hidayah", "karunia", "nikmat", "ridho", "ridha", "maghfirah", "barokah",
  "berkah", "sallallahu", "alaihi", "wasallam", "bapak", "saudara",
  "saudari", "almamater", "skripsi", "tesis", "disertasi", "makalah",
  "prosiding", "kuliah", "magang", "lulus", "wisuda", "yudisium",
  "semester", "matakuliah", "kurikulum", "silabus", "fakultas", "jurusan",
  "prodi", "universitas", "institut", "akademi", "politeknik", "dekan",
  "kajur", "kaprodi", "sekretaris", "masyarakat", "syariat", "syariah",
  "khatulistiwa", "bhatara", "maaf", "taat", "sate", "pate", "kiai", "kyai",
  "internet", "komponen", "keterangan", "ringkasan", "ketentuan",
  "penulisan", "pelaksanaan", "pendahuluan", "pembukaan", "penutup",
  "dokumentasi", "pengesahan", "persembahan", "pengantar", "pustaka",
  "tipografi", "perataan", "spasi", "margin", "kertas", "huruf", "ukuran",
  "miring", "tebal", "garis", "pojok", "sisi", "sudah", "saja", "sengaja",
  "mengikuti", "harapan", "semoga", "bermanfaat", "terima", "kasih",
  "penting", "sering", "kuning", "pusing", "garing", "jaring", "saring",
  "piring", "daging", "kambing", "anjing", "kucing", "gunung", "gedung",
  "hidung", "cacing", "dinding", "bimbing", "banting", "banding", "hebat",
  "pelanggan", "anggaran", "tunggal", "massal", "daring", "saling",
  "kluster", "ritel", "promosi", "normalisasi", "stok", "desain",
  "tanggal", "motto", "pendamping",
  "prototipe", "autentikasi", "otorisasi", "antarmuka", "navigasi",
  "spesifikasi", "rekapitulasi", "kardinalitas", "entitas", "atribut",
  "relasi", "skenario", "notasi", "diagram", "usabilitas", "dasbor",
  "tautan", "peramban", "peladen", "galat", "kueri", "gawai", "luring",
  "unduh", "unggah", "situs", "beranda", "pemasok", "opname",
]);

// Kata serapan baku KBBI yang ejaannya sama persis dengan bahasa Inggris
// (tidak dimiringkan jika berdiri dalam kalimat Indonesia, namun boleh berada di dalam frasa/kalimat Inggris penuh)
const SHARED_KBBI_LOANWORDS = new Set([
  "data", "media", "video", "audio", "radio", "studio", "menu", "agenda",
  "bonus", "virus", "fokus", "status", "modus", "forum", "total", "final",
  "fatal", "vital", "oral", "moral", "legal", "ideal", "formal", "normal",
  "mental", "manual", "minimal", "maksimal", "optimal", "aktual", "visual",
  "virtual", "global", "lokal", "natural", "internal", "eksternal", "general",
  "federal", "mineral", "motor", "sensor", "mentor", "tutor", "editor",
  "monitor", "operator", "generator", "format", "target", "bank", "tank",
  "gas", "bus", "pos", "model", "modern", "unit", "level", "domain",
  "platform", "audit", "program", "plan", "problem", "area", "era", "horizontal",
  "regional", "digital", "transfer", "fase", "akses", "proses", "produk",
  "struktur", "faktor", "dokumen", "indikator", "valid", "ilegal", "netral",
  "real", "fundamental", "potensial", "esensial",
  "modal", "label", "web", "admin", "basis",
]);

const INDONESIAN_ALL_KNOWN = new Set([...ID_ONLY_WORDS, ...SHARED_KBBI_LOANWORDS]);

// Safelist kata baku KBBI yang sering salah dimiringkan AI karena berbau serapan teknis/sering muncul bersama istilah asing
const HARD_KBBI_TRAP_WORDS = new Set([
  "pelanggan", "anggaran", "tunggal", "massal", "daring", "saling",
  "label", "kluster", "ritel", "diskon", "promosi", "survei",
  "audit", "algoritma", "implementasi", "evaluasi", "validasi",
  "normalisasi", "aplikasi", "web", "admin", "stok", "desain",
  "modal", "tanggal", "motto", "pendamping",
  "prototipe", "autentikasi", "otorisasi", "antarmuka", "navigasi",
  "spesifikasi", "rekapitulasi", "kardinalitas", "entitas", "atribut",
  "relasi", "skenario", "aktor", "notasi", "diagram", "usabilitas",
  "dasbor", "tautan", "peramban", "peladen", "galat", "kueri", "gawai",
  "luring", "unduh", "unggah", "situs", "beranda", "pemasok", "opname",
  "staf",
]);

// Frasa / ungkapan asing multikata & singkatan Latin ilmiah (match case-insensitive)
const FOREIGN_PHRASES: string[] = [
  "et al.", "et al", "et cetera", "etc.", "e.g.", "i.e.", "vs.", "op. cit.",
  "loc. cit.", "ibid.", "et seq.", "vice versa", "status quo", "ad hoc",
  "ad-hoc", "per se", "de facto", "de jure", "a priori", "a posteriori",
  "in vitro", "in vivo", "in situ", "in silico", "in house", "in-house",
  "ex officio", "ipso facto", "prima facie", "cum laude", "magna cum laude",
  "summa cum laude", "curriculum vitae", "modus operandi", "lingua franca",
  "bona fide", "pro bono", "nota bene", "ceteris paribus", "mutatis mutandis",
  "per capita", "persona non grata", "post mortem", "inter alia",
  "sine qua non", "quid pro quo", "real time", "real-time", "use case",
  "open source", "open-source", "case study", "best practice", "best practices",
  "big data", "user interface", "user experience", "machine learning",
  "deep learning", "artificial intelligence", "natural language processing",
  "computer vision", "internet of things", "cloud computing", "edge computing",
  "data mining", "data warehouse", "data science", "data lake",
  "business intelligence", "enterprise resource planning", "supply chain",
  "supply chain management", "cash flow", "balance sheet", "break even",
  "break-even point", "return on investment", "return on equity",
  "return on assets", "net present value", "market share", "target market",
  "digital marketing", "content marketing", "customer service",
  "customer relationship", "customer satisfaction", "brand awareness",
  "value proposition", "business model", "standard operating procedure",
  "human resource", "human resources", "key performance indicator",
  "quality assurance", "quality control", "project management",
  "change management", "risk management", "knowledge management",
  "software engineering", "software development", "database management",
  "version control", "pull request", "code review", "unit test",
  "unit testing", "integration testing", "black box", "white box",
  "user acceptance", "agile methodology", "sprint planning", "daily standup",
  "single sign-on", "role-based access", "two-factor authentication",
  "zero trust", "end-to-end", "end to end", "peer-to-peer", "peer to peer",
  "step-by-step", "step by step", "up-to-date", "up to date",
  "state-of-the-art", "state of the art", "face-to-face", "face to face",
  "day-to-day", "trial and error", "by default", "on the job",
  "work from home", "work-life balance", "e-commerce", "e-learning",
  "e-government", "e-business", "e-wallet", "e-banking", "e-money", "e-book",
  "landing page", "search engine", "bounce rate", "p-value",
  "confidence interval", "null hypothesis", "confusion matrix",
  "cross-validation", "mixed-method", "cross-sectional", "modal dialog",
  "role-based access control", "entity-relationship diagram",
  "entity relationship diagram", "black-box testing", "white-box testing",
  "responsive web design", "system development life cycle",
  "business process model and notation", "equivalence partitioning",
  "boundary value analysis", "database migration", "audit trail",
  "safety stock", "cnc router", "fiber laser", "make-to-order",
  "object-relational mapping", "active record", "general manager",
  "use case diagram",
];

// Kata tunggal bahasa Inggris/asing umum dalam laporan akademik (di luar SHARED_KBBI_LOANWORDS)
const FOREIGN_SINGLE_WORDS = new Set([
  "software", "hardware", "middleware", "firmware", "framework", "library",
  "package", "module", "database", "dataset", "datasets", "dataframe",
  "warehouse", "query", "queries", "schema", "backup", "restore", "recovery",
  "failover", "rollback", "commit", "branch", "merge", "deploy", "deployment",
  "pipeline", "workflow", "workload", "throughput", "latency", "bandwidth",
  "uptime", "downtime", "scalability", "availability", "reliability",
  "maintainability", "usability", "accessibility", "portability", "security",
  "privacy", "encryption", "decryption", "hashing", "authentication",
  "authorization", "token", "tokens", "session", "cookie", "cookies", "cache",
  "caching", "buffer", "queue", "stack", "heap", "thread", "async",
  "synchronous", "asynchronous", "callback", "promise", "webhook", "endpoint",
  "payload", "header", "footer", "sidebar", "navbar", "dashboard",
  "homepage", "website", "webpage", "browser", "crawler", "scraper", "plugin",
  "addon", "extension", "widget", "template", "frontend", "backend",
  "fullstack", "serverless", "microservices", "monolith", "container",
  "containerization", "orchestration", "virtualization", "hypervisor",
  "cloud", "on-premise", "hybrid", "native", "cross-platform", "responsive",
  "interactive", "realtime", "offline", "online", "login", "logout", "signup",
  "signin", "checkout", "payment", "gateway", "invoice", "receipt",
  "shipping", "tracking", "inventory", "procurement", "vendor", "supplier",
  "customer", "client", "user", "users", "end-user", "stakeholder",
  "stakeholders", "shareholder", "owner", "manager", "supervisor", "employee",
  "staff", "team", "leader", "leadership", "mentoring", "coaching",
  "onboarding", "outsourcing", "freelance", "startup", "unicorn",
  "marketplace", "dropship", "reseller", "affiliate", "branding", "marketing",
  "campaign", "engagement", "conversion", "retention", "churn", "funnel",
  "awareness", "impression", "reach", "storytelling", "copywriting",
  "content", "creator", "influencer", "follower", "followers", "subscriber",
  "viewer", "insight", "insights", "analytics", "reporting", "benchmark",
  "benchmarking", "baseline", "milestone", "deliverable", "roadmap",
  "timeline", "deadline", "backlog", "sprint", "scrum", "kanban", "agile",
  "waterfall", "prototype", "prototyping", "wireframe", "mockup", "heuristic",
  "persona", "journey", "empathy", "ideation", "iteration", "validation",
  "feedback", "review", "retrospective", "meeting", "briefing",
  "brainstorming", "workshop", "training", "webinar", "podcast", "streaming",
  "broadcast", "upload", "download", "install", "uninstall", "setup",
  "update", "upgrade", "downgrade", "patch", "bug", "bugs", "error",
  "warning", "debug", "debugging", "crash", "freeze", "glitch",
  "troubleshooting", "maintenance", "support", "helpdesk", "ticketing",
  "issue", "pull", "push", "fetch", "clone", "fork", "repository", "release",
  "versioning", "changelog", "documentation", "readme", "snippet",
  "boilerplate", "refactoring", "testing", "coverage", "assertion", "mock",
  "stub", "fixture", "regression", "automation", "automated", "scheduling",
  "scheduler", "cron", "daemon", "worker", "handler", "listener",
  "controller", "service", "entity", "migration", "seeding", "pagination",
  "sorting", "filtering", "searching", "indexing", "clustering", "sharding",
  "replication", "transaction", "deadlock", "concurrency", "mutex",
  "semaphore", "bottleneck", "profiling", "monitoring", "logging", "tracing",
  "alerting", "observability", "compliance", "governance", "sustainability",
  "efficiency", "effectiveness", "performance", "accuracy", "precision",
  "recall", "loss", "epoch", "batch", "gradient", "overfitting",
  "underfitting", "classification", "reinforcement", "supervised",
  "unsupervised", "embedding", "transformer", "attention", "prompt",
  "hallucination", "inference", "fine-tuning", "feature", "features",
  "weight", "bias", "threshold", "hyperparameter", "outlier", "outliers",
  "noise", "variance", "covariance", "correlation", "significance", "sample",
  "population", "questionnaire", "respondent", "interview", "observation",
  "finding", "findings", "conclusion", "limitation", "recommendation", "gap",
  "novelty", "grounded", "conceptual", "empirical", "qualitative",
  "quantitative", "longitudinal", "purposive", "snowball", "random",
  "sampling", "coding", "triangulation", "saturation", "trustworthiness",
  "credibility", "transferability", "dependability", "confirmability",
  "system", "systems", "application", "applications", "management",
  "development", "engineering", "architecture", "infrastructure", "server",
  "servers", "network", "networks", "security", "smart", "clean", "fresh",
  "fast", "slow", "core", "edge", "node", "nodes", "grid", "card", "badge",
  "popup", "tooltip", "dropdown", "slider", "toggle", "switch",
  "checkbox", "breadcrumb", "accordion", "carousel", "toast", "banner",
  "layout", "viewport", "breakpoint", "scroll", "hover", "click", "drag",
  "drop", "swipe", "blur", "focus", "submit", "reset", "cancel", "save",
  "delete", "edit", "create", "read", "remove", "search", "filter", "sort",
  "export", "import", "share", "copy", "paste", "undo", "redo", "preview",
  "print", "publish", "draft", "archive", "trash", "folder", "file", "files",
  "image", "images", "icon", "icons", "button", "input", "output", "form",
  "field", "placeholder", "value", "values", "badge", "chip", "avatar",
  "profile", "account", "role", "roles", "permission", "permissions",
  "host", "hosting", "bucket", "storage", "socket", "stream", "response",
  "request", "body", "code", "script", "table", "column", "row", "record",
  "view", "router", "route", "rule", "rules", "path", "slug", "link", "backlink", "traffic",
  "bounce", "lead", "leads", "growth", "revenue", "profit", "cost", "budget",
  "fee", "tax", "billing", "cart", "wishlist", "order", "buyer", "seller",
  "merchant", "retail", "wholesale", "stock", "supply", "demand", "forecast",
  "brief", "pitch", "deck", "slide", "survey", "rating", "score", "rank",
  "ranking", "metric", "metrics", "trend", "task", "ticket", "story", "epic",
  "component", "theme", "asset", "bundle", "tool", "tools", "toolkit",
  "engine", "layer", "tier", "cluster", "mesh", "graph", "tree", "array",
  "list", "object", "class", "method", "function", "variable", "constant",
  "interface", "enum", "struct", "trait", "generic", "closure", "await",
  "event", "hook", "state", "props", "store", "reducer", "action", "effect",
  "render", "mount", "build", "compile", "lint", "test", "spec", "suite",
  "assert", "scan", "check", "verify", "validate", "parse", "encode",
  "decode", "hash", "salt", "encrypt", "decrypt", "email", "website",
  "smartphone", "device", "devices", "hardware", "software", "bandwidth",
  "throughput", "uptime", "workflow", "feedback", "benchmark", "framework",
  "knowledge", "understanding", "behavior", "behaviour", "environment",
  "assessment", "measurement", "improvement", "improve", "improves",
  "improved", "improving", "requirements", "discipline", "approach",
  "distributed", "distribute", "compute", "computes", "computed",
  "operational", "functional", "structural", "achieve", "achieves",
  "achieved", "provide", "provides", "provided", "providing", "require",
  "requires", "required", "requiring", "enable", "enables", "enabled",
  "ensure", "ensures", "ensured", "reduce", "reduces", "reduced",
  "reducing", "enhance", "enhances", "enhanced", "enhancing", "sustainable",
  "scalable", "reliable", "maintainable",
]);

const PROPER_NOUNS_AND_BRANDS = new Set([
  "google", "microsoft", "apple", "meta", "facebook", "instagram", "tiktok",
  "whatsapp", "youtube", "twitter", "linkedin", "github", "gitlab",
  "bitbucket", "docker", "kubernetes", "amazon", "aws", "azure", "android",
  "windows", "linux", "ubuntu", "debian", "macos", "iphone", "ipad", "ios",
  "oracle", "mysql", "postgresql", "mongodb", "redis", "firebase",
  "supabase", "react", "angular", "vue", "laravel", "codeigniter",
  "symfony", "spring", "java", "python", "javascript", "typescript", "php",
  "ruby", "golang", "kotlin", "swift", "rust", "flutter", "dart", "tailwind",
  "bootstrap", "wordpress", "figma", "canva", "notion", "trello", "jira",
  "slack", "zoom", "shopee", "tokopedia", "bukalapak", "gojek", "grab",
  "traveloka", "ovo", "gopay", "dana", "qris", "bpjs", "bumn", "umkm",
  "ojk", "indonesia", "jakarta", "bandung", "surabaya", "yogyakarta",
  "semarang", "medan", "makassar", "bali", "singapore", "malaysia",
  "thailand", "germany", "italy", "sydney", "tokyo", "london", "paris",
  "harvard", "stanford", "mit", "ieee", "apa", "mla", "spss", "excel",
  "word", "powerpoint", "onedrive", "chrome", "firefox", "safari", "arial",
  "calibri", "cambria", "times", "roman", "verdana", "tahoma", "georgia",
  "helvetica", "garamond", "pressman", "somerville", "jogiyanto", "sugiyono",
]);

const ENGLISH_PREFIX_EXCEPTIONS = new Set([
  "management", "meaning", "memory", "member", "mention", "message", "method",
  "metric", "metrics", "mobile", "middleware", "migration", "milestone",
  "benchmark", "serverless", "testing", "security", "service", "session",
  "settings", "search", "select", "setup", "server", "keyboard", "keynote",
  "kernel", "personal", "performance", "permission", "persistent",
  "design", "deploy", "deployment", "develop", "development", "delivery",
  "desktop", "device", "debugging", "decision", "dependency", "dashboard",
  "database", "display", "distributed", "discipline", "discover", "discovery",
  "dialog", "dialogue", "diagram", "diagnosis", "dialysis", "diaphragm",
]);

const ID_HYPHEN_PREFIXES = new Set([
  "di", "me", "mem", "men", "meng", "meny", "ter", "ber", "ke", "pe",
  "pem", "pen", "peng", "peny", "se",
]);

const ID_HYPHEN_SUFFIXES = new Set([
  "nya", "ku", "mu", "lah", "kah", "tah", "pun",
]);

const ENGLISH_CONNECTOR_GAP_RE =
  /^(?:\s+|\s+(?:of|and|or|in|on|at|to|for|with|from|by|as|the|a|an|is|are|was|were|be|been|has|have|had|that|this|can|will|not|into|over|under|per|vs\.?|via|et)\s+|[-/])$/i;

const FOREIGN_PHRASE_RES: RegExp[] = FOREIGN_PHRASES
  .slice()
  .sort((a, b) => b.length - a.length)
  .map((phrase) => {
    const escaped = phrase.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\s+/g, "\\s+");
    const prefixBoundary = "(?<![A-Za-z0-9_-])";
    const suffixBoundary = phrase.endsWith(".")
      ? "(?![A-Za-z0-9_])"
      : "(?![A-Za-z0-9_-])";
    return new RegExp(`${prefixBoundary}${escaped}${suffixBoundary}`, "gi");
  });

function hasCuratedForeignStem(lower: string): boolean {
  if (lower.length < 5) return false;
  if (INDONESIAN_ALL_KNOWN.has(lower) || HARD_KBBI_TRAP_WORDS.has(lower)) {
    return false;
  }
  if (isLikelyIndonesianAffixedWord(lower)) {
    return false;
  }

  // Hanya terima infleksi reguler Inggris (-s, -es, -ies, -ed, -ied) jika bentuk dasarnya
  // terdaftar secara eksplisit di kamus FOREIGN_SINGLE_WORDS (tanpa heuristik akhiran/konsonan ganda).
  const stemCandidates: string[] = [];
  if (lower.endsWith("ies") && lower.length >= 6) {
    stemCandidates.push(`${lower.slice(0, -3)}y`);
  } else if (lower.endsWith("ied") && lower.length >= 6) {
    stemCandidates.push(`${lower.slice(0, -3)}y`);
  } else if (lower.endsWith("es") && lower.length >= 5) {
    stemCandidates.push(lower.slice(0, -2), lower.slice(0, -1));
  } else if (lower.endsWith("s") && lower.length >= 5 && !lower.endsWith("ss")) {
    stemCandidates.push(lower.slice(0, -1));
  } else if (lower.endsWith("ed") && lower.length >= 6) {
    stemCandidates.push(lower.slice(0, -2), lower.slice(0, -1));
  }
  for (const stem of stemCandidates) {
    if (
      !INDONESIAN_ALL_KNOWN.has(stem) &&
      !HARD_KBBI_TRAP_WORDS.has(stem) &&
      FOREIGN_SINGLE_WORDS.has(stem)
    ) {
      return true;
    }
  }

  return false;
}

function isLikelyIndonesianAffixedWord(lower: string): boolean {
  if (lower.length < 6) return false;
  if (FOREIGN_SINGLE_WORDS.has(lower) || ENGLISH_PREFIX_EXCEPTIONS.has(lower)) {
    return false;
  }
  if (/^(?:meng|meny|mem|men|me|peng|peny|pem|pen|ber|ter|di|ke|se)[a-z]{4,}$/.test(lower)) {
    return true;
  }
  if (/^[a-z]{3,}(?:kan|nya|lah|kah|isasi)$/.test(lower)) {
    return true;
  }
  return false;
}

function classifySingleWordToken(rawWord: string, atClauseStart: boolean): boolean {
  if (!rawWord || rawWord.length < 2) return false;
  // Lewati akronim kapital penuh, angka, atau kode
  if (/^[A-Z0-9]{2,}$/.test(rawWord)) return false;
  if (/^\d/.test(rawWord)) return false;
  // Lewati CamelCase produk/kode (JavaScript, MySQL, Next.js, autoFix)
  if (/[a-z][A-Z]/.test(rawWord) || /\./.test(rawWord)) return false;

  const lower = rawWord.toLowerCase();
  if (INDONESIAN_ALL_KNOWN.has(lower) || HARD_KBBI_TRAP_WORDS.has(lower)) return false;
  if (PROPER_NOUNS_AND_BRANDS.has(lower)) return false;

  if (FOREIGN_SINGLE_WORDS.has(lower)) return true;

  // Kata TitleCase di tengah kalimat tanpa kecocokan langsung di kamus diasumsikan nama diri/instansi/judul
  const isTitleCase = /^[A-Z][a-z]+$/.test(rawWord);
  if (isTitleCase && !atClauseStart) {
    return false;
  }

  return hasCuratedForeignStem(lower);
}

function computeProtectedRanges(text: string): TextRange[] {
  const ranges: TextRange[] = [];
  const patterns = [
    /https?:\/\/\S+/gi,
    /\bwww\.\S+/gi,
    /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g,
    /(?:[A-Za-z]:)?(?:\\|\/)[A-Za-z0-9_.-]+(?:(?:\\|\/)[A-Za-z0-9_.-]+)*/g,
    /\b[A-Za-z0-9_-]+\.(?:docx|pdf|xlsx|pptx|csv|json|xml|html|css|js|ts|tsx|py|java|php|sql|png|jpg|jpeg|svg|zip)\b/gi,
    /\b[a-z]+(?:_[a-z0-9]+)+\b/g,
    /\bv?\d+(?:\.\d+)+\b/gi,
  ];
  for (const re of patterns) {
    re.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) {
      ranges.push({ start: m.index, end: m.index + m[0].length });
    }
  }
  return ranges;
}

function overlapsProtected(start: number, end: number, protectedRanges: TextRange[]): boolean {
  return protectedRanges.some((r) => start < r.end && end > r.start);
}

function escapeRegexLiteral(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function findLiteralRanges(text: string, terms: string[]): TextRange[] {
  const ranges: TextRange[] = [];
  if (!terms || terms.length === 0) return ranges;

  const uniqueTerms = Array.from(
    new Set(
      terms
        .map((t) => t.trim())
        .filter((t) => t.length >= 2 && t.length <= 120)
    )
  ).sort((a, b) => b.length - a.length);

  for (const term of uniqueTerms) {
    const escaped = escapeRegexLiteral(term).replace(/\s+/g, "\\s+");
    const prefixBoundary = /^[A-Za-z0-9]/.test(term) ? "(?<![A-Za-z0-9_-])" : "";
    const suffixBoundary = term.endsWith(".")
      ? "(?![A-Za-z0-9_])"
      : /[A-Za-z0-9]$/.test(term)
        ? "(?![A-Za-z0-9_-])"
        : "";
    const re = new RegExp(`${prefixBoundary}${escaped}${suffixBoundary}`, "gi");
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) {
      ranges.push({ start: m.index, end: m.index + m[0].length });
    }
  }
  return ranges;
}

const TECHNICAL_IDENTIFIER_RE =
  /^(?:https?:\/\/|www\.|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})|\.(?:docx|doc|pdf|xlsx|pptx|csv|json|xml|html|css|js|ts|tsx|py|java|php|sql|png|jpg|jpeg|svg|zip)$/i;

function isCitationAuthorContext(
  text: string,
  start: number,
  end: number,
  matched: string
): boolean {
  const trimmed = matched.trim();
  if (!trimmed) return false;
  if (/^et\s+al\.?$/i.test(trimmed)) return false;
  if (!/^[A-Z]/.test(trimmed)) return false;

  const before = text.slice(Math.max(0, start - 60), start);
  const after = text.slice(end, Math.min(text.length, end + 60));

  // Sitasi naratif: Smith (2020), Brown et al. (2021), Smith & Jones (2022)
  if (
    /^\s*(?:et\s+al\.?\s*)?(?:(?:,|&|\bdan\b|\band\b)\s*[A-Z][A-Za-z.'-]+(?:\s+[A-Z][A-Za-z.'-]+){0,2}\s*)?\(\s*(?:19|20)\d{2}[a-z]?\s*(?:[,):])/.test(
      after
    )
  ) {
    return true;
  }

  // Sitasi dalam kurung: (Smith, 2020), (Brown et al., 2021), (Smith & Jones, 2020)
  const lastOpenParen = before.lastIndexOf("(");
  const lastCloseParen = before.lastIndexOf(")");
  if (lastOpenParen > lastCloseParen) {
    const closeInAfter = after.indexOf(")");
    const tailInParen = closeInAfter >= 0 ? after.slice(0, closeInAfter + 1) : after;
    if (
      /\b(?:19|20)\d{2}[a-z]?\b/.test(tailInParen) &&
      /^\s*(?:,|et\s+al\.?|&|\band\b|\bdan\b)/.test(tailInParen)
    ) {
      return true;
    }
  }

  return false;
}

const KBBI_WRAPPER_WITH_ACRONYM_WORDS = new Set([
  "sistem", "format", "file", "metode", "model", "data", "tipe", "kode",
  "tabel", "gambar", "berkas", "modul", "proses", "basis", "skema",
  "standar", "fitur", "aplikasi", "algoritma", "dokumen", "layanan",
  "server", "media", "menu", "unit", "level", "area", "fase", "status",
]);

function isLeadingIndonesianOrKbbiToken(wordLower: string): boolean {
  return (
    ID_ONLY_WORDS.has(wordLower) ||
    SHARED_KBBI_LOANWORDS.has(wordLower) ||
    HARD_KBBI_TRAP_WORDS.has(wordLower) ||
    KBBI_WRAPPER_WITH_ACRONYM_WORDS.has(wordLower) ||
    isLikelyIndonesianAffixedWord(wordLower)
  );
}

export function sanitizeAiItalicCandidate(term: string): string | null {
  const parts = term.trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return null;

  let startIdx = 0;
  if (parts.length >= 2) {
    while (startIdx < parts.length - 1) {
      const tok = parts[startIdx];
      const tokClean = tok.toLowerCase().replace(/^[^a-z]+|[^a-z]+$/g, "");
      const rest = parts.slice(startIdx + 1);
      const restAllUppercaseAcronyms = rest.every((r) => /^[A-Z0-9._-]+$/.test(r));
      const isKbbiWithAcronym =
        tokClean.length >= 2 &&
        isLeadingIndonesianOrKbbiToken(tokClean) &&
        restAllUppercaseAcronyms;
      const isPureIndonesianLeading =
        tokClean.length >= 2 &&
        (ID_ONLY_WORDS.has(tokClean) ||
          isLikelyIndonesianAffixedWord(tokClean) ||
          tokClean === "sistem" ||
          tokClean === "metode" ||
          tokClean === "berkas");
      if (isKbbiWithAcronym || isPureIndonesianLeading) {
        startIdx++;
        continue;
      }
      break;
    }
  }

  const normalized = parts.slice(startIdx).join(" ");
  return isValidAiItalicCandidate(normalized) ? normalized : null;
}

export function isValidAiItalicCandidate(term: string): boolean {
  const trimmed = term.trim();
  if (trimmed.length < 2 || trimmed.length > 120 || /[\r\n]/.test(trimmed)) {
    return false;
  }
  // Tolak URL, email, nama file, versi, snake_case, camelCase, akronim kapital penuh
  if (TECHNICAL_IDENTIFIER_RE.test(trimmed)) return false;
  if (/\b[a-z]+(?:_[a-z0-9]+)+\b/.test(trimmed)) return false;
  if (/[a-z][A-Z]/.test(trimmed)) return false;
  if (!/[a-z]/.test(trimmed)) return false;
  if (/^[A-Z0-9._-]+$/.test(trimmed)) return false;

  if (isLatinAcademicTermForEnglishDoc(trimmed)) return true;

  const rawTokens = trimmed.split(/\s+/);
  if (
    rawTokens.length >= 2 &&
    rawTokens.some((tok) => {
      const tokLower = tok.toLowerCase().replace(/^[^a-z]+|[^a-z]+$/g, "");
      return tokLower.length >= 2 && isLeadingIndonesianOrKbbiToken(tokLower);
    }) &&
    rawTokens
      .filter((tok) => {
        const tokLower = tok.toLowerCase().replace(/^[^a-z]+|[^a-z]+$/g, "");
        return !(tokLower.length >= 2 && isLeadingIndonesianOrKbbiToken(tokLower));
      })
      .every((tok) => /^[A-Z0-9._-]+$/.test(tok))
  ) {
    return false;
  }

  const words = trimmed.toLowerCase().match(/[a-z]+/g);
  if (!words || words.length === 0) return false;

  if (words.length === 1) {
    const w = words[0];
    if (
      w.length <= 2 ||
      HARD_KBBI_TRAP_WORDS.has(w) ||
      INDONESIAN_ALL_KNOWN.has(w) ||
      PROPER_NOUNS_AND_BRANDS.has(w) ||
      isLikelyIndonesianAffixedWord(w)
    ) {
      return false;
    }
    return true;
  }

  // Frasa multi-kata: tolak bila semua token adalah kata Indonesia/serapan KBBI atau bercampur imbuhan/kata khas Indonesia
  if (
    words.every(
      (w) =>
        ID_ONLY_WORDS.has(w) ||
        SHARED_KBBI_LOANWORDS.has(w) ||
        HARD_KBBI_TRAP_WORDS.has(w) ||
        isLikelyIndonesianAffixedWord(w)
    )
  ) {
    return false;
  }
  if (words.some((w) => ID_ONLY_WORDS.has(w) || isLikelyIndonesianAffixedWord(w))) {
    return false;
  }
  return true;
}

export function isIndonesianText(samples: string[]): boolean {
  let idHits = 0;
  let enHits = 0;
  for (const sample of samples) {
    const tokens = sample.toLowerCase().match(/[a-z]+/g);
    if (!tokens) continue;
    for (const t of tokens) {
      if (INDONESIAN_STOPWORDS.has(t)) idHits++;
      else if (ENGLISH_STOPWORDS.has(t)) enHits++;
    }
  }
  return idHits >= 3 && idHits > enHits * 1.15;
}

export function isParagraphPredominantlyEnglish(text: string): boolean {
  const tokens = text.toLowerCase().match(/[a-z]+/g);
  if (!tokens || tokens.length < 4) return false;
  let idHits = 0;
  let enHits = 0;
  for (const t of tokens) {
    if (ID_ONLY_WORDS.has(t)) idHits++;
    else if (ENGLISH_STOPWORDS.has(t)) enHits++;
  }
  return enHits >= 3 && enHits >= idHits * 2;
}

function detectForeignClauseSpans(
  text: string,
  protectedRanges: TextRange[]
): ForeignSpan[] {
  const spans: ForeignSpan[] = [];
  // Pisahkan berdasarkan kalimat atau tanda kutip penjelas
  const segmentRe = /[^.!?\r\n]+/g;
  let segMatch: RegExpExecArray | null;

  const evalSegment = (segStart: number, segText: string, allowSubClauses = false) => {
    const rawTrimmedStart = segText.search(/\S/);
    if (rawTrimmedStart < 0) return;
    let start = segStart + rawTrimmedStart;
    let inner = segText.slice(rawTrimmedStart);
    const trailMatch = /[\s.!?]+$/.exec(inner);
    if (trailMatch) {
      inner = inner.slice(0, inner.length - trailMatch[0].length);
    }
    // Buang tanda kutip pembuka/penutup dari span miring bila melingkupi klausa
    if (
      inner.length >= 2 &&
      ((inner.startsWith('"') && inner.endsWith('"')) ||
        (inner.startsWith("“") && inner.endsWith("”")))
    ) {
      start += 1;
      inner = inner.slice(1, -1).trim();
      const postQuoteTrail = /[.!?]+$/.exec(inner);
      if (postQuoteTrail) {
        inner = inner.slice(0, inner.length - postQuoteTrail[0].length).trimEnd();
      }
    }
    if (!inner) return;
    const end = start + inner.length;
    if (overlapsProtected(start, end, protectedRanges)) return;

    const words = inner.match(/[A-Za-z]+(?:-[A-Za-z]+)*/g);
    if (!words || words.length < 3) return;

    let idOnlyHits = 0;
    let enFuncHits = 0;
    let foreignHits = 0;
    let titleCaseNonFunc = 0;

    for (let i = 0; i < words.length; i++) {
      const w = words[i];
      const lower = w.toLowerCase();
      if (/^[A-Z0-9]{2,}$/.test(w)) continue;
      if (ID_ONLY_WORDS.has(lower) || isLikelyIndonesianAffixedWord(lower)) {
        idOnlyHits++;
        continue;
      }
      if (ENGLISH_STOPWORDS.has(lower)) {
        enFuncHits++;
        continue;
      }
      if (
        FOREIGN_SINGLE_WORDS.has(lower) ||
        hasCuratedForeignStem(lower)
      ) {
        foreignHits++;
      } else if (/^[A-Z][a-z]+$/.test(w) && i > 0) {
        titleCaseNonFunc++;
      }
    }

    const alphaCount = words.filter((w) => !/^[A-Z0-9]{2,}$/.test(w)).length;
    if (alphaCount >= 3 && idOnlyHits === 0) {
      if (enFuncHits === 0 && titleCaseNonFunc >= Math.ceil(alphaCount * 0.6)) {
        return;
      }
      if (
        enFuncHits >= 2 ||
        (enFuncHits >= 1 && foreignHits >= 2) ||
        foreignHits >= Math.ceil(alphaCount * 0.6)
      ) {
        spans.push({
          start,
          end,
          term: text.slice(start, end),
          kind: "sentence",
        });
        return;
      }
    }

    // Jika kalimat campuran Indonesia + klausa asing (dipisahkan koma/titik dua/titik koma), cek sub-klausa
    if (allowSubClauses && /[,;:]/.test(segText)) {
      const subRe = /[^,;:]+/g;
      let subM: RegExpExecArray | null;
      while ((subM = subRe.exec(segText)) !== null) {
        evalSegment(segStart + subM.index, subM[0], false);
      }
    }
  };

  // Evaluasi kutipan utuh pada level teks penuh sebelum dipotong titik akhir di dalam tanda kutip
  const quoteRe = /["“]([^"”\r\n]+)["”]/g;
  let qMatch: RegExpExecArray | null;
  while ((qMatch = quoteRe.exec(text)) !== null) {
    evalSegment(qMatch.index + 1, qMatch[1], false);
  }

  while ((segMatch = segmentRe.exec(text)) !== null) {
    evalSegment(segMatch.index, segMatch[0], true);
  }

  return spans;
}

export function findForeignSpans(
  text: string,
  hybridOpts?: HybridForeignOptions
): ForeignSpan[] {
  if (!text || text.trim().length < 2) return [];
  const baseProtectedRanges = computeProtectedRanges(text);
  const aiProperNounRanges = findLiteralRanges(text, hybridOpts?.aiProperNouns ?? []);
  const aiExcludeRanges = findLiteralRanges(text, hybridOpts?.aiExcludeTerms ?? []);

  // Evaluasi istilah AI valid lebih dulu (dengan guard keras KBBI, proper noun, sitasi, URL/kode)
  const aiSpans: ForeignSpan[] = [];
  const validAiTerms = Array.from(
    new Set(
      (hybridOpts?.aiItalicTerms ?? [])
        .map((t) => sanitizeAiItalicCandidate(t))
        .filter((t): t is string => t !== null)
    )
  ).sort((a, b) => b.length - a.length);

  for (const term of validAiTerms) {
    const escaped = escapeRegexLiteral(term).replace(/\s+/g, "\\s+");
    const prefixBoundary = /^[A-Za-z0-9]/.test(term) ? "(?<![A-Za-z0-9_-])" : "";
    const suffixBoundary = term.endsWith(".")
      ? "(?![A-Za-z0-9_])"
      : /[A-Za-z0-9]$/.test(term)
        ? "(?![A-Za-z0-9_-])"
        : "";
    const re = new RegExp(`${prefixBoundary}${escaped}${suffixBoundary}`, "gi");
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) {
      const start = m.index;
      const end = start + m[0].length;
      if (overlapsProtected(start, end, baseProtectedRanges)) continue;
      if (overlapsProtected(start, end, aiProperNounRanges)) continue;
      // Homonym excludeTerms hanya membatalkan kandidat AI jika excludeTerm mencakup seluruh span kandidat
      // sehingga excludeTerms: ["modal"] tetap melindungi "modal" tapi mengizinkan frasa "modal dialog".
      if (aiExcludeRanges.some((ex) => ex.start <= start && ex.end >= end)) continue;
      if (isCitationAuthorContext(text, start, end, m[0])) continue;
      if (aiSpans.some((s) => start >= s.start && end <= s.end)) continue;

      const wordCount = (m[0].trim().match(/\S+/g) ?? []).length;
      aiSpans.push({
        start,
        end,
        term: m[0],
        kind: wordCount >= 4 ? "sentence" : wordCount >= 2 ? "phrase" : "word",
      });
    }
  }

  // Untuk heuristik lokal, lindungi seluruh proper noun AI serta excludeTerms yang tidak ditutup span AI valid yang lebih panjang
  const filteredExcludeRanges = aiExcludeRanges.filter(
    (ex) => !aiSpans.some((s) => s.start < ex.start || s.end > ex.end ? s.start <= ex.start && s.end >= ex.end : false)
  );
  const protectedRanges: TextRange[] = [
    ...baseProtectedRanges,
    ...aiProperNounRanges,
    ...filteredExcludeRanges,
  ];
  const rawSpans: ForeignSpan[] = [...aiSpans];

  // Saat Mode AI aktif (aiAuthoritative), hindari deteksi klausa bebas lokal secara sepihak.
  // Namun bila supplementCuratedTerms aktif (dokumen Indonesia non-caption), lengkapi
  // dengan kamus frasa & kata asing baku yang tidak diblokir proper noun / excludeTerms / KBBI.
  if (!hybridOpts?.aiAuthoritative) {
    // 1. Deteksi kalimat atau kutipan berbahasa asing penuh
    rawSpans.push(...detectForeignClauseSpans(text, protectedRanges));
  }

  if (!hybridOpts?.aiAuthoritative || hybridOpts?.supplementCuratedTerms) {
    // 2. Deteksi frasa multikata & ungkapan Latin baku
    for (const re of FOREIGN_PHRASE_RES) {
      re.lastIndex = 0;
      let m: RegExpExecArray | null;
      while ((m = re.exec(text)) !== null) {
        const start = m.index;
        const end = start + m[0].length;
        if (overlapsProtected(start, end, protectedRanges)) continue;
        if (isCitationAuthorContext(text, start, end, m[0])) continue;
        if (rawSpans.some((s) => s.start <= start && s.end >= end)) continue;
        rawSpans.push({
          start,
          end,
          term: m[0],
          kind: "phrase",
        });
      }
    }

    // 3. Deteksi kata tunggal & bentuk berimbuhan Indonesia ber-strip (mis. di-download, database-nya)
    const wordRe = /[A-Za-z][A-Za-z0-9]*(?:-[A-Za-z0-9]+)*/g;
    let wm: RegExpExecArray | null;
    while ((wm = wordRe.exec(text)) !== null) {
      const raw = wm[0];
      const start = wm.index;
      const end = start + raw.length;
      if (overlapsProtected(start, end, protectedRanges)) continue;
      if (isCitationAuthorContext(text, start, end, raw)) continue;
      if (rawSpans.some((s) => start < s.end && end > s.start)) continue;

      // Tentukan apakah berada di awal kalimat/klausa
      const beforeCtx = text.slice(Math.max(0, start - 3), start);
      const atClauseStart = start === 0 || /(?:^|[.!?:;("\u201C]\s*)$/.test(beforeCtx);

      if (raw.includes("-")) {
        const parts = raw.split("-");
        const firstLower = parts[0].toLowerCase();
        const lastLower = parts[parts.length - 1].toLowerCase();

        if (parts.length >= 2 && ID_HYPHEN_PREFIXES.has(firstLower)) {
          const stem = parts.slice(1).join("-");
          const stemStart = start + parts[0].length + 1;
          const stemEnd = end;
          if (
            parts.slice(1).some((p) => classifySingleWordToken(p, false)) ||
            FOREIGN_SINGLE_WORDS.has(stem.toLowerCase())
          ) {
            rawSpans.push({
              start: stemStart,
              end: stemEnd,
              term: text.slice(stemStart, stemEnd),
              kind: "word",
            });
          }
          continue;
        }

        if (parts.length >= 2 && ID_HYPHEN_SUFFIXES.has(lastLower)) {
          const stem = parts.slice(0, -1).join("-");
          const stemStart = start;
          const stemEnd = end - parts[parts.length - 1].length - 1;
          if (
            parts.slice(0, -1).some((p) => classifySingleWordToken(p, atClauseStart)) ||
            FOREIGN_SINGLE_WORDS.has(stem.toLowerCase())
          ) {
            rawSpans.push({
              start: stemStart,
              end: stemEnd,
              term: text.slice(stemStart, stemEnd),
              kind: "word",
            });
          }
          continue;
        }

        // Kata majemuk ber-strip Inggris (real-time, open-source, e-commerce, user-friendly)
        const lowerRaw = raw.toLowerCase();
        const meaningfulParts = parts.filter((p) => p.toLowerCase() !== "e");
        if (
          FOREIGN_SINGLE_WORDS.has(lowerRaw) ||
          (meaningfulParts.length >= 1 &&
            parts.some((p) => classifySingleWordToken(p, atClauseStart)) &&
            !parts.some((p) => ID_ONLY_WORDS.has(p.toLowerCase())))
        ) {
          rawSpans.push({ start, end, term: raw, kind: "word" });
        }
        continue;
      }

      // Lindungi kata pengantar umum Indonesia/serapan di depan akronim kapital penuh (mis. "file PDF", "format CDR")
      const lowerSingle = raw.toLowerCase();
      if (
        KBBI_WRAPPER_WITH_ACRONYM_WORDS.has(lowerSingle) &&
        /^\s+[A-Z0-9]{2,}(?![a-z])/.test(text.slice(end))
      ) {
        continue;
      }

      if (classifySingleWordToken(raw, atClauseStart)) {
        rawSpans.push({ start, end, term: raw, kind: "word" });
      }
    }
  }

  if (rawSpans.length === 0) return [];

  // Urutkan & gabungkan span tumpang tindih (interval merge)
  rawSpans.sort((a, b) => a.start - b.start || b.end - a.end);
  const deduped: ForeignSpan[] = [];
  for (const s of rawSpans) {
    const prev = deduped[deduped.length - 1];
    if (!prev || s.start >= prev.end) {
      deduped.push({ ...s });
    } else if (s.end > prev.end) {
      prev.end = s.end;
      prev.term = text.slice(prev.start, prev.end);
      if (s.kind === "sentence") prev.kind = "sentence";
      else if (prev.kind === "word" && s.kind === "phrase") prev.kind = "phrase";
    }
  }

  // Gabungkan span asing berdekatan yang hanya dipisahkan spasi atau penghubung Inggris (of/and/the/...)
  const merged: ForeignSpan[] = [];
  for (const curr of deduped) {
    const prev = merged[merged.length - 1];
    if (!prev) {
      merged.push(curr);
      continue;
    }
    const gap = text.slice(prev.end, curr.start);
    if (
      gap.length > 0 &&
      gap.length <= 12 &&
      ENGLISH_CONNECTOR_GAP_RE.test(gap) &&
      !overlapsProtected(prev.end, curr.start, protectedRanges)
    ) {
      prev.end = curr.end;
      prev.term = text.slice(prev.start, prev.end);
      if (prev.kind !== "sentence") {
        prev.kind = curr.kind === "sentence" ? "sentence" : "phrase";
      }
    } else {
      merged.push(curr);
    }
  }

  return merged;
}
