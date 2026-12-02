/**
 * CERIA COUNSELING CENTER – Your Safe Space to Grow
 * Backend: Google Apps Script + Google Spreadsheet
 *
 * CARA PAKAI SINGKAT
 * 1. Buka script.google.com > Proyek baru > tempel seluruh kode ini ke Code.gs.
 * 2. Pilih fungsi setupAwal lalu klik Jalankan (izinkan akses). Spreadsheet dibuat otomatis
 *    dan ID-nya tampil di Execution log serta di sheet "Pengaturan".
 *    (Atau isi SPREADSHEET_ID di bawah jika kamu sudah punya spreadsheet sendiri.)
 * 3. Terapkan > Deployment baru > Jenis: Aplikasi web.
 *    Jalankan sebagai: Saya | Yang memiliki akses: Siapa saja.
 * 4. Salin URL web app (berakhiran /exec) ke CONFIG.API_URL di script.js.
 *
 * Data pendaftaran hanya tersimpan di Spreadsheet milik admin. Jangan bagikan
 * spreadsheet secara publik. Website tidak menampilkan data pribadi konseli.
 */

// Kosongkan untuk dibuat otomatis oleh setupAwal(), atau tempel ID spreadsheet milikmu.
var SPREADSHEET_ID = '';

var NAMA_SPREADSHEET = 'Database Ceria Counseling Center';
var SHEET = {
  PENDAFTARAN: 'Pendaftaran',
  KONSELOR: 'Konselor',
  LAYANAN: 'Layanan',
  ARTIKEL: 'Artikel',
  JADWAL: 'Jadwal',
  PESAN: 'Pesan',
  PENGATURAN: 'Pengaturan'
};

var HEADERS = {
  Pendaftaran: ['Kode Registrasi', 'Waktu Daftar', 'Nama', 'Kontak', 'Layanan', 'Konselor', 'Topik', 'Tanggal', 'Waktu', 'Metode', 'Keterangan', 'Persetujuan', 'Status', 'Catatan Admin'],
  Konselor: ['ID', 'Nama', 'Avatar', 'Deskripsi', 'Bidang Layanan', 'Foto (URL)', 'Aktif'],
  Layanan: ['ID', 'Nama', 'Ikon', 'Deskripsi Singkat', 'Deskripsi', 'Tujuan', 'Manfaat', 'Sasaran', 'Prosedur', 'Aktif'],
  Artikel: ['ID', 'Kategori', 'Judul', 'Gambar (URL)', 'Ringkasan', 'Isi', 'Tampil'],
  Jadwal: ['ID Konselor', 'Konselor', 'Hari', 'Jam', 'Status'],
  Pesan: ['Waktu', 'Nama', 'Kontak', 'Pesan', 'Status'],
  Pengaturan: ['Kunci', 'Nilai']
};

var STATUS_LIST = ['Menunggu Konfirmasi', 'Dikonfirmasi', 'Dijadwalkan Ulang', 'Selesai', 'Dibatalkan', 'Ditolak'];
var STATUS_TIDAK_AKTIF = ['Dibatalkan', 'Ditolak'];
var HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
var MAKS_HARI_KE_DEPAN = 60;
var MAKS_DAFTAR_PER_JAM = 5;

// Data awal (layanan, konselor, artikel, pengaturan) diisi otomatis saat setupAwal().
var SEED = {
  "pengaturan": {
    "nama_lembaga": "Ceria Counseling Center",
    "jam_operasional": "Senin – Jumat, 09.00 – 15.00 WIB",
    "lokasi": "Semarang, Jawa Tengah",
    "admin1_nama": "Nova",
    "admin1_wa": "08199987101",
    "admin2_nama": "Fara",
    "admin2_wa": "088214881763",
    "instagram": "ceriacounselingcenter"
  },
  "layanan": [
    {
      "id": "L1",
      "nama": "Konseling Individu",
      "ikon": "user-round",
      "ringkas": "Pendampingan satu lawan satu untuk memahami diri dan menyelesaikan masalah pribadi, emosional, sosial, maupun akademik.",
      "deskripsi": "Layanan bantuan secara individual untuk membantu konseli memahami diri dan menyelesaikan permasalahan pribadi, emosional, sosial, maupun akademik.",
      "tujuan": [
        "Membantu konseli memahami perasaan, pikiran, dan akar dari masalah yang dihadapi",
        "Menemukan langkah penyelesaian yang realistis dan sesuai kemampuan",
        "Menguatkan kemampuan konseli dalam mengambil keputusan sendiri"
      ],
      "manfaat": [
        "Ruang bercerita yang aman, tenang, dan tanpa penghakiman",
        "Dukungan emosional yang terarah",
        "Rencana tindak lanjut yang jelas setelah sesi"
      ],
      "sasaran": "Siswa, mahasiswa, dan individu yang membutuhkan pendampingan pribadi secara tertutup.",
      "prosedur": [
        "Isi formulir pendaftaran dan setujui kebijakan privasi",
        "Admin mengonfirmasi jadwal melalui WhatsApp atau email",
        "Sesi dibuka dengan perkenalan dan kesepakatan kerahasiaan",
        "Konseli dan konselor menelaah masalah secara bertahap",
        "Menyusun langkah tindak lanjut bersama",
        "Sesi ditutup dan dijadwalkan lanjutan jika diperlukan"
      ],
      "aktif": true
    },
    {
      "id": "L2",
      "nama": "Bimbingan Kelompok",
      "ikon": "users-round",
      "ringkas": "Belajar bersama dalam kelompok kecil untuk melatih komunikasi, kepercayaan diri, dan pemahaman diri.",
      "deskripsi": "Layanan bimbingan yang dilakukan dalam suasana kelompok untuk membantu konseli mengembangkan kemampuan sosial, komunikasi, kepercayaan diri, dan pemahaman diri.",
      "tujuan": [
        "Melatih keterampilan komunikasi dan kerja sama",
        "Meningkatkan kepercayaan diri melalui interaksi yang positif",
        "Belajar dari pengalaman dan sudut pandang anggota lain"
      ],
      "manfaat": [
        "Merasa tidak sendirian karena banyak yang mengalami hal serupa",
        "Latihan langsung bersosialisasi di lingkungan yang suportif",
        "Wawasan baru dari diskusi kelompok"
      ],
      "sasaran": "Kelompok kecil, misalnya teman sekelas, organisasi, atau komunitas yang ingin berkembang bersama.",
      "prosedur": [
        "Daftarkan kelompok melalui formulir dan jelaskan topik yang dibutuhkan",
        "Admin mengonfirmasi jumlah peserta dan jadwal",
        "Pembukaan: perkenalan dan kesepakatan aturan kelompok",
        "Kegiatan inti berupa diskusi dan latihan terpandu",
        "Refleksi bersama di akhir sesi",
        "Penutupan dan penentuan kebutuhan lanjutan"
      ],
      "aktif": true
    },
    {
      "id": "L3",
      "nama": "Bimbingan Klasikal",
      "ikon": "presentation",
      "ringkas": "Materi pengembangan pribadi, sosial, belajar, dan karier yang disampaikan kepada satu kelas atau kelompok besar.",
      "deskripsi": "Layanan bimbingan yang diberikan kepada kelompok besar atau kelas dengan materi pengembangan pribadi, sosial, belajar, dan karier.",
      "tujuan": [
        "Memberikan pemahaman umum tentang topik pengembangan diri",
        "Membekali peserta dengan keterampilan hidup yang praktis",
        "Mencegah munculnya masalah melalui informasi sejak dini"
      ],
      "manfaat": [
        "Materi disampaikan secara interaktif dan mudah dipahami",
        "Menjangkau banyak peserta sekaligus",
        "Peserta mengenali kebutuhan layanan lanjutan"
      ],
      "sasaran": "Kelas, angkatan, atau kelompok besar di sekolah, kampus, maupun komunitas.",
      "prosedur": [
        "Ajukan permintaan melalui formulir dan sebutkan topik serta jumlah peserta",
        "Admin dan konselor menyepakati materi dan jadwal",
        "Penyampaian materi dengan metode interaktif",
        "Diskusi, tanya jawab, dan latihan singkat",
        "Evaluasi dan umpan balik peserta",
        "Tindak lanjut bagi peserta yang membutuhkan layanan lain"
      ],
      "aktif": true
    },
    {
      "id": "L4",
      "nama": "Konseling Karier",
      "ikon": "compass",
      "ringkas": "Kenali minat, bakat, dan kemampuanmu untuk merencanakan pendidikan lanjutan serta pilihan karier.",
      "deskripsi": "Layanan yang membantu konseli mengenali minat, bakat, kemampuan, serta merencanakan pendidikan lanjutan dan pilihan karier masa depan.",
      "tujuan": [
        "Mengenali minat, bakat, nilai diri, dan kemampuan",
        "Memahami pilihan pendidikan dan dunia kerja",
        "Menyusun rencana langkah menuju tujuan karier"
      ],
      "manfaat": [
        "Keputusan karier yang lebih mantap dan berdasar",
        "Gambaran jelas tentang langkah berikutnya",
        "Berkurangnya kebingungan saat memilih jurusan atau pekerjaan"
      ],
      "sasaran": "Siswa menjelang kelulusan, mahasiswa, dan pencari kerja yang ingin memperjelas arah.",
      "prosedur": [
        "Isi formulir dan tulis kebingungan karier yang dirasakan",
        "Admin mengonfirmasi jadwal sesi",
        "Eksplorasi minat, bakat, dan nilai-nilai pribadi",
        "Pembahasan pilihan pendidikan dan karier",
        "Penyusunan rencana tindakan jangka pendek dan panjang",
        "Penutupan dan peninjauan ulang jika diperlukan"
      ],
      "aktif": true
    },
    {
      "id": "L5",
      "nama": "Konseling Keluarga",
      "ikon": "heart-handshake",
      "ringkas": "Membantu konseli dan anggota keluarga memahami masalah, memperbaiki komunikasi, dan membangun hubungan yang lebih harmonis.",
      "deskripsi": "Layanan yang membantu konseli dan anggota keluarga memahami permasalahan, meningkatkan komunikasi, serta membangun hubungan keluarga yang lebih harmonis.",
      "tujuan": [
        "Membantu anggota keluarga saling memahami sudut pandang",
        "Memperbaiki pola komunikasi dalam keluarga",
        "Menemukan solusi yang bisa diterima bersama"
      ],
      "manfaat": [
        "Suasana dialog yang tertib dan saling menghargai",
        "Konflik dibicarakan dengan cara yang lebih sehat",
        "Hubungan keluarga yang lebih hangat"
      ],
      "sasaran": "Konseli bersama orang tua, saudara, atau anggota keluarga lain yang bersedia mengikuti sesi.",
      "prosedur": [
        "Isi formulir dan jelaskan secara singkat situasi keluarga",
        "Admin mengonfirmasi kesediaan dan jadwal peserta",
        "Perkenalan dan kesepakatan aturan sesi",
        "Setiap anggota menyampaikan pandangan secara bergantian",
        "Menyusun kesepakatan dan langkah perbaikan bersama",
        "Penutupan dan tindak lanjut sesuai kebutuhan"
      ],
      "aktif": true
    }
  ],
  "konselor": [
    {
      "id": "K1",
      "nama": "Afif Ahzabi, S.Pd., Kons.",
      "avatar": 1,
      "deskripsi": "Konselor Ceria Counseling Center yang siap mendengarkan dengan tenang dan menemani konseli menemukan langkah berikutnya.",
      "bidang": "Layanan konseling umum",
      "foto": "",
      "aktif": true
    },
    {
      "id": "K2",
      "nama": "Oktian Naufal, S.Pd., Kons.",
      "avatar": 2,
      "deskripsi": "Konselor Ceria Counseling Center yang mengedepankan empati, keterbukaan, dan sikap tanpa menghakimi dalam setiap sesi.",
      "bidang": "Layanan konseling umum",
      "foto": "",
      "aktif": true
    },
    {
      "id": "K3",
      "nama": "Syarifa Ainun, S.Pd., Kons.",
      "avatar": 3,
      "deskripsi": "Konselor Ceria Counseling Center yang hadir sebagai teman bicara terpercaya untuk memahami diri dan menghadapi masalah.",
      "bidang": "Layanan konseling umum",
      "foto": "",
      "aktif": true
    },
    {
      "id": "K4",
      "nama": "Nuarifa Nastiti, S.Pd., Kons.",
      "avatar": 4,
      "deskripsi": "Konselor Ceria Counseling Center yang menjaga kerahasiaan dan mendampingi konseli mengembangkan potensi dirinya.",
      "bidang": "Layanan konseling umum",
      "foto": "",
      "aktif": true
    }
  ],
  "artikel": [
    {
      "id": "A01",
      "kategori": "Sosial",
      "judul": "Cara Meningkatkan Kepercayaan Diri",
      "gambar": "",
      "ringkasan": "Percaya diri bukan bakat bawaan. Ia bisa dilatih lewat kebiasaan kecil yang dilakukan setiap hari.",
      "isi": "Banyak orang mengira percaya diri hanya dimiliki mereka yang pandai bicara di depan umum. Padahal, cara meningkatkan kepercayaan diri justru dimulai dari hal-hal sederhana yang sering terlewat, yaitu mengenal diri sendiri apa adanya.\n\n## Mulai dari mengenali kekuatanmu\nCoba tuliskan tiga hal yang menurutmu sudah kamu lakukan dengan baik minggu ini. Tidak harus besar. Menyelesaikan tugas tepat waktu atau membantu teman pun layak dicatat.\n\n## Latihan kecil yang konsisten\n- Berani menyapa lebih dulu pada satu orang setiap hari\n- Menyampaikan pendapat singkat saat diskusi kelas\n- Mengurangi membandingkan diri dengan unggahan orang lain di media sosial\n\n## Terima kesalahan sebagai bagian dari belajar\nSalah ucap atau gagal mencoba bukan tanda kamu kurang mampu. Itu tanda kamu sedang bergerak. Jika rasa minder terus mengganggu aktivitas, berbicara dengan konselor bisa membantumu menemukan akar perasaan tersebut."
    },
    {
      "id": "A02",
      "kategori": "Sosial",
      "judul": "Membangun Hubungan Sosial yang Sehat",
      "gambar": "",
      "ringkasan": "Hubungan yang sehat dibangun dari rasa saling menghargai, bukan dari seberapa banyak teman yang kamu punya.",
      "isi": "Hubungan sosial yang sehat membuat kita merasa diterima dan tetap menjadi diri sendiri. Sebaliknya, hubungan yang melelahkan sering ditandai dengan rasa takut ditinggalkan atau terus-menerus harus menyenangkan orang lain.\n\n## Ciri hubungan yang sehat\n- Kamu bebas berpendapat tanpa takut dimusuhi\n- Ada timbal balik, bukan hanya satu pihak yang memberi\n- Perbedaan dihargai, bukan diperolok\n\n## Belajar menetapkan batas\nMengatakan tidak pada permintaan yang memberatkan bukan berarti egois. Batas yang jelas justru membuat pertemanan lebih jujur dan tahan lama.\n\n## Pilih lingkungan yang mendukung\nKamu tidak harus dekat dengan semua orang. Fokuslah pada beberapa hubungan yang membuatmu merasa aman dan bertumbuh. Bila kamu sering merasa sulit bergaul atau mengalami perundungan, jangan ragu mencari dukungan konselor."
    },
    {
      "id": "A03",
      "kategori": "Sosial",
      "judul": "Mengelola Emosi dalam Kehidupan Sehari-hari",
      "gambar": "",
      "ringkasan": "Marah, cemas, dan sedih itu wajar. Yang penting adalah bagaimana kita menanggapinya.",
      "isi": "Mengelola emosi bukan berarti menekan perasaan. Emosi adalah sinyal bahwa ada sesuatu yang penting bagi kita. Tugas kita adalah mendengarkannya tanpa membiarkannya mengendalikan tindakan.\n\n## Langkah sederhana saat emosi memuncak\n- Berhenti sejenak dan tarik napas dalam beberapa kali\n- Beri nama pada perasaanmu, misalnya \"aku kecewa\" atau \"aku cemas\"\n- Tanyakan pada diri sendiri apa yang sebenarnya memicunya\n- Tunda keputusan besar sampai kamu lebih tenang\n\n## Salurkan dengan cara yang sehat\nBercerita pada orang yang dipercaya, menulis jurnal, atau berjalan santai dapat membantu perasaan lebih terurai.\n\n## Kapan perlu bantuan\nJika emosi berat berlangsung berminggu-minggu atau mengganggu tidur, belajar, dan hubungan dengan orang lain, itu saatnya berbicara dengan konselor atau tenaga profesional."
    },
    {
      "id": "A04",
      "kategori": "Sosial",
      "judul": "Pentingnya Komunikasi dalam Pertemanan",
      "gambar": "",
      "ringkasan": "Salah paham sering muncul bukan karena niat buruk, melainkan karena sesuatu tidak pernah dibicarakan.",
      "isi": "Pertemanan yang awet biasanya punya satu kesamaan: pelakunya mau saling bicara. Komunikasi dalam pertemanan membantu mencegah asumsi yang keliru dan memberi ruang untuk saling memahami.\n\n## Dengarkan sebelum menanggapi\nCoba dengarkan sampai temanmu selesai bicara. Ulangi dengan kata-katamu sendiri untuk memastikan kamu paham maksudnya.\n\n## Gunakan kalimat \"aku\"\nBilang \"aku merasa diabaikan saat pesanku tidak dibalas\" terasa lebih ringan daripada \"kamu selalu cuek\". Cara ini mengurangi sikap defensif.\n\n## Berani menyelesaikan masalah\nMenghindar mungkin terasa aman, tetapi masalah yang dibiarkan biasanya membesar. Pilih waktu yang tepat, sampaikan dengan tenang, dan siap menerima sudut pandang yang berbeda."
    },
    {
      "id": "A05",
      "kategori": "Belajar",
      "judul": "Tips Meningkatkan Motivasi Belajar",
      "gambar": "",
      "ringkasan": "Semangat belajar naik turun itu normal. Berikut cara menjaganya tetap menyala.",
      "isi": "Hampir setiap pelajar pernah merasa malas dan kehilangan semangat. Cara meningkatkan motivasi belajar yang paling efektif biasanya bukan dengan memaksa diri, tetapi dengan membuat prosesnya terasa bermakna dan bisa dijalani.\n\n## Tentukan alasanmu\nTanyakan pada diri sendiri, untuk apa aku belajar ini? Kaitkan materi dengan cita-cita atau minatmu agar terasa relevan.\n\n## Pecah target menjadi kecil\n- Target harian yang spesifik, misalnya membaca dua halaman\n- Beri penghargaan kecil setelah target tercapai\n- Catat kemajuanmu supaya terlihat hasilnya\n\n## Ciptakan suasana yang nyaman\nBelajar di tempat yang rapi, jauhkan gawai yang mengganggu, dan cari teman belajar yang saling menyemangati. Bila motivasi hilang cukup lama, bisa jadi ada masalah lain di baliknya, dan konselor siap membantumu menelusurinya."
    },
    {
      "id": "A06",
      "kategori": "Belajar",
      "judul": "Strategi Mengatasi Prokrastinasi Akademik",
      "gambar": "",
      "ringkasan": "Menunda tugas bukan soal malas semata. Kenali pemicunya, lalu atasi dengan langkah yang tepat.",
      "isi": "Prokrastinasi akademik adalah kebiasaan menunda tugas belajar, padahal kita tahu akibatnya. Sering kali penyebabnya adalah takut gagal, bingung memulai, atau tugas yang terasa terlalu besar.\n\n## Kenali pemicunya\nCatat kapan kamu paling sering menunda. Apakah saat tugas sulit, saat lelah, atau saat ponsel ada di dekatmu?\n\n## Strategi yang bisa dicoba\n- Aturan dua menit: mulai kerjakan hanya dua menit, biasanya kamu akan lanjut\n- Teknik fokus 25 menit lalu istirahat 5 menit\n- Pasang tenggat pribadi lebih awal dari tenggat resmi\n- Minta teman menjadi pengingat\n\n## Maafkan diri dan mulai lagi\nBerhenti menyalahkan diri atas penundaan kemarin. Fokus pada langkah pertama hari ini. Jika kebiasaan ini terasa sulit diubah sendirian, konseling dapat membantumu menyusun strategi yang cocok."
    },
    {
      "id": "A07",
      "kategori": "Belajar",
      "judul": "Cara Mengelola Waktu Belajar secara Efektif",
      "gambar": "",
      "ringkasan": "Waktu belajar yang tertata membuat kegiatan sekolah, organisasi, dan istirahat tetap seimbang.",
      "isi": "Mengelola waktu belajar secara efektif bukan berarti belajar tanpa henti. Intinya adalah memakai waktu yang ada untuk hal yang paling penting, tanpa mengorbankan istirahat.\n\n## Buat jadwal yang realistis\nTuliskan semua kegiatan mingguan, lalu tentukan blok waktu belajar. Sisakan jeda agar jadwal tidak terlalu kaku.\n\n## Utamakan yang penting dan mendesak\n- Kerjakan tugas dengan tenggat terdekat lebih dulu\n- Pisahkan tugas berat untuk saat energimu paling baik\n- Hindari mengerjakan banyak hal sekaligus\n\n## Evaluasi tiap akhir pekan\nLihat jadwal mana yang berjalan dan mana yang tidak. Sesuaikan, jangan menyerah. Tidur cukup dan makan teratur juga bagian dari manajemen waktu, karena tubuh yang lelah sulit diajak fokus."
    },
    {
      "id": "A08",
      "kategori": "Belajar",
      "judul": "Mengatasi Kesulitan dalam Belajar",
      "gambar": "",
      "ringkasan": "Setiap orang punya cara belajar yang berbeda. Temukan caramu dan jangan sungkan meminta bantuan.",
      "isi": "Merasa sulit memahami pelajaran bisa dialami siapa saja. Kesulitan belajar tidak otomatis berarti kamu kurang pintar. Bisa jadi cara belajarnya belum cocok, atau ada hal lain yang mengganggu konsentrasi.\n\n## Cari tahu letak kesulitannya\nApakah kamu sulit memahami materi, sulit mengingat, atau sulit fokus? Jawabannya akan menentukan solusi.\n\n## Coba cara belajar yang bervariasi\n- Membuat peta pikiran atau ringkasan visual\n- Menjelaskan kembali materi kepada teman\n- Mengerjakan latihan soal secara bertahap\n\n## Jangan ragu bertanya\nBertanya kepada guru, dosen, atau teman bukan tanda lemah. Jika kesulitan belajar disertai rasa cemas berlebihan, atau terjadi terus meski sudah berusaha, konselor dapat membantu mengenali kendala dan merencanakan dukungan yang sesuai."
    },
    {
      "id": "A09",
      "kategori": "Karier",
      "judul": "Mengenali Minat dan Bakat untuk Masa Depan",
      "gambar": "",
      "ringkasan": "Minat dan bakat adalah kompas awal untuk memilih jalur pendidikan dan pekerjaan.",
      "isi": "Mengenali minat dan bakat adalah langkah awal merencanakan masa depan. Minat berkaitan dengan apa yang kamu sukai, sedangkan bakat berkaitan dengan kecenderungan kemampuan yang mudah kamu kembangkan.\n\n## Pertanyaan untuk refleksi\n- Kegiatan apa yang membuatmu lupa waktu?\n- Hal apa yang sering diminta orang lain untuk kamu bantu?\n- Mata pelajaran atau topik apa yang membuatmu penasaran?\n\n## Coba banyak hal\nIkut organisasi, kursus singkat, atau proyek kecil membantumu melihat apa yang cocok. Tidak masalah jika minatmu berubah, itu bagian dari proses mengenal diri.\n\n## Jangan hanya menebak\nHasil refleksi bisa dilengkapi dengan diskusi bersama konselor, sehingga arahmu lebih jelas dan tidak sekadar ikut-ikutan teman."
    },
    {
      "id": "A10",
      "kategori": "Karier",
      "judul": "Tips Menentukan Pilihan Karier",
      "gambar": "",
      "ringkasan": "Bingung memilih jurusan atau pekerjaan? Pertimbangkan beberapa hal ini sebelum memutuskan.",
      "isi": "Menentukan pilihan karier terasa berat karena menyangkut masa depan. Kabar baiknya, kamu tidak perlu langsung menemukan jawaban sempurna. Kamu hanya perlu mengambil keputusan terbaik dengan informasi yang ada.\n\n## Pertimbangkan empat hal\n- Minat: apa yang kamu sukai\n- Kemampuan: apa yang bisa kamu kembangkan\n- Nilai pribadi: apa yang penting bagimu, misalnya stabilitas atau kebebasan\n- Peluang: bagaimana prospek dan kebutuhan di lapangan\n\n## Cari informasi dari sumber langsung\nBerbincanglah dengan orang yang sudah bekerja di bidang yang kamu incar. Pengalaman nyata sering lebih jujur daripada brosur.\n\n## Siapkan rencana cadangan\nMemiliki alternatif membuatmu lebih tenang. Konseling karier dapat membantu menyusun pilihan dan langkah yang masuk akal untukmu."
    },
    {
      "id": "A11",
      "kategori": "Karier",
      "judul": "Persiapan Memasuki Dunia Kerja",
      "gambar": "",
      "ringkasan": "Dunia kerja menuntut lebih dari nilai akademik. Siapkan keterampilan dan mentalmu sejak sekarang.",
      "isi": "Memasuki dunia kerja adalah transisi besar. Selain ijazah, perusahaan umumnya mencari sikap dan keterampilan yang membuat seseorang mudah bekerja sama dan terus belajar.\n\n## Keterampilan yang perlu dilatih\n- Komunikasi yang jelas dan sopan\n- Kerja sama tim\n- Kemampuan memecahkan masalah\n- Disiplin dan tanggung jawab\n\n## Siapkan berkas dan diri\nSusun CV yang rapi dan jujur, latih menjawab pertanyaan wawancara, dan cari tahu tentang tempat yang kamu lamar.\n\n## Siapkan mental\nPenolakan adalah hal biasa dalam proses melamar kerja. Anggap sebagai bahan belajar, bukan penilaian atas nilai dirimu. Magang atau kegiatan sukarela juga bisa menjadi bekal pengalaman sebelum benar-benar bekerja."
    },
    {
      "id": "A12",
      "kategori": "Karier",
      "judul": "Mengenal Potensi Diri untuk Menentukan Karier",
      "gambar": "",
      "ringkasan": "Potensi diri adalah modal utama. Semakin kamu mengenalnya, semakin mantap langkah kariermu.",
      "isi": "Potensi diri mencakup kemampuan, kepribadian, nilai, dan semangat yang kamu miliki. Banyak orang baru menyadarinya setelah bekerja bertahun-tahun, padahal mengenalnya lebih awal akan membantu menentukan arah yang tepat.\n\n## Cara mengenal potensi diri\n- Minta pendapat jujur dari orang terdekat tentang kelebihanmu\n- Perhatikan pengalaman yang membuatmu bangga\n- Catat kegiatan yang membuatmu bersemangat dan yang menguras tenaga\n\n## Hubungkan dengan pilihan karier\nSetelah punya gambaran, cocokkan dengan bidang pekerjaan yang membutuhkan kekuatanmu. Ingat bahwa potensi dapat dilatih, jadi jangan membatasi diri hanya pada apa yang sudah bisa hari ini.\n\n## Dampingi dengan diskusi\nSesi konseling karier memberi ruang untuk menelaah potensi secara lebih terarah dan menyusun rencana pengembangannya."
    },
    {
      "id": "A13",
      "kategori": "Keluarga",
      "judul": "Pentingnya Komunikasi dalam Keluarga",
      "gambar": "",
      "ringkasan": "Rumah terasa lebih hangat ketika setiap anggota keluarga merasa didengar.",
      "isi": "Komunikasi dalam keluarga adalah fondasi hubungan yang saling percaya. Ketika anggota keluarga merasa didengar, mereka lebih terbuka dan lebih mudah mencari solusi bersama saat ada masalah.\n\n## Sediakan waktu bersama\nMakan malam tanpa gawai atau obrolan santai di akhir pekan bisa menjadi kesempatan sederhana untuk saling bercerita.\n\n## Dengarkan dengan sungguh-sungguh\n- Tatap lawan bicara dan jangan memotong\n- Tanyakan perasaannya, bukan hanya fakta kejadiannya\n- Hargai pendapat meski berbeda\n\n## Pilih kata dengan hati-hati\nNada tinggi dan label negatif membuat pesan sulit diterima. Sampaikan kebutuhan dengan tenang dan jelas. Jika komunikasi di rumah terasa buntu, konseling keluarga dapat menjadi ruang yang netral untuk memulai kembali."
    },
    {
      "id": "A14",
      "kategori": "Keluarga",
      "judul": "Membangun Hubungan Keluarga yang Harmonis",
      "gambar": "",
      "ringkasan": "Keluarga yang harmonis bukan keluarga tanpa masalah, tetapi keluarga yang mau menyelesaikannya bersama.",
      "isi": "Keluarga harmonis sering dibayangkan selalu damai. Kenyataannya, setiap keluarga pasti menghadapi perbedaan. Yang membedakan adalah cara menyikapinya.\n\n## Kebiasaan yang menguatkan\n- Saling mengucapkan terima kasih dan maaf\n- Membuat kegiatan rutin bersama, sekecil apa pun\n- Membagi tanggung jawab rumah secara adil\n\n## Beri ruang untuk bertumbuh\nSetiap anggota keluarga punya kebutuhan dan tahap perkembangan berbeda. Menghargai privasi dan pilihan masing-masing membantu menjaga rasa aman.\n\n## Rawat hubungan setiap hari\nHarmoni tidak dibangun dalam semalam. Ia tumbuh dari perhatian kecil yang konsisten. Bila ada luka lama yang belum selesai, pendampingan konselor dapat membantu keluarga membicarakannya dengan lebih aman."
    },
    {
      "id": "A15",
      "kategori": "Keluarga",
      "judul": "Mengatasi Konflik antara Orang Tua dan Anak",
      "gambar": "",
      "ringkasan": "Perbedaan pandangan antara orang tua dan anak itu wajar. Kuncinya ada pada cara membicarakannya.",
      "isi": "Konflik antara orang tua dan anak sering muncul karena perbedaan harapan, zaman, atau cara menyampaikan kasih sayang. Orang tua mungkin ingin melindungi, sementara anak ingin dipercaya.\n\n## Untuk anak dan remaja\n- Pilih waktu saat suasana tenang untuk bicara\n- Sampaikan perasaan dan alasanmu dengan sopan\n- Cobalah memahami kekhawatiran orang tua\n\n## Untuk orang tua\n- Dengarkan dulu sebelum menasihati\n- Hindari membandingkan anak dengan orang lain\n- Libatkan anak dalam keputusan yang menyangkut dirinya\n\n## Cari titik tengah\nTidak semua hal harus dimenangkan salah satu pihak. Kesepakatan yang dibuat bersama biasanya lebih mudah dijalankan. Jika perdebatan terus berulang, konseling keluarga bisa menjadi jalan untuk menengahi dengan adil."
    },
    {
      "id": "A16",
      "kategori": "Keluarga",
      "judul": "Membangun Hubungan yang Saling Memahami dalam Keluarga",
      "gambar": "",
      "ringkasan": "Saling memahami dimulai dari kemauan melihat keadaan dari sudut pandang anggota keluarga lain.",
      "isi": "Saling memahami dalam keluarga berarti kita berusaha mengerti perasaan dan kebutuhan orang lain, meski tidak selalu sependapat. Sikap ini menumbuhkan rasa aman bagi setiap anggota.\n\n## Latih empati di rumah\nSebelum bereaksi, tanyakan pada diri sendiri: apa yang mungkin sedang ia rasakan? Pertanyaan sederhana ini sering mengubah cara kita menanggapi.\n\n## Kenali bahasa kasih sayang masing-masing\nAda yang menunjukkan sayang lewat kata-kata, ada yang lewat tindakan, ada pula lewat kebersamaan. Mengetahuinya membantu mencegah salah tafsir.\n\n## Beri waktu dan kesabaran\nPemahaman tumbuh perlahan. Rayakan kemajuan kecil, seperti obrolan yang berakhir tanpa bertengkar. Saat dibutuhkan, konselor dapat mendampingi keluarga membangun pola komunikasi yang lebih sehat."
    }
  ]
};

/* =========================================================
 * SETUP
 * ======================================================= */

function setupAwal() {
  var ss = getSS_(true);
  Object.keys(HEADERS).forEach(function (nama) {
    var sh = ss.getSheetByName(nama) || ss.insertSheet(nama);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS[nama].length).setValues([HEADERS[nama]]);
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS[nama].length)
      .setFontWeight('bold').setBackground('#123B75').setFontColor('#FFFFFF');
  });

  // Kolom teks agar nomor telepon, tanggal, dan jam tidak berubah format otomatis.
  var p = ss.getSheetByName(SHEET.PENDAFTARAN);
  [4, 8, 9].forEach(function (c) { p.getRange(2, c, 2000, 1).setNumberFormat('@'); });
  p.getRange(2, 13, 2000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUS_LIST, true).setAllowInvalid(false).build()
  );
  p.setColumnWidths(1, 14, 150);
  ss.getSheetByName(SHEET.PESAN).getRange(2, 3, 2000, 1).setNumberFormat('@');
  var j = ss.getSheetByName(SHEET.JADWAL);
  j.getRange(2, 4, 500, 1).setNumberFormat('@');
  j.getRange(2, 5, 500, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Tersedia', 'Libur'], true).build()
  );
  ss.getSheetByName(SHEET.PENGATURAN).getRange(2, 2, 100, 1).setNumberFormat('@');

  isiDataAwal_(ss);

  var def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1') || ss.getSheetByName('Lembar1');
  if (def && ss.getSheets().length > 1) { try { ss.deleteSheet(def); } catch (e) {} }

  Logger.log('SELESAI. ID Spreadsheet: ' + ss.getId());
  Logger.log('URL Spreadsheet: ' + ss.getUrl());
  return ss.getId();
}

function isiDataAwal_(ss) {
  var sh;

  sh = ss.getSheetByName(SHEET.LAYANAN);
  if (sh.getLastRow() < 2 && SEED.layanan) {
    var rows = SEED.layanan.map(function (l) {
      return [l.id, l.nama, l.ikon, l.ringkas, l.deskripsi, gabung_(l.tujuan), gabung_(l.manfaat), l.sasaran, gabung_(l.prosedur), l.aktif ? 'Ya' : 'Tidak'];
    });
    sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }

  sh = ss.getSheetByName(SHEET.KONSELOR);
  if (sh.getLastRow() < 2 && SEED.konselor) {
    var kr = SEED.konselor.map(function (k) {
      return [k.id, k.nama, k.avatar, k.deskripsi, k.bidang, k.foto, k.aktif ? 'Ya' : 'Tidak'];
    });
    sh.getRange(2, 1, kr.length, kr[0].length).setValues(kr);
  }

  sh = ss.getSheetByName(SHEET.ARTIKEL);
  if (sh.getLastRow() < 2 && SEED.artikel) {
    var ar = SEED.artikel.map(function (a) {
      return [a.id, a.kategori, a.judul, a.gambar, a.ringkasan, a.isi, 'Ya'];
    });
    sh.getRange(2, 1, ar.length, ar[0].length).setValues(ar);
    sh.setColumnWidth(6, 420);
  }

  sh = ss.getSheetByName(SHEET.JADWAL);
  if (sh.getLastRow() < 2 && SEED.konselor) {
    // Jadwal awal sebagai contoh. Ubah langsung di sheet ini sesuai ketersediaan konselor.
    var jam = ['09:00', '10:00', '11:00', '13:00', '14:00'];
    var hari = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat'];
    var jr = [];
    SEED.konselor.forEach(function (k) {
      hari.forEach(function (h) {
        jam.forEach(function (t) { jr.push([k.id, k.nama, h, t, 'Tersedia']); });
      });
    });
    sh.getRange(2, 1, jr.length, 5).setValues(jr);
  }

  sh = ss.getSheetByName(SHEET.PENGATURAN);
  if (sh.getLastRow() < 2 && SEED.pengaturan) {
    var pr = Object.keys(SEED.pengaturan).map(function (key) { return [key, SEED.pengaturan[key]]; });
    pr.push(['email_notifikasi_admin', '']);
    pr.push(['spreadsheet_id', ss.getId()]);
    sh.getRange(2, 1, pr.length, 2).setValues(pr);
    sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 360);
  }
}

/* =========================================================
 * ENDPOINT
 * ======================================================= */

function doGet(e) {
  try {
    var aksi = (e && e.parameter && e.parameter.action) || 'ping';
    var p = e.parameter || {};
    if (aksi === 'init') return json_({ ok: true, data: ambilInit_() });
    if (aksi === 'slots') return json_({ ok: true, slots: ambilSlot_(p.konselor, p.tanggal) });
    if (aksi === 'status') return json_(cekStatus_(p.kode));
    return json_({ ok: true, pesan: 'Ceria Counseling Center API aktif' });
  } catch (err) {
    return json_({ ok: false, pesan: 'Terjadi kesalahan pada server. Silakan coba lagi.' }, err);
  }
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'daftar') return json_(simpanPendaftaran_(body));
    if (body.action === 'pesan') return json_(simpanPesan_(body));
    return json_({ ok: false, pesan: 'Aksi tidak dikenal.' });
  } catch (err) {
    return json_({ ok: false, pesan: 'Terjadi kesalahan pada server. Silakan coba lagi.' }, err);
  }
}

function json_(obj, err) {
  if (err) console.error(err && err.stack ? err.stack : err);
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* =========================================================
 * DATA PUBLIK (tanpa data pribadi konseli)
 * ======================================================= */

function ambilInit_() {
  var ss = getSS_(false);
  var layanan = bacaTabel_(ss, SHEET.LAYANAN).filter(aktif_).map(function (r) {
    return {
      id: r['ID'], nama: r['Nama'], ikon: r['Ikon'], ringkas: r['Deskripsi Singkat'], deskripsi: r['Deskripsi'],
      tujuan: pisah_(r['Tujuan']), manfaat: pisah_(r['Manfaat']), sasaran: r['Sasaran'], prosedur: pisah_(r['Prosedur'])
    };
  });
  var konselor = bacaTabel_(ss, SHEET.KONSELOR).filter(aktif_).map(function (r) {
    return { id: r['ID'], nama: r['Nama'], avatar: Number(r['Avatar']) || 1, deskripsi: r['Deskripsi'], bidang: r['Bidang Layanan'], foto: r['Foto (URL)'] };
  });
  var artikel = bacaTabel_(ss, SHEET.ARTIKEL).filter(function (r) { return String(r['Tampil']).toLowerCase() !== 'tidak'; }).map(function (r) {
    return { id: r['ID'], kategori: r['Kategori'], judul: r['Judul'], gambar: r['Gambar (URL)'], ringkasan: r['Ringkasan'], isi: r['Isi'] };
  });
  var pengaturan = {};
  var hiddenKeys = ['email_notifikasi_admin', 'spreadsheet_id'];
  bacaTabel_(ss, SHEET.PENGATURAN).forEach(function (r) {
    if (r['Kunci'] && hiddenKeys.indexOf(r['Kunci']) === -1) pengaturan[r['Kunci']] = String(r['Nilai']);
  });
  return { layanan: layanan, konselor: konselor, artikel: artikel, pengaturan: pengaturan };
}

function ambilSlot_(idKonselor, tanggal) {
  if (!idKonselor || !/^\d{4}-\d{2}-\d{2}$/.test(tanggal || '')) return [];
  var ss = getSS_(false);
  var hari = HARI[tanggalKeDate_(tanggal).getDay()];
  var jadwal = bacaTabel_(ss, SHEET.JADWAL).filter(function (r) {
    return String(r['ID Konselor']) === String(idKonselor) && r['Hari'] === hari && r['Status'] === 'Tersedia';
  }).map(function (r) { return String(r['Jam']); });

  var k = cariBaris_(ss, SHEET.KONSELOR, 'ID', idKonselor);
  if (!k) return [];
  var terpakai = bacaTabel_(ss, SHEET.PENDAFTARAN).filter(function (r) {
    return r['Konselor'] === k['Nama'] && String(r['Tanggal']) === tanggal && STATUS_TIDAK_AKTIF.indexOf(r['Status']) === -1;
  }).map(function (r) { return String(r['Waktu']); });

  var sekarang = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  return jadwal.filter(function (jam) {
    return terpakai.indexOf(jam) === -1 && (tanggal + ' ' + jam) > sekarang;
  }).sort();
}

function cekStatus_(kode) {
  kode = String(kode || '').trim().toUpperCase();
  if (!/^CCC-\d{6}-[A-Z0-9]{4}$/.test(kode)) return { ok: false, pesan: 'Format kode registrasi tidak valid.' };
  var r = cariBaris_(getSS_(false), SHEET.PENDAFTARAN, 'Kode Registrasi', kode);
  if (!r) return { ok: false, pesan: 'Kode registrasi tidak ditemukan.' };
  // Hanya data non-pribadi yang dikembalikan.
  return {
    ok: true,
    data: {
      kode: r['Kode Registrasi'], layanan: r['Layanan'], konselor: r['Konselor'], tanggal: String(r['Tanggal']),
      waktu: String(r['Waktu']), metode: r['Metode'], status: r['Status'], catatan: r['Catatan Admin'] || ''
    }
  };
}

/* =========================================================
 * PENYIMPANAN
 * ======================================================= */

function simpanPendaftaran_(d) {
  if (d.website) return { ok: true, pesan: 'OK' }; // honeypot untuk bot

  var nama = bersih_(d.nama, 80);
  var kontak = bersih_(d.kontak, 80);
  var topik = bersih_(d.topik, 600);
  var ket = bersih_(d.keterangan, 600);
  var metode = d.metode === 'Online' || d.metode === 'Tatap Muka' ? d.metode : '';
  var tanggal = String(d.tanggal || '');
  var waktu = String(d.waktu || '');

  if (nama.length < 3) return gagal_('Nama lengkap minimal 3 karakter.');
  if (!kontakValid_(kontak)) return gagal_('Isi nomor WhatsApp atau email yang valid.');
  if (!topik || topik.length < 5) return gagal_('Ceritakan topik singkat yang ingin dikonsultasikan.');
  if (!metode) return gagal_('Pilih metode konseling.');
  if (d.setuju !== true) return gagal_('Persetujuan kebijakan privasi wajib dicentang.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal) || !/^\d{2}:\d{2}$/.test(waktu)) return gagal_('Tanggal atau waktu tidak valid.');

  var tgl = tanggalKeDate_(tanggal);
  var hariIni = new Date(); hariIni.setHours(0, 0, 0, 0);
  var batas = new Date(hariIni.getTime() + MAKS_HARI_KE_DEPAN * 86400000);
  if (tgl < hariIni || tgl > batas) return gagal_('Pilih tanggal dalam ' + MAKS_HARI_KE_DEPAN + ' hari ke depan.');

  // Batasi pendaftaran berulang dari kontak yang sama.
  var cache = CacheService.getScriptCache();
  var kunci = 'daftar_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, kontak.toLowerCase()));
  var hitung = Number(cache.get(kunci) || 0);
  if (hitung >= MAKS_DAFTAR_PER_JAM) return gagal_('Terlalu banyak pendaftaran dalam waktu singkat. Coba lagi nanti atau hubungi admin.');

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return gagal_('Server sedang sibuk. Silakan coba lagi sebentar lagi.');
  try {
    var ss = getSS_(false);
    var layanan = cariBaris_(ss, SHEET.LAYANAN, 'ID', d.layananId);
    var konselor = cariBaris_(ss, SHEET.KONSELOR, 'ID', d.konselorId);
    if (!layanan || !aktif_(layanan)) return gagal_('Layanan tidak ditemukan.');
    if (!konselor || !aktif_(konselor)) return gagal_('Konselor tidak ditemukan.');

    if (ambilSlot_(d.konselorId, tanggal).indexOf(waktu) === -1) {
      return gagal_('Jadwal tersebut sudah terisi atau tidak tersedia. Silakan pilih waktu lain.');
    }

    var sh = ss.getSheetByName(SHEET.PENDAFTARAN);
    var kode = buatKode_(sh);
    var wib = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    sh.appendRow([
      kode, wib, aman_(nama), aman_(kontak), layanan['Nama'], konselor['Nama'], aman_(topik),
      tanggal, waktu, metode, aman_(ket), 'Setuju', 'Menunggu Konfirmasi', ''
    ]);
    cache.put(kunci, String(hitung + 1), 3600);
    notifikasiAdmin_(ss, kode, layanan['Nama'], konselor['Nama'], tanggal, waktu, metode);

    return {
      ok: true,
      pesan: 'Pendaftaran berhasil dikirim.',
      data: { kode: kode, layanan: layanan['Nama'], konselor: konselor['Nama'], tanggal: tanggal, waktu: waktu, metode: metode, status: 'Menunggu Konfirmasi' }
    };
  } finally {
    lock.releaseLock();
  }
}

function simpanPesan_(d) {
  if (d.website) return { ok: true, pesan: 'OK' };
  var nama = bersih_(d.nama, 80), kontak = bersih_(d.kontak, 80), pesan = bersih_(d.pesan, 1500);
  if (nama.length < 3) return gagal_('Nama minimal 3 karakter.');
  if (!kontakValid_(kontak)) return gagal_('Isi nomor WhatsApp atau email yang valid.');
  if (pesan.length < 10) return gagal_('Pesan terlalu singkat. Tulis minimal 10 karakter.');

  var cache = CacheService.getScriptCache();
  var kunci = 'pesan_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, kontak.toLowerCase()));
  var n = Number(cache.get(kunci) || 0);
  if (n >= MAKS_DAFTAR_PER_JAM) return gagal_('Terlalu banyak pesan dalam waktu singkat. Coba lagi nanti.');

  var sh = getSS_(false).getSheetByName(SHEET.PESAN);
  var wib = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  sh.appendRow([wib, aman_(nama), aman_(kontak), aman_(pesan), 'Baru']);
  cache.put(kunci, String(n + 1), 3600);
  return { ok: true, pesan: 'Pesan berhasil dikirim. Admin akan menghubungimu.' };
}

/* =========================================================
 * UTILITAS
 * ======================================================= */

function getSS_(buatJikaTidakAda) {
  var props = PropertiesService.getScriptProperties();
  var id = SPREADSHEET_ID || props.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var aktifSS = SpreadsheetApp.getActiveSpreadsheet();
  if (aktifSS) { props.setProperty('SPREADSHEET_ID', aktifSS.getId()); return aktifSS; }
  if (!buatJikaTidakAda) throw new Error('Spreadsheet belum disiapkan. Jalankan setupAwal() terlebih dahulu.');
  var baru = SpreadsheetApp.create(NAMA_SPREADSHEET);
  props.setProperty('SPREADSHEET_ID', baru.getId());
  return baru;
}

function bacaTabel_(ss, nama) {
  var sh = ss.getSheetByName(nama);
  if (!sh || sh.getLastRow() < 2) return [];
  var nilai = sh.getDataRange().getDisplayValues();
  var head = nilai.shift();
  return nilai.filter(function (b) { return b.join('') !== ''; }).map(function (b) {
    var o = {};
    head.forEach(function (h, i) { o[h] = b[i]; });
    return o;
  });
}

function cariBaris_(ss, nama, kolom, nilai) {
  var hasil = bacaTabel_(ss, nama).filter(function (r) { return String(r[kolom]).toUpperCase() === String(nilai).toUpperCase(); });
  return hasil.length ? hasil[0] : null;
}

function aktif_(r) {
  var v = String(r['Aktif'] === undefined ? 'Ya' : r['Aktif']).toLowerCase();
  return v !== 'tidak' && v !== 'false' && v !== 'no';
}

function gabung_(arr) { return (arr || []).join(' | '); }
function pisah_(s) { return String(s || '').split('|').map(function (x) { return x.trim(); }).filter(Boolean); }
function gagal_(pesan) { return { ok: false, pesan: pesan }; }

function bersih_(s, maks) {
  return String(s === undefined || s === null ? '' : s).replace(/[\u0000-\u001F\u007F]/g, ' ').replace(/\s+/g, ' ').trim().substring(0, maks);
}

// Mencegah formula injection di Spreadsheet.
function aman_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }

function kontakValid_(k) {
  var email = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(k);
  var hp = /^(\+?62|0)8\d{7,12}$/.test(k.replace(/[\s\-]/g, ''));
  return email || hp;
}

function tanggalKeDate_(s) {
  var p = s.split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

function buatKode_(sh) {
  var ada = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (b) { ada[b[0]] = true; });
  var huruf = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var prefix = 'CCC-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd') + '-';
  for (var n = 0; n < 50; n++) {
    var acak = '';
    for (var i = 0; i < 4; i++) acak += huruf.charAt(Math.floor(Math.random() * huruf.length));
    if (!ada[prefix + acak]) return prefix + acak;
  }
  throw new Error('Gagal membuat kode unik');
}

function notifikasiAdmin_(ss, kode, layanan, konselor, tanggal, waktu, metode) {
  try {
    var r = cariBaris_(ss, SHEET.PENGATURAN, 'Kunci', 'email_notifikasi_admin');
    var email = r && String(r['Nilai']).trim();
    if (!email) return;
    MailApp.sendEmail(email, 'Pendaftaran Baru ' + kode + ' – Ceria Counseling Center',
      'Ada pendaftaran konseling baru.\n\nKode: ' + kode + '\nLayanan: ' + layanan + '\nKonselor: ' + konselor +
      '\nJadwal: ' + tanggal + ' ' + waktu + '\nMetode: ' + metode +
      '\n\nBuka sheet "Pendaftaran" untuk melihat detail dan mengubah status.');
  } catch (e) { console.error(e); }
}
