/* ==========================================================================
   KataBaku Pro - Modul Data Kamus Lokal & Cache Dataset Excel
   Berisi pasangan kata terkurasi bawaan, daftar kata/frasa baku umum,
   serta salinan cadangan (fallback) dari dua dataset Excel agar web tetap
   dapat dipakai meskipun dibuka secara offline tanpa server lokal.
   File .xlsx asli di folder proyek tidak pernah dihapus atau diubah.
   ========================================================================== */

/**
 * Daftar pasangan koreksi bawaan (kunci = bentuk tidak baku, nilai = bentuk baku & catatan).
 */
const KOREKSI_BAWAAN = {
    'abjat': { baku: 'abjad', catatan: 'Bentuk baku yang digunakan adalah “abjad”.' },
    'absorsi': { baku: 'absorpsi', catatan: 'Gunakan bentuk “absorpsi”.' },
    'adap': { baku: 'adab', catatan: 'Bentuk bakunya “adab”.' },
    'adesi': { baku: 'adhesi', catatan: 'Bentuk bakunya “adhesi”.' },
    'ajektif': { baku: 'adjektif', catatan: 'Gunakan ejaan “adjektif”.' },
    'adpokat': { baku: 'advokat', catatan: 'Bentuk bakunya “advokat”.' },
    'afdol': { baku: 'afdal', catatan: 'Bentuk bakunya “afdal”.' },
    'ajeg': { baku: 'ajek', catatan: 'Gunakan bentuk “ajek”.' },
    'akherat': { baku: 'akhirat', catatan: 'Bentuk bakunya “akhirat”.' },
    'asesoris': { baku: 'aksesori', catatan: 'Gunakan ejaan “aksesori”.' },
    'aktip': { baku: 'aktif', catatan: 'Huruf akhir bentuk bakunya adalah f.' },
    'aktifitas': { baku: 'aktivitas', catatan: 'Bentuk bakunya menggunakan v: “aktivitas”.' },
    'aquarium': { baku: 'akuarium', catatan: 'Gunakan ejaan serapan “akuarium”.' },
    'almunium': { baku: 'aluminium', catatan: 'Bentuk bakunya “aluminium”.' },
    'ambulan': { baku: 'ambulans', catatan: 'Bentuk bakunya berakhiran -s.' },
    'analisa': { baku: 'analisis', catatan: 'Untuk nomina yang berarti penyelidikan, gunakan “analisis”.' },
    'handal': { baku: 'andal', catatan: 'Bentuk bakunya “andal”.' },
    'antene': { baku: 'antena', catatan: 'Gunakan ejaan “antena”.' },
    'antri': { baku: 'antre', catatan: 'Bentuk bakunya “antre”.' },
    'anugrah': { baku: 'anugerah', catatan: 'Bentuk bakunya “anugerah”.' },
    'apotik': { baku: 'apotek', catatan: 'Gunakan bentuk “apotek”.' },
    'azas': { baku: 'asas', catatan: 'Bentuk bakunya menggunakan s: “asas”.' },
    'atlit': { baku: 'atlet', catatan: 'Gunakan ejaan “atlet”.' },
    'atmosfir': { baku: 'atmosfer', catatan: 'Bentuk bakunya “atmosfer”.' },
    'otentik': { baku: 'autentik', catatan: 'Bentuk baku yang dipakai dalam daftar ini adalah “autentik”.' },
    'otopsi': { baku: 'autopsi', catatan: 'Gunakan ejaan “autopsi”.' },
    'adzan': { baku: 'azan', catatan: 'Bentuk serapan bakunya “azan”.' },
    'bandrol': { baku: 'banderol', catatan: 'Bentuk bakunya “banderol”.' },
    'barzah': { baku: 'barzakh', catatan: 'Gunakan ejaan “barzakh”.' },
    'batere': { baku: 'baterai', catatan: 'Bentuk bakunya “baterai”.' },
    'bathil': { baku: 'batil', catatan: 'Gunakan bentuk “batil”.' },
    'bazaar': { baku: 'bazar', catatan: 'Bentuk bakunya “bazar”.' },
    'bengkoang': { baku: 'bengkuang', catatan: 'Gunakan ejaan “bengkuang”.' },
    'blangko': { baku: 'blanko', catatan: 'Bentuk bakunya “blanko”.' },
    'bolpen': { baku: 'bolpoin', catatan: 'Gunakan ejaan “bolpoin”.' },
    'bosen': { baku: 'bosan', catatan: 'Bentuk bakunya “bosan”.' },
    'bemper': { baku: 'bumper', catatan: 'Gunakan bentuk “bumper”.' },
    'bis': { baku: 'bus', catatan: 'Untuk kendaraan umum, bentuk bakunya “bus”.' },
    'cabe': { baku: 'cabai', catatan: 'Bentuk baku yang digunakan adalah “cabai”.' },
    'cape': { baku: 'capai', catatan: 'Gunakan “capai” untuk menyatakan lelah.' },
    'cidera': { baku: 'cedera', catatan: 'Bentuk bakunya “cedera”.' },
    'cendikia': { baku: 'cendekia', catatan: 'Gunakan ejaan “cendekia”.' },
    'cengkeh': { baku: 'cengkih', catatan: 'Bentuk bakunya “cengkih”.' },
    'coklat': { baku: 'cokelat', catatan: 'Gunakan ejaan “cokelat”.' },
    'daptar': { baku: 'daftar', catatan: 'Bentuk bakunya “daftar”.' },
    'dekrit': { baku: 'dekret', catatan: 'Gunakan bentuk “dekret”.' },
    'deodorant': { baku: 'deodoran', catatan: 'Bentuk bakunya “deodoran”.' },
    'derajad': { baku: 'derajat', catatan: 'Bentuk bakunya “derajat”.' },
    'design': { baku: 'desain', catatan: 'Gunakan padanan Indonesia “desain”.' },
    'detil': { baku: 'detail', catatan: 'Bentuk bakunya “detail”.' },
    'diagnosa': { baku: 'diagnosis', catatan: 'Nomina bakunya “diagnosis”.' },
    'deviden': { baku: 'dividen', catatan: 'Gunakan ejaan “dividen”.' },
    'donator': { baku: 'donatur', catatan: 'Bentuk bakunya “donatur”.' },
    'duren': { baku: 'durian', catatan: 'Gunakan bentuk “durian”.' },
    'efektip': { baku: 'efektif', catatan: 'Bentuk bakunya berakhiran f.' },
    'efektifitas': { baku: 'efektivitas', catatan: 'Bentuk bakunya “efektivitas”.' },
    'eksport': { baku: 'ekspor', catatan: 'Gunakan bentuk “ekspor”.' },
    'extra': { baku: 'ekstra', catatan: 'Gunakan ejaan Indonesia “ekstra”.' },
    'ekstrim': { baku: 'ekstrem', catatan: 'Bentuk bakunya “ekstrem”.' },
    'ekwivalen': { baku: 'ekuivalen', catatan: 'Gunakan ejaan “ekuivalen”.' },
    'elit': { baku: 'elite', catatan: 'Bentuk bakunya “elite”.' },
    'ensiklopediaa': { baku: 'ensiklopedia', catatan: 'Hilangkan huruf a yang berlebih.' },
    'pebruari': { baku: 'februari', catatan: 'Bentuk bakunya “februari”.' },
    'filem': { baku: 'film', catatan: 'Gunakan bentuk “film”.' },
    'finish': { baku: 'finis', catatan: 'Gunakan ejaan “finis”.' },
    'photo': { baku: 'foto', catatan: 'Gunakan ejaan Indonesia “foto”.' },
    'frekwensi': { baku: 'frekuensi', catatan: 'Bentuk bakunya “frekuensi”.' },
    'ghaib': { baku: 'gaib', catatan: 'Gunakan ejaan “gaib”.' },
    'galery': { baku: 'galeri', catatan: 'Bentuk bakunya “galeri”.' },
    'geyser': { baku: 'geiser', catatan: 'Gunakan ejaan “geiser”.' },
    'glamour': { baku: 'glamor', catatan: 'Bentuk bakunya “glamor”.' },
    'group': { baku: 'grup', catatan: 'Gunakan ejaan “grup”.' },
    'goa': { baku: 'gua', catatan: 'Bentuk bakunya “gua”.' },
    'gubug': { baku: 'gubuk', catatan: 'Gunakan ejaan “gubuk”.' },
    'goncang': { baku: 'guncang', catatan: 'Bentuk bakunya “guncang”.' },
    'hadist': { baku: 'hadis', catatan: 'Gunakan ejaan “hadis”.' },
    'hapal': { baku: 'hafal', catatan: 'Bentuk bakunya “hafal”.' },
    'hakekat': { baku: 'hakikat', catatan: 'Gunakan ejaan “hakikat”.' },
    'hektar': { baku: 'hektare', catatan: 'Bentuk bakunya “hektare”.' },
    'hirarki': { baku: 'hierarki', catatan: 'Gunakan ejaan “hierarki”.' },
    'higenis': { baku: 'higienis', catatan: 'Bentuk bakunya “higienis”.' },
    'hipotesa': { baku: 'hipotesis', catatan: 'Bentuk bakunya “hipotesis”.' },
    'ijasah': { baku: 'ijazah', catatan: 'Gunakan ejaan “ijazah”.' },
    'ihlas': { baku: 'ikhlas', catatan: 'Bentuk bakunya “ikhlas”.' },
    'import': { baku: 'impor', catatan: 'Gunakan bentuk “impor”.' },
    'indera': { baku: 'indra', catatan: 'Bentuk bakunya “indra”.' },
    'ijin': { baku: 'izin', catatan: 'Gunakan ejaan “izin”.' },
    'jadual': { baku: 'jadwal', catatan: 'Bentuk bakunya “jadwal”.' },
    'jagad': { baku: 'jagat', catatan: 'Gunakan bentuk “jagat”.' },
    'jendral': { baku: 'jenderal', catatan: 'Bentuk bakunya “jenderal”.' },
    'jerigen': { baku: 'jeriken', catatan: 'Gunakan ejaan “jeriken”.' },
    'jogging': { baku: 'joging', catatan: 'Bentuk serapan bakunya “joging”.' },
    'karir': { baku: 'karier', catatan: 'Bentuk bakunya “karier”.' },
    'kharisma': { baku: 'karisma', catatan: 'Gunakan ejaan “karisma”.' },
    'katagori': { baku: 'kategori', catatan: 'Bentuk bakunya “kategori”.' },
    'kaos': { baku: 'kaus', catatan: 'Gunakan ejaan “kaus”.' },
    'kemaren': { baku: 'kemarin', catatan: 'Bentuk bakunya “kemarin”.' },
    'ksatria': { baku: 'kesatria', catatan: 'Gunakan ejaan “kesatria”.' },
    'kuatir': { baku: 'khawatir', catatan: 'Bentuk bakunya “khawatir”.' },
    'komplek': { baku: 'kompleks', catatan: 'Gunakan bentuk “kompleks”.' },
    'komplit': { baku: 'komplet', catatan: 'Bentuk bakunya “komplet”.' },
    'kongkrit': { baku: 'konkret', catatan: 'Gunakan ejaan “konkret”.' },
    'kosa kata': { baku: 'kosakata', catatan: 'Gabungan ini ditulis serangkai: “kosakata”.' },
    'kwalitas': { baku: 'kualitas', catatan: 'Bentuk bakunya “kualitas”.' },
    'kwantitas': { baku: 'kuantitas', catatan: 'Bentuk bakunya “kuantitas”.' },
    'kuisioner': { baku: 'kuesioner', catatan: 'Gunakan ejaan “kuesioner”.' },
    'kwitansi': { baku: 'kuitansi', catatan: 'Bentuk bakunya “kuitansi”.' },
    'lapal': { baku: 'lafal', catatan: 'Gunakan ejaan “lafal”.' },
    'almari': { baku: 'lemari', catatan: 'Bentuk bakunya “lemari”.' },
    'lembab': { baku: 'lembap', catatan: 'Gunakan bentuk “lembap”.' },
    'linier': { baku: 'linear', catatan: 'Bentuk bakunya “linear”.' },
    'loby': { baku: 'lobi', catatan: 'Gunakan ejaan “lobi”.' },
    'lobang': { baku: 'lubang', catatan: 'Bentuk bakunya “lubang”.' },
    'losin': { baku: 'lusin', catatan: 'Gunakan ejaan “lusin”.' },
    'maghrib': { baku: 'magrib', catatan: 'Bentuk bakunya “magrib”.' },
    'mahluk': { baku: 'makhluk', catatan: 'Gunakan ejaan “makhluk”.' },
    'malpraktek': { baku: 'malapraktik', catatan: 'Bentuk bakunya “malapraktik”.' },
    'managemen': { baku: 'manajemen', catatan: 'Gunakan ejaan “manajemen”.' },
    'manager': { baku: 'manajer', catatan: 'Bentuk bakunya “manajer”.' },
    'mangkok': { baku: 'mangkuk', catatan: 'Gunakan ejaan “mangkuk”.' },
    'marathon': { baku: 'maraton', catatan: 'Bentuk bakunya “maraton”.' },
    'mesjid': { baku: 'masjid', catatan: 'Gunakan ejaan “masjid”.' },
    'mateng': { baku: 'matang', catatan: 'Bentuk bakunya “matang”.' },
    'madzab': { baku: 'mazhab', catatan: 'Gunakan ejaan “mazhab”.' },
    'mempesona': { baku: 'memesona', catatan: 'Bentuk bakunya “memesona”.' },
    'merubah': { baku: 'mengubah', catatan: 'Bentuk baku dari verba ini adalah “mengubah”.' },
    'mentri': { baku: 'menteri', catatan: 'Gunakan ejaan “menteri”.' },
    'mencontek': { baku: 'menyontek', catatan: 'Bentuk bakunya “menyontek”.' },
    'merk': { baku: 'merek', catatan: 'Gunakan bentuk “merek”.' },
    'materai': { baku: 'meterai', catatan: 'Bentuk bakunya “meterai”.' },
    'metoda': { baku: 'metode', catatan: 'Gunakan ejaan “metode”.' },
    'milyar': { baku: 'miliar', catatan: 'Bentuk bakunya “miliar”.' },
    'moderen': { baku: 'modern', catatan: 'Gunakan ejaan “modern”.' },
    'mosaik': { baku: 'mozaik', catatan: 'Bentuk bakunya “mozaik”.' },
    'musium': { baku: 'museum', catatan: 'Gunakan ejaan “museum”.' },
    'napsu': { baku: 'nafsu', catatan: 'Bentuk bakunya “nafsu”.' },
    'naas': { baku: 'nahas', catatan: 'Gunakan ejaan “nahas”.' },
    'nahkoda': { baku: 'nakhoda', catatan: 'Bentuk bakunya “nakhoda”.' },
    'nenas': { baku: 'nanas', catatan: 'Gunakan ejaan “nanas”.' },
    'nafas': { baku: 'napas', catatan: 'Bentuk bakunya “napas”.' },
    'nasehat': { baku: 'nasihat', catatan: 'Gunakan ejaan “nasihat”.' },
    'nomer': { baku: 'nomor', catatan: 'Bentuk bakunya “nomor”.' },
    'notulen': { baku: 'notula', catatan: 'Bentuk bakunya “notula”.' },
    'nopember': { baku: 'november', catatan: 'Gunakan ejaan “november”.' },
    'obyek': { baku: 'objek', catatan: 'Bentuk bakunya “objek”.' },
    'obyektif': { baku: 'objektif', catatan: 'Gunakan ejaan “objektif”.' },
    'olah raga': { baku: 'olahraga', catatan: 'Kata ini ditulis serangkai: “olahraga”.' },
    'omset': { baku: 'omzet', catatan: 'Bentuk bakunya “omzet”.' },
    'orangtua': { baku: 'orang tua', catatan: 'Bentuk bakunya ditulis terpisah: “orang tua”.' },
    'orchestra': { baku: 'orkestra', catatan: 'Gunakan ejaan “orkestra”.' },
    'faham': { baku: 'paham', catatan: 'Bentuk bakunya “paham”.' },
    'famplet': { baku: 'pamflet', catatan: 'Gunakan ejaan “pamflet”.' },
    'paradox': { baku: 'paradoks', catatan: 'Bentuk bakunya “paradoks”.' },
    'pas photo': { baku: 'pasfoto', catatan: 'Bentuk bakunya ditulis serangkai: “pasfoto”.' },
    'pasport': { baku: 'paspor', catatan: 'Gunakan ejaan “paspor”.' },
    'pedes': { baku: 'pedas', catatan: 'Bentuk bakunya “pedas”.' },
    'perduli': { baku: 'peduli', catatan: 'Gunakan ejaan “peduli”.' },
    'plesetan': { baku: 'pelesetan', catatan: 'Bentuk bakunya “pelesetan”.' },
    'pleton': { baku: 'peleton', catatan: 'Gunakan ejaan “peleton”.' },
    'pirsawan': { baku: 'pemirsa', catatan: 'Bentuk bakunya “pemirsa”.' },
    'penasehat': { baku: 'penasihat', catatan: 'Gunakan ejaan “penasihat”.' },
    'pengrajin': { baku: 'perajin', catatan: 'Bentuk bakunya “perajin”.' },
    'pemukiman': { baku: 'permukiman', catatan: 'Gunakan bentuk “permukiman”.' },
    'presentase': { baku: 'persentase', catatan: 'Bentuk bakunya “persentase”.' },
    'prosentase': { baku: 'persentase', catatan: 'Gunakan ejaan “persentase”.' },
    'praktek': { baku: 'praktik', catatan: 'Nomina bakunya “praktik”.' },
    'perancis': { baku: 'prancis', catatan: 'Gunakan ejaan “prancis”.' },
    'perangko': { baku: 'prangko', catatan: 'Bentuk bakunya “prangko”.' },
    'propinsi': { baku: 'provinsi', catatan: 'Gunakan ejaan “provinsi”.' },
    'project': { baku: 'proyek', catatan: 'Gunakan padanan “proyek”.' },
    'putera': { baku: 'putra', catatan: 'Bentuk bakunya “putra”.' },
    'puteri': { baku: 'putri', catatan: 'Bentuk bakunya “putri”.' },
    'rebo': { baku: 'rabu', catatan: 'Gunakan ejaan “rabu”.' },
    'rame': { baku: 'ramai', catatan: 'Bentuk bakunya “ramai”.' },
    'rangking': { baku: 'ranking', catatan: 'Gunakan ejaan “ranking”.' },
    'rapih': { baku: 'rapi', catatan: 'Bentuk bakunya “rapi”.' },
    'raport': { baku: 'rapor', catatan: 'Gunakan ejaan “rapor”.' },
    'respon': { baku: 'respons', catatan: 'Bentuk bakunya “respons”.' },
    'restauran': { baku: 'restoran', catatan: 'Gunakan ejaan “restoran”.' },
    'rejeki': { baku: 'rezeki', catatan: 'Bentuk bakunya “rezeki”.' },
    'resiko': { baku: 'risiko', catatan: 'Gunakan ejaan “risiko”.' },
    'ronsen': { baku: 'rontgen', catatan: 'Bentuk bakunya “rontgen”.' },
    'sholat': { baku: 'salat', catatan: 'Bentuk baku yang digunakan adalah “salat”.' },
    'shalat': { baku: 'salat', catatan: 'Gunakan bentuk “salat”.' },
    'sambel': { baku: 'sambal', catatan: 'Bentuk bakunya “sambal”.' },
    'samudera': { baku: 'samudra', catatan: 'Gunakan ejaan “samudra”.' },
    'sansekerta': { baku: 'sanskerta', catatan: 'Bentuk bakunya “sanskerta”.' },
    'syaraf': { baku: 'saraf', catatan: 'Gunakan ejaan “saraf”.' },
    'sate': { baku: 'satai', catatan: 'Bentuk bakunya “satai”.' },
    'saos': { baku: 'saus', catatan: 'Gunakan ejaan “saus”.' },
    'sekedar': { baku: 'sekadar', catatan: 'Bentuk bakunya “sekadar”.' },
    'sekertaris': { baku: 'sekretaris', catatan: 'Gunakan ejaan “sekretaris”.' },
    'sekuler': { baku: 'sekular', catatan: 'Bentuk bakunya “sekular”.' },
    'seprei': { baku: 'seprai', catatan: 'Gunakan ejaan “seprai”.' },
    'srigala': { baku: 'serigala', catatan: 'Bentuk bakunya “serigala”.' },
    'service': { baku: 'servis', catatan: 'Gunakan bentuk serapan “servis”.' },
    'silahkan': { baku: 'silakan', catatan: 'Bentuk bakunya tanpa h: “silakan”.' },
    'sistim': { baku: 'sistem', catatan: 'Gunakan ejaan “sistem”.' },
    'score': { baku: 'skor', catatan: 'Gunakan bentuk “skor”.' },
    'stress': { baku: 'stres', catatan: 'Bentuk bakunya “stres”.' },
    'strawberry': { baku: 'stroberi', catatan: 'Gunakan ejaan “stroberi”.' },
    'subyek': { baku: 'subjek', catatan: 'Bentuk bakunya “subjek”.' },
    'sumatera': { baku: 'sumatra', catatan: 'Bentuk bakunya “sumatra”.' },
    'survey': { baku: 'survei', catatan: 'Gunakan ejaan “survei”.' },
    'sutera': { baku: 'sutra', catatan: 'Bentuk bakunya “sutra”.' },
    'souvenir': { baku: 'suvenir', catatan: 'Gunakan ejaan “suvenir”.' },
    'taxi': { baku: 'taksi', catatan: 'Bentuk bakunya “taksi”.' },
    'tauge': { baku: 'taoge', catatan: 'Gunakan ejaan “taoge”.' },
    'tape': { baku: 'tapai', catatan: 'Bentuk bakunya “tapai”.' },
    'theater': { baku: 'teater', catatan: 'Gunakan ejaan “teater”.' },
    'tehnik': { baku: 'teknik', catatan: 'Bentuk bakunya “teknik”.' },
    'tekhnologi': { baku: 'teknologi', catatan: 'Gunakan ejaan “teknologi”.' },
    'terlanjur': { baku: 'telanjur', catatan: 'Bentuk bakunya “telanjur”.' },
    'telpon': { baku: 'telepon', catatan: 'Gunakan ejaan “telepon”.' },
    'telor': { baku: 'telur', catatan: 'Bentuk bakunya “telur”.' },
    'tentram': { baku: 'tenteram', catatan: 'Gunakan ejaan “tenteram”.' },
    'teoritis': { baku: 'teoretis', catatan: 'Bentuk bakunya “teoretis”.' },
    'terpercaya': { baku: 'tepercaya', catatan: 'Gunakan ejaan “tepercaya”.' },
    'trampil': { baku: 'terampil', catatan: 'Bentuk bakunya “terampil”.' },
    'terimakasih': { baku: 'terima kasih', catatan: 'Ungkapan ini ditulis terpisah: “terima kasih”.' },
    'test': { baku: 'tes', catatan: 'Gunakan ejaan “tes”.' },
    'thesis': { baku: 'tesis', catatan: 'Bentuk bakunya “tesis”.' },
    'ticket': { baku: 'tiket', catatan: 'Gunakan ejaan “tiket”.' },
    'team': { baku: 'tim', catatan: 'Gunakan bentuk “tim”.' },
    'type': { baku: 'tipe', catatan: 'Bentuk bakunya “tipe”.' },
    'taubat': { baku: 'tobat', catatan: 'Gunakan ejaan “tobat”.' },
    'tradisionil': { baku: 'tradisional', catatan: 'Bentuk bakunya “tradisional”.' },
    'transport': { baku: 'transpor', catatan: 'Gunakan bentuk “transpor”.' },
    'tour': { baku: 'tur', catatan: 'Gunakan padanan “tur”.' },
    'touris': { baku: 'turis', catatan: 'Gunakan bentuk “turis”.' },
    'rubah': { baku: 'ubah', catatan: 'Untuk makna menjadikan berbeda, bentuk verba bakunya “ubah”.' },
    'okulele': { baku: 'ukulele', catatan: 'Bentuk bakunya “ukulele”.' },
    'ultra modern': { baku: 'ultramodern', catatan: 'Bentuk ini ditulis serangkai.' },
    'onta': { baku: 'unta', catatan: 'Gunakan ejaan “unta”.' },
    'urin': { baku: 'urine', catatan: 'Bentuk bakunya “urine”.' },
    'hutang': { baku: 'utang', catatan: 'Gunakan ejaan “utang”.' },
    'vampire': { baku: 'vampir', catatan: 'Bentuk bakunya “vampir”.' },
    'panili': { baku: 'vanili', catatan: 'Gunakan ejaan “vanili”.' },
    'vidio': { baku: 'video', catatan: 'Bentuk bakunya “video”.' },
    'villa': { baku: 'vila', catatan: 'Gunakan ejaan “vila”.' },
    'volum': { baku: 'volume', catatan: 'Bentuk bakunya “volume”.' },
    'jaman': { baku: 'zaman', catatan: 'Gunakan ejaan “zaman”.' },
    'zigzag': { baku: 'zig-zag', catatan: 'Bentuk bakunya menggunakan tanda hubung.' }
};

/**
 * Cadangan data dari 2 file Excel (.xlsx) agar tetap terbaca walau server belum dijalankan.
 * Saat server lokal aktif, data ini disegarkan otomatis langsung dari file .xlsx di disk.
 */
const EXCEL_DATASET_FALLBACK = [
    { tidakBaku: "aktifitas", baku: "aktivitas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "apotik", baku: "apotek", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "antri", baku: "antre", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "azas", baku: "asas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "atlit", baku: "atlet", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "atmosfir", baku: "atmosfer", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "bis", baku: "bus", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "cabe", baku: "cabai", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "cendikiawan", baku: "cendekiawan", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "cinderamata", baku: "cendera mata", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "diagnosa", baku: "diagnosis", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "dipersilahkan", baku: "dipersilakan", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "ekstrim", baku: "ekstrem", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "himbau", baku: "imbau", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "hakekat", baku: "hakikat", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "hirarki", baku: "hierarki", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "ijin", baku: "izin", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "jadual", baku: "jadwal", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "jaman", baku: "zaman", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "jenasah", baku: "jenazah", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "kaedah", baku: "kaidah", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "karir", baku: "karier", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "kongkrit", baku: "konkret", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "kreatifitas", baku: "kreativitas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "kwalitas", baku: "kualitas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "kwantitas", baku: "kuantitas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "lobang", baku: "lubang", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "mahluk", baku: "makhluk", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "managemen", baku: "manajemen", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "materai", baku: "meterai", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "metoda", baku: "metode", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "milyar", baku: "miliar", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "nasehat", baku: "nasihat", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "obyek", baku: "objek", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "praktek", baku: "praktik", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "propinsi", baku: "provinsi", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "prosentase", baku: "persentase", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "rejeki", baku: "rezeki", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "resiko", baku: "risiko", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "sekedar", baku: "sekadar", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "silahkan", baku: "silakan", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "sistim", baku: "sistem", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "subyek", baku: "subjek", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "survey", baku: "survei", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "tauladan", baku: "teladan", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "tehnik", baku: "teknik", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "telor", baku: "telur", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "terlanjur", baku: "telanjur", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "trampil", baku: "terampil", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "ustadz", baku: "ustaz", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "wudhu", baku: "wudu", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "jendral", baku: "jenderal", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "anugrah", baku: "anugerah", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "berfikir", baku: "berpikir", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "difinisi", baku: "definisi", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "efektifitas", baku: "efektivitas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "faham", baku: "paham", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "fihak", baku: "pihak", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "fikir", baku: "pikir", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "frekwensi", baku: "frekuensi", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "gubug", baku: "gubuk", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "ijasah", baku: "ijazah", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "insyaf", baku: "insaf", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "komoditi", baku: "komoditas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "komplit", baku: "komplet", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "kwalifikasi", baku: "kualifikasi", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "kwitansi", baku: "kuitansi", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "lembab", baku: "lembap", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "mangkok", baku: "mangkuk", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "mempengaruhi", baku: "memengaruhi", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "mensukseskan", baku: "menyukseskan", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "merubah", baku: "mengubah", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "menganalisa", baku: "menganalisis", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "menasehati", baku: "menasihati", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "mengkonsumsi", baku: "mengonsumsi", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "mengijinkan", baku: "mengizinkan", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "nafas", baku: "napas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "nomer", baku: "nomor", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "omset", baku: "omzet", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "pas photo", baku: "pasfoto", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "perduli", baku: "peduli", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "pernafasan", baku: "pernapasan", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "produktifitas", baku: "produktivitas", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "rapih", baku: "rapi", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "sekertaris", baku: "sekretaris", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "supir", baku: "sopir", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "standard", baku: "standar", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "coklat", baku: "cokelat", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "poto", baku: "foto", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "pebruari", baku: "februari", status: "Perlu verifikasi sumber sebelum produksi", source: "draf_kamus_pasangan_kata_baku.xlsx" },
    { tidakBaku: "abjat", baku: "abjad", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "akherat", baku: "akhirat", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "akte", baku: "akta", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "akhli", baku: "ahli", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "anggauta", baku: "anggota", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "beaya", baku: "biaya", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "belangko", baku: "blangko", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "bengkoang", baku: "bengkuang", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "besuk", baku: "besok", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "bisnisman", baku: "pebisnis", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "bludru", baku: "beludru", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "budjet", baku: "bujet", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "bumi putra", baku: "bumiputra", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "cengkeh", baku: "cengkih", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "dekrit", baku: "dekret", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "desertir", baku: "desersi", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "detil", baku: "detail", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "duren", baku: "durian", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "eksport", baku: "ekspor", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "ekstrakulikuler", baku: "ekstrakurikuler", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "elit", baku: "elite", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "empek-empek", baku: "pempek", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "faksimili", baku: "faksimile", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "foto copy", baku: "fotokopi", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "fotocopy", baku: "fotokopi", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "gladi", baku: "geladi", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "hadist", baku: "hadis", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "hadits", baku: "hadis", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "handal", baku: "andal", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "hapal", baku: "hafal", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "hektar", baku: "hektare", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "hipotesa", baku: "hipotesis", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "idul fitri", baku: "Idulfitri", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "intermezo", baku: "intermeso", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "jum'at", baku: "Jumat", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "kaos", baku: "kaus", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "katagori", baku: "kategori", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "kedele", baku: "kedelai", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "kemaren", baku: "kemarin", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "kerjasama", baku: "kerja sama", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "kharisma", baku: "karisma", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "komersil", baku: "komersial", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "komplek", baku: "kompleks", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "konsekwensi", baku: "konsekuensi", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "kordinasi", baku: "koordinasi", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "kordinator", baku: "koordinator", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "kost", baku: "kos", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "lajim", baku: "lazim", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "legalisir", baku: "legalisasi", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "ma'af", baku: "maaf", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "mantera", baku: "mantra", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "mesjid", baku: "masjid", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "milyuner", baku: "miliuner", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "mushola", baku: "musala", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "musholla", baku: "musala", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "nara sumber", baku: "narasumber", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "negri", baku: "negeri", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "orisinil", baku: "orisinal", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "panca indera", baku: "pancaindra", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "pasca sarjana", baku: "pascasarjana", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "pemukiman", baku: "permukiman", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "pengrajin", baku: "perajin", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "pengrusakan", baku: "perusakan", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "perobahan", baku: "perubahan", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "ramadhan", baku: "Ramadan", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "rangking", baku: "ranking", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "raport", baku: "rapor", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "respon", baku: "respons", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "shalat", baku: "salat", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "sholat", baku: "salat", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "syah", baku: "sah", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "taqwa", baku: "takwa", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "terimakasih", baku: "terima kasih", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "trilyun", baku: "triliun", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" },
    { tidakBaku: "varitas", baku: "varietas", status: "Perlu verifikasi sumber sebelum produksi", source: "kumpulan_kata_baku_lanjutan_02.xlsx" }
];

/**
 * Daftar kosakata dan frasa baku yang umum digunakan dalam penulisan bahasa Indonesia.
 */
const KATA_BAKU_BAWAAN = new Set((`
    saya aku kamu anda dia beliau kami kita mereka ini itu tersebut
    dan atau tetapi namun karena agar supaya jika apabila ketika saat
    di ke dari pada untuk dengan tanpa dalam luar atas bawah antara
    adalah ialah merupakan sudah telah sedang akan dapat bisa harus
    tidak bukan belum jangan ada menjadi membuat melakukan
    rumah sekolah buku meja kursi orang anak teman keluarga orang tua
    bahasa indonesia kata kalimat tulisan membaca menulis belajar
    makan minum pergi datang pulang bekerja bermain berjalan berlari
    baik benar tepat jelas mudah sulit besar kecil panjang pendek
    hari minggu senin selasa rabu kamis jumat sabtu januari februari
    maret april mei juni juli agustus september oktober november desember
    antre apotek analisis aktivitas aktif aktual akuarium aluminium
    ambulans andal antena anugerah aparat apostrof asas asasi atlet
    atmosfer auditorium autentik autopsi azan abjad absorpsi adab
    adhesi adjektif advokat afdal ajek akhirat aksesori
    baterai batil bazar besok biseps blanko blender boks bolpoin bosan
    bus cabai capai cedera cendekia cendekiawan cengkeram cengkih
    cenderamata cokelat daftar desain detail detergen diagnosis
    dividen donatur durian efektif efektivitas ekosistem ekspor ekstra
    ekstrem ekuivalen elips elite emas embus empas ensiklopedia episode
    epos esai esens etanol fakih faksimile familier farmakope favorit
    februari feri filipina film filsuf finis flat folio formal foto
    fotokopi frekuensi gaib galaktosa galeri gap geiser gelondong
    genealogi genius genting gerebek gerendel gips glamor glaukoma
    glosarium glukosa gongseng griya grup gua gubuk gudeg guncang
    hadis hafal hakikat hektare heterogen hierarki hieroglif higienis
    himne hipermetropia hipotek hipotesis ideal ideologi ihwal ijazah
    ikat ikhlas iktibar iktikaf ilusi impor influenza infus inkognito
    insting intelijen intens interogasi introspeksi isap izin jadwal
    jagat jajar jamaah jenderal jenius jerapah jeriken jip joging
    join jubileum judo jujitsu junior junktur juz kacamata kafah
    kafetaria kaidah kakbah kaleidoskop kamerawan kamuflase kanguru
    kanker kantong karburasi karburator karena karier karisma kasip
    kategori katering kaus kayangan kedaluwarsa kemarin kemboja kepok
    kesatria khawatir klab kles klien klor klub koboi komoditas kompleks
    komplet konferensi kongres konkret koper kosakata kover kreatif
    kreativitas kualitas kuantitas kuesioner kuintal kuota lafal laskar
    lazim lemari lembap leukemia linear lobi lubang lusin maaf mafhum
    magnet magrib maizena majelis mak comblang makhluk manajemen manajer
    mandek mangkuk manuskrip maraton margarin marginal masjid masyhur
    matang mazhab memerhatikan memerintah memerlukan memesona mengapa
    mengubah menteri mentimun menyontek menyukseskan merek meterai metode
    miliar modern mozaik musabab museum nafsu nahas nakhoda nanas napas
    narasumber nasihat nazar negeri neto nifas nomor nonaktif nonformal
    notula objek objektif ojek olahraga omzet orang tua oranye organisasi
    orisinal orkestra otomatis paderi paham pamflet pankreas paradoks
    paramedis parasut pascapanen pasfoto pasif paspor paten paviliun
    pedas peduli pelesetan pelesir peleton pelihara pelintir pembaruan
    pemirsa penasihat perajin peranti perkedel permukiman persentase
    perusak petai pikir praktik prancis prangko proaktif provinsi proyek
    putra putri rabu radioaktif rakaat ramai ranking ransel rapi rapor
    rasional razia real realisasi realitas relief religius rematik
    renaisans reptilia reservoir respons restoran resume rezeki rezim
    rida risiko ritme rontgen rubuh saf sah sahabat sahaja sahdu sahib
    sajak sakaguru sakelar saksama salat sambal sampo samudra sangsi
    sanskerta saraf satai saus sedekah sekadar sekop sekretaris sekte
    sekular selebritas selektivitas selendro selulosa semadi semenda
    senapati sengkalan sentigram sentimental sentimeter sentosa sentral
    sepatbor seprai sepur serban serbaneka seriawan serigala serunai
    servis setagen setip setir setrika setrip seyogianya siapa pun siar
    silakan silaturahmi silinder simpel sinagoge sindrom sinkop sinse
    sintesis sirene sirup sistem ski skolastik skor skors slang smes
    sofbal solenoide sombrero sop sopir sosiodrama spageti spanduk
    spesial spesies spionase spiritual spons sprin srek stan standar
    standardisasi stanza starter stereotip stiker stok stres striker
    stroberi studi subbab subbagian subjek subkontraktor subsider
    substansi substitusi subtropik subunit sukacita suling sumatra
    suplemen supremasi surah surga survei susastra sutra suvenir
    swasembada sweter swipoa syafaat syahadat syahid syair syariat syekh
    syirik syiwa syogun syubhat tablig takhayul takhta taksi takzim
    tampak tamsil tanker taoco taoge tapai taplak tarif tarkhim
    tataniaga tawakal teater tekad teknik teknologi teladan telanjur
    telantar telentang telepon telur tenteram teoretis tepercaya terampil
    terima kasih tes tesis tetapi tidak tiket tim tip tipe tobat tokek
    toleransi torpedo tradisional transpor tur turis turnamen ubah
    ukulele ultramodern unta urine utang vaksinasi vakum valid vampir
    vanili variasi varietas vas vegetaris verifikasi vermak video vila
    vinyet volume wiraswasta yogyakarta yudikatif yudisial yurisdiksi
    zaman zamzam zhuhur zigot zig-zag ziter zona
`).trim().split(/\s+/));
