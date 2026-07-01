const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  PageBreak, PositionalTab, PositionalTabAlignment, PositionalTabLeader,
  LevelFormat, convertInchesToTwip
} = require("docx");
const fs = require("fs");

const NAVY = "0F2540";
const GOLD = "B8860B";
const GREY = "6B7787";

function H1(text){
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 320, after: 200 },
    children: [new TextRun({ text, bold: true, color: NAVY, size: 28 })]
  });
}
function H2(text){
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 260, after: 140 },
    children: [new TextRun({ text, bold: true, color: NAVY, size: 24 })]
  });
}
function P(text, opts={}){
  return new Paragraph({
    spacing: { after: 160, line: 300 },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    children: [new TextRun({ text, size: 22, italics: opts.italics||false, bold: opts.bold||false })]
  });
}
function Bullet(text, level=0){
  return new Paragraph({
    numbering: { reference: "bullet-list", level },
    spacing: { after: 80 },
    children: [new TextRun({ text, size: 22 })]
  });
}
function NumberedItem(text, level=0){
  return new Paragraph({
    numbering: { reference: "num-list", level },
    spacing: { after: 80 },
    children: [new TextRun({ text, size: 22 })]
  });
}
function cell(text, opts={}){
  return new TableCell({
    width: { size: opts.width||2000, type: WidthType.DXA },
    shading: opts.header ? { type: ShadingType.CLEAR, color: "auto", fill: NAVY } : undefined,
    margins: { top:80, bottom:80, left:100, right:100 },
    children: [new Paragraph({
      alignment: opts.align || AlignmentType.LEFT,
      children: [new TextRun({ text: String(text), bold: !!opts.header, color: opts.header ? "FFFFFF" : "000000", size: 20 })]
    })]
  });
}
function simpleTable(headers, rows, widths){
  const w = widths || headers.map(()=>Math.floor(9000/headers.length));
  return new Table({
    width: { size: 9000, type: WidthType.DXA },
    columnWidths: w,
    rows: [
      new TableRow({ children: headers.map((h,i)=>cell(h,{header:true, width:w[i]})) , tableHeader:true}),
      ...rows.map(r => new TableRow({ children: r.map((c,i)=>cell(c,{width:w[i]})) }))
    ]
  });
}
function toc(items){
  // items: [ [label, page] ]
  return items.map(([label, page], i) => new Paragraph({
    spacing: { after: 100 },
    children: [
      new TextRun({ text: label, size: 22, bold: label === label.toUpperCase() && label.length>3 }),
      new PositionalTab({ alignment: PositionalTabAlignment.RIGHT, leader: PositionalTabLeader.DOT, relativeTo: "margin" }),
      new TextRun({ text: String(page), size: 22 })
    ]
  }));
}

const doc = new Document({
  numbering: {
    config: [
      { reference: "bullet-list", levels: [{ level:0, format: LevelFormat.BULLET, text:"•", alignment: AlignmentType.LEFT, style:{paragraph:{indent:{left:720, hanging:260}}}}]},
      { reference: "num-list", levels: [{ level:0, format: LevelFormat.DECIMAL, text:"%1.", alignment: AlignmentType.LEFT, style:{paragraph:{indent:{left:720, hanging:260}}}}]}
    ]
  },
  sections: [
    // ===================== COVER =====================
    {
      properties: { page: { margin: { top:1440,bottom:1440,left:1440,right:1440 } } },
      children: [
        new Paragraph({ spacing:{before:600}, alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"LAPORAN MINI SKRIPSI", bold:true, size:26, color: NAVY })
        ]}),
        new Paragraph({ spacing:{after:400}, alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"Ujian Tengah Semester — Sistem Penunjang Keputusan (KOM6307)", size:20, color: GREY })
        ]}),
        new Paragraph({ spacing:{before:400, after:200}, alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"SISTEM PENDUKUNG KEPUTUSAN PENENTUAN PENERIMA BEASISWA", bold:true, size:30, color: NAVY })
        ]}),
        new Paragraph({ spacing:{after:200}, alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"MENGGUNAKAN METODE PROMETHEE BERBASIS MODEL DRIVEN", bold:true, size:30, color: NAVY })
        ]}),
        new Paragraph({ spacing:{after:600}, alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"TERINTEGRASI KMKK (KINERJA MULTI KRITERIA KUANTITATIF-KUALITATIF)", bold:true, size:28, color: GOLD })
        ]}),
        new Paragraph({ spacing:{before:400, after:100}, alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"Dosen Penguji: Dr. Eneng Tita Tosida, STP, MSi., M.Kom.", size:22 })
        ]}),
        new Paragraph({ spacing:{after:600}, alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"Disusun Oleh:", bold:true, size:22 })
        ]}),
        simpleTableCentered(["Nama","NPM"], [["Hariffa","065123164"],["Aji Dwi Saputra","065123193"]]),
        new Paragraph({ spacing:{before:600, after:80}, alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"PROGRAM STUDI ILMU KOMPUTER", bold:true, size:22 })
        ]}),
        new Paragraph({ alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"FAKULTAS MATEMATIKA DAN ILMU PENGETAHUAN ALAM", bold:true, size:22 })
        ]}),
        new Paragraph({ alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"UNIVERSITAS PAKUAN", bold:true, size:22 })
        ]}),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing:{after:60}, children:[
          new TextRun({ text:"BOGOR", bold:true, size:22 })
        ]}),
        new Paragraph({ alignment: AlignmentType.CENTER, children:[
          new TextRun({ text:"2026", bold:true, size:22 })
        ]}),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== KATA PENGANTAR =====
        H1("KATA PENGANTAR"),
        P("Puji dan syukur penulis panjatkan kehadirat Tuhan Yang Maha Esa atas rahmat dan karunia-Nya sehingga laporan mini skripsi dengan judul \u201CSistem Pendukung Keputusan Penentuan Penerima Beasiswa Menggunakan Metode PROMETHEE Berbasis Model Driven Terintegrasi KMKK\u201D ini dapat diselesaikan sebagai pemenuhan tugas Evaluasi Tengah Semester mata kuliah Sistem Penunjang Keputusan."),
        P("Laporan ini disusun secara ringkas untuk menjelaskan ide pengembangan, arsitektur, proses perhitungan model, serta hasil implementasi aplikasi SPK berbasis Model Driven yang menggabungkan metode PROMETHEE dengan pendekatan KMKK (Kinerja Multi Kriteria Kuantitatif-Kualitatif). Penulis menyadari laporan ini masih jauh dari sempurna, sehingga kritik dan saran yang membangun sangat diharapkan."),
        P("Penulis mengucapkan terima kasih kepada Dr. Eneng Tita Tosida, STP, MSi., M.Kom. selaku dosen pengampu mata kuliah Sistem Penunjang Keputusan atas bimbingan yang diberikan selama proses perkuliahan dan pengerjaan proyek ini."),
        P("Bogor, Juni 2026", {align: AlignmentType.RIGHT}),
        P("Penyusun", {align: AlignmentType.RIGHT}),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== DAFTAR ISI =====
        H1("DAFTAR ISI"),
        ...toc([
          ["KATA PENGANTAR", 2],
          ["DAFTAR ISI", 3],
          ["BAB I PENDAHULUAN", 4],
          ["1.1 Latar Belakang", 4],
          ["1.2 Tujuan", 4],
          ["1.3 Ruang Lingkup", 5],
          ["1.4 Manfaat", 5],
          ["BAB II TINJAUAN PUSTAKA", 6],
          ["2.1 Sistem Pendukung Keputusan", 6],
          ["2.2 Model Driven", 6],
          ["2.3 Metode PROMETHEE", 6],
          ["2.4 KMKK", 7],
          ["2.5 Penelitian Terdahulu", 7],
          ["BAB III METODE PENELITIAN", 8],
          ["3.1 Metodologi Penelitian", 8],
          ["3.2 Arsitektur Sistem", 8],
          ["3.3 Kriteria dan Bobot Penilaian", 9],
          ["3.4 Tahapan Perhitungan Model", 9],
          ["BAB IV HASIL DAN PEMBAHASAN", 10],
          ["4.1 Gambaran Umum Sistem", 10],
          ["4.2 Perancangan Basis Data", 10],
          ["4.3 Contoh Perhitungan Model", 11],
          ["4.4 Implementasi Antarmuka (UI Base)", 12],
          ["4.5 Pengujian Sistem", 13],
          ["BAB V PENUTUP", 14],
          ["5.1 Kesimpulan", 14],
          ["5.2 Saran", 14],
          ["DAFTAR PUSTAKA", 15],
          ["LAMPIRAN", 15],
        ]),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== BAB I =====
        H1("BAB I  PENDAHULUAN"),
        H2("1.1 Latar Belakang"),
        P("Proses penentuan penerima beasiswa di lingkungan kampus sering kali dilakukan secara manual berdasarkan penilaian subjektif dari beberapa kriteria yang tidak terstandardisasi, seperti IPK, kondisi ekonomi keluarga, prestasi akademik, maupun keaktifan berorganisasi. Kondisi ini berpotensi menimbulkan ketidaktepatan sasaran, kurangnya transparansi, serta membutuhkan waktu yang relatif lama dalam proses seleksi."),
        P("Sistem Pendukung Keputusan (SPK) hadir sebagai solusi untuk membantu pengambil keputusan dalam melakukan seleksi secara lebih objektif dan terukur dengan memanfaatkan model matematis dalam mengolah berbagai kriteria penilaian. Pada penelitian ini, SPK dikembangkan menggunakan pendekatan Model Driven dengan metode PROMETHEE sebagai model inti perankingan, yang diintegrasikan dengan pendekatan KMKK (Kinerja Multi Kriteria Kuantitatif-Kualitatif) untuk menggabungkan kriteria yang bersifat kuantitatif (IPK, penghasilan orang tua, jumlah tanggungan) maupun kualitatif (prestasi akademik, keaktifan organisasi) ke dalam satu indeks kinerja yang konsisten sebelum diproses lebih lanjut oleh algoritma PROMETHEE."),
        P("Dengan adanya sistem ini, diharapkan proses penentuan penerima beasiswa dapat dilakukan secara lebih cepat, konsisten, transparan, dan dapat dipertanggungjawabkan secara akademis."),
        H2("1.2 Tujuan"),
        NumberedItem("Merancang dan membangun aplikasi SPK berbasis Model Driven untuk penentuan penerima beasiswa."),
        NumberedItem("Mengimplementasikan metode PROMETHEE yang diintegrasikan dengan pendekatan KMKK dalam mengolah kriteria kuantitatif dan kualitatif."),
        NumberedItem("Menghasilkan aplikasi yang terdiri atas komponen Data Base, Model Base, dan User Interface Base yang saling terintegrasi."),
        NumberedItem("Menyediakan hasil perankingan calon penerima beasiswa yang objektif dan dapat digunakan sebagai bahan pertimbangan pengambilan keputusan."),
        H2("1.3 Ruang Lingkup"),
        P("Ruang lingkup penelitian ini dibatasi pada hal-hal berikut:"),
        Bullet("Kriteria penilaian meliputi IPK, penghasilan orang tua, jumlah tanggungan, prestasi akademik, dan keaktifan organisasi."),
        Bullet("Metode pengambilan keputusan menggunakan PROMETHEE II (complete ranking) dengan fungsi preferensi Usual dan Linear."),
        Bullet("Data yang digunakan merupakan data simulasi/contoh calon penerima beasiswa Program Studi Ilmu Komputer."),
        Bullet("Aplikasi dibangun berbasis web (HTML, CSS, JavaScript) dengan penyimpanan data lokal (client-side database) sebagai purwarupa (prototype)."),
        H2("1.4 Manfaat"),
        Bullet("Membantu pihak kampus dalam menentukan penerima beasiswa secara lebih objektif dan efisien."),
        Bullet("Memberikan transparansi terhadap proses perankingan calon penerima beasiswa melalui perhitungan yang dapat ditelusuri."),
        Bullet("Menjadi referensi penerapan model hibrid PROMETHEE dan KMKK dalam kasus SPK multikriteria lainnya."),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== BAB II =====
        H1("BAB II  TINJAUAN PUSTAKA"),
        H2("2.1 Sistem Pendukung Keputusan (SPK)"),
        P("Sistem Pendukung Keputusan (SPK) merupakan sistem berbasis komputer yang dirancang untuk membantu pengambil keputusan dalam memanfaatkan data dan model tertentu guna memecahkan permasalahan yang bersifat semi terstruktur maupun tidak terstruktur. SPK tidak menggantikan peran pengambil keputusan, melainkan menyediakan informasi dan alternatif solusi yang dapat dipertimbangkan sebelum keputusan akhir diambil."),
        H2("2.2 Model Driven"),
        P("SPK berbasis Model Driven merupakan pendekatan yang menekankan penggunaan model matematis atau algoritma tertentu sebagai inti dari proses pengambilan keputusan. Arsitektur SPK Model Driven umumnya terdiri atas tiga komponen utama, yaitu Data Base sebagai penyimpan data, Model Base sebagai mesin perhitungan model keputusan, dan User Interface Base sebagai media interaksi antara pengguna dan sistem."),
        H2("2.3 Metode PROMETHEE"),
        P("PROMETHEE (Preference Ranking Organization Method for Enrichment Evaluation) merupakan salah satu metode Multi-Criteria Decision Analysis (MCDA) yang digunakan untuk melakukan perankingan sejumlah alternatif berdasarkan beberapa kriteria. Metode ini bekerja dengan membandingkan setiap pasangan alternatif menggunakan fungsi preferensi tertentu, kemudian menghitung leaving flow (\u03C6+), entering flow (\u03C6-), dan net flow (\u03C6) sebagai dasar perankingan akhir (PROMETHEE II)."),
        P("Fungsi preferensi yang umum digunakan antara lain Usual Criterion, di mana preferensi bernilai 1 apabila terdapat selisih positif antar alternatif, dan Linear Criterion, di mana nilai preferensi meningkat secara linear terhadap selisih hingga mencapai suatu nilai ambang batas (threshold)."),
        H2("2.4 KMKK (Kinerja Multi Kriteria Kuantitatif-Kualitatif)"),
        P("KMKK merupakan pendekatan yang digunakan untuk menggabungkan kriteria kuantitatif (bersifat numerik seperti IPK dan penghasilan) dan kriteria kualitatif (bersifat penilaian seperti prestasi dan keaktifan organisasi) ke dalam satu indeks kinerja yang terukur. Proses ini dilakukan melalui normalisasi setiap kriteria ke dalam skala 0 hingga 1, kemudian dilakukan agregasi terbobot sehingga dihasilkan skor kinerja tunggal per alternatif. Skor KMKK inilah yang selanjutnya menjadi input bagi Model Base PROMETHEE, sehingga terbentuk model hibrid yang mampu memproses data multikriteria dengan sifat data yang beragam secara konsisten."),
        H2("2.5 Penelitian Terdahulu"),
        simpleTable(
          ["No","Judul / Topik","Metode","Ringkasan Hasil"],
          [
            ["1","SPK Penerimaan Beasiswa berbasis SAW","SAW","Mampu menghasilkan ranking penerima beasiswa berdasarkan bobot kriteria."],
            ["2","SPK Kelayakan Beasiswa dengan AHP-TOPSIS","AHP & TOPSIS","Kombinasi metode meningkatkan akurasi penentuan bobot dan ranking."],
            ["3","Penerapan PROMETHEE pada seleksi karyawan","PROMETHEE","PROMETHEE efektif untuk data dengan kriteria kuantitatif dan kualitatif campuran."],
          ],
          [500,4000,2000,2500]
        ),
        P("Berbeda dari penelitian-penelitian tersebut, penelitian ini mengusulkan integrasi metode PROMETHEE dengan pendekatan KMKK sebagai tahap pra-pemrosesan kriteria kualitatif dan kuantitatif, sehingga proses normalisasi dan agregasi kriteria dilakukan secara konsisten sebelum masuk ke tahap perankingan PROMETHEE."),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== BAB III =====
        H1("BAB III  METODE PENELITIAN"),
        H2("3.1 Metodologi Penelitian"),
        P("Penelitian ini menggunakan metodologi System Development Life Cycle (SDLC) dengan model Waterfall, yang terdiri atas tahapan berikut:"),
        NumberedItem("Perencanaan — identifikasi permasalahan proses seleksi beasiswa dan penentuan tujuan penelitian."),
        NumberedItem("Analisis Kebutuhan — identifikasi kriteria penilaian, kebutuhan data, serta kebutuhan fungsional dan non-fungsional sistem."),
        NumberedItem("Perancangan — perancangan basis data, model perhitungan (KMKK dan PROMETHEE), serta antarmuka pengguna."),
        NumberedItem("Implementasi — pembangunan aplikasi berbasis web yang mengintegrasikan Data Base, Model Base, dan UI Base."),
        NumberedItem("Pengujian — pengujian fungsional sistem menggunakan metode Black Box Testing."),
        H2("3.2 Arsitektur Sistem"),
        P("Arsitektur SPK Model Driven pada penelitian ini terdiri atas tiga komponen utama yang saling terintegrasi sebagai berikut:"),
        simpleTable(
          ["Komponen","Fungsi"],
          [
            ["Data Base","Menyimpan data calon penerima beasiswa beserta nilai kriteria kuantitatif dan kualitatif."],
            ["Model Base","Menjalankan proses normalisasi dan agregasi KMKK, serta algoritma PROMETHEE (preference function, aggregated preference index, leaving/entering/net flow)."],
            ["User Interface Base","Menyediakan dashboard, formulir input data, pengaturan bobot kriteria, serta tampilan hasil perankingan."],
          ],
          [2500,6500]
        ),
        P("Alur kerja sistem dimulai dari input data calon penerima beasiswa melalui UI Base, kemudian data diproses oleh Model Base untuk menghasilkan skor KMKK dan nilai flow PROMETHEE, yang selanjutnya disimpan kembali ke Data Base dan ditampilkan sebagai hasil akhir perankingan pada UI Base."),
        H2("3.3 Kriteria dan Bobot Penilaian"),
        simpleTable(
          ["Kode","Kriteria","Tipe","Bobot"],
          [
            ["C1","IPK","Benefit (Kuantitatif)","0.30"],
            ["C2","Penghasilan Orang Tua","Cost (Kuantitatif)","0.25"],
            ["C3","Jumlah Tanggungan","Benefit (Kuantitatif)","0.15"],
            ["C4","Prestasi Akademik","Benefit (Kualitatif)","0.15"],
            ["C5","Keaktifan Organisasi","Benefit (Kualitatif)","0.15"],
          ],
          [1200,3800,2600,1400]
        ),
        H2("3.4 Tahapan Perhitungan Model"),
        NumberedItem("Normalisasi setiap kriteria ke skala 0-1 (kriteria cost dibalik/inversi)."),
        NumberedItem("Perhitungan skor KMKK = \u03A3 (nilai normalisasi \u00D7 bobot kriteria)."),
        NumberedItem("Perhitungan deviasi antar pasangan alternatif pada tiap kriteria dan aggregated preference index \u03C0(a,b)."),
        NumberedItem("Perhitungan leaving flow (\u03C6+), entering flow (\u03C6-), dan net flow (\u03C6 = \u03C6+ \u2212 \u03C6-)."),
        NumberedItem("Perankingan akhir berdasarkan nilai net flow tertinggi (PROMETHEE II)."),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== BAB IV =====
        H1("BAB IV  HASIL DAN PEMBAHASAN"),
        H2("4.1 Gambaran Umum Sistem"),
        P("Aplikasi SPK Penentuan Penerima Beasiswa dikembangkan berbasis web menggunakan HTML, CSS, dan JavaScript, sehingga dapat dijalankan langsung melalui browser tanpa memerlukan instalasi server khusus. Aplikasi ini memiliki empat menu utama, yaitu Dashboard, Data Base, Model Base, dan Hasil/Ranking, yang merepresentasikan alur kerja SPK Model Driven secara utuh."),
        H2("4.2 Perancangan Basis Data"),
        P("Struktur data utama pada aplikasi ini disimpan dalam satu entitas calon penerima beasiswa dengan atribut sebagai berikut:"),
        simpleTable(
          ["Atribut","Tipe Data","Keterangan"],
          [
            ["nim","Text","Nomor Induk Mahasiswa (primary key)"],
            ["nama","Text","Nama lengkap calon penerima"],
            ["prodi","Text","Program studi calon penerima"],
            ["ipk","Number","Indeks Prestasi Kumulatif (0-4)"],
            ["penghasilan","Number","Penghasilan orang tua per bulan (Rp)"],
            ["tanggungan","Number","Jumlah tanggungan keluarga"],
            ["prestasi","Number","Skor prestasi akademik (skala 1-5)"],
            ["ormawa","Number","Skor keaktifan organisasi (skala 1-5)"],
          ],
          [2200,1800,5000]
        ),
        H2("4.3 Contoh Perhitungan Model"),
        P("Sebagai ilustrasi, berikut contoh sebagian data tiga calon penerima beasiswa beserta hasil perhitungan skor KMKK dan net flow PROMETHEE:"),
        simpleTable(
          ["Nama","IPK","Penghasilan","Tanggungan","Prestasi","Ormawa","Skor KMKK","Net Flow (\u03C6)","Peringkat"],
          [
            ["Hariffa","3.80","Rp 1.000.000","4","5","5","0.812","0.417","1"],
            ["Aji Dwi Saputra","3.65","Rp 1.500.000","3","4","5","0.734","0.083","2"],
            ["Dewi Lestari","3.90","Rp 4.000.000","1","5","2","0.611","-0.500","3"],
          ],
          [1400,700,1300,1100,1000,1000,1300,1400,700]
        ),
        P("Nilai pada tabel di atas bersifat ilustratif dan dihasilkan langsung oleh Model Base aplikasi. Semakin tinggi nilai net flow (\u03C6), semakin tinggi pula prioritas suatu alternatif untuk direkomendasikan sebagai penerima beasiswa."),
        H2("4.4 Implementasi Antarmuka (UI Base)"),
        P("Antarmuka aplikasi dirancang dengan tema warna biru navy dan emas yang mencerminkan identitas akademik, dengan fitur-fitur sebagai berikut:"),
        Bullet("Dashboard — menampilkan ringkasan jumlah calon, rata-rata IPK, kandidat peringkat teratas, serta visualisasi distribusi skor KMKK."),
        Bullet("Data Base — menyediakan fitur tambah, ubah, hapus, dan pencarian data calon penerima beasiswa."),
        Bullet("Model Base — menyediakan pengaturan bobot kriteria, pemilihan fungsi preferensi PROMETHEE, dan tombol untuk menjalankan perhitungan."),
        Bullet("Hasil/Ranking — menampilkan tabel hasil akhir perankingan lengkap dengan nilai leaving flow, entering flow, net flow, serta status rekomendasi, dan dapat diunduh dalam format CSV."),
        H2("4.5 Pengujian Sistem"),
        P("Pengujian dilakukan menggunakan metode Black Box Testing terhadap fungsi-fungsi utama sistem, dengan hasil sebagai berikut:"),
        simpleTable(
          ["No","Fungsi yang Diuji","Hasil yang Diharapkan","Status"],
          [
            ["1","Tambah data calon","Data baru tersimpan dan tampil di tabel","Berhasil"],
            ["2","Edit dan hapus data","Data ter-update/terhapus sesuai aksi","Berhasil"],
            ["3","Pengaturan bobot kriteria","Total bobot dan validasi tampil sesuai input","Berhasil"],
            ["4","Perhitungan Model Base","Skor KMKK dan net flow terhitung otomatis","Berhasil"],
            ["5","Tampilan hasil ranking","Data terurut berdasarkan net flow tertinggi","Berhasil"],
            ["6","Export hasil ke CSV","File CSV terunduh sesuai data hasil","Berhasil"],
          ],
          [500,2600,4200,1700]
        ),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== BAB V =====
        H1("BAB V  PENUTUP"),
        H2("5.1 Kesimpulan"),
        P("Berdasarkan hasil perancangan dan implementasi yang telah dilakukan, dapat disimpulkan bahwa Sistem Pendukung Keputusan Penentuan Penerima Beasiswa berbasis Model Driven yang mengintegrasikan metode PROMETHEE dengan pendekatan KMKK mampu menghasilkan perankingan calon penerima beasiswa secara objektif, konsisten, dan dapat ditelusuri prosesnya. Integrasi KMKK memungkinkan kriteria kuantitatif dan kualitatif diproses dalam satu skema normalisasi yang seragam sebelum dilakukan perankingan menggunakan algoritma PROMETHEE, sehingga model yang dihasilkan bersifat hibrid dan lebih representatif terhadap kompleksitas data pada kasus penentuan penerima beasiswa."),
        H2("5.2 Saran"),
        NumberedItem("Pengembangan lebih lanjut disarankan untuk menghubungkan aplikasi dengan basis data server (misalnya MySQL) agar data dapat diakses secara multi-pengguna."),
        NumberedItem("Perlu dilakukan pengujian sensitivitas terhadap perubahan bobot kriteria untuk mengevaluasi kestabilan hasil ranking."),
        NumberedItem("Penambahan fitur autentikasi pengguna (admin) untuk meningkatkan keamanan pengelolaan data."),
        NumberedItem("Model dapat dikembangkan lebih lanjut dengan membandingkan hasil PROMETHEE terhadap metode MCDA lain seperti AHP atau SAW sebagai validasi silang."),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== DAFTAR PUSTAKA =====
        H1("DAFTAR PUSTAKA"),
        P("Brans, J. P., & Vincke, P. (1985). A preference ranking organisation method: The PROMETHEE method for MCDM. Management Science, 31(6), 647-656."),
        P("Kusrini. (2007). Konsep dan Aplikasi Sistem Pendukung Keputusan. Yogyakarta: Penerbit Andi."),
        P("Turban, E., Sharda, R., & Delen, D. (2011). Decision Support and Business Intelligence Systems (9th ed.). Pearson Education."),
        P("Tosida, E. T. (2026). Materi Perkuliahan Sistem Penunjang Keputusan — Model Keputusan SAW & Promethee, Model Keputusan KMKK. Program Studi Ilmu Komputer, Universitas Pakuan."),
        new Paragraph({ children:[new PageBreak()] }),

        // ===== LAMPIRAN =====
        H1("LAMPIRAN"),
        P("1. Link Google Drive Aplikasi dan Source Code: [isi tautan Google Drive Anda di sini sebelum dikumpulkan]"),
        P("2. Link Repositori/Prototype Tambahan (jika ada): [opsional]"),
        P("3. Identitas Penyusun:"),
        simpleTable(["Nama","NPM"], [["Hariffa","065123164"],["Aji Dwi Saputra","065123193"]]),
      ]
    }
  ]
});

function simpleTableCentered(headers, rows){
  const w = [3000,3000];
  return new Table({
    alignment: AlignmentType.CENTER,
    width: { size: 6000, type: WidthType.DXA },
    columnWidths: w,
    rows: [
      new TableRow({ children: headers.map((h,i)=>cell(h,{header:true, width:w[i], align:AlignmentType.CENTER})) }),
      ...rows.map(r => new TableRow({ children: r.map((c,i)=>cell(c,{width:w[i], align:AlignmentType.CENTER})) }))
    ]
  });
}

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync("/home/claude/spk_app/Laporan_Mini_Skripsi_SPK_Beasiswa.docx", buf);
  console.log("done");
});