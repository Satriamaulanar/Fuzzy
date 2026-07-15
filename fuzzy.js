const XLSX = require("xlsx");
const readline = require("readline-sync");

// ======================================
// DATA SISWA (Ganti angka di sini untuk tes efek fuzzy)
// ======================================
const dataSiswa = [
    {
        nama: "Andi",
        waktuSebelumnya: 2,   // menit (Ubah untuk eksperimen simulasi)
        nilaiSebelumnya: 95     // nilai (Ubah untuk eksperimen simulasi)
    }
];

// ======================================
// FUNGSI FUZZY TSUKAMOTO ASLI
// Menentukan jumlah soal & batas waktu
// ======================================
function fuzzyQuiz(waktu, nilai) {
    // 1. FUZZIFIKASI (Menghitung Derajat Keanggotaan 0 sampai 1)
    
    // Keanggotaan Waktu
    let muCepat = 0, muSedangWaktu = 0, muLama = 0;
    if (waktu <= 4) muCepat = 1;
    else if (waktu > 4 && waktu < 7) muCepat = (7 - waktu) / (7 - 4);

    if (waktu > 4 && waktu < 7) {
        if (waktu <= 5.5) muSedangWaktu = (waktu - 4) / (5.5 - 4);
        else muSedangWaktu = (7 - waktu) / (7 - 5.5);
    }

    if (waktu >= 7) muLama = 1;
    else if (waktu > 4 && waktu < 7) muLama = (waktu - 4) / (7 - 4);

    // Keanggotaan Nilai
    let muRendah = 0, muSedangNilai = 0, muTinggi = 0;
    if (nilai <= 50) muRendah = 1;
    else if (nilai > 50 && nilai < 80) muRendah = (80 - nilai) / (80 - 50);

    if (nilai > 50 && nilai < 80) {
        if (nilai <= 65) muSedangNilai = (nilai - 50) / (65 - 50);
        else muSedangNilai = (80 - nilai) / (80 - 65);
    }

    if (nilai >= 80) muTinggi = 1;
    else if (nilai > 50 && nilai < 80) muTinggi = (nilai - 50) / (80 - 50);

    // 2. INFERENSI (Rule Fuzzy & Implikasi MIN)
    
    // RULE 1: JIKA Waktu Cepat DAN Nilai Tinggi, MAKA Soal Banyak (10), Waktu Singkat (10)
    let aPred1 = Math.min(muCepat, muTinggi);
    let zSoal1 = 20;
    let zWaktu1 = 10;

    // RULE 2: JIKA Waktu Lama DAN Nilai Rendah, MAKA Soal Sedikit (5), Waktu Lama (15)
    let aPred2 = Math.min(muLama, muRendah);
    let zSoal2 = 10;
    let zWaktu2 = 15;

    // RULE 3: Default/Kondisi Sedang, MAKA Soal Sedang (7), Waktu Sedang (12)
    let aPred3 = 1 - Math.max(aPred1, aPred2); 
    let zSoal3 = 15;
    let zWaktu3 = 12;

    // 3. DEFUZZIFIKASI (Rata-rata Terbobot)
    let totalAlfa = aPred1 + aPred2 + aPred3;
    
    if (totalAlfa === 0) {
        return { jumlahSoal: 15, batasWaktu: 12 };
    }

    let hasilSoal = ((aPred1 * zSoal1) + (aPred2 * zSoal2) + (aPred3 * zSoal3)) / totalAlfa;
    let hasilWaktu = ((aPred1 * zWaktu1) + (aPred2 * zWaktu2) + (aPred3 * zWaktu3)) / totalAlfa;

    // TAMPILKAN ANALISIS FUZZY KE TERMINAL (UNTUK TRANSPARANSI & BAHAN SIDANG)
    console.log("\n>>> ANALISIS LOGIKA FUZZY TSUKAMOTO <<<");
    console.log("1. Fuzzifikasi Waktu :");
    console.log(`   - Cepat  : ${muCepat.toFixed(2)}`);
    console.log(`   - Sedang : ${muSedangWaktu.toFixed(2)}`);
    console.log(`   - Lama   : ${muLama.toFixed(2)}`);
    console.log("2. Fuzzifikasi Nilai :");
    console.log(`   - Rendah : ${muRendah.toFixed(2)}`);
    console.log(`   - Sedang : ${muSedangNilai.toFixed(2)}`);
    console.log(`   - Tinggi : ${muTinggi.toFixed(2)}`);
    console.log("3. Bobot Aturan (Alpha Predikat) :");
    console.log(`   - Rule 1 (Cepat & Tinggi) : ${aPred1.toFixed(2)} -> Soal: ${zSoal1}`);
    console.log(`   - Rule 2 (Lama & Rendah)  : ${aPred2.toFixed(2)} -> Soal: ${zSoal2}`);
    console.log(`   - Rule 3 (Sedang/Default) : ${aPred3.toFixed(2)} -> Soal: ${zSoal3}`);
    console.log("=======================================");

    return {
        // Angka dibulatkan karena jumlah soal wajib bulat (integer)
        jumlahSoal: Math.round(hasilSoal),
        batasWaktu: Math.round(hasilWaktu)
    };
}

// ======================================
// MEMBACA DATA EXCEL (BANK SOAL 20+ SOAL)
// ======================================
const workbook = XLSX.readFile("bank_soal_smart_quiz.xlsx");
const sheet = workbook.Sheets["Soal"];
let semuaSoal = XLSX.utils.sheet_to_json(sheet);

// ======================================
// PROSES SETIAP SISWA
// ======================================
dataSiswa.forEach((siswa) => {

    let hasilFuzzy = fuzzyQuiz(
        siswa.waktuSebelumnya,
        siswa.nilaiSebelumnya
    );

    let jumlahSoal = hasilFuzzy.jumlahSoal;
    let batasWaktu = hasilFuzzy.batasWaktu;

    // Mengacak seluruh soal yang ada di Excel secara acak/random
    semuaSoal.sort(() => Math.random() - 0.5);

    let jawabanBenar = 0;

    console.log("\n========================");
    console.log("SMART QUIZ FUZZY TSUKAMOTO");
    console.log("========================");
    console.log("Nama        :", siswa.nama);
    console.log("Jumlah soal :", jumlahSoal);
    console.log("Batas waktu :", batasWaktu, "menit");

    let waktuMulai = Date.now();

    for (let i = 0; i < jumlahSoal; i++) {

        // Cek batasan waktu pengerjaan
        let waktuSekarang = Date.now();
        if ((waktuSekarang - waktuMulai) > batasWaktu * 60000) {
            console.log("\nWAKTU HABIS!");
            break;
        }

        let soal = semuaSoal[i];

        console.log("\n=================================");
        console.log(`Soal ${i + 1} dari ${jumlahSoal}`);
        console.log(soal.Pertanyaan);
        console.log("A.", soal.A);
        console.log("B.", soal.B);
        console.log("C.", soal.C);
        console.log("D.", soal.D);

        let jawaban = readline.question("Jawaban Anda : ");
        jawaban = jawaban.toUpperCase();

        if (jawaban === soal.Jawaban.toUpperCase()) {
            console.log("Benar!");
            jawabanBenar += 1;
        } else {
            console.log("Salah!");
            console.log("Jawaban benar :", soal.Jawaban);
        }
    }

    // ======================================
    // HASIL AKHIR (SISTEM PENILAIAN & DURASI WAKTU)
    // ======================================
    let waktuSelesai = Date.now();
    let totalWaktuDetik = Math.floor((waktuSelesai - waktuMulai) / 1000); 
    
    // Konversi detik ke format menit dan detik
    let menit = Math.floor(totalWaktuDetik / 60);
    let detik = totalWaktuDetik % 60;

    let nilaiAkhir = (jawabanBenar / jumlahSoal) * 100;

    console.log("\n========================");
    console.log("HASIL AKHIR KUIS");
    console.log("========================");
    console.log("Nama         :", siswa.nama);
    console.log("Total Benar  :", jawabanBenar);
    console.log("Nilai Akhir  :", nilaiAkhir.toFixed(0));
    console.log(`Total Waktu  : ${menit} menit ${detik} detik`);

    if (nilaiAkhir >= 80)
        console.log("Kategori     : Sangat Baik");
    else if (nilaiAkhir >= 60)
        console.log("Kategori     : Baik");
    else
        console.log("Kategori     : Perlu Belajar Lagi");
});
