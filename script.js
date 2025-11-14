// Tunggu hingga semua elemen HTML dimuat
document.addEventListener('DOMContentLoaded', () => {

    // --- Ambil Elemen DOM ---
    const stokDisplay = document.getElementById('stok-tersedia');
    const inputStokAwal = document.getElementById('input-stok-awal');
    const btnSetStok = document.getElementById('btn-set-stok');
    const btnResetStok = document.getElementById('btn-reset-stok');

    const inputNama = document.getElementById('input-nama');
    const inputJumlah = document.getElementById('input-jumlah');
    const inputTipe = document.getElementById('input-tipe');
    const btnSubmitTransaksi = document.getElementById('btn-submit-transaksi');

    const btnExportExcel = document.getElementById('btn-export-excel');
    const btnKirimWA = document.getElementById('btn-kirim-wa');
    const btnResetLaporan = document.getElementById('btn-reset-laporan');
    const tabelBody = document.getElementById('tabel-body');

    // --- Variabel Global (dari Local Storage) ---
    let stokSekarang = 0;
    let riwayatLaporan = [];

    // --- Fungsi Utama ---

    /**
     * Memuat data dari Local Storage saat aplikasi dibuka
     */
    function muatData() {
        const stokSimpanan = localStorage.getItem('stokGalon');
        const laporanSimpanan = localStorage.getItem('laporanGalon');

        if (stokSimpanan) {
            stokSekarang = parseInt(stokSimpanan, 10);
        }

        if (laporanSimpanan) {
            riwayatLaporan = JSON.parse(laporanSimpanan);
        }

        updateStokDisplay();
        renderTabelLaporan();
    }

    /**
     * Menyimpan data ke Local Storage
     */
    function simpanData() {
        localStorage.setItem('stokGalon', stokSekarang);
        localStorage.setItem('laporanGalon', JSON.stringify(riwayatLaporan));
    }

    /**
     * Update tampilan stok di HTML
     */
    function updateStokDisplay() {
        stokDisplay.textContent = stokSekarang;
    }

    /**
     * Menampilkan ulang data di tabel laporan
     */
    function renderTabelLaporan() {
        // Kosongkan tabel dulu
        tabelBody.innerHTML = '';

        // Urutkan dari yang terbaru (reverse)
        const laporanTerbalik = [...riwayatLaporan].reverse();

        laporanTerbalik.forEach(item => {
            const tr = document.createElement('tr');
            
            // Format tanggal (YYYY-MM-DD)
            const tanggal = new Date(item.tanggal).toISOString().split('T')[0];
            
            tr.innerHTML = `
                <td>${tanggal}</td>
                <td>${item.nama}</td>
                <td><span class="tipe-${item.tipe}">${item.tipe}</span></td>
                <td>${item.jumlah}</td>
                <td>${item.sisaStok}</td>
            `;
            
            // Beri warna berdasarkan tipe
            if (item.tipe === 'keluar') {
                tr.style.color = '#c0392b';
            } else {
                tr.style.color = '#27ae60';
            }

            tabelBody.appendChild(tr);
        });
    }

    /**
     * Menangani submit transaksi baru (Keluar/Masuk)
     */
    function handleTransaksi() {
        const nama = inputNama.value;
        const jumlah = parseInt(inputJumlah.value, 10);
        const tipe = inputTipe.value;

        // Validasi
        if (nama === '' || !jumlah || jumlah <= 0) {
            alert('Harap isi Nama dan Jumlah dengan benar.');
            return;
        }

        if (tipe === 'keluar' && jumlah > stokSekarang) {
            alert('Stok tidak mencukupi! Stok tersedia: ' + stokSekarang);
            return;
        }

        // Proses Transaksi
        let sisaStokSetelahTransaksi;

        if (tipe === 'keluar') {
            stokSekarang -= jumlah;
            sisaStokSetelahTransaksi = stokSekarang;
        } else { // tipe === 'masuk'
            stokSekarang += jumlah;
            sisaStokSetelahTransaksi = stokSekarang;
        }

        // Buat objek laporan
        const transaksiBaru = {
            tanggal: new Date().toISOString(),
            nama: nama,
            tipe: tipe,
            jumlah: jumlah,
            sisaStok: sisaStokSetelahTransaksi
        };

        // Tambahkan ke riwayat
        riwayatLaporan.push(transaksiBaru);

        // Simpan, update UI, dan reset form
        simpanData();
        updateStokDisplay();
        renderTabelLaporan();
        
        // Reset form
        inputNama.value = '';
        inputJumlah.value = '1';

        // Jika transaksi KELUAR, buat struk
        if (tipe === 'keluar') {
            buatStruk(transaksiBaru);
        }
    }

    /**
     * Membuat dan mencetak struk (sesuai permintaan)
     */
    function buatStruk(transaksi) {
        document.getElementById('struk-tanggal').textContent = new Date(transaksi.tanggal).toLocaleString('id-ID');
        document.getElementById('struk-nama').textContent = transaksi.nama;
        document.getElementById('struk-jumlah').textContent = transaksi.jumlah;
        document.getElementById('struk-sisa-stok').textContent = transaksi.sisaStok;

        // Panggil dialog cetak (print)
        window.print();
    }

    /**
     * Ekspor data ke file Excel (menggunakan library SheetJS)
     */
    function exportKeExcel() {
        if (riwayatLaporan.length === 0) {
            alert('Tidak ada data laporan untuk diekspor.');
            return;
        }

        // Ubah data agar sesuai format Excel
        const dataUntukExcel = riwayatLaporan.map(item => ({
            "Tanggal": new Date(item.tanggal).toLocaleString('id-ID'),
            "Nama": item.nama,
            "Tipe": item.tipe,
            "Jumlah (Galon)": item.jumlah,
            "Sisa Stok": item.sisaStok
        }));

        const worksheet = XLSX.utils.json_to_sheet(dataUntukExcel);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "LaporanGalon");

        // Buat file Excel dan unduh
        XLSX.writeFile(workbook, "Laporan_Galon.xlsx");
    }

    /**
     * Kirim laporan ringkas via WhatsApp
     */
    function kirimLaporanWA() {
        // Hitung total keluar hari ini
        const hariIni = new Date().toISOString().split('T')[0];
        let totalKeluarHariIni = 0;

        riwayatLaporan.forEach(item => {
            const tanggalItem = item.tanggal.split('T')[0];
            if (item.tipe === 'keluar' && tanggalItem === hariIni) {
                totalKeluarHariIni += item.jumlah;
            }
        });
        
        // Ambil nama terakhir yang ambil (jika ada)
        const transaksiKeluarTerakhir = [...riwayatLaporan].reverse().find(item => item.tipe === 'keluar');
        const namaPengambil = transaksiKeluarTerakhir ? transaksiKeluarTerakhir.nama : 'N/A';

        // Buat pesan
        let pesan = `*Laporan Stok Galon Harian* 💧\n\n`;
        pesan += `Nama Pengambil (Terakhir): *${namaPengambil}*\n`;
        pesan += `Jumlah Galon Tersedia: *${stokSekarang} Galon*\n`;
        pesan += `Total Laporan Keluar Hari Ini: *${totalKeluarHariIni} Galon*\n\n`;
        pesan += `(Laporan ini dibuat otomatis)`;

        // Encode pesan untuk URL
        const pesanTerenkode = encodeURIComponent(pesan);
        
        // Buka tab baru ke WhatsApp Web (tanpa nomor, agar bisa pilih kontak)
        window.open(`https://wa.me/?text=${pesanTerenkode}`, '_blank');
    }

    // --- Event Listeners (Penghubung Tombol ke Fungsi) ---

    // Setel Stok Awal
    btnSetStok.addEventListener('click', () => {
        const stokBaru = parseInt(inputStokAwal.value, 10);
        if (!isNaN(stokBaru) && stokBaru >= 0) {
            stokSekarang = stokBaru;
            simpanData();
            updateStokDisplay();
            inputStokAwal.value = '';
            alert(`Stok berhasil diatur ke ${stokBaru}`);
        } else {
            alert('Masukkan angka stok yang valid.');
        }
    });

    // Tombol Transaksi
    btnSubmitTransaksi.addEventListener('click', handleTransaksi);

    // Tombol Ekspor
    btnExportExcel.addEventListener('click', exportKeExcel);

    // Tombol WA
    btnKirimWA.addEventListener('click', kirimLaporanWA);

    // Tombol Reset Stok
    btnResetStok.addEventListener('click', () => {
        if (confirm('APAKAH ANDA YAKIN?\nIni akan mengatur ulang STOK SAAT INI menjadi 0.')) {
            stokSekarang = 0;
            simpanData();
            updateStokDisplay();
            alert('Stok galon berhasil direset menjadi 0.');
        }
    });

    // Tombol Reset Laporan
    btnResetLaporan.addEventListener('click', () => {
        if (confirm('APAKAH ANDA YAKIN?\nIni akan MENGHAPUS SEMUA RIWAYAT LAPORAN.')) {
            riwayatLaporan = [];
            simpanData();
            renderTabelLaporan();
            alert('Semua riwayat laporan berhasil dihapus.');
        }
    });

    // --- Inisialisasi ---
    muatData();
});