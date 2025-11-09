// =============================================
// FUNGSI EXPORT LAPORAN
// =============================================

// Fungsi untuk export data income ke Excel
function exportIncomeToExcel($koneksi, $period) {
    $income_data = getTotalIncome($koneksi, $period);
    $stats = getIncomeStatistics($koneksi);
    
    // Header untuk Excel
    header('Content-Type: application/vnd.ms-excel');
    header('Content-Disposition: attachment;filename="laporan_income_' . $period . '_' . date('Y-m-d') . '.xls"');
    header('Cache-Control: max-age=0');
    
    $output = fopen('php://output', 'w');
    
    // Header Excel
    fwrite($output, "LAPORAN INCOME - PERIODE: " . strtoupper($period) . "\n\n");
    fwrite($output, "Tanggal Export: " . date('d F Y H:i:s') . "\n\n");
    
    // Data Income
    fwrite($output, "Total Income: Rp " . number_format($income_data, 0, ',', '.') . "\n");
    fwrite($output, "Rata-rata Harian: Rp " . number_format($stats['average_daily'], 0, ',', '.') . "\n");
    fwrite($output, "Pertumbuhan: " . number_format($stats['growth_rate'], 1) . "%\n\n");
    
    // Detail pesanan
    fwrite($output, "DETAIL PESANAN:\n");
    fwrite($output, "ID Pesanan\tTanggal\tDapur\tTotal\tStatus\n");
    
    $query = "SELECT p.id_pesanan, p.tgl_pesan, u.nama as dapur, p.total_harga, p.status_pembayaran 
              FROM pesanan p 
              JOIN user u ON p.id_dapur = u.id 
              WHERE p.status_pembayaran = 'Lunas'";
    
    switch($period) {
        case 'today':
            $query .= " AND DATE(p.tgl_pesan) = CURDATE()";
            break;
        case 'month':
            $query .= " AND MONTH(p.tgl_pesan) = MONTH(CURDATE()) AND YEAR(p.tgl_pesan) = YEAR(CURDATE())";
            break;
        case 'year':
            $query .= " AND YEAR(p.tgl_pesan) = YEAR(CURDATE())";
            break;
    }
    
    $query .= " ORDER BY p.tgl_pesan DESC";
    
    $result = $koneksi->query($query);
    if ($result && $result->num_rows > 0) {
        while ($row = $result->fetch_assoc()) {
            fwrite($output, $row['id_pesanan'] . "\t" . 
                    $row['tgl_pesan'] . "\t" . 
                    $row['dapur'] . "\t" . 
                    "Rp " . number_format($row['total_harga'], 0, ',', '.') . "\t" . 
                    $row['status_pembayaran'] . "\n");
        }
    }
    
    fclose($output);
    exit;
}

// Fungsi untuk export data laba kotor
function exportLabaKotorToExcel($koneksi) {
    $laba_kotor = getLabaKotor($koneksi);
    
    header('Content-Type: application/vnd.ms-excel');
    header('Content-Disposition: attachment;filename="laporan_laba_kotor_' . date('Y-m-d') . '.xls"');
    header('Cache-Control: max-age=0');
    
    $output = fopen('php://output', 'w');
    
    fwrite($output, "LAPORAN LABA KOTOR\n\n");
    fwrite($output, "Periode: " . date('F Y') . "\n");
    fwrite($output, "Tanggal Export: " . date('d F Y H:i:s') . "\n\n");
    
    // Ringkasan
    fwrite($output, "RINGKASAN:\n");
    fwrite($output, "Total Pendapatan: Rp " . number_format($laba_kotor['total_pendapatan'], 0, ',', '.') . "\n");
    fwrite($output, "Total Biaya Bahan: Rp " . number_format($laba_kotor['total_biaya_bahan'], 0, ',', '.') . "\n");
    fwrite($output, "Laba Kotor: Rp " . number_format($laba_kotor['laba_kotor'], 0, ',', '.') . "\n");
    fwrite($output, "Margin Laba: " . $laba_kotor['margin_laba'] . "%\n\n");
    
    // Detail per dapur
    fwrite($output, "DETAIL PER DAPUR:\n");
    fwrite($output, "Dapur\tPendapatan\tBiaya Bahan\tLaba Kotor\tMargin\n");
    
    foreach ($laba_kotor['data_per_dapur'] as $dapur => $data) {
        fwrite($output, $dapur . "\t" . 
                "Rp " . number_format($data['pendapatan'], 0, ',', '.') . "\t" . 
                "Rp " . number_format($data['biaya_bahan'], 0, ',', '.') . "\t" . 
                "Rp " . number_format($data['laba_kotor'], 0, ',', '.') . "\t" . 
                $data['margin'] . "%\n");
    }
    
    fclose($output);
    exit;
}

// Handle export request
if (isset($_GET['action']) && $_GET['action'] == 'export_income') {
    $period = $_GET['period'] ?? 'today';
    exportIncomeToExcel($koneksi, $period);
}

if (isset($_GET['action']) && $_GET['action'] == 'export_laba_kotor') {
    exportLabaKotorToExcel($koneksi);
}
