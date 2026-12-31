/* demo/backend.js — DIBANGUN OTOMATIS oleh bangun-demo.js dari 22 berkas .gs (jangan diedit).
 * Backend ASLI dijalankan di peramban di atas simulator GAS (mode demo, tanpa server). */
window.DemoBackend = function (G) {
  var SpreadsheetApp = G.SpreadsheetApp, CacheService = G.CacheService, PropertiesService = G.PropertiesService, LockService = G.LockService, Utilities = G.Utilities,
    ContentService = G.ContentService, Session = G.Session, UrlFetchApp = G.UrlFetchApp, MailApp = G.MailApp, DriveApp = G.DriveApp, ScriptApp = G.ScriptApp, Logger = G.Logger, Date = G.Date, globalThis = G.global;
/* ===== Config.gs ===== */
/* ============================================================================
 * Config.gs — QIS ONE · struktur database, departemen, fitur, hak akses awal,
 * jenis dokumen, dan pengaturan bawaan. Tidak ada rahasia di berkas ini:
 * semua rahasia ada di Script Properties (lihat Sistem.gs & Inti.gs).
 * ========================================================================== */
var APP_VERSION = '2.1.0';
var APP_NAMA = 'QIS ONE';
var SESI_JAM = 8;                 // F-01: sesi berakhir setelah 8 jam tidak aktif
var BATAS_GAGAL_LOGIN = 5;        // akun terkunci sementara
var MENIT_KUNCI = 15;

/* ---------- Spreadsheet (dipisah per domain, lihat PRD 4.1) ---------- */
var DB_NAMA = { MASTER: 'DB_MASTER', SALES: 'DB_SALES', PLAN: 'DB_PLAN', SCM: 'DB_SCM', PROD_QC: 'DB_PROD_QC', FINANCE: 'DB_FINANCE', HR_GA: 'DB_HR_GA', SYSTEM: 'DB_SYSTEM' };

/* Akhiran tipe kolom: ":n" angka · ":b" ya/tidak · ":j" JSON. Tanpa akhiran = teks.
 * Opsi: jejak = tambah kolom Dibuat/Diubah · log = hanya ditambah, tidak dimuat utuh · diam = tidak membatalkan cache respons */
var SKEMA = {
  /* DB_MASTER */
  Item: ['MASTER', 'Item_ID', 'Kode_Item Nama_Item Kategori Satuan Harga_Standar:n Harga_Jual:n Stok_Min:n Titik_Pesan_Ulang:n Lead_Time_Hari:n Vendor_Utama_ID Lokasi_Gudang Wajib_IQC:b Spesifikasi Status', { jejak: 1 }],
  Vendor: ['MASTER', 'Vendor_ID', 'Kode_Vendor Nama_Vendor PIC Telepon Email Alamat NPWP Termin_Hari:n Status', { jejak: 1 }],
  Customer: ['MASTER', 'Customer_ID', 'Kode_Customer Nama_Customer PIC Telepon Email Alamat NPWP Termin_Hari:n Limit_Kredit:n Status', { jejak: 1 }],
  Employee: ['MASTER', 'Employee_ID', 'NIK Nama Departemen Jabatan Telepon Email Tarif_Jam:n Status', { jejak: 1 }],
  Cost_Center: ['MASTER', 'Cost_Center_ID', 'Kode Nama Departemen Status', { jejak: 1 }],
  Mesin: ['MASTER', 'Mesin_ID', 'Kode_Mesin Nama_Mesin Lokasi Tarif_Jam:n Target_OEE:n Status', { jejak: 1 }],
  Gudang: ['MASTER', 'Gudang_ID', 'Kode_Gudang Nama_Gudang Jenis Alamat Status', { jejak: 1 }],
  BOM_Header: ['MASTER', 'BOM_ID', 'No_BOM Item_Produk_ID Revisi:n Tgl_Efektif Total_Nilai:n Departemen Status Alasan_Tolak Catatan', { jejak: 1 }],
  BOM_Detail: ['MASTER', 'BOM_Detail_ID', 'BOM_ID Item_Produk_ID Item_Komponen_ID Qty_Per_Unit:n Satuan Scrap_Persen:n Urutan_Proses:n Catatan Hapus', {}],
  Routing: ['MASTER', 'Routing_ID', 'BOM_ID Item_Produk_ID Urutan:n Nama_Proses Mesin_ID Menit_Per_Unit:n Setup_Menit:n Hapus', {}],
  QC_Standar: ['MASTER', 'Standar_ID', 'Item_ID Jenis Parameter Spesifikasi Status', { jejak: 1 }],
  /* DB_SALES */
  Leads: ['SALES', 'Lead_ID', 'Tanggal Perusahaan Kontak Telepon Email Sumber Kebutuhan Nilai_Potensi:n Tahap PIC Catatan', { jejak: 1 }],
  Quotation_H: ['SALES', 'Quotation_ID', 'No_Quotation Tanggal Customer_ID Lead_ID Estimasi_ID Berlaku_Sampai Subtotal:n Diskon:n Pajak:n Total_Nilai:n Mata_Uang Kurs:n Status Alasan_Tolak Sales_PIC Departemen Catatan Lampiran:j', { jejak: 1 }],
  Quotation_D: ['SALES', 'Detail_ID', 'Quotation_ID Item_ID Qty:n Satuan Harga:n Diskon_Persen:n Jumlah:n Hapus', {}],
  Sales_Order_H: ['SALES', 'SO_ID', 'No_SO Tanggal Customer_ID Quotation_ID Project_ID No_PO_Customer Subtotal:n Diskon:n Pajak:n Total_Nilai:n Mata_Uang Kurs:n Tgl_Kirim_Janji Status Alasan_Tolak Sales_PIC Departemen Catatan Lampiran:j', { jejak: 1 }],
  Sales_Order_D: ['SALES', 'Detail_ID', 'SO_ID Item_ID Qty:n Satuan Harga:n Diskon_Persen:n Jumlah:n Qty_Kirim:n Hapus', {}],
  Cost_Estimation: ['SALES', 'Estimasi_ID', 'No_Estimasi Tanggal Customer_ID Item_ID Qty:n Biaya_Material:n Biaya_Tenaga:n Biaya_Overhead:n HPP_Unit:n Margin_Persen:n Harga_Usulan:n Kelayakan Spesifikasi Status Departemen', { jejak: 1 }],
  /* DB_PLAN */
  Project: ['PLAN', 'Project_ID', 'No_Project Nama_Project SO_ID Customer_ID PIC Tgl_Mulai Tgl_Selesai Nilai_Kontrak:n Budget:n Status Alert_Budget Catatan', { jejak: 1 }],
  WBS: ['PLAN', 'WBS_ID', 'Project_ID Induk_ID Kode Nama Urut:n Bobot:n Tgl_Mulai Tgl_Selesai Mulai_Aktual Selesai_Aktual Progres:n Sumber PIC_ID Status Catatan Hapus', { jejak: 1 }],
  WBS_Progres: ['PLAN', 'Log_ID', 'WBS_ID Project_ID Tanggal Progres:n Total:n Oleh Catatan', {}],
  Project_RAP: ['PLAN', 'RAP_ID', 'Project_ID Kategori Uraian Nilai:n Hapus', { jejak: 1 }],
  MPS: ['PLAN', 'MPS_ID', 'No_MPS SO_ID Project_ID Item_Produk_ID Qty:n Tgl_Mulai Tgl_Selesai Status Catatan', { jejak: 1 }],
  MRP_Result: ['PLAN', 'MRP_ID', 'Run_ID Item_ID Qty_Kebutuhan:n Qty_Stok:n Qty_PO:n Qty_Kurang:n Tgl_Butuh Tgl_Pesan Vendor_ID Project_ID PR_ID Status Dibuat_Pada', {}],
  Work_Order_H: ['PLAN', 'WO_ID', 'No_WO Jenis SO_ID Project_ID MPS_ID WO_Induk_ID WO_Asal_ID NCR_ID Item_Produk_ID Mesin_ID Qty_Target:n Qty_Selesai:n Qty_Reject:n Tgl_Mulai_Rencana Tgl_Selesai_Rencana Tgl_Mulai_Aktual Tgl_Selesai_Aktual Status Alasan_Tolak Prioritas Biaya_Material_Aktual:n Biaya_Tenaga_Aktual:n Biaya_Overhead_Aktual:n Nilai_WIP:n Total_Nilai:n Departemen Catatan', { jejak: 1 }],
  Work_Order_D: ['PLAN', 'Detail_ID', 'WO_ID Item_ID Qty_Rencana:n Qty_Aktual:n Satuan Batch_Terpakai:j Hapus', {}],
  /* DB_SCM */
  PR_H: ['SCM', 'PR_ID', 'No_PR Tanggal Departemen Cost_Center_ID Project_ID Sumber Tgl_Butuh Total_Nilai:n Status Alasan_Tolak Lewat_Budget:b Catatan Lampiran:j', { jejak: 1 }],
  PR_D: ['SCM', 'Detail_ID', 'PR_ID Item_ID Qty:n Satuan Harga:n Jumlah:n Vendor_ID Qty_PO:n Hapus', {}],
  PO_H: ['SCM', 'PO_ID', 'No_PO Tanggal Vendor_ID PR_ID Project_ID Cost_Center_ID Tgl_Kirim Termin_Hari:n Subtotal:n Diskon:n Pajak:n Total_Nilai:n Status Alasan_Tolak Lewat_PR:b Lewat_Budget:b Departemen Catatan Lampiran:j', { jejak: 1 }],
  PO_D: ['SCM', 'Detail_ID', 'PO_ID PR_D_ID Item_ID Qty:n Satuan Harga:n Diskon_Persen:n Jumlah:n Qty_Terima:n Hapus', {}],
  GRN_H: ['SCM', 'GRN_ID', 'No_GRN Tanggal PO_ID Vendor_ID Gudang_ID No_SJ_Vendor Status Catatan Lampiran:j', { jejak: 1 }],
  GRN_D: ['SCM', 'Detail_ID', 'GRN_ID PO_D_ID Item_ID Qty:n Satuan No_Batch Harga:n Status_QC Qty_Tolak:n QC_ID', {}],
  Batch: ['SCM', 'No_Batch', 'Item_ID Asal_Tipe Asal_ID Vendor_ID Tgl_Masuk Harga_Satuan:n Status_QC Catatan', {}],
  Stok_Saldo: ['SCM', 'Saldo_ID', 'Item_ID Gudang_ID No_Batch Qty:n Tgl_Masuk', {}],
  Stok_Mutasi: ['SCM', 'Mutasi_ID', 'Tanggal Item_ID Gudang_ID Jenis Qty:n Satuan No_Batch Ref_Tipe Ref_No Harga_Satuan:n Nilai:n Catatan Dibuat_Oleh Dibuat_Pada', { log: 1 }],
  Delivery_Order_H: ['SCM', 'DO_ID', 'No_DO Tanggal SO_ID Customer_ID Gudang_ID Kendaraan Pengemudi Alamat_Kirim Tgl_Kirim Status Catatan', { jejak: 1 }],
  Delivery_Order_D: ['SCM', 'Detail_ID', 'DO_ID SO_D_ID Item_ID Qty:n Satuan Batch:j Hapus', {}],
  /* DB_PROD_QC */
  Production_Report: ['PROD_QC', 'Report_ID', 'Tanggal Shift WO_ID Proses_Routing Mesin_ID Operator_ID Jam_Mulai Jam_Selesai Menit_Kerja:n Qty_Good:n Qty_Reject:n Kode_Defect Jam_Downtime:n Biaya:n Catatan Kunci_Klien Dibuat_Pada', {}],
  Downtime_Log: ['PROD_QC', 'Downtime_ID', 'Tanggal Shift Mesin_ID WO_ID Alasan Jam_Mulai Jam_Selesai Menit:n Foto:j Operator_ID Catatan Kunci_Klien Dibuat_Pada', {}],
  QC_Inspection: ['PROD_QC', 'QC_ID', 'No_QC Tanggal Jenis Ref_Tipe Ref_ID Ref_D_ID Item_ID No_Batch Qty_Lot:n Jml_Sampel:n Keputusan Qty_Bermasalah:n NCR_ID Inspector_ID Status Catatan Dibuat_Pada', {}],
  QC_Detail: ['PROD_QC', 'Detail_ID', 'QC_ID Parameter Spesifikasi Nilai_Ukur Hasil', {}],
  NCR: ['PROD_QC', 'NCR_ID', 'No_NCR Tanggal Sumber Ref_Tipe Ref_ID Ref_No Item_ID No_Batch Gudang_ID Qty_Bermasalah:n Total_Nilai:n Kode_Defect Deskripsi_Masalah Foto_URL:j Keputusan WO_Rework_ID CAPA_ID QC_ID Departemen Status Alasan_Tolak Inspector_ID Approver_ID Tgl_Selesai', { jejak: 1 }],
  OEE_Harian: ['PROD_QC', 'OEE_ID', 'Tanggal Mesin_ID Menit:n Down:n Ideal:n Good:n Reject:n Rusak:n Rusak_Kali:n', {}],
  CAPA: ['PROD_QC', 'CAPA_ID', 'No_CAPA Tanggal Sumber NCR_ID Judul Deskripsi Item_ID Mesin_ID Tingkat Mengapa:j Akar_Masalah Kategori_Akar PIC_ID Target_Selesai Tgl_Selesai Verifikator_ID Tgl_Verifikasi Efektif Hasil_Verifikasi Lampiran:j Departemen Status Alasan_Tolak Catatan', { jejak: 1 }],
  CAPA_Tindakan: ['PROD_QC', 'Detail_ID', 'CAPA_ID Jenis Tindakan PIC_ID Target Selesai_Pada Bukti:j Status Hapus', {}],
  Kalibrasi: ['PROD_QC', 'Kalibrasi_ID', 'Kode_Alat Nama_Alat Merk No_Seri Lokasi Rentang_Ukur Interval_Bulan:n Tgl_Terakhir Tgl_Berikut Lembaga Hasil Riwayat:j PIC_ID Catatan Status', { jejak: 1 }],
  /* DB_FINANCE */
  Akun: ['FINANCE', 'Kode_Akun', 'Nama_Akun Tipe Kelompok Sistem:b Status', { jejak: 1 }],
  Jurnal_GL: ['FINANCE', 'Baris_ID', 'No_Jurnal Tanggal Periode Kode_Akun Debit:n Kredit:n Keterangan Ref_Tipe Ref_No Sumber Cost_Center_ID Project_ID Dibuat_Oleh Dibuat_Pada', { log: 1 }],
  Saldo_Akun: ['FINANCE', 'Saldo_ID', 'Periode Kode_Akun Debit:n Kredit:n', { rapat: 1 }],
  Periode_Akuntansi: ['FINANCE', 'Periode', 'Status Ditutup_Oleh Ditutup_Pada Catatan', {}],
  Jurnal_Manual: ['FINANCE', 'JM_ID', 'No_JM Tanggal Keterangan Total_Nilai:n Balik:b No_Jurnal Departemen Status Alasan_Tolak Catatan Lampiran:j', { jejak: 1 }],
  Jurnal_Manual_D: ['FINANCE', 'Detail_ID', 'JM_ID Kode_Akun Debit:n Kredit:n Keterangan Cost_Center_ID Project_ID Hapus', {}],
  Pajak: ['FINANCE', 'Pajak_ID', 'Masa Jenis Arah Ref_Tipe Ref_ID Ref_No Lawan_ID No_Faktur Tgl_Faktur DPP:n Nilai:n Kompensasi:n NTPN Tgl_Setor Rekening Status Catatan', { jejak: 1 }],
  Budget_Mutasi: ['FINANCE', 'Mutasi_ID', 'Tanggal Tahun Dari_CC Ke_CC Nilai:n Alasan Dibuat_Oleh Dibuat_Pada', {}],
  Budget: ['FINANCE', 'Budget_ID', 'Tahun Cost_Center_ID Nilai:n Catatan Status', { jejak: 1 }],
  AP_Invoice: ['FINANCE', 'AP_ID', 'No_AP No_Invoice_Vendor Tanggal Jatuh_Tempo Vendor_ID PO_ID Subtotal:n Pajak:n Total_Nilai:n Dibayar:n Status_Match Selisih_Nilai:n Status Alasan_Tolak Departemen Catatan Lampiran:j', { jejak: 1 }],
  AP_Invoice_D: ['FINANCE', 'Detail_ID', 'AP_ID PO_D_ID Item_ID Qty:n Harga:n Jumlah:n Hapus', {}],
  AP_Payment: ['FINANCE', 'Bayar_ID', 'No_Bayar Tanggal AP_ID Nilai:n Metode Rekening Bukti:j Dibuat_Oleh Dibuat_Pada', {}],
  AR_Invoice: ['FINANCE', 'AR_ID', 'No_AR Tanggal Jatuh_Tempo Customer_ID SO_ID DO_ID Subtotal:n Pajak:n Total_Nilai:n Mata_Uang Kurs:n Diterima:n Status Catatan', { jejak: 1 }],
  AR_Invoice_D: ['FINANCE', 'Detail_ID', 'AR_ID Item_ID Qty:n Satuan Harga:n Jumlah:n', {}],
  AR_Receipt: ['FINANCE', 'Terima_ID', 'No_Terima Tanggal AR_ID Nilai:n Metode Rekening Bukti:j Dibuat_Oleh Dibuat_Pada', {}],
  Kas_Bank: ['FINANCE', 'Kas_ID', 'Tanggal Jenis Akun Kategori Keterangan Ref_Tipe Ref_No Nilai:n Dibuat_Oleh Dibuat_Pada Kode_Akun Cost_Center_ID Project_ID', {}],
  /* DB_HR_GA — data pribadi & gaji hanya bisa dibaca lewat fitur sdm/payroll */
  Karyawan_Detail: ['HR_GA', 'Employee_ID', 'Status_Kerja Tgl_Masuk Tgl_Keluar Akhir_Kontrak Jenis_Kelamin Tgl_Lahir Alamat Kontak_Darurat NIK_KTP NPWP Status_PTKP No_BPJS_TK No_BPJS_Kes Ikut_TK:b Ikut_JP:b Ikut_Kes:b Bank No_Rekening Atas_Nama Gaji_Pokok:n Tunj_Tetap:n Tunj_Harian:n Shift_ID Jatah_Cuti:n Tahun_Awal Bruto_Awal:n Iuran_Awal:n PPh_Awal:n Dokumen:j Catatan', { jejak: 1 }],
  Shift: ['HR_GA', 'Shift_ID', 'Kode Nama Jam_Masuk Jam_Keluar Istirahat:n Toleransi:n Hari_Kerja Status', { jejak: 1 }],
  Jadwal_Shift: ['HR_GA', 'Jadwal_ID', 'Minggu Employee_ID Shift_ID', {}],
  Libur: ['HR_GA', 'Tanggal', 'Nama Jenis Hapus', {}],
  Absensi: ['HR_GA', 'Absen_ID', 'Tanggal Employee_ID Shift_ID Jam_Masuk Jam_Keluar Menit_Kerja:n Terlambat:n Pulang_Cepat:n Menit_Lembur:n Lembur_Setuju:n Status_Lembur Status Sumber Catatan', {}],
  Absensi_Rekap: ['HR_GA', 'Rekap_ID', 'Periode Employee_ID Hari_Kerja:n Hadir:n Sakit:n Izin:n Cuti:n Alpa:n Telat_Kali:n Telat_Menit:n Lembur_Menit:n', {}],
  Cuti: ['HR_GA', 'Cuti_ID', 'No_Cuti Tanggal Employee_ID Jenis Tgl_Mulai Tgl_Selesai Jumlah_Hari:n Alasan Lampiran:j Departemen Status Alasan_Tolak Catatan', { jejak: 1 }],
  Payroll_H: ['HR_GA', 'Payroll_ID', 'No_Payroll Periode Tanggal Dari Sampai Karyawan:n Total_Bruto:n Total_Potongan:n Total_PPh:n Total_BPJS:n Total_BPJS_Persh:n Total_Nilai:n Rekening Dibayar_Pada Departemen Status Alasan_Tolak Catatan', { jejak: 1 }],
  Payroll_D: ['HR_GA', 'Slip_ID', 'Payroll_ID No_Slip Periode Tanggal Employee_ID NIK Nama Departemen Jabatan PTKP Hari_Kerja:n Hadir:n Sakit:n Cuti:n Izin:n Alpa:n Telat_Menit:n Lembur_Menit:n Gaji_Pokok:n Tunj_Tetap:n Tunj_Harian:n Upah_Lembur:n Bonus:n Pot_Absen:n Bruto:n JHT:n JP:n Kesehatan:n PPh21:n Pot_Lain:n Total_Potongan:n Neto:n BPJS_Persh:n Bruto_Pajak:n Tarif:n Status Galat Catatan Hapus', {}],
  KPI: ['HR_GA', 'KPI_ID', 'Periode Employee_ID Departemen Penilai_ID Rincian:j Nilai:n Predikat Status Catatan', { jejak: 1 }],
  Training: ['HR_GA', 'Training_ID', 'Nama_Training Jenis Penyelenggara Tgl_Mulai Tgl_Selesai Biaya:n Peserta:j Lampiran:j Status Catatan', { jejak: 1 }],
  Aset: ['HR_GA', 'Aset_ID', 'Kode_Aset Nama_Aset Kategori Lokasi Departemen PIC_ID Mesin_ID Tgl_Perolehan Nilai_Perolehan:n Nilai_Sisa:n Umur_Bulan:n Akumulasi:n Susut_Terakhir Perolehan Kondisi Foto:j Tgl_Lepas Nilai_Lepas:n Status Catatan', { jejak: 1 }],
  Maintenance: ['HR_GA', 'MTN_ID', 'No_MTN Tanggal Jenis Aset_ID Mesin_ID Lokasi Judul Deskripsi Prioritas Pelapor_ID Teknisi Tgl_Jadwal Mulai_Pada Selesai_Pada Tindakan Biaya:n Foto:j Interval_Hari:n Status Catatan Kunci_Klien', { jejak: 1 }],
  ATK_Request: ['HR_GA', 'ATK_ID', 'No_ATK Tanggal Departemen Cost_Center_ID Total_Nilai:n Diserahkan_Oleh Diserahkan_Pada Status Alasan_Tolak Catatan', { jejak: 1 }],
  ATK_Detail: ['HR_GA', 'Detail_ID', 'ATK_ID Item_ID Qty:n Satuan Harga:n Jumlah:n Qty_Beri:n Hapus', {}],
  Legalitas: ['HR_GA', 'Legal_ID', 'Jenis Nama Nomor Instansi Tgl_Terbit Tgl_Berakhir Ingatkan_Hari:n PIC_ID Dokumen:j Catatan Status', { jejak: 1 }],
  /* DB_SYSTEM */
  Users: ['SYSTEM', 'User_ID', 'Username Email Telepon Nama_Lengkap Password_Hash Salt Role_ID Departemen Employee_ID Status Login_Terakhir Gagal_Login:n Kunci_Sampai Harus_Ganti_Sandi:b Sesi_Rev:n Google_ID', { jejak: 1 }],
  Roles: ['SYSTEM', 'Role_ID', 'Nama_Role Mode Dasbor Keterangan Status', { jejak: 1 }],
  Akses_Matrix: ['SYSTEM', 'Akses_ID', 'Role_ID Fitur Hak Lingkup', {}],
  Approval_Rules: ['SYSTEM', 'Rule_ID', 'Jenis_Dokumen Kondisi_Field Operator Nilai_Batas:n Urutan_1 Urutan_2 Urutan_3 Urut:n Aktif:b', { jejak: 1 }],
  Approval_Log: ['SYSTEM', 'Approval_ID', 'Jenis_Dokumen Ref_ID Ref_No Putaran:n Langkah:n Total_Langkah:n Role_ID Departemen Status User_ID Nama_User Waktu Catatan Pengaju_ID Pihak Nilai:n Catatan_Pengaju Dibuat_Pada', {}],
  Audit_Log: ['SYSTEM', 'Log_ID', 'Waktu User_ID Nama_User Aksi Modul Ref_No Data_Sebelum Data_Sesudah IP_Hash', { log: 1, diam: 1 }],
  Error_Log: ['SYSTEM', 'Err_ID', 'Waktu Tingkat Modul Pesan User_ID Ms:n', { log: 1, diam: 1 }],
  Notif_InApp: ['SYSTEM', 'Notif_ID', 'User_ID Judul Isi Tautan Jenis Dibaca:b Dibuat_Pada', { diam: 1 }],
  Notif_Queue: ['SYSTEM', 'Antrian_ID', 'Kanal Tujuan Nama_Penerima Subjek Pesan Event Ref_ID Blast_ID Lampiran_ID Status Percobaan:n Respon Dibuat_Pada Dikirim_Pada', { diam: 1 }],
  Blast_WA: ['SYSTEM', 'Blast_ID', 'Judul Pesan Sasaran Total:n Terkirim:n Gagal:n Ukuran_Batch:n Jeda_Detik Status Dibuat_Oleh Tanggal Selesai_Pada', { diam: 1 }],
  CRM_Kontak: ['SYSTEM', 'Kontak_ID', 'Nama Perusahaan Email No_WA Segmen Sumber Ref_ID Tag Status_WA Cek_WA_Pada Opt_Out:b Catatan Jumlah_Pesan:n Terakhir_Dihubungi', { jejak: 1 }],
  CRM_Interaksi: ['SYSTEM', 'Interaksi_ID', 'Kontak_ID Kanal Arah Ringkasan Ref_ID Oleh Tanggal', { diam: 1 }],
  Berkas: ['SYSTEM', 'Berkas_ID', 'File_ID Nama Mime Ukuran:n Fitur Diunggah_Oleh Dibuat_Pada', { diam: 1 }],
  Counter_Dokumen: ['SYSTEM', 'Kunci', 'Urut:n Diubah_Pada', { diam: 1 }],
  Config: ['SYSTEM', 'Kunci', 'Nilai Keterangan', {}]
};

/* ---------- Departemen ---------- */
var DEPT = {
  SALES: 'Sales Marketing', SENG: 'Sales Engineering', PPIC: 'PMO & PPIC', PROD: 'Production Engineering', SCM: 'Supply Chain',
  QC: 'QA & QC', FIN: 'Finance & Accounting', HR: 'Human Resources', GA: 'General Affairs', DIR: 'Direksi', IT: 'Teknologi Informasi'
};

/* ---------- Fitur: [kode, nama, kelompok, departemen pemilik, departemen yang boleh melihat, hak awal per role]
 * Hak awal berurutan: SUPERADMIN, DIREKSI, MANAGER, STAFF, OPERATOR (PRD 3.2). L=Lihat T=Tambah U=Ubah H=Hapus A=Approve */
var FITUR = [
  ['item', 'Item & Material', 'Master Data', ['SCM', 'PPIC', 'PROD', 'SENG'], '*', ['LTUH', 'L', 'L', 'L', '']],
  ['bom', 'Bill of Materials & Routing', 'Master Data', ['PROD', 'SENG'], ['PPIC', 'SCM', 'QC', 'FIN'], ['LTUH', 'L', 'LTUA', 'LTU', 'L']],
  ['vendor', 'Vendor', 'Master Data', ['SCM', 'FIN'], ['PPIC', 'QC', 'GA'], ['LTUH', 'L', 'L', 'L', '']],
  ['customer', 'Customer', 'Master Data', ['SALES', 'FIN'], ['SENG', 'PPIC', 'QC', 'SCM'], ['LTUH', 'L', 'L', 'L', '']],
  ['karyawan', 'Karyawan', 'Master Data', ['HR', 'PROD'], ['FIN', 'GA'], ['LTUH', 'L', 'L', 'L', '']],
  ['mesin', 'Mesin & Work Center', 'Master Data', ['PROD', 'PPIC'], ['QC', 'GA'], ['LTUH', 'L', 'L', 'L', '']],
  ['gudang', 'Gudang', 'Master Data', ['SCM'], ['PPIC', 'PROD', 'QC'], ['LTUH', 'L', 'L', 'L', '']],
  ['cost_center', 'Cost Center', 'Master Data', ['FIN'], '*', ['LTUH', 'L', 'L', 'L', '']],
  ['standar_qc', 'Standar Mutu', 'Master Data', ['QC'], ['PROD', 'SENG', 'SCM'], ['LTUH', 'L', 'LTU', 'LTU', 'L']],
  ['lead', 'Leads & Pipeline', 'Penjualan', ['SALES'], ['SENG'], ['LTUH', 'L', 'LTU', 'LTU', '']],
  ['estimasi', 'Estimasi Biaya', 'Penjualan', ['SENG'], ['SALES', 'PPIC', 'FIN'], ['LTUH', 'L', 'LTUA', 'LTU', '']],
  ['quotation', 'Quotation', 'Penjualan', ['SALES'], ['SENG', 'FIN'], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['so', 'Sales Order', 'Penjualan', ['SALES'], ['SENG', 'PPIC', 'PROD', 'SCM', 'QC', 'FIN'], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['project', 'Project', 'Perencanaan', ['PPIC'], ['SALES', 'SENG', 'PROD', 'FIN', 'SCM'], ['LTUH', 'L', 'LTUA', 'LTU', '']],
  ['mps', 'Jadwal Induk (MPS)', 'Perencanaan', ['PPIC'], ['PROD', 'SCM', 'SALES'], ['LTUH', 'L', 'LTUA', 'LTU', '']],
  ['mrp', 'Kebutuhan Material (MRP)', 'Perencanaan', ['PPIC'], ['PROD', 'SCM'], ['LTUH', 'L', 'LTU', 'LTU', '']],
  ['wo', 'Work Order', 'Perencanaan', ['PPIC', 'PROD'], ['SCM', 'QC', 'SALES', 'FIN'], ['LTUH', 'L', 'LTUA', 'LTU', 'L']],
  ['pr', 'Purchase Requisition', 'Rantai Pasok', '*', '*', ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['po', 'Purchase Order', 'Rantai Pasok', ['SCM'], ['FIN', 'PPIC', 'QC'], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['grn', 'Penerimaan Barang (GRN)', 'Rantai Pasok', ['SCM'], ['QC', 'FIN', 'PPIC'], ['LTUH', 'L', 'LUA', 'LTU', 'LT']],
  ['stok', 'Stok & Gudang', 'Rantai Pasok', ['SCM'], ['PPIC', 'PROD', 'QC', 'FIN', 'SALES'], ['LTUH', 'L', 'LU', 'LTU', 'L']],
  ['do', 'Surat Jalan', 'Rantai Pasok', ['SCM'], ['SALES', 'QC', 'FIN', 'PPIC'], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['produksi', 'Laporan Produksi & Downtime', 'Produksi & Mutu', ['PROD'], ['PPIC', 'QC', 'FIN'], ['LTUH', 'L', 'LUA', 'LTU', 'LT']],
  ['qc', 'Inspeksi QC', 'Produksi & Mutu', ['QC'], ['SCM', 'PROD', 'SALES', 'PPIC'], ['LTUH', 'L', 'LUA', 'LTU', 'LT']],
  ['ncr', 'NCR', 'Produksi & Mutu', ['QC'], ['SCM', 'PROD', 'PPIC', 'SALES'], ['LTUH', 'L', 'LUA', 'LTU', 'LT']],
  ['capa', 'CAPA', 'Produksi & Mutu', ['QC'], ['PROD', 'SCM', 'PPIC', 'SENG'], ['LTUH', 'L', 'LTUA', 'LTU', '']],
  ['kalibrasi', 'Kalibrasi Alat Ukur', 'Produksi & Mutu', ['QC'], ['PROD', 'GA'], ['LTUH', 'L', 'LTU', 'LTU', 'L']],
  ['budget', 'Budget', 'Keuangan', ['FIN'], '*', ['LTUH', 'L', 'LUA', 'L', '']],
  ['ap', 'Hutang (AP)', 'Keuangan', ['FIN'], ['SCM'], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['ar', 'Piutang (AR)', 'Keuangan', ['FIN'], ['SALES'], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['kas', 'Kas & Bank', 'Keuangan', ['FIN'], [], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['gl', 'General Ledger & Laporan Keuangan', 'Keuangan', ['FIN'], [], ['LTUH', 'L', 'LA', 'LTU', '']],
  ['pajak', 'Pajak & BPJS', 'Keuangan', ['FIN'], [], ['LTUH', 'L', 'LU', 'LTU', '']],
  ['sdm', 'Data Kepegawaian & Gaji Pokok', 'SDM', ['HR'], [], ['LTUH', 'L', 'LTU', 'LTU', '']],
  ['absensi', 'Absensi & Shift', 'SDM', '*', '*', ['LTUH', 'L', 'LTUA', 'LT', 'LT']],
  ['cuti', 'Cuti & Izin', 'SDM', '*', '*', ['LTUH', 'L', 'LTUA', 'LT', 'LT']],
  ['payroll', 'Payroll', 'SDM', ['HR'], [], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['kpi', 'Penilaian Kinerja (KPI)', 'SDM', '*', '*', ['LTUH', 'L', 'LTU', 'L', 'L']],
  ['training', 'Training & Sertifikat', 'SDM', ['HR'], '*', ['LTUH', 'L', 'LTU', 'LTU', 'L']],
  ['aset', 'Aset Perusahaan', 'Umum (GA)', ['GA'], ['FIN', 'PROD', 'IT'], ['LTUH', 'L', 'LTU', 'LTU', '']],
  ['maintenance', 'Maintenance & Lapor Kerusakan', 'Umum (GA)', '*', '*', ['LTUH', 'L', 'LTU', 'LT', 'LT']],
  ['atk', 'Permintaan ATK', 'Umum (GA)', '*', '*', ['LTUH', 'L', 'LTUA', 'LT', '']],
  ['legalitas', 'Legalitas & Perizinan', 'Umum (GA)', ['GA'], ['FIN', 'HR'], ['LTUH', 'L', 'LTU', 'LTU', '']],
  ['laporan', 'Laporan & Analitik', 'Laporan & Kontak', '*', '*', ['L', 'L', 'L', 'L', '']],
  ['crm', 'Kontak CRM', 'Laporan & Kontak', ['SALES', 'SCM', 'HR'], [], ['LTUH', 'L', 'LTU', 'LTU', '']],
  ['blast', 'Broadcast WhatsApp', 'Laporan & Kontak', ['SALES', 'HR'], [], ['LTUH', '', 'LT', '', '']],
  ['eksekutif', 'Dashboard Eksekutif', 'Sistem', '*', '*', ['L', 'L', '', '', '']],
  ['pengaturan', 'Pengaturan Sistem', 'Sistem', '*', '*', ['LTUH', '', '', '', '']],
  ['audit', 'Audit Log', 'Sistem', '*', '*', ['L', '', '', '', '']]
];

var ROLE_AWAL = [
  ['SUPERADMIN', 'Super Admin / IT', 'KANTOR', 'SISTEM', 'Kelola pengguna, hak akses, master data, audit log', 'Semua'],
  ['DIREKSI', 'Direksi / C-Level', 'KANTOR', 'EKSEKUTIF', 'Dashboard eksekutif, hanya melihat', 'Semua'],
  ['MANAGER', 'Manager / Supervisor', 'KANTOR', 'DEPARTEMEN', 'Persetujuan berjenjang dan data departemennya', 'Departemen'],
  ['STAFF', 'Staff / Admin Departemen', 'KANTOR', 'STAF', 'Input dokumen harian departemennya', 'Departemen'],
  ['OPERATOR', 'Operator / Inspector QC', 'PABRIK', 'PABRIK', 'Tampilan sederhana untuk lantai pabrik', 'Departemen']
];

/* ---------- Jenis dokumen (dipakai penomoran, approval, verifikasi QR) ---------- */
var DOK = {
  QUO: { nama: 'Quotation', h: 'Quotation_H', d: 'Quotation_D', fk: 'Quotation_ID', no: 'No_Quotation', fitur: 'quotation', pihak: 'Customer_ID', setuju: 'Disetujui' },
  SO: { nama: 'Sales Order', h: 'Sales_Order_H', d: 'Sales_Order_D', fk: 'SO_ID', no: 'No_SO', fitur: 'so', pihak: 'Customer_ID', setuju: 'Disetujui' },
  BOM: { nama: 'Bill of Materials', h: 'BOM_Header', d: 'BOM_Detail', fk: 'BOM_ID', no: 'No_BOM', fitur: 'bom', pihak: 'Item_Produk_ID', setuju: 'Aktif' },
  WO: { nama: 'Work Order', h: 'Work_Order_H', d: 'Work_Order_D', fk: 'WO_ID', no: 'No_WO', fitur: 'wo', pihak: 'Item_Produk_ID', setuju: 'Dijadwalkan' },
  PR: { nama: 'Purchase Requisition', h: 'PR_H', d: 'PR_D', fk: 'PR_ID', no: 'No_PR', fitur: 'pr', pihak: 'Departemen', setuju: 'Disetujui' },
  PO: { nama: 'Purchase Order', h: 'PO_H', d: 'PO_D', fk: 'PO_ID', no: 'No_PO', fitur: 'po', pihak: 'Vendor_ID', setuju: 'Disetujui' },
  GRN: { nama: 'Penerimaan Barang', h: 'GRN_H', d: 'GRN_D', fk: 'GRN_ID', no: 'No_GRN', fitur: 'grn', pihak: 'Vendor_ID' },
  DO: { nama: 'Surat Jalan', h: 'Delivery_Order_H', d: 'Delivery_Order_D', fk: 'DO_ID', no: 'No_DO', fitur: 'do', pihak: 'Customer_ID' },
  QC: { nama: 'Sertifikat Mutu', h: 'QC_Inspection', d: 'QC_Detail', fk: 'QC_ID', no: 'No_QC', fitur: 'qc', pihak: 'Item_ID' },
  NCR: { nama: 'NCR', h: 'NCR', no: 'No_NCR', fitur: 'ncr', pihak: 'Item_ID', setuju: 'Disetujui' },
  AP: { nama: 'Invoice Vendor', h: 'AP_Invoice', d: 'AP_Invoice_D', fk: 'AP_ID', no: 'No_AP', fitur: 'ap', pihak: 'Vendor_ID', setuju: 'Siap Dibayar' },
  AR: { nama: 'Invoice', h: 'AR_Invoice', d: 'AR_Invoice_D', fk: 'AR_ID', no: 'No_AR', fitur: 'ar', pihak: 'Customer_ID' },
  CAPA: { nama: 'CAPA', h: 'CAPA', d: 'CAPA_Tindakan', fk: 'CAPA_ID', no: 'No_CAPA', fitur: 'capa', pihak: 'Judul', setuju: 'Berjalan' },
  JM: { nama: 'Jurnal Manual', h: 'Jurnal_Manual', d: 'Jurnal_Manual_D', fk: 'JM_ID', no: 'No_JM', fitur: 'gl', pihak: 'Keterangan', setuju: 'Diposting' },
  CUTI: { nama: 'Pengajuan Cuti', h: 'Cuti', no: 'No_Cuti', fitur: 'cuti', pihak: 'Employee_ID', setuju: 'Disetujui' },
  PAY: { nama: 'Payroll', h: 'Payroll_H', no: 'No_Payroll', fitur: 'payroll', pihak: 'Periode', setuju: 'Disetujui' },
  ATK: { nama: 'Permintaan ATK', h: 'ATK_Request', d: 'ATK_Detail', fk: 'ATK_ID', no: 'No_ATK', fitur: 'atk', pihak: 'Departemen', setuju: 'Disetujui' },
  SLIP: { nama: 'Slip Gaji', h: 'Payroll_D', no: 'No_Slip', fitur: 'payroll', pihak: 'Employee_ID' }
};

/* Aturan approval awal: [jenis, operator, batas, langkah1, langkah2, langkah3]. Format langkah: ROLE@DEPARTEMEN (PENGAJU = departemen pengaju) */
var ATURAN_AWAL = [
  ['PR', '>', 50000000, 'MANAGER@PENGAJU', 'MANAGER@FIN', 'DIREKSI@*'],
  ['PR', '>=', 0, 'MANAGER@PENGAJU', '', ''],
  ['PO', '>', 100000000, 'MANAGER@SCM', 'MANAGER@FIN', 'DIREKSI@*'],
  ['PO', '>=', 0, 'MANAGER@SCM', '', ''],
  ['SO', '>', 500000000, 'MANAGER@SALES', 'MANAGER@FIN', ''],
  ['SO', '>=', 0, 'MANAGER@SALES', '', ''],
  ['QUO', '>=', 0, 'MANAGER@SALES', '', ''],
  ['BOM', '>=', 0, 'MANAGER@PROD', '', ''],
  ['NCR', '>=', 0, 'MANAGER@QC', '', ''],
  ['AP', '>', 100000000, 'MANAGER@FIN', 'DIREKSI@*', ''],
  ['AP', '>=', 0, 'MANAGER@FIN', '', ''],
  ['CAPA', '>=', 0, 'MANAGER@QC', '', ''],
  ['JM', '>=', 0, 'MANAGER@FIN', '', ''],
  ['CUTI', '>=', 0, 'MANAGER@PENGAJU', '', ''],
  ['PAY', '>=', 0, 'MANAGER@HR', 'DIREKSI@*', ''],
  ['ATK', '>=', 0, 'MANAGER@PENGAJU', '', '']
];

/* Tarif efektif bulanan (Lampiran PP 58/2023). Bisa diubah di Pengaturan bila peraturannya berganti. */
var TER_AWAL = 'A|5400000:0,5650000:0.25,5950000:0.5,6300000:0.75,6750000:1,7500000:1.25,8550000:1.5,9650000:1.75,10050000:2,10350000:2.25,10700000:2.5,11050000:3,11600000:3.5,12500000:4,13750000:5,15100000:6,16950000:7,19750000:8,24150000:9,26450000:10,28000000:11,30050000:12,32400000:13,35400000:14,39100000:15,43850000:16,47800000:17,51400000:18,56300000:19,62200000:20,68600000:21,77500000:22,89000000:23,103000000:24,125000000:25,157000000:26,206000000:27,337000000:28,454000000:29,550000000:30,695000000:31,910000000:32,1400000000:33,0:34\n' +
  'B|6200000:0,6500000:0.25,6850000:0.5,7300000:0.75,9200000:1,10750000:1.5,11250000:2,11600000:2.5,12600000:3,13600000:4,14950000:5,16400000:6,18450000:7,21850000:8,26000000:9,27700000:10,29350000:11,31450000:12,33950000:13,37100000:14,41100000:15,45800000:16,49500000:17,53800000:18,58500000:19,64000000:20,71000000:21,80000000:22,93000000:23,109000000:24,129000000:25,163000000:26,211000000:27,374000000:28,459000000:29,555000000:30,704000000:31,957000000:32,1405000000:33,0:34\n' +
  'C|6600000:0,6950000:0.25,7350000:0.5,7800000:0.75,8850000:1,9800000:1.25,10950000:1.5,11200000:1.75,12050000:2,12950000:3,14150000:4,15550000:5,17050000:6,19500000:7,22700000:8,26600000:9,28100000:10,30100000:11,32600000:12,35400000:13,38900000:14,43000000:15,47400000:16,51200000:17,55800000:18,60400000:19,66700000:20,74500000:21,83200000:22,95600000:23,110000000:24,134000000:25,169000000:26,221000000:27,390000000:28,463000000:29,561000000:30,709000000:31,965000000:32,1419000000:33,0:34';

/* ---------- Bagan akun awal: [kode, nama, tipe, kelompok]. Akun kas & bank dibuat dari daftar AKUN_KAS. */
var AKUN_AWAL = [
  ['1-1190', 'Kas & Bank Lainnya', 'ASET', 'Aset Lancar'], ['1-1199', 'Kas Dalam Perjalanan', 'ASET', 'Aset Lancar'], ['1-1210', 'Piutang Usaha', 'ASET', 'Aset Lancar'], ['1-1230', 'Piutang Karyawan', 'ASET', 'Aset Lancar'],
  ['1-1310', 'Persediaan Bahan Baku', 'ASET', 'Aset Lancar'], ['1-1320', 'Persediaan Setengah Jadi', 'ASET', 'Aset Lancar'], ['1-1330', 'Persediaan Barang Jadi', 'ASET', 'Aset Lancar'], ['1-1340', 'Persediaan Bahan Penunjang & ATK', 'ASET', 'Aset Lancar'], ['1-1350', 'Barang Dalam Proses', 'ASET', 'Aset Lancar'],
  ['1-1410', 'PPN Masukan', 'ASET', 'Aset Lancar'], ['1-1510', 'Uang Muka & Biaya Dibayar di Muka', 'ASET', 'Aset Lancar'], ['1-2110', 'Aset Tetap', 'ASET', 'Aset Tetap'], ['1-2190', 'Akumulasi Penyusutan', 'ASET', 'Aset Tetap'],
  ['2-1110', 'Hutang Usaha', 'KEWAJIBAN', 'Kewajiban Lancar'], ['2-1120', 'Barang Diterima Belum Ditagih', 'KEWAJIBAN', 'Kewajiban Lancar'], ['2-1190', 'Hutang Lain-lain', 'KEWAJIBAN', 'Kewajiban Lancar'], ['2-1210', 'PPN Keluaran', 'KEWAJIBAN', 'Kewajiban Lancar'], ['2-1220', 'Hutang PPh 21', 'KEWAJIBAN', 'Kewajiban Lancar'], ['2-1230', 'Hutang BPJS', 'KEWAJIBAN', 'Kewajiban Lancar'], ['2-1310', 'Hutang Gaji', 'KEWAJIBAN', 'Kewajiban Lancar'], ['2-2110', 'Pinjaman Jangka Panjang', 'KEWAJIBAN', 'Kewajiban Jangka Panjang'],
  ['3-1110', 'Modal Disetor', 'EKUITAS', 'Ekuitas'], ['3-1210', 'Laba Ditahan', 'EKUITAS', 'Ekuitas'], ['3-1900', 'Ekuitas Saldo Awal', 'EKUITAS', 'Ekuitas'],
  ['4-1110', 'Penjualan', 'PENDAPATAN', 'Pendapatan'], ['4-1190', 'Pendapatan Jasa & Lainnya', 'PENDAPATAN', 'Pendapatan'],
  ['5-1110', 'Harga Pokok Penjualan', 'HPP', 'Harga Pokok Penjualan'], ['5-1210', 'Kerugian Barang Reject', 'HPP', 'Harga Pokok Penjualan'], ['5-1310', 'Selisih Harga & Biaya Produksi', 'HPP', 'Harga Pokok Penjualan'], ['5-1410', 'Biaya Konversi Dibebankan ke Produksi', 'HPP', 'Harga Pokok Penjualan'], ['5-1420', 'Upah Produksi', 'HPP', 'Harga Pokok Penjualan'], ['5-1430', 'Overhead Pabrik', 'HPP', 'Harga Pokok Penjualan'],
  ['6-1110', 'Beban Gaji & Tunjangan', 'BEBAN', 'Beban Operasional'], ['6-1120', 'Beban BPJS Perusahaan', 'BEBAN', 'Beban Operasional'], ['6-1130', 'Beban Training', 'BEBAN', 'Beban Operasional'], ['6-1210', 'Beban Listrik, Air & Telepon', 'BEBAN', 'Beban Operasional'], ['6-1220', 'Beban Sewa', 'BEBAN', 'Beban Operasional'], ['6-1230', 'Beban Perlengkapan Kantor', 'BEBAN', 'Beban Operasional'], ['6-1240', 'Beban Transportasi & Pengiriman', 'BEBAN', 'Beban Operasional'], ['6-1250', 'Beban Pemeliharaan', 'BEBAN', 'Beban Operasional'], ['6-1260', 'Beban Perizinan & Legal', 'BEBAN', 'Beban Operasional'], ['6-1310', 'Beban Penyusutan', 'BEBAN', 'Beban Operasional'], ['6-1410', 'Beban Pajak & Denda', 'BEBAN', 'Beban Operasional'], ['6-1900', 'Beban Operasional Lain', 'BEBAN', 'Beban Operasional'],
  ['7-1110', 'Pendapatan Bunga', 'PENDAPATAN_LAIN', 'Pendapatan & Beban Lain'], ['7-1190', 'Pendapatan Lain-lain', 'PENDAPATAN_LAIN', 'Pendapatan & Beban Lain'],
  ['8-1110', 'Beban Bunga & Administrasi Bank', 'BEBAN_LAIN', 'Pendapatan & Beban Lain'], ['8-1210', 'Selisih Persediaan', 'BEBAN_LAIN', 'Pendapatan & Beban Lain'], ['8-1220', 'Laba/Rugi Pelepasan Aset', 'BEBAN_LAIN', 'Pendapatan & Beban Lain'], ['8-1290', 'Selisih Pembulatan', 'BEBAN_LAIN', 'Pendapatan & Beban Lain'], ['8-1900', 'Beban Lain-lain', 'BEBAN_LAIN', 'Pendapatan & Beban Lain']
];
/* Kategori transaksi kas manual → akun lawan bawaan (bisa diganti saat mencatat) */
var KATEGORI_KAS = [['Listrik & Air', '6-1210'], ['Transportasi', '6-1240'], ['Sewa', '6-1220'], ['Pemeliharaan', '6-1250'], ['Perlengkapan Kantor', '6-1230'], ['Perizinan', '6-1260'], ['Training', '6-1130'], ['Pajak', '6-1410'], ['Biaya Project', '5-1430'], ['Gaji', '2-1310'], ['Pinjaman Karyawan', '1-1230'], ['Setoran Modal', '3-1110'], ['Saldo Awal', '3-1900'], ['Bunga Bank', '7-1110'], ['Biaya Admin', '8-1110'], ['Transfer Antarakun', '1-1199'], ['Lainnya', '']];
/* Hari libur nasional & cuti bersama 2027 (SKB 3 Menteri No. 1205, 3, 2 Tahun 2026). 1 = cuti bersama. HR bisa mengubahnya. */
var LIBUR_AWAL = [
  ['2026-12-25', 'Hari Raya Natal'], ['2027-01-01', 'Tahun Baru 2027'], ['2027-01-05', 'Isra Mikraj 1448 H'], ['2027-02-05', 'Cuti bersama Imlek', 1], ['2027-02-06', 'Tahun Baru Imlek 2578'], ['2027-03-08', 'Hari Suci Nyepi'], ['2027-03-09', 'Cuti bersama Idulfitri', 1], ['2027-03-10', 'Idulfitri 1448 H'], ['2027-03-11', 'Idulfitri 1448 H'], ['2027-03-12', 'Cuti bersama Idulfitri', 1], ['2027-03-15', 'Cuti bersama Idulfitri', 1], ['2027-03-25', 'Cuti bersama Wafat Yesus Kristus', 1], ['2027-03-26', 'Wafat Yesus Kristus'], ['2027-03-28', 'Kebangkitan Yesus Kristus'],
  ['2027-05-01', 'Hari Buruh Internasional'], ['2027-05-06', 'Kenaikan Yesus Kristus'], ['2027-05-17', 'Iduladha 1448 H'], ['2027-05-18', 'Cuti bersama Iduladha', 1], ['2027-05-19', 'Cuti bersama Waisak', 1], ['2027-05-20', 'Hari Raya Waisak 2571 BE'], ['2027-06-01', 'Hari Lahir Pancasila'], ['2027-06-06', 'Tahun Baru Islam 1449 H'], ['2027-08-15', 'Maulid Nabi Muhammad SAW'], ['2027-08-17', 'Hari Kemerdekaan RI'], ['2027-12-24', 'Cuti bersama Natal', 1], ['2027-12-25', 'Hari Raya Natal'], ['2027-12-26', 'Isra Mikraj 1449 H']
];

var CONFIG_AWAL = [
  ['NAMA_PERUSAHAAN', 'PT Contoh Manufaktur Indonesia', 'Nama di kop dokumen'],
  ['ALAMAT', 'Kawasan Industri, Jawa Barat', 'Alamat di kop dokumen'],
  ['TELEPON', '', 'Telepon di kop dokumen'],
  ['EMAIL', '', 'Email perusahaan'],
  ['NPWP', '', 'NPWP perusahaan'],
  ['APP_URL', '', 'Alamat aplikasi (dipakai di tautan notifikasi)'],
  ['PPN_PERSEN', '11', 'PPN (%)'],
  ['TARIF_TENAGA_JAM', '45000', 'Tarif tenaga kerja bawaan per jam (Rp)'],
  ['TERMIN_HARI', '30', 'Jatuh tempo bawaan (hari)'],
  ['BATAS_ALERT_BUDGET', '90', 'Peringatan saat biaya aktual melewati … % budget proyek'],
  ['SHIFT', '1|07:00|15:00\n2|15:00|23:00\n3|23:00|07:00', 'Shift: nomor|mulai|selesai'],
  ['DAFTAR_SATUAN', 'PCS, SET, UNIT, KG, METER, LEMBAR, BATANG, LITER, DUS, ROLL', 'Daftar satuan'],
  ['KODE_DEFECT', 'SRF|Permukaan Cacat\nDIM|Dimensi Keluar Toleransi\nGOR|Gores / Penyok\nMAT|Cacat Material\nWLD|Las Tidak Sempurna\nLAI|Lainnya', 'Kode defect: kode|nama'],
  ['ALASAN_DOWNTIME', 'RUSAK|Mesin Rusak|build\nMATERIAL|Material Habis|inventory_2\nSETUP|Ganti Setup|swap_horiz\nLISTRIK|Listrik|bolt\nQC|Menunggu QC|verified\nLAIN|Lainnya|more_horiz', 'Alasan downtime: kode|nama|ikon'],
  ['AKUN_KAS', 'Bank Operasional, Bank Valas, Kas Kecil', 'Daftar akun kas & bank'],
  ['ABSEN_LOKASI', '', 'Titik absen: lintang,bujur,radius meter (kosong = lokasi tidak diperiksa)'],
  ['ABSEN_MULAI', '', 'Tanggal mulai memakai absensi (sebelum tanggal ini dianggap hadir)'],
  ['LEMBUR_BULAT', '30', 'Lembur dihitung per … menit'],
  ['JENIS_CUTI', 'TAHUNAN|Cuti Tahunan|YA|YA\nSAKIT|Sakit|TIDAK|YA\nIZIN|Izin Keperluan Penting|TIDAK|YA\nMELAHIRKAN|Cuti Melahirkan|TIDAK|YA\nTANPA|Izin Tanpa Upah|TIDAK|TIDAK', 'Jenis cuti: kode|nama|potong jatah|dibayar'],
  ['JATAH_CUTI', '12', 'Jatah cuti tahunan bawaan (hari)'],
  ['CUTI_BERSAMA_POTONG', 'YA', 'YA = cuti bersama mengurangi jatah cuti tahunan'],
  ['PAYROLL_CUTOFF', '0', 'Tanggal tutup absensi payroll (0 = akhir bulan, mis. 20 = tanggal 21 s.d. 20)'],
  ['PAYROLL_PAKAI_ABSENSI', 'YA', 'YA = potong gaji untuk mangkir dan izin tanpa upah'],
  ['TARIF_BPJS', 'JHT|2|3.7|0\nJP|1|2|11086300\nJKK|0|0.89|0\nJKM|0|0.3|0\nKES|1|4|12000000', 'BPJS: program|% karyawan|% perusahaan|batas upah'],
  ['PPH21_METODE', 'TER', 'TER = dihitung otomatis · TIDAK = tidak dihitung'],
  ['PTKP', 'TK/0|54000000|A\nTK/1|58500000|A\nTK/2|63000000|B\nTK/3|67500000|B\nK/0|58500000|A\nK/1|63000000|B\nK/2|67500000|B\nK/3|72000000|C', 'PTKP setahun: status|nilai|kategori TER'],
  ['TARIF_PASAL17', '60000000|5\n250000000|15\n500000000|25\n5000000000|30\n0|35', 'Tarif PPh Pasal 17: sampai PKP|% (0 = selebihnya)'],
  ['TARIF_TER', TER_AWAL, 'Tarif efektif bulanan PPh 21: kategori|sampai bruto:% (0 = selebihnya)'],
  ['KPI_TEMPLAT', '*|Kehadiran|20|100|HADIR\n*|Kualitas kerja|30|100|\n*|Pencapaian target|35|100|\n*|Kerja sama & disiplin|15|100|', 'Indikator KPI: departemen|indikator|bobot %|target|HADIR = terisi otomatis'],
  ['KATEGORI_ASET', 'Mesin & Peralatan|96\nKendaraan|96\nBangunan|240\nKomputer & Elektronik|48\nPerabot Kantor|48\nLainnya|48', 'Kategori aset: nama|umur manfaat (bulan)'],
  ['NOTIF_WA_AKTIF', 'TIDAK', 'Saklar utama WhatsApp'],
  ['NOTIF_EMAIL_AKTIF', 'YA', 'Saklar utama email'],
  ['NOTIF_MATRIKS', '{}', 'Saklar & templat per kejadian (diatur lewat menu)'],
  ['KEEP_WARM', 'YA', 'Hangatkan cache setiap menit agar aplikasi cepat']
];

/* ===== Inti.gs ===== */
/* ============================================================================
 * Inti.gs — mesin server QIS ONE (pola gas-scale-turbo2)
 * Pintu masuk REST, cache berversi, mesin database, kunci tulis, token sesi,
 * pemeriksaan hak akses, audit, dan penomoran dokumen.
 * ========================================================================== */
var _DB = {};            // tabel yang sudah dimuat pada eksekusi ini
var _PEND = {};          // perubahan yang belum ditulis
var _LOGQ = {};          // baris log yang belum ditulis
var _JRN = {};           // jurnal otomatis yang terkumpul pada transaksi ini (lihat BukuBesar.gs)
var _SSM = {};           // spreadsheet terbuka
var _PROP = null;        // Script Properties (dibaca sekali)
var _PROP_UBAH = {};     // Script Properties yang berubah
var _NQ = 0;             // jumlah notifikasi baru masuk antrean
var _AKSI = null;        // registry aksi
var _KUNCI = false;      // sedang memegang kunci tulis

/* ---------- 1. Pintu masuk REST ---------- */
function doPost(e) {
  var t0 = Date.now(), req, res;
  try { req = JSON.parse(e.postData.contents); }
  catch (x) { return json_({ ok: false, error: { code: 'VALIDATION', message: 'Format permintaan tidak valid.' } }); }
  if (req.action === 'batch') {                                   // maks. 10 aksi BACA dalam satu eksekusi
    var calls = (req.payload && req.payload.calls) || [];
    res = { ok: true, data: calls.slice(0, 10).map(function (c) {
      var a = daftarAksi_()[c.action];
      if (a && a.tulis) return gagal_('VALIDATION', 'Batch hanya untuk aksi baca.');
      return jalankan_({ action: c.action, token: req.token, payload: c.payload || {} });
    }) };
  } else {
    var sesudah = req.payload && req.payload._sesudah;
    if (sesudah) delete req.payload._sesudah;
    res = jalankan_(req);
    if (res.ok && sesudah) res.sesudah = bacaSesudah_(sesudah, res, req.token);
  }
  res.ms = Date.now() - t0; res.v = APP_VERSION;
  if (_NQ > 0) res.nq = _NQ;
  if (res.ms > 8000) catatError_('Peringatan', req.action, 'Lambat: ' + res.ms + ' ms', '', res.ms);
  return json_(res);
}
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.w) return json_({ ok: true, data: hangatkan_(String(p.w)) });
  return json_({ ok: true, app: APP_NAMA, versi: APP_VERSION, siap: !!prop_('SS_SYSTEM') });
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function gagal_(code, message, fields) { return { ok: false, error: { code: code, message: message, fields: fields || null } }; }
function galat_(code, message, fields) { var e = new Error(message); e.code = code; e.fields = fields || null; return e; }

/* Setiap modul menyediakan fungsi aksiXxx_() → urutan berkas di Apps Script bebas. */
function daftarAksi_() {
  if (_AKSI) return _AKSI;
  _AKSI = {};
  [aksiAuth_, aksiApproval_, aksiMaster_, aksiPenjualan_, aksiPerencanaan_, aksiPasokan_, aksiProduksi_, aksiMutu_, aksiKeuangan_, aksiBukuBesar_, aksiProyek_, aksiKinerja_, aksiKepegawaian_, aksiGaji_, aksiUmum_, aksiDasbor_, aksiLaporan_, aksiNotifikasi_, aksiMigrasi_, aksiSistem_]
    .forEach(function (f) { var d = f(); Object.keys(d).forEach(function (k) { _AKSI[k] = d[k]; }); });
  return _AKSI;
}

/* Definisi aksi: { f:'fitur', h:'LTU' (salah satu cukup), tulis, publik, luar, cache, fn(ctx,p) }
 * luar = mengatur kunci sendiri (untuk kerja Drive/UrlFetch yang tidak boleh di dalam kunci). */
function jalankan_(req) {
  var nama = String(req.action || ''), a = daftarAksi_()[nama], p = req.payload || {}, ctx = { u: null, hak: {}, aksi: nama, dev: req.dev };
  if (!a) return gagal_('VALIDATION', 'Aksi tidak dikenal: ' + nama);
  try {
    var sesi = null;
    if (!a.publik) {
      sesi = bacaToken_(req.token);
      var u = sesi ? DB.get('Users', sesi.u) : null;
      if (!u || u.Status !== 'Aktif' || Number(u.Sesi_Rev || 0) !== Number(sesi.r || 0)) throw galat_('AUTH_REQUIRED', 'Sesi berakhir. Silakan masuk lagi.');
      ctx.u = u; ctx.hak = hakEfektif_(u); ctx.google = !!sesi.g;
      if (u.Harus_Ganti_Sandi && !ctx.google && nama.indexOf('auth.') !== 0) throw galat_('GANTI_SANDI', 'Ganti kata sandi Anda terlebih dahulu.');
      cekHak_(ctx, a);
    }
    var res, kunci = null;
    if (a.tulis) {
      res = a.luar ? { ok: true, data: a.fn(ctx, p) } : tulisIdempoten_(ctx, a, p);
    } else {
      if (a.cache !== false && !p._fresh) {
        kunci = 'r_' + versi_('data') + '_' + (ctx.u ? ctx.u.User_ID : 'publik') + '_' + nama + '_' + hashPendek_(JSON.stringify(p) + hariIni_());
        var hit = CacheX.get(kunci);
        if (hit) { hit.cached = true; return bubuhiToken_(hit, sesi); }
      }
      delete p._fresh;
      res = { ok: true, data: a.fn(ctx, p) };
      if (kunci) CacheX.put(kunci, res, 600);
    }
    return bubuhiToken_(res, sesi);
  } catch (err) {
    if (!err.code) { catatError_('Kritis', nama, String(err.message || err).slice(0, 400) + ' ' + String(err.stack || '').split('\n').slice(1, 3).join(' ').slice(0, 300), ctx.u ? ctx.u.User_ID : ''); }
    return gagal_(err.code || 'SERVER', err.code ? err.message : 'Terjadi kesalahan di server: ' + err.message, err.fields);
  }
}
function bubuhiToken_(res, sesi) {                                  // sesi bergeser: diperbarui bila sudah > 10 menit
  if (!sesi || Date.now() - sesi.i < 600000) return res;
  var r = Object.assign({}, res); r.tokenBaru = buatToken_(sesi.u, sesi.r, sesi.g); return r;
}
/* Tulis aman diulang: permintaan dengan _kunci sama dijalankan paling banyak sekali. */
function tulisIdempoten_(ctx, a, p) {
  var idem = p._kunci ? 'idem_' + String(p._kunci).slice(0, 60) : ''; delete p._kunci;
  return kunci_(function () {
    if (idem) { var lama = CacheX.get(idem); if (lama) { lama.ulang = true; return lama; } }
    if (!prop_('GL_MULAI')) mulaiGl_(ctx);                             // sekali saja: saldo awal buku besar dari data yang sudah ada
    var res = { ok: true, data: a.fn(ctx, p) };
    flush_();
    if (idem) CacheX.put(idem, res, 21600);
    return res;
  });
}
function bacaSesudah_(daftar, res, tokenAwal) {
  var token = res.tokenBaru || (res.data && res.data.token) || tokenAwal, semua = [];
  (daftar || []).forEach(function (c) { if (c[0] === '@beranda') semua = semua.concat((res.data && res.data.awal) || []); else semua.push(c); });   // login: data halaman pertama ikut dikirim
  return semua.slice(0, 8).map(function (c) {
    var a = daftarAksi_()[c[0]];
    if (!a || a.tulis) return gagal_('VALIDATION', '_sesudah hanya untuk aksi baca.');
    var r = Object.assign({}, jalankan_({ action: c[0], token: token, payload: JSON.parse(JSON.stringify(c[1] || {})) })); r.q = [c[0], c[1] || {}]; return r;
  });
}

/* ---------- 2. Script Properties (satu pintu) ---------- */
function prop_(k, def) {
  if (!_PROP) _PROP = PropertiesService.getScriptProperties().getProperties();
  var v = _PROP[k]; return v === undefined || v === null || v === '' ? (def === undefined ? '' : def) : v;
}
function setProp_(k, v) { if (!_PROP) prop_(k); _PROP[k] = String(v); _PROP_UBAH[k] = String(v); }
function hapusProp_(k) { PropertiesService.getScriptProperties().deleteProperty(k); if (_PROP) delete _PROP[k]; delete _PROP_UBAH[k]; }
function flushProp_() { if (Object.keys(_PROP_UBAH).length) { PropertiesService.getScriptProperties().setProperties(_PROP_UBAH); _PROP_UBAH = {}; } }

/* ---------- 3. Cache berversi ----------
 * Versi disimpan di Script Properties dan HANYA dinaikkan di dalam kunci tulis,
 * sehingga pembaca tidak mungkin menimpa kenaikan versi milik penulis. */
var CacheX = {
  SZ: 90000,
  c: function () { return CacheService.getScriptCache(); },
  get: function (key) {
    try {
      var c = this.c(), head = c.get(key); if (head == null) return null;
      if (head.indexOf('__chunks:') !== 0) return JSON.parse(head);
      var n = +head.slice(9), keys = []; for (var i = 0; i < n; i++) keys.push(key + '#' + i);
      var parts = c.getAll(keys), s = '';
      for (var j = 0; j < n; j++) { if (parts[keys[j]] == null) return null; s += parts[keys[j]]; }
      return JSON.parse(s);
    } catch (e) { return null; }
  },
  put: function (key, val, ttl) {
    try {
      var s = JSON.stringify(val), c = this.c();
      if (s.length <= this.SZ) { c.put(key, s, ttl); return true; }
      var n = Math.ceil(s.length / this.SZ); if (n > 40) return false;
      var m = {}; for (var i = 0; i < n; i++) m[key + '#' + i] = s.substr(i * this.SZ, this.SZ);
      c.putAll(m, ttl); c.put(key, '__chunks:' + n, ttl); return true;     // kepala ditulis terakhir
    } catch (e) { return false; }
  }
};
function versiSemua_() { try { return JSON.parse(prop_('VERS', '{}')); } catch (e) { return {}; } }
function versi_(lingkup) { return versiSemua_()[lingkup] || '0'; }
function naikkanVersi_(daftar) {
  var v = versiSemua_(), t = Date.now().toString(36) + Math.floor(Math.random() * 46656).toString(36);
  daftar.forEach(function (s) { v[s] = t; });
  setProp_('VERS', JSON.stringify(v));
}
function bersihkanCache() {                                          // jalankan setelah mengedit langsung di Sheets
  _PROP = null; _DB = {};
  naikkanVersi_(Object.keys(SKEMA).map(function (t) { return 'tab_' + t; }).concat(['data'])); flushProp_();
  return 'Cache dibersihkan.';
}
function hashPendek_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)).slice(0, 16); }

/* ---------- 4. Mesin database ---------- */
function skema_(t) {
  var s = SKEMA[t]; if (!s) throw new Error('Tabel ' + t + ' tidak dikenal.');
  if (!s.siap) {
    var tipe = {}, o = s[3] || {}, kol = (s[1] + ' ' + s[2] + (o.jejak ? ' Dibuat_Oleh Dibuat_Pada Diubah_Oleh Diubah_Pada' : '')).split(/\s+/).map(function (k) { var b = k.split(':'); if (b[1]) tipe[b[0]] = b[1]; return b[0]; });
    s.siap = { db: s[0], pk: s[1], kol: kol, tipe: tipe, jejak: !!o.jejak, log: !!o.log, diam: !!o.diam, celah: o.rapat ? 40 : 1 };
  }
  return s.siap;
}
function ss_(db) {
  if (!_SSM[db]) { var id = prop_('SS_' + db); if (!id) throw galat_('SETUP', 'Database belum disiapkan. Jalankan fungsi setupAplikasi di Apps Script.'); _SSM[db] = SpreadsheetApp.openById(id); }
  return _SSM[db];
}
function sheet_(t) { var sh = ss_(skema_(t).db).getSheetByName(t); if (!sh) throw galat_('SETUP', 'Tab "' + t + '" tidak ada. Jalankan ulang setupAplikasi.'); return sh; }
function masuk_(v, tipe) {                                           // nilai sel → nilai data
  if (tipe === 'n') return typeof v === 'number' ? v : (parseFloat(String(v).replace(',', '.')) || 0);
  if (tipe === 'b') return v === true || /^(true|ya|1)$/i.test(String(v));
  if (tipe === 'j') { if (v && typeof v === 'object') return v; try { return v ? JSON.parse(v) : []; } catch (e) { return []; } }
  if (v instanceof Date) { var tz = Session.getScriptTimeZone(), jam = Utilities.formatDate(v, tz, 'HH:mm:ss'); return v.getFullYear() < 1901 ? jam.slice(0, 5) : Utilities.formatDate(v, tz, jam === '00:00:00' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss'); }
  return v === null || v === undefined ? '' : String(v);
}
function keluar_(v, tipe) {                                          // nilai data → nilai sel (aman dari injeksi formula)
  if (v === null || v === undefined) return '';
  if (tipe === 'n') return Number(v) || 0;
  if (tipe === 'b') return v === true ? 'TRUE' : 'FALSE';
  if (tipe === 'j' || typeof v === 'object') v = JSON.stringify(v);
  v = String(v); if (v.length > 45000) v = v.slice(0, 45000);
  return /^[=+\-@']/.test(v) ? "'" + v : v;
}
function muat_(t) {
  if (_DB[t]) return _DB[t];
  var s = skema_(t); if (s.log) throw new Error('Tabel log ' + t + ' dibaca lewat ekor_().');
  var key = 't_' + t + '_' + versi_('tab_' + t), hit = CacheX.get(key), head, arr;
  if (hit) { head = hit.h; arr = hit.r; }
  else {
    var sh = sheet_(t), last = sh.getLastRow(), nc = Math.max(1, sh.getLastColumn()), semua = last > 0 ? sh.getRange(1, 1, last, nc).getValues() : [[]];
    head = semua[0].map(String);
    arr = semua.slice(1).map(function (r) { return r.map(function (v, j) { return v === '' ? '' : masuk_(v, s.tipe[head[j]]); }); });
    CacheX.put(key, { h: head, r: arr }, 21600);
  }
  var rows = arr.map(function (r) { return keObjek_(head, r, s); });
  return (_DB[t] = { head: head, rows: rows, n0: rows.length, idx: null, idxN: -1 });
}
function keObjek_(head, r, s) {
  var o = {}, kosong = true;
  for (var j = 0; j < head.length; j++) { if (!head[j]) continue; var v = r[j]; if (v !== '' && v !== undefined) kosong = false; o[head[j]] = v === '' || v === undefined ? masuk_('', s.tipe[head[j]]) : v; }
  if (kosong) o.__kosong = true;
  return o;
}
function indeks_(t) { var d = muat_(t), pk = skema_(t).pk; if (d.idxN !== d.rows.length) { d.idx = {}; d.rows.forEach(function (r, i) { if (!r.__kosong && r[pk] !== '') d.idx[r[pk]] = i; }); d.idxN = d.rows.length; } return d.idx; }
function pend_(t) { return (_PEND[t] = _PEND[t] || { tambah: [], ubah: {}, diam: true }); }
function wajibKunci_() { if (!_KUNCI) throw new Error('Penulisan data harus di dalam kunci.'); }
var DB = {
  all: function (t) { return muat_(t).rows.filter(function (r) { return !r.__kosong; }); },
  get: function (t, id) { if (!id) return null; var i = indeks_(t)[id]; return i === undefined ? null : muat_(t).rows[i]; },
  cari: function (t, f) { return DB.all(t).filter(f); },
  satu: function (t, f) { var r = muat_(t).rows; for (var i = 0; i < r.length; i++) if (!r[i].__kosong && f(r[i])) return r[i]; return null; },
  tambah: function (t, row, ctx) {
    wajibKunci_(); var d = muat_(t), s = skema_(t), o = {};
    s.kol.forEach(function (k) { o[k] = row[k] === undefined ? masuk_('', s.tipe[k]) : row[k]; });
    if (s.jejak) { o.Dibuat_Oleh = row.Dibuat_Oleh || (ctx && ctx.u ? ctx.u.User_ID : ''); o.Dibuat_Pada = kini_(); o.Diubah_Oleh = o.Dibuat_Oleh; o.Diubah_Pada = o.Dibuat_Pada; }
    if (!o[s.pk]) throw new Error('Kunci ' + s.pk + ' kosong.');
    if (indeks_(t)[o[s.pk]] !== undefined) throw galat_('KONFLIK', 'Data ' + o[s.pk] + ' sudah ada.');
    d.rows.push(o); d.idx[o[s.pk]] = d.rows.length - 1; d.idxN = d.rows.length;
    var p = pend_(t); p.tambah.push(o); if (!s.diam) p.diam = false;
    return o;
  },
  ubah: function (t, id, patch, ctx, diam) {
    wajibKunci_(); var d = muat_(t), s = skema_(t), i = indeks_(t)[id]; if (i === undefined) throw galat_('TIDAK_ADA', 'Data ' + id + ' tidak ditemukan.');
    var r = d.rows[i]; Object.keys(patch).forEach(function (k) { r[k] = patch[k]; });
    if (s.jejak && ctx) { r.Diubah_Oleh = ctx.u ? ctx.u.User_ID : ''; r.Diubah_Pada = kini_(); }
    var p = pend_(t); if (i < d.n0) p.ubah[i] = 1; if (!s.diam && !diam) p.diam = false;
    return r;
  },
  catat: function (t, row) { (_LOGQ[t] = _LOGQ[t] || []).push(row); }
};
function flush_() {
  tuangJurnal_();                                                      // semua jurnal transaksi ini ditulis bersama datanya
  var ubahTab = [], bumpData = false, tabel = Object.keys(_PEND), log = Object.keys(_LOGQ);
  try {
    tabel.forEach(function (t) {
      var p = _PEND[t], d = _DB[t], s = skema_(t), idx = Object.keys(p.ubah).map(Number).sort(function (a, b) { return a - b; });
      if (!idx.length && !p.tambah.length) return;
      ubahTab.push(t); if (!p.diam) bumpData = true;
      var sh = sheet_(t), baris = function (r) { return d.head.map(function (c) { return c ? keluar_(r[c], s.tipe[c]) : ''; }); }, i = 0;
      while (i < idx.length) {                                        // baris bersebelahan → satu setValues
        var a = idx[i], b = a; while (i + 1 < idx.length && idx[i + 1] - b <= s.celah) { i++; b = idx[i]; }
        sh.getRange(a + 2, 1, b - a + 1, d.head.length).setValues(d.rows.slice(a, b + 1).map(baris)); i++;
      }
      if (p.tambah.length) { tulisBawah_(sh, d.n0 + 2, d.head, p.tambah.map(baris)); d.n0 = d.rows.length; }
    });
    log.forEach(function (t) {
      var s = skema_(t), sh = sheet_(t), rows = _LOGQ[t]; if (!rows.length) return;
      ubahTab.push(t); if (!s.diam) bumpData = true;
      tulisBawah_(sh, Math.max(2, sh.getLastRow() + 1), s.kol, rows.map(function (r) { return s.kol.map(function (c) { return keluar_(r[c], s.tipe[c]); }); }));
    });
    if (ubahTab.length) SpreadsheetApp.flush();
  } finally {
    if (ubahTab.length) {
      naikkanVersi_(ubahTab.map(function (t) { return 'tab_' + t; }).concat(bumpData ? ['data'] : []));
      flushProp_();
    }
  }
  tabel.forEach(function (t) {                                        // tulis-tembus: tabel baru langsung ke cache
    if (ubahTab.indexOf(t) < 0) return; var d = _DB[t];
    CacheX.put('t_' + t + '_' + versi_('tab_' + t), { h: d.head, r: d.rows.map(function (r) { return d.head.map(function (c) { var v = r[c]; return v === undefined || r.__kosong ? '' : v; }); }) }, 21600);
  });
  _PEND = {}; _LOGQ = {}; flushProp_();
}
function tulisBawah_(sh, mulai, head, vals) {
  var perlu = mulai + vals.length - 1, maks = sh.getMaxRows(); if (perlu > maks) sh.insertRowsAfter(maks, perlu - maks + 500);
  sh.getRange(mulai, 1, vals.length, head.length).setValues(vals);
}
/* Tabel log: baca N baris terakhir / cari lewat TextFinder tanpa memuat seluruh tabel. */
function ekor_(t, n) {
  var s = skema_(t), key = 'e_' + t + '_' + n + '_' + versi_('tab_' + t), hit = CacheX.get(key); if (hit) return hit;
  var sh = sheet_(t), last = sh.getLastRow(), mulai = Math.max(2, last - n + 1), rows = [];
  if (last >= 2) rows = sh.getRange(mulai, 1, last - mulai + 1, s.kol.length).getValues().map(function (r) { return keObjek_(s.kol, r.map(function (v, j) { return masuk_(v, s.tipe[s.kol[j]]); }), s); }).filter(function (r) { return !r.__kosong; });
  CacheX.put(key, rows, 3600); return rows;
}

/* ---------- 5. Kunci tulis ---------- */
function kunci_(fn) {
  if (_KUNCI) return fn();
  var l = LockService.getScriptLock();
  if (!l.tryLock(20000)) throw galat_('SERVER_BUSY', 'Server sedang sibuk. Mencoba ulang otomatis…');
  try { _KUNCI = true; _DB = {}; _PROP = null; _PEND = {}; _LOGQ = {}; _JRN = {}; var r = fn(); flush_(); return r; }
  catch (e) { _PEND = {}; _LOGQ = {}; _JRN = {}; _DB = {}; _PROP_UBAH = {}; _PROP = null; _NQ = 0; throw e; }
  finally { _KUNCI = false; l.releaseLock(); }
}

/* ---------- 6. Rahasia, sandi, token ---------- */
function acak_(n) {
  var h = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789', s = '';
  while (s.length < n) Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid()).forEach(function (b) { if (s.length < n) s += h[(b & 255) % h.length]; });
  return s;
}
function rahasia_(k) { var v = prop_(k); if (!v) { v = acak_(64); setProp_(k, v); flushProp_(); } return v; }   // SESSION_SECRET, SANDI_PEPPER, QR_SECRET
function hmac_(s, k) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, rahasia_(k), Utilities.Charset.UTF_8)).replace(/=+$/, ''); }
function hashSandi_(sandi, salt) {                                   // hash iteratif + salt per pengguna + pepper di Script Properties
  var kunci = salt + rahasia_('SANDI_PEPPER'), h = String(sandi);
  for (var i = 0; i < 200; i++) h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h + salt, kunci, Utilities.Charset.UTF_8));
  return h;
}
function samaAman_(a, b) { a = String(a); b = String(b); if (a.length !== b.length) return false; var r = 0; for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i); return r === 0; }
function samarkan_(v) { v = String(v || ''); return !v ? '' : v.length <= 8 ? '••••••' : v.slice(0, 4) + '••••••' + v.slice(-3); }
function buatToken_(uid, rev, google) {                                // g = sesi ini masuk lewat Google
  var t = Date.now(), o = { u: uid, r: Number(rev || 0), i: t, x: t + SESI_JAM * 3600e3 }; if (google) o.g = 1; var b = Utilities.base64EncodeWebSafe(JSON.stringify(o)).replace(/=+$/, '');
  return b + '.' + hmac_(b, 'SESSION_SECRET');
}
function bacaToken_(t) {
  try {
    var p = String(t || '').split('.'); if (p.length !== 2 || !samaAman_(hmac_(p[0], 'SESSION_SECRET'), p[1])) return null;
    var b = p[0]; while (b.length % 4) b += '=';
    var o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString());
    return o.x > Date.now() ? o : null;
  } catch (e) { return null; }
}
/* Kode verifikasi dokumen untuk QR (publik, tanpa data sensitif) */
function kodeVerif_(jenis, id) { return jenis + '.' + id + '.' + hmac_(jenis + '|' + id, 'QR_SECRET').slice(0, 20); }

/* ---------- 7. Hak akses (RBAC) — selalu diperiksa di server ---------- */
function fitur_(k) { for (var i = 0; i < FITUR.length; i++) if (FITUR[i][0] === k) return FITUR[i]; return null; }
function hakMentah_(role) { var m = {}; DB.all('Akses_Matrix').forEach(function (r) { if (r.Role_ID === role) m[r.Fitur] = r; }); return m; }
function hakEfektif_(u) {
  var m = hakMentah_(u.Role_ID), h = {};
  FITUR.forEach(function (f) {
    var r = m[f[0]], hak = r ? r.Hak : ''; if (!hak) return;
    if (r.Lingkup !== 'Semua') {
      if (f[3] !== '*' && f[3].indexOf(u.Departemen) < 0) hak = (f[4] === '*' || f[4].indexOf(u.Departemen) > -1) && hak.indexOf('L') > -1 ? 'L' : '';
    }
    if (hak) h[f[0]] = hak;
  });
  return h;
}
function boleh_(ctx, fitur, hak) { var h = ctx.hak[fitur] || ''; return hak.split('').some(function (x) { return h.indexOf(x) > -1; }); }
function cekHak_(ctx, a) {
  if (!a.f) return;
  var fs = Array.isArray(a.f) ? a.f : [a.f];
  if (!fs.some(function (f) { return boleh_(ctx, f, a.h || 'L'); })) {
    catatError_('Peringatan', ctx.aksi, 'Akses ditolak', ctx.u.User_ID);
    throw galat_('FORBIDDEN', 'Anda tidak memiliki izin untuk tindakan ini.');
  }
}
function wajibHak_(ctx, fitur, hak) { if (!boleh_(ctx, fitur, hak)) throw galat_('FORBIDDEN', 'Anda tidak memiliki izin untuk tindakan ini.'); }

/* ---------- 8. Penomoran, audit, dan alat bantu ---------- */
var ROMAWI = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];
function pad_(n, l) { n = String(n); while (n.length < l) n = '0' + n; return n; }
function urut_(kunci) { var r = DB.get('Counter_Dokumen', kunci), n = (r ? r.Urut : 0) + 1; if (r) DB.ubah('Counter_Dokumen', kunci, { Urut: n, Diubah_Pada: kini_() }); else DB.tambah('Counter_Dokumen', { Kunci: kunci, Urut: n, Diubah_Pada: kini_() }); return n; }
function idBaru_(kode) { return kode + '-' + pad_(urut_(kode), 4); }                       // ITM-0001
function nomor_(kode) {                                                                   // PR/XII/2026/0089
  var t = hariIni_(), y = t.slice(0, 4), n = pad_(urut_(kode + '-' + y), 4);
  return { id: kode + '-' + y + '-' + n, no: kode + '/' + ROMAWI[+t.slice(5, 7) - 1] + '/' + y + '/' + n };
}
function idDariNo_(no) { var p = String(no || '').split('/'); return p.length === 4 ? p[0] + '-' + p[2] + '-' + p[3] : String(no || ''); }   // WO/XII/2026/0001 → WO-2026-0001
function bulanLalu_(b, n) { var y = +b.slice(0, 4), m = +b.slice(5, 7) - (n === undefined ? 1 : n); while (m < 1) { m += 12; y--; } while (m > 12) { m -= 12; y++; } return y + '-' + pad_(m, 2); }
function akhirBulan_(b) { return tglTambah_(bulanLalu_(b, -1) + '-01', -1); }
function bulanSah_(b) { return /^\d{4}-(0[1-9]|1[0-2])$/.test(String(b || '')); }
function hariKe_(t) { return new Date(String(t).slice(0, 10) + 'T12:00:00Z').getUTCDay(); }   // 0 = Minggu
function hariIni_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'); }
function kini_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'); }
function tglTambah_(t, n) { t = String(t); return new Date(Date.UTC(+t.slice(0, 4), +t.slice(5, 7) - 1, +t.slice(8, 10) + n)).toISOString().slice(0, 10); }
function selisihHari_(a, b) { return Math.round((new Date(String(b).slice(0, 10) + 'T12:00:00+07:00') - new Date(String(a).slice(0, 10) + 'T12:00:00+07:00')) / 864e5); }
function tglSah_(t) { return /^\d{4}-\d{2}-\d{2}/.test(String(t || '')); }
function num_(v) { return Number(v) || 0; }
function bulat_(v, d) { var k = Math.pow(10, d === undefined ? 2 : d); return Math.round((Number(v) || 0) * k + 1e-9) / k; }
function jumlah_(rows, k) { return rows.reduce(function (s, r) { return s + num_(typeof k === 'function' ? k(r) : r[k]); }, 0); }
function rupiah_(n) { return 'Rp ' + String(Math.round(num_(n))).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function angka_(n) { var s = String(bulat_(n, 3)).split('.'); return s[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (s[1] ? ',' + s[1] : ''); }
function ambil_(o, daftar) { var h = {}; daftar.split(/\s+/).forEach(function (k) { if (o && o[k] !== undefined) h[k] = o[k]; }); return h; }
/* Daftar ringkas: { k:[kolom], r:[[nilai]] } — jauh lebih kecil daripada array objek */
function ringkas_(rows, kolom) { var k = kolom.split(/\s+/); return { k: k, r: rows.map(function (r) { return k.map(function (c) { return r[c] === undefined ? '' : r[c]; }); }) }; }
function wajib_(o, daftar) {
  var f = {}; Object.keys(daftar).forEach(function (k) { var v = o[k]; if (v === undefined || v === null || String(v).trim() === '') f[k] = daftar[k] + ' wajib diisi'; });
  if (Object.keys(f).length) throw galat_('VALIDATION', 'Lengkapi isian yang ditandai.', f);
}
function tolak_(kolom, pesan) { var f = {}; f[kolom] = pesan; return galat_('VALIDATION', pesan, f); }
function cekVersi_(row, ver) { if (ver && row.Diubah_Pada && ver !== row.Diubah_Pada) { var u = DB.get('Users', row.Diubah_Oleh); throw galat_('KONFLIK', 'Data ini baru saja diubah oleh ' + (u ? u.Nama_Lengkap : 'pengguna lain') + '. Muat ulang sebelum menyimpan.'); } }
var POLA_RAHASIA = /(token|password|sandi|secret|salt|hash|api[_-]?key)/i;
function bersihAudit_(o) { if (!o) return ''; var h = {}; Object.keys(o).forEach(function (k) { if (/^(Diubah_|Dibuat_|__)/.test(k)) return; h[k] = POLA_RAHASIA.test(k) ? '[DISAMARKAN]' : o[k]; }); return h; }
function audit_(ctx, aksi, modul, ref, sebelum, sesudah) {
  var a = bersihAudit_(sebelum), b = bersihAudit_(sesudah);
  if (a && b) { var x = {}, y = {}; Object.keys(b).forEach(function (k) { if (JSON.stringify(a[k]) !== JSON.stringify(b[k])) { x[k] = a[k] === undefined ? '' : a[k]; y[k] = b[k]; } }); a = x; b = y; }
  DB.catat('Audit_Log', { Log_ID: 'LOG-' + Date.now().toString(36) + acak_(3), Waktu: kini_(), User_ID: ctx && ctx.u ? ctx.u.User_ID : 'SISTEM', Nama_User: ctx && ctx.u ? ctx.u.Nama_Lengkap : 'Sistem', Aksi: aksi, Modul: modul, Ref_No: ref || '',
    Data_Sebelum: a ? JSON.stringify(a).slice(0, 20000) : '', Data_Sesudah: b ? JSON.stringify(b).slice(0, 20000) : '', IP_Hash: ctx && ctx.dev ? hashPendek_(String(ctx.dev)) : '' });
}
function catatError_(tingkat, modul, pesan, uid, ms) {               // ditampung di cache, dipindah ke sheet oleh pemicu menit
  try { var c = CacheService.getScriptCache(), a = JSON.parse(c.get('err_antre') || '[]'); a.push({ Err_ID: 'ERR-' + Date.now().toString(36) + acak_(3), Waktu: kini_(), Tingkat: tingkat, Modul: modul, Pesan: pesan, User_ID: uid || '', Ms: ms || 0 }); c.put('err_antre', JSON.stringify(a.slice(-60)), 21600); } catch (e) { }
}
function konfig_(k, def) { var r = DB.get('Config', k); return r && r.Nilai !== '' ? r.Nilai : (def === undefined ? '' : def); }
function konfigDaftar_(k) { return String(konfig_(k)).split('\n').map(function (b) { return b.split('|').map(function (x) { return x.trim(); }); }).filter(function (b) { return b[0]; }); }
function peta_(rows, k) { var m = {}; rows.forEach(function (r) { m[r[k]] = r; }); return m; }
function kelompok_(rows, k) { var m = {}; rows.forEach(function (r) { var g = typeof k === 'function' ? k(r) : r[k]; (m[g] = m[g] || []).push(r); }); return m; }
function periode_(p, bawaanHari) { var s = tglSah_(p.sampai) ? p.sampai.slice(0, 10) : hariIni_(), d = tglSah_(p.dari) ? p.dari.slice(0, 10) : tglTambah_(s, -(bawaanHari || 365)); return { dari: d, sampai: s, isi: function (t) { t = String(t).slice(0, 10); return t >= d && t <= s; } }; }

/* ---------- 9. Hangatkan cache ---------- */
function hangatkan_(lingkup) {
  var c = CacheService.getScriptCache(), f = 'warm_' + lingkup; if (c.get(f)) return 'lewati'; c.put(f, '1', 240);
  if (!prop_('SS_SYSTEM')) return 'belum disiapkan';
  ['Users', 'Akses_Matrix', 'Config', 'Item', 'Vendor', 'Customer', 'Project', 'Approval_Log', 'Work_Order_H', 'Stok_Saldo', 'Batch', 'PR_H', 'PO_H', 'Sales_Order_H', 'Kas_Bank', 'AR_Invoice', 'Production_Report', 'Downtime_Log', 'Routing', 'Mesin', 'WBS'].concat(prop_('SS_HR_GA') ? ['Akun', 'Saldo_Akun', 'Employee', 'Karyawan_Detail', 'Absensi', 'Shift', 'Jadwal_Shift', 'Libur', 'Cuti'] : []).forEach(function (t) { muat_(t); });
  return 'ok';
}

/* ===== Approval.gs ===== */
/* ============================================================================
 * Approval.gs — mesin persetujuan dinamis (PRD 3.3). Aturan = data, bukan kode.
 * Rute: ROLE@DEPARTEMEN. PENGAJU = departemen pembuat dokumen. * = semua departemen.
 * ========================================================================== */
function aksiApproval_() {
  return {
    'approval.kotak': { fn: function (ctx, p) { return daftarKotak_(ctx, p.tab || 'tunggu'); } },
    'approval.detail': { fn: detailApproval_ },
    'approval.putus': { tulis: true, fn: putuskan_ },
    'aturan.list': { f: 'pengaturan', fn: function () { return DB.all('Approval_Rules').sort(function (a, b) { return a.Jenis_Dokumen < b.Jenis_Dokumen ? -1 : a.Jenis_Dokumen > b.Jenis_Dokumen ? 1 : a.Urut - b.Urut; }); } },
    'aturan.simpan': { f: 'pengaturan', h: 'TU', tulis: true, fn: simpanAturan_ },
    'aturan.hapus': { f: 'pengaturan', h: 'H', tulis: true, fn: function (ctx, p) { var r = DB.ubah('Approval_Rules', p.id, { Aktif: false, Urut: 999 }, ctx); audit_(ctx, 'Hapus', 'Aturan approval', r.Rule_ID); return true; } }
  };
}
function bandingkan_(a, op, b) { a = num_(a); b = num_(b); return op === '>' ? a > b : op === '>=' ? a >= b : op === '<' ? a < b : op === '<=' ? a <= b : a === b; }
function langkahSah_(l) { var p = String(l || '').split('@'); return p.length === 2 && DB.get('Roles', p[0]) && (p[1] === '*' || p[1] === 'PENGAJU' || DEPT[p[1]]); }
function simpanAturan_(ctx, p) {
  var r = ambil_(p, 'Jenis_Dokumen Kondisi_Field Operator Nilai_Batas Urutan_1 Urutan_2 Urutan_3 Urut Aktif');
  if (!DOK[r.Jenis_Dokumen] || !DOK[r.Jenis_Dokumen].setuju) throw tolak_('Jenis_Dokumen', 'Pilih jenis dokumen.');
  if (['>', '>=', '<', '<=', '='].indexOf(r.Operator) < 0) throw tolak_('Operator', 'Pilih operator.');
  r.Kondisi_Field = r.Kondisi_Field || 'Total_Nilai'; r.Nilai_Batas = num_(r.Nilai_Batas); r.Aktif = r.Aktif !== false;
  var urut = [r.Urutan_1, r.Urutan_2, r.Urutan_3].filter(function (x) { return x; });
  if (!urut.length) throw tolak_('Urutan_1', 'Isi minimal satu langkah persetujuan.');
  urut.forEach(function (l) { if (!langkahSah_(l)) throw tolak_('Urutan_1', 'Langkah persetujuan tidak dikenal: ' + l); });
  r.Urutan_1 = urut[0] || ''; r.Urutan_2 = urut[1] || ''; r.Urutan_3 = urut[2] || '';
  if (p.Rule_ID) { var lama = Object.assign({}, DB.get('Approval_Rules', p.Rule_ID)); audit_(ctx, 'Ubah', 'Aturan approval', p.Rule_ID, lama, DB.ubah('Approval_Rules', p.Rule_ID, r, ctx)); return { id: p.Rule_ID }; }
  var id = idBaru_('RUL'); r.Urut = r.Urut || 1; DB.tambah('Approval_Rules', Object.assign({ Rule_ID: id }, r), ctx); audit_(ctx, 'Tambah', 'Aturan approval', id, null, r); return { id: id };
}
/* Aturan pertama yang cocok menurut urutan (Urut kecil lebih dulu) */
function cariAturan_(jenis, row) {
  return DB.cari('Approval_Rules', function (r) { return r.Aktif && r.Jenis_Dokumen === jenis && bandingkan_(row[r.Kondisi_Field || 'Total_Nilai'], r.Operator, r.Nilai_Batas); }).sort(function (a, b) { return a.Urut - b.Urut || b.Nilai_Batas - a.Nilai_Batas; })[0] || null;
}
function hakApprove_(role, fitur) { if (role === 'DIREKSI' || role === 'SUPERADMIN') return true; var r = DB.get('Akses_Matrix', role + '|' + fitur); return !!r && r.Hak.indexOf('A') > -1; }
function penyetuju_(role, dept, fitur, kecuali) { return DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.User_ID !== kecuali && u.Role_ID === role && (dept === '*' || u.Departemen === dept) && hakApprove_(role, fitur); }); }
function pihak_(jenis, row) {
  var k = DOK[jenis].pihak, id = row[k];
  if (k === 'Vendor_ID') return (DB.get('Vendor', id) || {}).Nama_Vendor || ''; if (k === 'Customer_ID') return (DB.get('Customer', id) || {}).Nama_Customer || '';
  if (k === 'Employee_ID') { var m = DB.get('Employee', id); return m ? m.Nama + ' · ' + (DEPT[m.Departemen] || m.Departemen) : ''; } if (k === 'Periode') return bulanTeks_(id);
  if (k === 'Item_Produk_ID' || k === 'Item_ID') { var i = DB.get('Item', id); return i ? i.Kode_Item + ' — ' + i.Nama_Item : ''; }
  return DEPT[id] || id || '';
}
/* Ajukan dokumen. opsi: { depan:[langkah], belakang:[langkah], catatan } */
function ajukan_(ctx, jenis, id, opsi) {
  opsi = opsi || {}; var D = DOK[jenis], row = DB.get(D.h, id), aturan = cariAturan_(jenis, row), dept = row.Departemen || ctx.u.Departemen;
  var rute = (opsi.depan || []).concat(aturan ? [aturan.Urutan_1, aturan.Urutan_2, aturan.Urutan_3] : []).concat(opsi.belakang || []).filter(function (x) { return x; });
  var langkah = [], sudah = {};
  rute.forEach(function (l) {
    var p = l.split('@'), role = p[0], d = p[1] === 'PENGAJU' ? dept : p[1];
    if (ctx.u.Role_ID === role && (d === '*' || d === ctx.u.Departemen)) return;                     // pengaju tidak menyetujui dokumennya sendiri
    if (!penyetuju_(role, d, D.fitur, ctx.u.User_ID).length) { role = 'DIREKSI'; d = '*'; }          // tidak ada pejabatnya → naik ke Direksi
    if (!penyetuju_(role, d, D.fitur, ctx.u.User_ID).length) { role = 'SUPERADMIN'; d = '*'; }
    if (!penyetuju_(role, d, D.fitur, ctx.u.User_ID).length) return;                                 // hanya ada satu admin di sistem
    var k = role + '@' + d; if (sudah[k]) return; sudah[k] = 1; langkah.push([role, d]);
  });
  if (rute.length && !langkah.length && ctx.u.Role_ID !== 'DIREKSI' && ctx.u.Role_ID !== 'SUPERADMIN') ['DIREKSI', 'SUPERADMIN'].some(function (r) { if (!penyetuju_(r, '*', D.fitur, ctx.u.User_ID).length) return false; langkah.push([r, '*']); return true; });
  var patch = { Status: langkah.length ? 'Menunggu Approval' : D.setuju, Alasan_Tolak: '' };
  DB.ubah(D.h, id, patch, ctx);
  audit_(ctx, 'Ubah', D.nama + ' diajukan', row[D.no]);
  if (!langkah.length) { selesaiApproval_(ctx, jenis, DB.get(D.h, id)); return { status: DB.get(D.h, id).Status }; }
  var putaran = DB.cari('Approval_Log', function (a) { return a.Ref_ID === id; }).reduce(function (m, a) { return Math.max(m, a.Putaran); }, 0) + 1;
  langkah.forEach(function (l, i) {
    DB.tambah('Approval_Log', { Approval_ID: id + '.' + putaran + '.' + (i + 1), Jenis_Dokumen: jenis, Ref_ID: id, Ref_No: row[D.no], Putaran: putaran, Langkah: i + 1, Total_Langkah: langkah.length, Role_ID: l[0], Departemen: l[1], Status: i ? 'Antri' : 'Menunggu',
      Pengaju_ID: ctx.u.User_ID, Pihak: pihak_(jenis, row), Nilai: num_(row.Total_Nilai), Catatan_Pengaju: String(opsi.catatan || row.Catatan || '').slice(0, 500), Dibuat_Pada: kini_() });
  });
  kabariPenyetuju_(ctx, jenis, row, langkah[0], 1, langkah.length);
  return { status: 'Menunggu Approval', langkah: langkah.length };
}
function kabariPenyetuju_(ctx, jenis, row, l, ke, total) {
  penyetuju_(l[0], l[1], DOK[jenis].fitur, '').forEach(function (u) {
    notif_('APPROVAL_MINTA', { user: u }, { dokumen: DOK[jenis].nama, nomor: row[DOK[jenis].no], nilai: rupiah_(row.Total_Nilai), pihak: pihak_(jenis, row), pengaju: ctx.u.Nama_Lengkap, langkah: ke + '/' + total }, row[skema_(DOK[jenis].h).pk], '#/approval?id=' + row[skema_(DOK[jenis].h).pk]);
  });
}
function bolehPutus_(ctx, a) { return a.Status === 'Menunggu' && a.Role_ID === ctx.u.Role_ID && (a.Departemen === '*' || a.Departemen === ctx.u.Departemen) && a.Pengaju_ID !== ctx.u.User_ID && hakApprove_(a.Role_ID, DOK[a.Jenis_Dokumen].fitur); }
function kotakApproval_(ctx) { return DB.cari('Approval_Log', function (a) { return bolehPutus_(ctx, a); }); }
function daftarKotak_(ctx, tab) {
  var rows = tab === 'tunggu' ? kotakApproval_(ctx) : DB.cari('Approval_Log', function (a) {
    if (tab === 'setuju') return a.User_ID === ctx.u.User_ID && a.Status === 'Disetujui'; if (tab === 'tolak') return a.User_ID === ctx.u.User_ID && a.Status === 'Ditolak';
    return a.User_ID === ctx.u.User_ID || a.Pengaju_ID === ctx.u.User_ID && a.Langkah === 1 || bolehPutus_(ctx, a);
  });
  rows = rows.slice().sort(function (a, b) { return (b.Waktu || b.Dibuat_Pada) < (a.Waktu || a.Dibuat_Pada) ? -1 : 1; }).slice(0, 200);
  return ringkas_(rows, 'Approval_ID Jenis_Dokumen Ref_ID Ref_No Langkah Total_Langkah Status Pengaju_ID Pihak Nilai Waktu Catatan Catatan_Pengaju Dibuat_Pada');
}
function linimasa_(id) { return DB.cari('Approval_Log', function (a) { return a.Ref_ID === id; }).sort(function (a, b) { return a.Putaran - b.Putaran || a.Langkah - b.Langkah; }).map(function (a) { return ambil_(a, 'Putaran Langkah Role_ID Departemen Status User_ID Nama_User Waktu Catatan Pengaju_ID Dibuat_Pada'); }); }
function terlibat_(ctx, id) { return DB.all('Approval_Log').some(function (a) { return a.Ref_ID === id && (a.User_ID === ctx.u.User_ID || a.Pengaju_ID === ctx.u.User_ID || a.Role_ID === ctx.u.Role_ID && (a.Departemen === '*' || a.Departemen === ctx.u.Departemen)); }); }
function detailApproval_(ctx, p) {
  var D = DOK[p.jenis]; if (!D) throw galat_('VALIDATION', 'Jenis dokumen tidak dikenal.');
  if (!terlibat_(ctx, p.id)) wajibHak_(ctx, D.fitur, 'L');
  var h = DB.get(D.h, p.id); if (!h) throw galat_('TIDAK_ADA', 'Dokumen tidak ditemukan.');
  return { jenis: p.jenis, h: h, pihak: pihak_(p.jenis, h), d: (D.d ? detail_(D.d, D.fk, p.id) : []).map(function (d) { return p.jenis === 'JM' ? Object.assign({ Nama_Akun: (DB.get('Akun', d.Kode_Akun) || {}).Nama_Akun || '' }, d) : d; }), garis: linimasa_(p.id), info: infoApproval_(p.jenis, h), bisa: DB.all('Approval_Log').some(function (a) { return a.Ref_ID === p.id && bolehPutus_(ctx, a); }) };
}
function infoApproval_(jenis, h) {                                    // peringatan yang perlu dilihat penyetuju
  var i = [];
  if (h.Lewat_Budget) i.push('Melebihi sisa budget cost center. Perlu persetujuan Direksi.');
  if (h.Lewat_PR) i.push('Nilai PO melebihi nilai PR yang disetujui.');
  if (jenis === 'NCR') i.push('Keputusan yang diusulkan: ' + h.Keputusan + '.');
  if (jenis === 'CUTI') i = i.concat(infoCuti_(h)); if (jenis === 'PAY') i = i.concat(infoPayroll_(h)); if (jenis === 'JM' && Math.abs(jumlah_(detail_('Jurnal_Manual_D', 'JM_ID', h.JM_ID), 'Debit') - h.Total_Nilai) > 0.01) i.push('Total debit berbeda dengan nilai dokumen.');
  return i;
}
function putuskan_(ctx, p) {
  var a = DB.satu('Approval_Log', function (x) { return x.Ref_ID === p.id && x.Status === 'Menunggu'; });
  if (!a) throw galat_('KONFLIK', 'Dokumen ini sudah diputuskan oleh orang lain.'); if (!bolehPutus_(ctx, a)) throw galat_('FORBIDDEN', 'Dokumen ini bukan giliran persetujuan Anda.');
  var D = DOK[a.Jenis_Dokumen], row = DB.get(D.h, a.Ref_ID), pengaju = DB.get('Users', a.Pengaju_ID), cat = String(p.catatan || '').trim().slice(0, 500);
  if (!p.setuju && cat.length < 3) throw tolak_('catatan', 'Alasan penolakan wajib diisi.');
  if (row.Status !== 'Menunggu Approval') throw galat_('KONFLIK', 'Status dokumen sudah berubah.');
  DB.ubah('Approval_Log', a.Approval_ID, { Status: p.setuju ? 'Disetujui' : 'Ditolak', User_ID: ctx.u.User_ID, Nama_User: ctx.u.Nama_Lengkap, Waktu: kini_(), Catatan: cat });
  audit_(ctx, p.setuju ? 'Approve' : 'Tolak', D.nama, a.Ref_No, null, { langkah: a.Langkah + '/' + a.Total_Langkah, catatan: cat });
  var hasil = p.setuju ? 'disetujui' : 'ditolak';
  if (!p.setuju) {
    DB.cari('Approval_Log', function (x) { return x.Ref_ID === a.Ref_ID && x.Putaran === a.Putaran && x.Status === 'Antri'; }).forEach(function (x) { DB.ubah('Approval_Log', x.Approval_ID, { Status: 'Dilewati' }); });
    DB.ubah(D.h, a.Ref_ID, { Status: 'Ditolak', Alasan_Tolak: cat }, ctx);
  } else {
    var lanjut = DB.satu('Approval_Log', function (x) { return x.Ref_ID === a.Ref_ID && x.Putaran === a.Putaran && x.Langkah === a.Langkah + 1; });
    if (lanjut) { DB.ubah('Approval_Log', lanjut.Approval_ID, { Status: 'Menunggu' }); var c2 = { u: pengaju || ctx.u }; kabariPenyetuju_(c2, a.Jenis_Dokumen, row, [lanjut.Role_ID, lanjut.Departemen], lanjut.Langkah, lanjut.Total_Langkah); hasil = ''; }
    else { DB.ubah(D.h, a.Ref_ID, { Status: D.setuju }, ctx); selesaiApproval_(ctx, a.Jenis_Dokumen, DB.get(D.h, a.Ref_ID)); }
  }
  if (hasil && pengaju) notif_('APPROVAL_HASIL', { user: pengaju }, { dokumen: D.nama, nomor: a.Ref_No, hasil: hasil, oleh: ctx.u.Nama_Lengkap, catatan: cat || '-' }, a.Ref_ID, tautanDok_(a.Jenis_Dokumen, a.Ref_ID));
  return { status: DB.get(D.h, a.Ref_ID).Status };
}
function tautanDok_(jenis, id) { return '#/' + { QUO: 'quotation', SO: 'so', BOM: 'bom', WO: 'wo', PR: 'pr', PO: 'po', GRN: 'grn', DO: 'do', QC: 'qc', NCR: 'ncr', AP: 'ap', AR: 'ar', CAPA: 'capa', JM: 'jurnal', CUTI: 'cuti', PAY: 'payroll', ATK: 'atk' }[jenis] + '/' + id; }
/* Tindakan otomatis setelah persetujuan terakhir (PRD 4.6) */
function selesaiApproval_(ctx, jenis, row) {
  var f = { SO: soDisetujui_, BOM: bomDisetujui_, PO: poDisetujui_, NCR: ncrDisetujui_, AP: apDisetujui_, CAPA: capaDisetujui_, JM: jmDisetujui_, CUTI: cutiDisetujui_, PAY: payrollDisetujui_, ATK: atkDisetujui_ }[jenis];
  if (f) f(ctx, row);
}

/* ===== Auth.gs ===== */
/* ============================================================================
 * Auth.gs — login, sesi, pengguna, role, dan matriks hak akses
 * ========================================================================== */
function aksiAuth_() {
  return {
    'auth.login': { publik: true, tulis: true, luar: true, fn: masukAkun_ },
    'auth.config': { publik: true, cache: false, fn: function () { return { google: prop_('GOOGLE_CLIENT_ID') }; } },
    'auth.google': { publik: true, tulis: true, luar: true, fn: masukGoogle_ },
    'auth.googleHubung': { tulis: true, luar: true, fn: hubungGoogle_ },
    'google.setelan': { f: 'pengaturan', cache: false, fn: setelanGoogle_ },
    'google.simpan': { f: 'pengaturan', h: 'U', tulis: true, fn: simpanGoogle_ },
    'auth.lupa': { publik: true, tulis: true, fn: lupaSandi_ },
    'auth.boot': { cache: false, fn: boot_ },
    'auth.gantiSandi': { tulis: true, fn: gantiSandi_ },
    'auth.keluarSemua': { tulis: true, fn: function (ctx) { DB.ubah('Users', ctx.u.User_ID, { Sesi_Rev: num_(ctx.u.Sesi_Rev) + 1 }, ctx); return true; } },
    'user.list': { f: 'pengaturan', fn: function () { return ringkas_(DB.all('Users').map(function (u) { var o = Object.assign({}, u); o.Terkunci = u.Kunci_Sampai && u.Kunci_Sampai > kini_() ? 1 : 0; o.Google = u.Google_ID ? 1 : 0; return o; }), 'User_ID Username Nama_Lengkap Email Telepon Role_ID Departemen Employee_ID Status Login_Terakhir Terkunci Google Diubah_Pada'); } },
    'user.simpan': { f: 'pengaturan', h: 'TU', tulis: true, fn: simpanUser_ },
    'user.hubungkan': { f: 'pengaturan', h: 'U', tulis: true, fn: hubungkanUser_ },
    'user.mintaHubung': { tulis: true, fn: mintaHubung_ },
    'user.resetSandi': { f: 'pengaturan', h: 'U', tulis: true, fn: resetSandiUser_ },
    'role.list': { f: 'pengaturan', fn: function () { return { role: DB.all('Roles'), matriks: DB.all('Akses_Matrix'), fitur: FITUR.map(function (f) { return [f[0], f[1], f[2]]; }) }; } },
    'role.simpan': { f: 'pengaturan', h: 'TU', tulis: true, fn: simpanRole_ },
    'matriks.simpan': { f: 'pengaturan', h: 'U', tulis: true, fn: simpanMatriks_ }
  };
}
var PESAN_LOGIN = 'Nama pengguna atau kata sandi salah.';
function masukAkun_(ctx, p) {
  wajib_(p, { username: 'Nama pengguna', sandi: 'Kata sandi' });
  var un = String(p.username).trim().toLowerCase(), c = CacheService.getScriptCache(), kc = 'gagal_' + hashPendek_(un);
  var u = DB.satu('Users', function (r) { return r.Username.toLowerCase() === un || (r.Email && r.Email.toLowerCase() === un); });
  if (!u) {                                                          // akun tidak ada: perilaku & pesan sama agar tidak bisa ditebak
    hashSandi_(p.sandi, 'x'); var n = (+c.get(kc) || 0) + 1; c.put(kc, String(n), MENIT_KUNCI * 60);
    throw galat_('LOGIN', n >= BATAS_GAGAL_LOGIN ? 'Terlalu banyak percobaan. Coba lagi ' + MENIT_KUNCI + ' menit lagi.' : PESAN_LOGIN + ' Sisa ' + (BATAS_GAGAL_LOGIN - n) + ' percobaan.');
  }
  if (u.Kunci_Sampai && u.Kunci_Sampai > kini_()) throw galat_('LOGIN', 'Akun terkunci sementara. Coba lagi setelah pukul ' + u.Kunci_Sampai.slice(11, 16) + '.');
  var cocok = samaAman_(hashSandi_(p.sandi, u.Salt), u.Password_Hash);
  return kunci_(function () {
    ctx.u = u;
    if (!cocok) {
      var g = DB.get('Users', u.User_ID).Gagal_Login + 1, kunci = g >= BATAS_GAGAL_LOGIN;
      DB.ubah('Users', u.User_ID, { Gagal_Login: kunci ? 0 : g, Kunci_Sampai: kunci ? Utilities.formatDate(new Date(Date.now() + MENIT_KUNCI * 60000), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss') : '' }, null, true);
      if (kunci) audit_(ctx, 'Login', 'Akun terkunci', u.Username);
      flush_();
      throw galat_('LOGIN', kunci ? 'Akun terkunci ' + MENIT_KUNCI + ' menit karena terlalu banyak percobaan.' : PESAN_LOGIN + ' Sisa ' + (BATAS_GAGAL_LOGIN - g) + ' percobaan.');
    }
    return masukkan_(ctx, u, {}, false);
  });
}
/* Bagian akhir login, sama untuk kata sandi dan Google. Dipanggil di dalam kunci. */
function masukkan_(ctx, u, ubah, google) {
  if (u.Status !== 'Aktif') throw galat_('LOGIN', 'Akun Anda nonaktif. Hubungi Super Admin.');
  ctx.u = u; var baru = DB.ubah('Users', u.User_ID, Object.assign({ Login_Terakhir: kini_(), Gagal_Login: 0, Kunci_Sampai: '' }, ubah), null, true);
  audit_(ctx, 'Login', google ? 'Masuk dengan Google' : 'Masuk', u.Username); var pf = profil_(baru, google);
  return { token: buatToken_(u.User_ID, baru.Sesi_Rev, google), me: pf, awal: { EKSEKUTIF: [['dasbor.eksekutif', {}]], DEPARTEMEN: [['dasbor.departemen', {}]], STAF: [['dasbor.staf', {}]], PABRIK: [['pabrik.data', {}]], SISTEM: [['sistem.sehat', {}]] }[pf.dasbor] || [] };
}

/* ---------- Masuk dengan Google ----------
 * Browser mengirim ID token dari Google. Keasliannya diperiksa server Google (tokeninfo), lalu isinya diperiksa lagi di sini:
 * dibuat untuk Client ID kita, penerbitnya Google, belum kedaluwarsa, email terverifikasi, dan belum pernah dipakai.
 * Akun QIS ONE dikenali lewat Google_ID (nomor akun Google yang tidak pernah berubah). Email hanya dipakai saat pertama kali. */
function periksaGoogle_(kred) {
  var klien = prop_('GOOGLE_CLIENT_ID'), t = String(kred || ''), b = t.split('.'), o = null, c = CacheService.getScriptCache(), salah = function (m) { return galat_('LOGIN', m || 'Masuk dengan Google gagal. Coba lagi.'); };
  if (!klien) throw salah('Masuk dengan Google belum diaktifkan. Pakai nama pengguna dan kata sandi.');
  if (t.length > 4096 || b.length !== 3) throw salah();
  try { var s = b[1]; while (s.length % 4) s += '='; o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(s)).getDataAsString()); } catch (e) { throw salah(); }
  var sesuai = function (x) { return x && x.aud === klien && /^(https:\/\/)?accounts\.google\.com$/.test(String(x.iss)) && Number(x.exp) * 1000 > Date.now() && /^\d{5,40}$/.test(String(x.sub)) && String(x.email_verified) === 'true' && /@/.test(String(x.email)); };
  if (!sesuai(o)) throw salah(o && o.aud !== klien ? 'Client ID di Pengaturan tidak sama dengan yang dipakai tombol Google. Muat ulang halaman, lalu coba lagi.' : '');   // ditolak sebelum memakai kuota UrlFetch
  var pakai = 'gtok_' + hashPendek_(t), menit = 'gmnt_' + Math.floor(Date.now() / 60000), n = (+c.get(menit) || 0) + 1; if (c.get(pakai)) throw salah('Izin masuk ini sudah dipakai. Tekan tombol Google sekali lagi.'); if (n > 120) throw salah('Terlalu banyak permintaan. Tunggu satu menit.'); c.put(menit, String(n), 120);
  var r, j = null; try { r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(t), { muteHttpExceptions: true }); if (r.getResponseCode() === 200) j = JSON.parse(r.getContentText()); } catch (e) { r = null; }
  if (!r || r.getResponseCode() >= 500) throw salah('Layanan Google tidak bisa dihubungi. Pakai kata sandi dulu.');
  if (!sesuai(j) || j.sub !== o.sub) throw salah();
  var dom = String(prop_('GOOGLE_DOMAIN')).toLowerCase(), hd = String(j.hd || '').toLowerCase(), em = String(j.email).trim().toLowerCase(); if (dom && hd !== dom) throw salah('Gunakan akun Google @' + dom + '.');
  return { sub: String(j.sub), email: em, resmi: !!hd || /@gmail\.com$/.test(em), habis: function () { c.put(pakai, '1', 4000); } };
}
function masukGoogle_(ctx, p) {
  var g = periksaGoogle_(p.kredensial), u = DB.satu('Users', function (r) { return r.Google_ID === g.sub; });
  if (!u) {
    var m = DB.cari('Users', function (r) { return r.Status === 'Aktif' && r.Email.trim().toLowerCase() === g.email; });
    if (!m.length) throw galat_('LOGIN', 'Email ' + g.email + ' belum terdaftar. Minta Super Admin mengisi email ini di data pengguna Anda.');
    if (m.length > 1) throw galat_('LOGIN', 'Email ' + g.email + ' dipakai ' + m.length + ' akun. Minta Super Admin menyisakan satu.');
    u = m[0]; if (u.Google_ID) throw galat_('LOGIN', 'Akun ini terhubung ke akun Google lain. Masuk dengan kata sandi, lalu ganti lewat menu profil.');
    if (!g.resmi) throw galat_('LOGIN', 'Untuk email ini, masuk dulu dengan kata sandi, lalu pilih Hubungkan akun Google di menu profil.');   // Google bukan pengelola alamat email ini
  }
  return kunci_(function () { var h = masukkan_(ctx, DB.get('Users', u.User_ID), { Google_ID: g.sub }, true); g.habis(); return h; });
}
/* Menghubungkan akun Google sendiri, setelah kata sandi dicek ulang. */
function hubungGoogle_(ctx, p) {
  var u = ctx.u, c = CacheService.getScriptCache(), k = 'ghub_' + u.User_ID, n = +c.get(k) || 0; if (n >= BATAS_GAGAL_LOGIN) throw galat_('LOGIN', 'Terlalu banyak percobaan. Coba lagi ' + MENIT_KUNCI + ' menit lagi.');
  if (!samaAman_(hashSandi_(p.sandi, u.Salt), u.Password_Hash)) { c.put(k, String(n + 1), MENIT_KUNCI * 60); throw tolak_('sandi', 'Kata sandi salah.'); }
  var g = periksaGoogle_(p.kredensial); if (DB.satu('Users', function (r) { return r.Google_ID === g.sub && r.User_ID !== u.User_ID; })) throw galat_('KONFLIK', 'Akun Google ' + g.email + ' sudah dipakai pengguna lain.');
  return kunci_(function () { DB.ubah('Users', u.User_ID, { Google_ID: g.sub }, ctx); audit_(ctx, 'Ubah', 'Akun Google', u.Username, null, { Email_Google: g.email }); g.habis(); return { email: g.email }; });
}
function setelanGoogle_() { var a = DB.cari('Users', function (u) { return u.Status === 'Aktif'; }); return { klien: prop_('GOOGLE_CLIENT_ID'), domain: prop_('GOOGLE_DOMAIN'), aktif: a.length, email: a.filter(function (u) { return u.Email; }).length, terhubung: a.filter(function (u) { return u.Google_ID; }).length }; }
function simpanGoogle_(ctx, p) {
  var k = String(p.klien || '').trim(), d = String(p.domain || '').trim().toLowerCase().replace(/^@/, ''), l = setelanGoogle_();
  if (k && !/^[\w-]+\.apps\.googleusercontent\.com$/.test(k)) throw tolak_('klien', 'Client ID berakhiran .apps.googleusercontent.com. Pastikan bukan Client Secret yang ditempel.');
  if (d && (!/^[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(d) || d === 'gmail.com')) throw tolak_('domain', 'Isi domain Google Workspace, misalnya perusahaan.co.id. Kosongkan bila memakai Gmail biasa.');
  setProp_('GOOGLE_CLIENT_ID', k); setProp_('GOOGLE_DOMAIN', d); audit_(ctx, 'Ubah', 'Masuk dengan Google', '', { Client_ID: l.klien, Domain: l.domain }, { Client_ID: k, Domain: d }); return true;
}

/* ---------- Pengguna ↔ data karyawan (untuk absen, cuti, slip gaji) ---------- */
function hubungkanUser_(ctx, p) {
  var n = 0; if (p.baru) {
    var u = DB.get('Users', p.User_ID || ctx.u.User_ID); if (!u) throw galat_('TIDAK_ADA', 'Pengguna tidak ditemukan.'); if (u.Employee_ID && DB.get('Employee', u.Employee_ID)) throw galat_('KONFLIK', u.Nama_Lengkap + ' sudah terhubung ke data karyawan.');
    p.pasang = [[u.User_ID, simpanMaster_(ctx, 'karyawan', { NIK: p.NIK, Nama: p.Nama || u.Nama_Lengkap, Departemen: u.Departemen, Jabatan: p.Jabatan, Telepon: u.Telepon, Email: u.Email }).id]];
  }
  (p.pasang || []).slice(0, 500).forEach(function (x) {
    var u = DB.get('Users', x[0] === '@saya' ? ctx.u.User_ID : x[0]), e = DB.get('Employee', x[1]); if (!u) throw galat_('TIDAK_ADA', 'Pengguna tidak ditemukan.'); if (!e || e.Status === 'Nonaktif') throw tolak_('Employee_ID', 'Pilih karyawan yang masih aktif.'); if (u.Employee_ID === e.Employee_ID) return;
    audit_(ctx, 'Ubah', 'Pengguna', u.Username, { Employee_ID: u.Employee_ID }, { Employee_ID: e.Employee_ID }); DB.ubah('Users', u.User_ID, { Employee_ID: e.Employee_ID }, ctx); n++;
  });
  return { jumlah: n };
}
function mintaHubung_(ctx) {
  var c = CacheService.getScriptCache(), k = 'mhub_' + ctx.u.User_ID; if (c.get(k)) return true; c.put(k, '1', 21600);
  DB.all('Users').forEach(function (a) { if (a.Role_ID === 'SUPERADMIN' && a.Status === 'Aktif') lonceng_(a.User_ID, 'Akun belum terhubung ke data karyawan', ctx.u.Nama_Lengkap + ' (' + ctx.u.Username + ') belum bisa absen. Isi Data karyawan di penggunanya.', '#/pengaturan?t=pengguna', 'sistem'); }); return true;
}
function lupaSandi_(ctx, p) {
  var un = String(p.username || '').trim().toLowerCase(); if (!un) throw tolak_('username', 'Isi nama pengguna dahulu.');
  var c = CacheService.getScriptCache(), k = 'lupa_' + hashPendek_(un); if (c.get(k)) return true; c.put(k, '1', 1800);
  var u = DB.satu('Users', function (r) { return r.Username.toLowerCase() === un || r.Email.toLowerCase() === un; });
  if (u) DB.all('Users').forEach(function (a) { if (a.Role_ID === 'SUPERADMIN' && a.Status === 'Aktif') lonceng_(a.User_ID, 'Permintaan reset sandi', u.Nama_Lengkap + ' (' + u.Username + ') lupa kata sandi.', '#/pengaturan?tab=pengguna&cari=' + u.Username, 'sistem'); });
  return true;                                                       // jawaban selalu sama
}
function profil_(u, google) {
  var r = DB.get('Roles', u.Role_ID) || {};
  return { id: u.User_ID, nama: u.Nama_Lengkap, username: u.Username, email: u.Email, role: u.Role_ID, roleNama: r.Nama_Role || u.Role_ID, mode: r.Mode || 'KANTOR', dasbor: r.Dasbor || 'STAF', dept: u.Departemen, deptNama: DEPT[u.Departemen] || u.Departemen, gantiSandi: !!u.Harus_Ganti_Sandi && !google, emp: u.Employee_ID && DB.get('Employee', u.Employee_ID) ? u.Employee_ID : '', google: u.Google_ID ? 1 : 0 };
}
function boot_(ctx) {
  var u = ctx.u, k = {};
  ['NAMA_PERUSAHAAN', 'ALAMAT', 'TELEPON', 'EMAIL', 'NPWP', 'APP_URL', 'PPN_PERSEN', 'TERMIN_HARI', 'SHIFT', 'DAFTAR_SATUAN', 'KODE_DEFECT', 'ALASAN_DOWNTIME', 'AKUN_KAS', 'JENIS_CUTI', 'KATEGORI_ASET', 'PTKP'].forEach(function (x) { k[x] = konfig_(x); });
  return { me: profil_(u, ctx.google), google: prop_('GOOGLE_CLIENT_ID'), perluSetup: prop_('SETUP_VERSI') !== APP_VERSION && boleh_(ctx, 'pengaturan', 'U') ? APP_VERSION : '', hak: ctx.hak, kon: k, dept: DEPT, badge: badge_(ctx), hari: hariIni_() };
}
function badge_(ctx) {
  var b = { notif: 0, approval: 0, qc: 0 };
  DB.all('Notif_InApp').forEach(function (n) { if (n.User_ID === ctx.u.User_ID && !n.Dibaca) b.notif++; });
  b.approval = kotakApproval_(ctx).length;
  if (boleh_(ctx, 'qc', 'TU')) b.qc = DB.cari('QC_Inspection', function (q) { return q.Status === 'Menunggu'; }).length;
  return b;
}
function cekSandi_(s, kolom) { s = String(s || ''); if (s.length < 8 || !/\d/.test(s) || !/[A-Za-z]/.test(s)) throw tolak_(kolom || 'baru', 'Minimal 8 karakter, berisi huruf dan angka.'); }
function gantiSandi_(ctx, p) {
  var u = DB.get('Users', ctx.u.User_ID);
  if (!samaAman_(hashSandi_(p.lama, u.Salt), u.Password_Hash)) throw tolak_('lama', 'Kata sandi lama salah.');
  cekSandi_(p.baru); if (p.baru === p.lama) throw tolak_('baru', 'Kata sandi baru harus berbeda.');
  var salt = Utilities.getUuid(), rev = num_(u.Sesi_Rev) + 1;
  DB.ubah('Users', u.User_ID, { Salt: salt, Password_Hash: hashSandi_(p.baru, salt), Harus_Ganti_Sandi: false, Sesi_Rev: rev }, ctx);
  audit_(ctx, 'Ubah', 'Kata sandi', u.Username);
  return { token: buatToken_(u.User_ID, rev) };
}
function simpanUser_(ctx, p) {
  var r = ambil_(p, 'Username Email Telepon Nama_Lengkap Role_ID Departemen Employee_ID Status'), id = p.User_ID, sandi = '';
  wajib_(r, { Username: 'Nama pengguna', Nama_Lengkap: 'Nama lengkap', Role_ID: 'Role', Departemen: 'Departemen' });
  r.Username = r.Username.trim().toLowerCase(); r.Status = r.Status || 'Aktif';
  if (!/^[a-z0-9._-]{3,40}$/.test(r.Username)) throw tolak_('Username', 'Gunakan 3–40 huruf kecil, angka, titik, atau garis.');
  if (!DB.get('Roles', r.Role_ID)) throw tolak_('Role_ID', 'Role tidak dikenal.'); if (!DEPT[r.Departemen]) throw tolak_('Departemen', 'Departemen tidak dikenal.');
  if (DB.satu('Users', function (x) { return x.Username === r.Username && x.User_ID !== id; })) throw tolak_('Username', 'Nama pengguna sudah dipakai.');
  r.Email = String(r.Email || '').trim(); var em = r.Email.toLowerCase(), asal = id ? DB.get('Users', id) : null; if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) throw tolak_('Email', 'Format email tidak benar.');
  if (em && (!asal || asal.Email.toLowerCase() !== em)) { var kembar = DB.satu('Users', function (x) { return x.User_ID !== id && x.Status === 'Aktif' && x.Email.toLowerCase() === em; }); if (kembar) throw tolak_('Email', 'Sudah dipakai ' + kembar.Nama_Lengkap + '. Satu email untuk satu pengguna.'); }
  if (asal && asal.Email.toLowerCase() !== em) r.Google_ID = '';        // email berganti: tautan Google lama dilepas
  if (id) {
    var lama = Object.assign({}, DB.get('Users', id)); cekVersi_(lama, p.ver);
    if (lama.Role_ID === 'SUPERADMIN' && (r.Role_ID !== 'SUPERADMIN' || r.Status !== 'Aktif') && DB.cari('Users', function (x) { return x.Role_ID === 'SUPERADMIN' && x.Status === 'Aktif'; }).length < 2) throw tolak_('Role_ID', 'Harus ada minimal satu Super Admin aktif.');
    if (r.Status !== 'Aktif' || r.Role_ID !== lama.Role_ID) r.Sesi_Rev = num_(lama.Sesi_Rev) + 1;      // sesi lama langsung berakhir
    audit_(ctx, 'Ubah', 'Pengguna', r.Username, lama, DB.ubah('Users', id, r, ctx));
  } else {
    if (!r.Employee_ID) { var nm = polos_(r.Nama_Lengkap), sm = DB.cari('Employee', function (e) { return e.Status !== 'Nonaktif' && polos_(e.Nama) === nm; }); if (sm.length === 1 && !DB.satu('Users', function (x) { return x.Employee_ID === sm[0].Employee_ID; })) r.Employee_ID = sm[0].Employee_ID; }   // nama sama persis dan belum dipakai: langsung dihubungkan
    sandi = acak_(10) + '7a'; var salt = Utilities.getUuid(); id = idBaru_('USR');
    DB.tambah('Users', Object.assign({ User_ID: id, Salt: salt, Password_Hash: hashSandi_(sandi, salt), Harus_Ganti_Sandi: true, Sesi_Rev: 1 }, r), ctx);
    audit_(ctx, 'Tambah', 'Pengguna', r.Username, null, r);
  }
  return { id: id, sandiAwal: sandi };
}
function resetSandiUser_(ctx, p) {
  var u = DB.get('Users', p.id); if (!u) throw galat_('TIDAK_ADA', 'Pengguna tidak ditemukan.');
  var sandi = acak_(10) + '7a', salt = Utilities.getUuid();
  DB.ubah('Users', u.User_ID, { Salt: salt, Password_Hash: hashSandi_(sandi, salt), Harus_Ganti_Sandi: true, Gagal_Login: 0, Kunci_Sampai: '', Sesi_Rev: num_(u.Sesi_Rev) + 1 }, ctx);
  audit_(ctx, 'Ubah', 'Reset sandi', u.Username);
  return { username: u.Username, sandiAwal: sandi };
}
function simpanRole_(ctx, p) {
  var r = ambil_(p, 'Nama_Role Mode Dasbor Keterangan Status'); wajib_(r, { Nama_Role: 'Nama role', Mode: 'Mode tampilan', Dasbor: 'Dashboard' }); r.Status = r.Status || 'Aktif';
  if (p.Role_ID) { var lama = Object.assign({}, DB.get('Roles', p.Role_ID)); audit_(ctx, 'Ubah', 'Role', r.Nama_Role, lama, DB.ubah('Roles', p.Role_ID, r, ctx)); return { id: p.Role_ID }; }
  var id = String(r.Nama_Role).toUpperCase().replace(/[^A-Z0-9]+/g, '_').slice(0, 30); if (DB.get('Roles', id)) throw tolak_('Nama_Role', 'Role ini sudah ada.');
  DB.tambah('Roles', Object.assign({ Role_ID: id }, r), ctx);
  var asal = hakMentah_(p.salinDari || 'STAFF');
  FITUR.forEach(function (f) { var a = asal[f[0]] || {}; DB.tambah('Akses_Matrix', { Akses_ID: id + '|' + f[0], Role_ID: id, Fitur: f[0], Hak: a.Hak || '', Lingkup: a.Lingkup || 'Departemen' }); });
  audit_(ctx, 'Tambah', 'Role', r.Nama_Role, null, r);
  return { id: id };
}
function simpanMatriks_(ctx, p) {
  if (!DB.get('Roles', p.role)) throw galat_('TIDAK_ADA', 'Role tidak ditemukan.');
  var sebelum = {}, sesudah = {};
  Object.keys(p.hak || {}).forEach(function (f) {
    if (!fitur_(f)) return; var x = p.hak[f], hak = 'LTUHA'.split('').filter(function (h) { return String(x.hak).indexOf(h) > -1; }).join('');
    if (hak && hak.indexOf('L') < 0) hak = 'L' + hak;                 // hak lain selalu menyertakan Lihat
    if (p.role === 'SUPERADMIN' && f === 'pengaturan' && !/L.*U/.test(hak)) throw galat_('VALIDATION', 'Super Admin harus tetap bisa membuka dan mengubah Pengaturan.');
    var id = p.role + '|' + f, r = DB.get('Akses_Matrix', id), baru = { Hak: hak, Lingkup: x.lingkup === 'Semua' ? 'Semua' : 'Departemen' };
    if (r && r.Hak === baru.Hak && r.Lingkup === baru.Lingkup) return;
    sebelum[f] = r ? r.Hak + ' · ' + r.Lingkup : ''; sesudah[f] = baru.Hak + ' · ' + baru.Lingkup;
    if (r) DB.ubah('Akses_Matrix', id, baru); else DB.tambah('Akses_Matrix', Object.assign({ Akses_ID: id, Role_ID: p.role, Fitur: f }, baru));
  });
  audit_(ctx, 'Ubah', 'Matriks akses', p.role, sebelum, sesudah);
  return Object.keys(sesudah).length;
}

/* ===== BukuBesar.gs ===== */
/* ============================================================================
 * BukuBesar.gs — General Ledger: jurnal otomatis dari semua transaksi, jurnal
 * manual ber-approval, tutup periode, laporan keuangan, pajak & BPJS.
 *
 * Tabel Jurnal_GL hanya ditambah (tidak pernah diubah). Saldo per akun per bulan
 * disimpan di Saldo_Akun, sehingga laporan tidak perlu membaca seluruh jurnal.
 * Jurnal dikumpulkan selama transaksi lalu ditulis bersama datanya (flush_).
 * ========================================================================== */
function aksiBukuBesar_() {
  return {
    'akun.list': { f: ['gl', 'kas'], fn: function () { return ringkas_(DB.all('Akun').slice().sort(function (a, b) { return a.Kode_Akun < b.Kode_Akun ? -1 : 1; }).map(function (a) { var o = Object.assign({}, a); o.Kendali = AKUN_KENDALI.indexOf(a.Kode_Akun) > -1 || akunKasApa_(a) ? 1 : 0; return o; }), 'Kode_Akun Nama_Akun Tipe Kelompok Sistem Kendali Status Diubah_Pada'); } },
    'akun.simpan': { f: 'gl', h: 'TU', tulis: true, fn: simpanAkun_ },
    'gl.jurnal': { f: 'gl', fn: daftarJurnal_ },
    'gl.buku': { f: 'gl', fn: bukuBesar_ },
    'gl.neracaSaldo': { f: 'gl', fn: neracaSaldo_ },
    'gl.laporan': { f: 'gl', fn: function (ctx, p) { var b = bulanSah_(p.periode) ? p.periode : hariIni_().slice(0, 7); return { periode: b, status: statusPeriode_(b), lr: labaRugi_(b), neraca: neraca_(b), tren: trenLaba_(b, 6) }; } },
    'gl.periode': { f: 'gl', fn: daftarPeriode_ },
    'gl.cocok': { f: 'gl', fn: cocokGl_ },
    'gl.tutup': { f: 'gl', h: 'AH', tulis: true, fn: tutupPeriode_ },
    'gl.buka': { f: 'gl', h: 'AH', tulis: true, fn: bukaPeriode_ },
    'jurnal.list': { f: 'gl', fn: function (ctx, p) { return daftarDok_('Jurnal_Manual', 'JM_ID No_JM Tanggal Keterangan Total_Nilai Balik No_Jurnal Status', p); } },
    'jurnal.get': { f: 'gl', fn: function (ctx, p) { return bungkusDok_('JM', p.id); } },
    'jurnal.simpan': { f: 'gl', h: 'TU', tulis: true, fn: simpanJm_ },
    'jurnal.ajukan': { f: 'gl', h: 'TU', tulis: true, fn: function (ctx, p) { cekDraf_('JM', p.id); return ajukan_(ctx, 'JM', p.id); } },
    'jurnal.batal': { f: 'gl', h: 'UH', tulis: true, fn: function (ctx, p) { batalkan_(ctx, 'JM', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval']); return true; } },
    'pajak.list': { f: 'pajak', fn: daftarPajak_ },
    'pajak.simpan': { f: 'pajak', h: 'TU', tulis: true, fn: simpanFaktur_ },
    'pajak.setor': { f: 'pajak', h: 'TU', tulis: true, fn: setorPajak_ }
  };
}
var BLN_ID = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
function bulanTeks_(b) { return bulanSah_(b) ? BLN_ID[+b.slice(5) - 1] + ' ' + b.slice(0, 4) : String(b || ''); }
/* Akun yang isinya selalu berasal dari buku pembantu: tidak boleh dijurnal manual */
var AKUN_KENDALI = ['1-1210', '1-1310', '1-1320', '1-1330', '1-1340', '1-1350', '2-1110', '2-1120'];
function akunKasApa_(a) { return !!a && /^1-11(?!99)/.test(a.Kode_Akun); }
function akunKas_(nama) { var a = DB.satu('Akun', function (r) { return /^1-11/.test(r.Kode_Akun) && r.Nama_Akun.toLowerCase() === String(nama).trim().toLowerCase(); }); return a ? a.Kode_Akun : '1-1190'; }
function akunStok_(it) { return { Raw: '1-1310', WIP: '1-1320', FG: '1-1330' }[it && it.Kategori] || '1-1340'; }
/* Setiap nama di daftar AKUN_KAS punya akun GL sendiri (dibuat otomatis) */
function pastikanAkunKas_(ctx) {
  String(konfig_('AKUN_KAS')).split(',').map(function (x) { return x.trim(); }).filter(String).forEach(function (n) {
    if (akunKas_(n) !== '1-1190' || n === 'Kas & Bank Lainnya') return; var i = 1; while (DB.get('Akun', '1-11' + pad_(i, 2)) && i < 90) i++;
    DB.tambah('Akun', { Kode_Akun: '1-11' + pad_(i, 2), Nama_Akun: n, Tipe: 'ASET', Kelompok: 'Aset Lancar', Sistem: true, Status: 'Aktif' }, ctx);
  });
}
function simpanAkun_(ctx, p) {
  var r = ambil_(p, 'Nama_Akun Tipe Kelompok Status'), kode = String(p.Kode_Akun || '').trim(), lama = p.baru ? null : DB.get('Akun', kode); wajib_(Object.assign({ Kode_Akun: kode }, r), { Kode_Akun: 'Kode akun', Nama_Akun: 'Nama akun', Tipe: 'Jenis' });
  if (!/^[1-9]-\d{4}$/.test(kode)) throw tolak_('Kode_Akun', 'Format kode: 6-1270 (satu angka, strip, empat angka).'); if (!KELOMPOK_AKUN[r.Tipe]) throw tolak_('Tipe', 'Pilih jenis akun.'); r.Kelompok = r.Kelompok || KELOMPOK_AKUN[r.Tipe][0]; r.Status = r.Status || 'Aktif';
  if (kode.charAt(0) !== KELOMPOK_AKUN[r.Tipe][1]) throw tolak_('Kode_Akun', 'Akun jenis ini harus diawali ' + KELOMPOK_AKUN[r.Tipe][1] + '-.');
  if (lama) { cekVersi_(lama, p.ver); if (lama.Sistem) { r.Tipe = lama.Tipe; r.Kelompok = lama.Kelompok; r.Status = 'Aktif'; if (akunKasApa_(lama)) r.Nama_Akun = lama.Nama_Akun; } var l = Object.assign({}, lama); audit_(ctx, 'Ubah', 'Akun', kode, l, DB.ubah('Akun', kode, r, ctx)); return { id: kode }; }
  if (DB.get('Akun', kode)) throw tolak_('Kode_Akun', 'Kode ' + kode + ' sudah dipakai.'); DB.tambah('Akun', Object.assign({ Kode_Akun: kode }, r), ctx); audit_(ctx, 'Tambah', 'Akun', kode, null, r); return { id: kode };
}
var KELOMPOK_AKUN = { ASET: ['Aset Lancar', '1'], KEWAJIBAN: ['Kewajiban Lancar', '2'], EKUITAS: ['Ekuitas', '3'], PENDAPATAN: ['Pendapatan', '4'], HPP: ['Harga Pokok Penjualan', '5'], BEBAN: ['Beban Operasional', '6'], PENDAPATAN_LAIN: ['Pendapatan & Beban Lain', '7'], BEBAN_LAIN: ['Pendapatan & Beban Lain', '8'] };

/* ---------- Mesin jurnal ----------
 * catatJurnal_(ctx, { tgl, tipe, no, ket, cc, prj, baris: [[akun, nilai]] }) · nilai plus = debit, minus = kredit */
function catatJurnal_(ctx, o) {
  if (!prop_('GL_MULAI')) return; var t = tglJurnal_(o.tgl || hariIni_()), k = [o.tipe, o.no, t].join('|');
  var j = _JRN[k] = _JRN[k] || { tgl: t, tipe: o.tipe, no: o.no || '', ket: o.ket || '', sumber: o.sumber || 'Otomatis', oleh: ctx && ctx.u ? ctx.u.User_ID : 'SISTEM', b: {}, urut: [] };
  o.baris.forEach(function (b, i) { var n = bulat_(b[1]); if (!n) return; var id = o.sumber === 'Manual' ? 'm' + i : b[0] + '|' + (o.cc || '') + '|' + (o.prj || ''); if (!j.b[id]) { j.b[id] = { a: b[0], n: 0, ket: b[2] || '', cc: b[3] || o.cc || '', prj: b[4] || o.prj || '' }; j.urut.push(id); } j.b[id].n = bulat_(j.b[id].n + n); });
}
function tuangJurnal_() {
  var J = _JRN, ks = Object.keys(J); if (!ks.length) return; _JRN = {}; var no = '';
  ks.forEach(function (k) {
    var j = J[k], b = j.urut.map(function (i) { return j.b[i]; }).filter(function (x) { return x.n; }), sel = bulat_(b.reduce(function (s, x) { return s + x.n; }, 0)); if (!b.length) return;
    if (sel) { if (Math.abs(sel) > 5) catatError_('Kritis', 'Jurnal ' + j.tipe, j.no + ' tidak seimbang ' + sel, j.oleh); b.push({ a: '8-1290', n: -sel, ket: 'Pembulatan', cc: '', prj: '' }); }
    var th = j.tgl.slice(0, 4), id = 'JU-' + th + '-' + pad_(urut_('JU-' + th), 5), per = j.tgl.slice(0, 7); no = id; j.id = id;
    b.sort(function (x, y) { return (x.n > 0 ? 0 : 1) - (y.n > 0 ? 0 : 1); }).forEach(function (x, i) {
      DB.catat('Jurnal_GL', { Baris_ID: id + '-' + pad_(i + 1, 2), No_Jurnal: id, Tanggal: j.tgl, Periode: per, Kode_Akun: x.a, Debit: x.n > 0 ? x.n : 0, Kredit: x.n < 0 ? -x.n : 0, Keterangan: String(x.ket || j.ket).slice(0, 300), Ref_Tipe: j.tipe, Ref_No: j.no, Sumber: j.sumber, Cost_Center_ID: x.cc, Project_ID: x.prj, Dibuat_Oleh: j.oleh, Dibuat_Pada: kini_() });
      tambahSaldo_(per, x.a, x.n > 0 ? x.n : 0, x.n < 0 ? -x.n : 0);
    });
    if (j.tipe === 'JM') { var m = DB.get('Jurnal_Manual', idDariNo_(j.no)); if (m && !m.No_Jurnal) DB.ubah('Jurnal_Manual', m.JM_ID, { No_Jurnal: id }); }
  });
  return no;
}
function tambahSaldo_(per, akun, d, k) {
  var id = per + '|' + akun, r = DB.get('Saldo_Akun', id);
  if (!r && !DB.satu('Saldo_Akun', function (x) { return x.Periode === per; })) DB.all('Akun').forEach(function (a) { if (a.Kode_Akun !== akun) DB.tambah('Saldo_Akun', { Saldo_ID: per + '|' + a.Kode_Akun, Periode: per, Kode_Akun: a.Kode_Akun, Debit: 0, Kredit: 0 }); });   // satu blok per bulan → tulis sekali
  if (r) DB.ubah('Saldo_Akun', id, { Debit: bulat_(r.Debit + d), Kredit: bulat_(r.Kredit + k) }); else DB.tambah('Saldo_Akun', { Saldo_ID: id, Periode: per, Kode_Akun: akun, Debit: d, Kredit: k });
}
function statusPeriode_(per) { var r = DB.get('Periode_Akuntansi', per); return r && r.Status === 'Ditutup' ? 'Ditutup' : 'Terbuka'; }
function tglJurnal_(t) { t = String(t).slice(0, 10); return statusPeriode_(t.slice(0, 7)) === 'Ditutup' ? hariIni_() : t; }          // dokumen bulan tertutup → dijurnal hari ini
function cekPeriode_(t, kolom) { if (prop_('GL_MULAI') && statusPeriode_(String(t).slice(0, 7)) === 'Ditutup') throw tolak_(kolom || 'Tanggal', 'Periode ' + bulanTeks_(String(t).slice(0, 7)) + ' sudah ditutup. Pakai tanggal bulan berjalan.'); return t; }

/* ---------- Jurnal otomatis ---------- */
function jurnalStok_(ctx, m, it, nilai) {                             // dipanggil mutasi_: setiap gerakan stok = satu pasang jurnal
  if (!nilai || m.Jenis === 'Transfer' || !prop_('GL_MULAI')) return; var tipe = m.Ref_Tipe, lawan = m.Akun || { GRN: '2-1120', WO: '1-1350', DO: '5-1110', NCR: '5-1210', ATK: '6-1230', ADJ: m.Ref_No === 'STOK-AWAL' ? '3-1900' : '8-1210' }[tipe] || '8-1210';
  catatJurnal_(ctx, { tipe: tipe, no: m.Ref_No, ket: { GRN: 'Penerimaan barang ', WO: 'Produksi ', DO: 'Pengiriman ', NCR: 'Keputusan ', ATK: 'Pemakaian ATK ' }[tipe] ? { GRN: 'Penerimaan barang ', WO: 'Produksi ', DO: 'Pengiriman ', NCR: 'Keputusan ', ATK: 'Pemakaian ATK ' }[tipe] + m.Ref_No : 'Penyesuaian stok ' + m.Ref_No, baris: [[akunStok_(it), nilai], [lawan, -nilai]] });
  if (tipe === 'WO') geserWip_(idDariNo_(m.Ref_No), -nilai);
}
function geserWip_(woId, n) { var w = DB.get('Work_Order_H', woId); if (w) DB.ubah('Work_Order_H', woId, { Nilai_WIP: bulat_(num_(w.Nilai_WIP) + n) }); }
function jurnalWip_(ctx, w, nilai, lawan, ket) { if (!nilai || !prop_('GL_MULAI')) return; catatJurnal_(ctx, { tipe: 'WO', no: w.No_WO, ket: ket, prj: w.Project_ID, baris: [['1-1350', nilai], [lawan, -nilai]] }); geserWip_(w.WO_ID, nilai); }
function tutupWip_(ctx, w) {                                          // sisa pembulatan biaya WO → selisih produksi
  if (!prop_('GL_MULAI')) return; var r = DB.get('Work_Order_H', w.WO_ID), n = num_(r.Nilai_WIP); if (!n) return;
  catatJurnal_(ctx, { tipe: 'WO', no: w.No_WO, ket: 'Selisih biaya ' + w.No_WO, baris: [['5-1310', n], ['1-1350', -n]] }); DB.ubah('Work_Order_H', w.WO_ID, { Nilai_WIP: 0 });
}
function hargaPo_(d) { return bulat_(num_(d.Harga) * (1 - num_(d.Diskon_Persen) / 100)); }
function apDisetujui_(ctx, a) { jurnalAp_(ctx, a, 1); }
function jurnalAp_(ctx, a, arah) {
  if (!prop_('GL_MULAI')) return; var g = detail_('AP_Invoice_D', 'AP_ID', a.AP_ID).reduce(function (s, x) { return s + x.Qty * hargaPo_(DB.get('PO_D', x.PO_D_ID) || {}); }, 0), t = arah > 0 ? a.Tanggal : hariIni_(); g = bulat_(g);
  catatJurnal_(ctx, { tgl: t, tipe: 'AP', no: a.No_AP, ket: (arah > 0 ? 'Invoice ' : 'Pembatalan invoice ') + a.No_Invoice_Vendor + ' · ' + pihak_('AP', a), baris: [['2-1120', g * arah], ['1-1410', a.Pajak * arah], ['5-1310', bulat_(a.Subtotal - g) * arah], ['2-1110', -a.Total_Nilai * arah]] });
  pajakDok_(ctx, 'Masukan', 'AP', a.AP_ID, a.No_AP, a.Vendor_ID, t, a.Subtotal, a.Pajak, arah);
}
function jurnalAr_(ctx, a) {
  var k = a.Kurs || 1, dpp = bulat_(a.Subtotal * k), pj = bulat_(a.Pajak * k); catatJurnal_(ctx, { tgl: a.Tanggal, tipe: 'AR', no: a.No_AR, ket: 'Invoice ' + a.No_AR + ' · ' + pihak_('AR', a), baris: [['1-1210', bulat_(a.Total_Nilai * k)], ['4-1110', -dpp], ['2-1210', -bulat_(bulat_(a.Total_Nilai * k) - dpp)]] });
  if (pj && prop_('GL_MULAI')) pajakDok_(ctx, 'Keluaran', 'AR', a.AR_ID, a.No_AR, a.Customer_ID, a.Tanggal, dpp, pj, 1);
}
function pajakDok_(ctx, arah, tipe, id, no, lawan, tgl, dpp, nilai, tanda) {
  if (!nilai) return; var pid = 'PJK-' + id, r = DB.get('Pajak', pid); if (tanda < 0) { if (r) DB.ubah('Pajak', pid, { Status: 'Batal' }, ctx); return; }
  var isi = { Masa: tglJurnal_(tgl).slice(0, 7), Jenis: 'PPN', Arah: arah, Ref_Tipe: tipe, Ref_ID: id, Ref_No: no, Lawan_ID: lawan, DPP: dpp, Nilai: nilai, Status: 'Terbuka' }; if (r) DB.ubah('Pajak', pid, isi, ctx); else DB.tambah('Pajak', Object.assign({ Pajak_ID: pid }, isi), ctx);
}
/* Saldo awal: dijalankan otomatis pada transaksi pertama setelah pembaruan ke v2 */
function mulaiGl_(ctx) {
  if (!prop_('SS_HR_GA') || !DB.all('Akun').length) return; var t = hariIni_(), b = {}, t0 = function (a, n) { n = bulat_(n); if (n) b[a] = bulat_((b[a] || 0) + n); }, bln = t.slice(0, 7);
  DB.all('Kas_Bank').forEach(function (k) { t0(akunKas_(k.Akun), k.Jenis === 'Masuk' ? k.Nilai : -k.Nilai); });
  DB.all('AR_Invoice').forEach(function (a) { if (['Terbit', 'Dibayar Sebagian'].indexOf(a.Status) > -1) t0('1-1210', (a.Total_Nilai - a.Diterima) * (a.Kurs || 1)); });
  DB.all('AP_Invoice').forEach(function (a) { if (['Siap Dibayar', 'Dibayar Sebagian'].indexOf(a.Status) > -1) t0('2-1110', -(a.Total_Nilai - a.Dibayar)); });
  var bt = peta_(DB.all('Batch'), 'No_Batch'); DB.all('Stok_Saldo').forEach(function (s) { t0(akunStok_(DB.get('Item', s.Item_ID)), s.Qty * num_((bt[s.No_Batch] || {}).Harga_Satuan)); }); t0('2-1120', -grni_());
  DB.all('Work_Order_H').forEach(function (w) { if (['Berjalan', 'Menunggu QC'].indexOf(w.Status) < 0) return; var n = bulat_(w.Biaya_Material_Aktual + w.Biaya_Tenaga_Aktual + w.Biaya_Overhead_Aktual); if (w.Jenis === 'Rework' && w.NCR_ID) n += num_((DB.get('NCR', w.NCR_ID) || {}).Total_Nilai); DB.ubah('Work_Order_H', w.WO_ID, { Nilai_WIP: n }); t0('1-1350', n); });
  setProp_('GL_MULAI', t); var baris = Object.keys(b).map(function (a) { return [a, b[a]]; });
  DB.all('AR_Invoice').forEach(function (a) { if (a.Tanggal.slice(0, 7) === bln && ['Draft', 'Dibatalkan'].indexOf(a.Status) < 0 && a.Pajak) { var n = bulat_(a.Pajak * (a.Kurs || 1)); baris.push(['2-1210', -n]); pajakDok_(ctx, 'Keluaran', 'AR', a.AR_ID, a.No_AR, a.Customer_ID, a.Tanggal, bulat_(a.Subtotal * (a.Kurs || 1)), n, 1); } });
  DB.all('AP_Invoice').forEach(function (a) { if (a.Tanggal.slice(0, 7) === bln && ['Siap Dibayar', 'Dibayar Sebagian', 'Lunas'].indexOf(a.Status) > -1 && a.Pajak) { baris.push(['1-1410', a.Pajak]); pajakDok_(ctx, 'Masukan', 'AP', a.AP_ID, a.No_AP, a.Vendor_ID, a.Tanggal, a.Subtotal, a.Pajak, 1); } });
  if (baris.length) { baris.push(['3-1900', -jumlah_(baris, function (x) { return x[1]; })]); catatJurnal_(ctx, { tgl: t, tipe: 'SALDO', no: 'SALDO-AWAL', ket: 'Saldo awal dari data QIS ONE sebelum buku besar aktif', baris: baris }); }
  audit_(ctx, 'Tambah', 'Buku besar dimulai', t);
}
/* Barang sudah diterima tetapi invoice-nya belum disetujui */
function grni_() {
  var n = 0, ncr = {}; DB.all('NCR').forEach(function (x) { if (x.Status === 'Selesai' && x.Ref_Tipe === 'GRN' && (x.Keputusan === 'Reject' || x.Keputusan === 'Retur Vendor')) ncr[x.QC_ID] = 1; });
  DB.all('GRN_D').forEach(function (d) { n += bulat_(d.Harga * d.Qty) - (d.QC_ID && ncr[d.QC_ID] ? bulat_(d.Qty_Tolak * d.Harga) : 0); });
  var ok = {}; DB.all('AP_Invoice').forEach(function (a) { if (['Siap Dibayar', 'Dibayar Sebagian', 'Lunas'].indexOf(a.Status) > -1) ok[a.AP_ID] = 1; }); DB.all('AP_Invoice_D').forEach(function (d) { if (ok[d.AP_ID] && !d.Hapus) n -= d.Qty * hargaPo_(DB.get('PO_D', d.PO_D_ID) || {}); }); return bulat_(n);
}

/* ---------- Jurnal manual ---------- */
function simpanJm_(ctx, p) {
  var h = p.h || {}; wajib_(h, { Tanggal: 'Tanggal', Keterangan: 'Keterangan' }); cekTanggalDok_(h.Tanggal); cekPeriode_(h.Tanggal); var td = 0, tk = 0;
  var d = (p.d || []).filter(function (b) { return b.Kode_Akun || num_(b.Debit) || num_(b.Kredit); }).map(function (b, i) {
    var a = DB.get('Akun', b.Kode_Akun), D1 = bulat_(b.Debit), K1 = bulat_(b.Kredit), ke = 'Baris ' + (i + 1) + ': '; if (!a || a.Status === 'Nonaktif') throw galat_('VALIDATION', ke + 'pilih akun.'); if (AKUN_KENDALI.indexOf(a.Kode_Akun) > -1) throw galat_('VALIDATION', ke + a.Nama_Akun + ' terisi otomatis dari transaksi, tidak bisa dijurnal manual.'); if (akunKasApa_(a)) throw galat_('VALIDATION', ke + 'catat perubahan ' + a.Nama_Akun + ' lewat menu Kas & Bank.');
    if (D1 < 0 || K1 < 0 || D1 && K1 || !D1 && !K1) throw galat_('VALIDATION', ke + 'isi salah satu, debit atau kredit.'); td += D1; tk += K1; return { Detail_ID: b.Detail_ID, Kode_Akun: a.Kode_Akun, Debit: D1, Kredit: K1, Keterangan: String(b.Keterangan || '').slice(0, 200), Cost_Center_ID: b.Cost_Center_ID || '', Project_ID: b.Project_ID || '' };
  });
  if (d.length < 2) throw galat_('VALIDATION', 'Jurnal minimal dua baris.'); if (Math.abs(td - tk) > 0.004) throw galat_('VALIDATION', 'Debit ' + rupiah_(td) + ' dan kredit ' + rupiah_(tk) + ' belum sama. Selisih ' + rupiah_(Math.abs(td - tk)) + '.');
  var row = simpanHeader_(ctx, 'JM', p.id, { Tanggal: h.Tanggal, Keterangan: String(h.Keterangan).slice(0, 300), Total_Nilai: bulat_(td), Balik: h.Balik === true, Departemen: 'FIN', Catatan: h.Catatan || '', Lampiran: lampiran_(h.Lampiran) }, p.ver); simpanDetail_('Jurnal_Manual_D', 'JM_ID', row.JM_ID, d);
  var o = { id: row.JM_ID, no: row.No_JM, status: row.Status }; if (p.ajukan) o.status = ajukan_(ctx, 'JM', row.JM_ID).status; return o;
}
function postingJm_(ctx, r, arah, tgl) { catatJurnal_(ctx, { tgl: tgl || r.Tanggal, tipe: arah < 0 ? 'JM-BALIK' : 'JM', no: r.No_JM, ket: (arah < 0 ? 'Pembalik: ' : '') + r.Keterangan, sumber: 'Manual', baris: detail_('Jurnal_Manual_D', 'JM_ID', r.JM_ID).map(function (d) { return [d.Kode_Akun, (d.Debit - d.Kredit) * arah, d.Keterangan, d.Cost_Center_ID, d.Project_ID]; }) }); }
function jmDisetujui_(ctx, r) { postingJm_(ctx, r, 1); }
function balikJurnal_() {                                             // pemicu harian: jurnal akrual dibalik di bulan berikutnya
  var b = hariIni_().slice(0, 7); kunci_(function () { DB.cari('Jurnal_Manual', function (r) { return r.Status === 'Diposting' && r.Balik && r.Tanggal.slice(0, 7) < b; }).forEach(function (r) { var ctx = { u: DB.get('Users', r.Dibuat_Oleh) }; postingJm_(ctx, r, -1, b + '-01'); DB.ubah('Jurnal_Manual', r.JM_ID, { Balik: false, Catatan: (r.Catatan ? r.Catatan + ' · ' : '') + 'Dibalik otomatis ' + b + '-01' }); audit_(null, 'Tambah', 'Jurnal pembalik', r.No_JM); }); });
}

/* ---------- Baca jurnal per rentang bulan tanpa memuat seluruh tabel ---------- */
function jurnalRentang_(a, b) {
  var key = 'jg_' + a + '_' + b + '_' + versi_('tab_Jurnal_GL'), hit = CacheX.get(key); if (hit) return hit; var s = skema_('Jurnal_GL'), sh = sheet_('Jurnal_GL'), n = sh.getLastRow() - 1, rows = []; if (n < 1) return rows;
  var per = sh.getRange(2, s.kol.indexOf('Periode') + 1, n, 1).getValues(), x = -1, y = -1; for (var i = 0; i < n; i++) { var v = masuk_(per[i][0]).slice(0, 7); if (v >= a && v <= b) { if (x < 0) x = i; y = i; } }
  if (x > -1) rows = sh.getRange(x + 2, 1, y - x + 1, s.kol.length).getValues().map(function (r) { return keObjek_(s.kol, r.map(function (v, j) { return masuk_(v, s.tipe[s.kol[j]]); }), s); }).filter(function (r) { r.Periode = r.Periode.slice(0, 7); return r.Periode >= a && r.Periode <= b; });
  CacheX.put(key, rows, 3600); return rows;
}
function daftarJurnal_(ctx, p) {
  var b = bulanSah_(p.periode) ? p.periode : hariIni_().slice(0, 7), m = {}, o = []; jurnalRentang_(b, b).forEach(function (r) { var j = m[r.No_Jurnal]; if (!j) { j = m[r.No_Jurnal] = { no: r.No_Jurnal, tgl: r.Tanggal, ket: r.Keterangan, tipe: r.Ref_Tipe, ref: r.Ref_No, sumber: r.Sumber, oleh: r.Dibuat_Oleh, total: 0, b: [] }; o.push(j); } j.total = bulat_(j.total + r.Debit); j.b.push([r.Kode_Akun, r.Debit, r.Kredit, r.Sumber === 'Manual' ? r.Keterangan : '']); });
  return { periode: b, status: statusPeriode_(b), total: o.length, jurnal: o.reverse().slice(0, 1500) };
}
/* {akun: saldo debit−kredit} untuk rentang bulan (kosong = sejak awal) */
function saldoAkun_(dari, sampai) { var m = {}; DB.all('Saldo_Akun').forEach(function (r) { if (dari && r.Periode < dari || r.Periode > sampai) return; m[r.Kode_Akun] = bulat_((m[r.Kode_Akun] || 0) + r.Debit - r.Kredit); }); return m; }
function bukuBesar_(ctx, p) {
  var a = DB.get('Akun', p.akun), b = bulanSah_(p.sampai) ? p.sampai : hariIni_().slice(0, 7), d = bulanSah_(p.dari) && p.dari <= b ? p.dari : b; if (!a) throw galat_('TIDAK_ADA', 'Akun tidak ditemukan.'); if (d < bulanLalu_(b, 11)) d = bulanLalu_(b, 11);
  var awal = saldoAkun_('', bulanLalu_(d))[a.Kode_Akun] || 0, s = awal, rows = jurnalRentang_(d, b).filter(function (r) { return r.Kode_Akun === a.Kode_Akun; }).sort(function (x, y) { return x.Tanggal < y.Tanggal ? -1 : x.Tanggal > y.Tanggal ? 1 : x.No_Jurnal < y.No_Jurnal ? -1 : 1; }).map(function (r) { s = bulat_(s + r.Debit - r.Kredit); r.Saldo = s; return r; });
  var o = ringkas_(rows.slice(-3000), 'Tanggal No_Jurnal Keterangan Ref_Tipe Ref_No Debit Kredit Saldo'); return { akun: ambil_(a, 'Kode_Akun Nama_Akun Tipe Kelompok'), dari: d, sampai: b, awal: awal, akhir: s, debit: bulat_(jumlah_(rows, 'Debit')), kredit: bulat_(jumlah_(rows, 'Kredit')), rows: o };
}
function neracaSaldo_(ctx, p) {
  var b = bulanSah_(p.periode) ? p.periode : hariIni_().slice(0, 7), aw = saldoAkun_('', bulanLalu_(b)), kini = {}; DB.all('Saldo_Akun').forEach(function (r) { if (r.Periode === b) kini[r.Kode_Akun] = r; });
  return { periode: b, status: statusPeriode_(b), rows: ringkas_(DB.all('Akun').slice().sort(function (x, y) { return x.Kode_Akun < y.Kode_Akun ? -1 : 1; }).map(function (a) { var k = kini[a.Kode_Akun] || { Debit: 0, Kredit: 0 }, s = aw[a.Kode_Akun] || 0; return { Kode_Akun: a.Kode_Akun, Nama_Akun: a.Nama_Akun, Kelompok: a.Kelompok, Awal: s, Debit: k.Debit, Kredit: k.Kredit, Akhir: bulat_(s + k.Debit - k.Kredit) }; }).filter(function (r) { return r.Awal || r.Debit || r.Kredit; }), 'Kode_Akun Nama_Akun Kelompok Awal Debit Kredit Akhir') };
}
function tipeAkun_() { var m = {}; DB.all('Akun').forEach(function (a) { m[a.Kode_Akun] = a; }); return m; }
function laba_(s, T) { return bulat_(-Object.keys(s).reduce(function (t, k) { var a = T[k]; return t + (a && /^[4-8]/.test(k) ? s[k] : 0); }, 0)); }
/* Laba rugi bulan ini dibanding bulan lalu, dan kumulatif sejak Januari */
function labaRugi_(b) {
  var T = tipeAkun_(), S = [saldoAkun_(b, b), saldoAkun_(bulanLalu_(b), bulanLalu_(b)), saldoAkun_(b.slice(0, 4) + '-01', b)], bagian = [['PENDAPATAN', 'Pendapatan', -1], ['HPP', 'Harga Pokok Penjualan', 1], ['BEBAN', 'Beban Operasional', 1], ['PENDAPATAN_LAIN', 'Pendapatan Lain', -1], ['BEBAN_LAIN', 'Beban Lain', 1]], tot = {};
  var o = bagian.map(function (g) { var rows = Object.keys(T).filter(function (k) { return T[k].Tipe === g[0] && S.some(function (s) { return s[k]; }); }).sort().map(function (k) { return [k, T[k].Nama_Akun].concat(S.map(function (s) { return bulat_((s[k] || 0) * g[2]); })); }), t = [2, 3, 4].map(function (i) { return bulat_(rows.reduce(function (x, r) { return x + r[i]; }, 0)); }); tot[g[0]] = t; return { nama: g[1], tipe: g[0], baris: rows, total: t }; });
  var h = function (f) { return [0, 1, 2].map(function (i) { return bulat_(f(i)); }); }, kotor = h(function (i) { return tot.PENDAPATAN[i] - tot.HPP[i]; }), op = h(function (i) { return kotor[i] - tot.BEBAN[i]; }), bersih = h(function (i) { return op[i] + tot.PENDAPATAN_LAIN[i] - tot.BEBAN_LAIN[i]; }); return { bagian: o, kotor: kotor, operasi: op, bersih: bersih, jual: tot.PENDAPATAN };
}
function neraca_(b) {
  var T = tipeAkun_(), S = [saldoAkun_('', b), saldoAkun_('', bulanLalu_(b))], P = [b, bulanLalu_(b)], g = {}, urut = [];
  Object.keys(T).sort().forEach(function (k) { var a = T[k]; if (!/^[123]/.test(k) || !S.some(function (s) { return s[k]; })) return; if (!g[a.Kelompok]) { g[a.Kelompok] = { nama: a.Kelompok, tipe: a.Tipe, baris: [] }; urut.push(a.Kelompok); } var t = a.Tipe === 'ASET' ? 1 : -1; g[a.Kelompok].baris.push([k, a.Nama_Akun].concat(S.map(function (s) { return bulat_((s[k] || 0) * t); }))); });
  var kini = P.map(function (x) { return laba_(saldoAkun_(x.slice(0, 4) + '-01', x), T); }), lalu = P.map(function (x) { return laba_(saldoAkun_('', (x.slice(0, 4) - 1) + '-12'), T); }); if (!g.Ekuitas) { g.Ekuitas = { nama: 'Ekuitas', tipe: 'EKUITAS', baris: [] }; urut.push('Ekuitas'); } if (lalu[0] || lalu[1]) g.Ekuitas.baris.push(['', 'Laba tahun-tahun lalu'].concat(lalu)); g.Ekuitas.baris.push(['', 'Laba tahun berjalan'].concat(kini));
  var o = urut.map(function (k) { var x = g[k]; x.total = [2, 3].map(function (i) { return bulat_(x.baris.reduce(function (s, r) { return s + r[i]; }, 0)); }); return x; }), j = function (f) { return [0, 1].map(function (i) { return bulat_(o.filter(f).reduce(function (s, x) { return s + x.total[i]; }, 0)); }); }, as = j(function (x) { return x.tipe === 'ASET'; }), ps = j(function (x) { return x.tipe !== 'ASET'; }); return { kelompok: o, aset: as, pasiva: ps, seimbang: Math.abs(as[0] - ps[0]) < 1 };
}
function trenLaba_(b, n) { var T = tipeAkun_(), bl = bulanDaftar_(b + '-01', n); return { bulan: bl, jual: bl.map(function (x) { var s = saldoAkun_(x, x); return Math.round(-Object.keys(s).reduce(function (t, k) { return t + (/^4/.test(k) ? s[k] : 0); }, 0)); }), laba: bl.map(function (x) { return Math.round(laba_(saldoAkun_(x, x), T)); }) }; }

/* ---------- Pencocokan buku pembantu dengan buku besar ---------- */
function cocokGl_() {
  if (!prop_('GL_MULAI')) return { mulai: '', baris: [] }; var s = saldoAkun_('', '9999-12'), o = [], T = function (nama, akun, n, tanda) { var g = bulat_((s[akun] || 0) * (tanda || 1)); o.push([nama, akun, bulat_(n), g, bulat_(n - g)]); }, kas = {};
  DB.all('Kas_Bank').forEach(function (k) { var a = akunKas_(k.Akun); kas[a] = (kas[a] || 0) + (k.Jenis === 'Masuk' ? k.Nilai : -k.Nilai); }); DB.all('Akun').forEach(function (a) { if (akunKasApa_(a) && (kas[a.Kode_Akun] || s[a.Kode_Akun])) T(a.Nama_Akun, a.Kode_Akun, kas[a.Kode_Akun] || 0); });
  T('Piutang usaha', '1-1210', DB.all('AR_Invoice').reduce(function (t, a) { return t + (['Terbit', 'Dibayar Sebagian'].indexOf(a.Status) > -1 ? (a.Total_Nilai - a.Diterima) * (a.Kurs || 1) : 0); }, 0));
  var st = {}, bt = peta_(DB.all('Batch'), 'No_Batch'); DB.all('Stok_Saldo').forEach(function (x) { var a = akunStok_(DB.get('Item', x.Item_ID)); st[a] = (st[a] || 0) + x.Qty * num_((bt[x.No_Batch] || {}).Harga_Satuan); }); [['Bahan baku', '1-1310'], ['Setengah jadi', '1-1320'], ['Barang jadi', '1-1330'], ['Penunjang & ATK', '1-1340']].forEach(function (x) { T('Persediaan ' + x[0].toLowerCase(), x[1], st[x[1]] || 0); });
  T('Barang dalam proses', '1-1350', jumlah_(DB.all('Work_Order_H'), 'Nilai_WIP')); T('Hutang usaha', '2-1110', DB.all('AP_Invoice').reduce(function (t, a) { return t + (['Siap Dibayar', 'Dibayar Sebagian'].indexOf(a.Status) > -1 ? a.Total_Nilai - a.Dibayar : 0); }, 0), -1); T('Barang diterima belum ditagih', '2-1120', grni_(), -1);
  return { mulai: prop_('GL_MULAI'), baris: o };
}

/* ---------- Tutup periode ---------- */
function daftarPeriode_() {
  var m = {}; DB.all('Saldo_Akun').forEach(function (r) { m[r.Periode] = 1; }); var kini = hariIni_().slice(0, 7); m[kini] = 1; var buka = Object.keys(m).sort().filter(function (b) { return statusPeriode_(b) === 'Terbuka'; })[0];
  return { berikut: buka, cek: buka && buka < kini ? cekTutup_(buka) : [], rows: Object.keys(m).sort().reverse().map(function (b) { var r = DB.get('Periode_Akuntansi', b) || {}; return { Periode: b, Status: statusPeriode_(b), Ditutup_Oleh: r.Ditutup_Oleh || '', Ditutup_Pada: r.Ditutup_Pada || '', Catatan: r.Catatan || '' }; }) };
}
function cekTutup_(b) {                                               // hal yang sebaiknya dibereskan sebelum menutup
  var o = [], n = function (t, f, teks, link) { var c = DB.cari(t, f).length; if (c) o.push({ n: c, teks: teks, link: link }); }, di = function (t) { return String(t).slice(0, 7) === b; };
  n('AR_Invoice', function (r) { return r.Status === 'Draft' && di(r.Dibuat_Pada); }, 'draf invoice customer belum diterbitkan', '#/ar?status=Draft'); n('AP_Invoice', function (r) { return ['Draft', 'Menunggu Approval'].indexOf(r.Status) > -1 && di(r.Tanggal); }, 'invoice vendor belum disetujui', '#/ap'); n('Jurnal_Manual', function (r) { return ['Draft', 'Menunggu Approval'].indexOf(r.Status) > -1 && di(r.Tanggal); }, 'jurnal manual belum diposting', '#/jurnal');
  if (DB.cari('Karyawan_Detail', function (r) { return r.Gaji_Pokok > 0; }).length && !DB.satu('Payroll_H', function (r) { return r.Periode === b && ['Disetujui', 'Dibayar'].indexOf(r.Status) > -1; })) o.push({ n: 1, teks: 'payroll bulan ini belum final', link: '#/payroll' });
  n('Aset', function (r) { return r.Status === 'Aktif' && r.Umur_Bulan > 0 && r.Tgl_Perolehan.slice(0, 7) <= b && (r.Susut_Terakhir || '') < b && r.Akumulasi < r.Nilai_Perolehan - r.Nilai_Sisa - 1; }, 'aset belum disusutkan', '#/aset'); var c = cocokGl_().baris.filter(function (x) { return Math.abs(x[4]) > 100; }).length; if (c) o.push({ n: c, teks: 'saldo berbeda dengan buku pembantu', link: '#/gl?t=cocok' }); return o;
}
function tutupPeriode_(ctx, p) {
  var b = p.periode, d = daftarPeriode_(); if (!bulanSah_(b) || b >= hariIni_().slice(0, 7)) throw galat_('VALIDATION', 'Hanya bulan yang sudah lewat yang bisa ditutup.'); if (statusPeriode_(b) === 'Ditutup') throw galat_('KONFLIK', bulanTeks_(b) + ' sudah ditutup.'); if (d.berikut < b) throw galat_('KONFLIK', 'Tutup ' + bulanTeks_(d.berikut) + ' lebih dahulu.');
  var isi = { Status: 'Ditutup', Ditutup_Oleh: ctx.u.User_ID, Ditutup_Pada: kini_(), Catatan: String(p.catatan || '').slice(0, 300) }; if (DB.get('Periode_Akuntansi', b)) DB.ubah('Periode_Akuntansi', b, isi); else DB.tambah('Periode_Akuntansi', Object.assign({ Periode: b }, isi)); audit_(ctx, 'Ubah', 'Tutup periode', b, null, { catatan: isi.Catatan }); return { periode: b };
}
function bukaPeriode_(ctx, p) {
  var t = DB.cari('Periode_Akuntansi', function (r) { return r.Status === 'Ditutup'; }).map(function (r) { return r.Periode; }).sort().pop(); if (!t || p.periode !== t) throw galat_('KONFLIK', 'Hanya periode tertutup terakhir (' + bulanTeks_(t) + ') yang bisa dibuka kembali.'); if (String(p.alasan || '').trim().length < 3) throw tolak_('alasan', 'Alasan wajib diisi.');
  DB.ubah('Periode_Akuntansi', t, { Status: 'Terbuka', Catatan: 'Dibuka kembali: ' + String(p.alasan).slice(0, 250) }); audit_(ctx, 'Ubah', 'Buka periode', t, null, { alasan: p.alasan }); return { periode: t };
}

/* ---------- Pajak & BPJS ---------- */
/* PPh 21 bersih satu masa. Desember bisa minus (kelebihan potong dikembalikan ke karyawan); minusnya mengurangi setoran masa berikutnya. */
function pphMasa_(masa, d) {
  var n = jumlah_(DB.cari('Payroll_H', function (r) { return r.Periode === masa && ['Disetujui', 'Dibayar'].indexOf(r.Status) > -1; }), 'Total_PPh'), l = (d || 0) < 6 ? pphMasa_(bulanLalu_(masa), (d || 0) + 1).bersih : 0;
  return { kotor: n, kom: l < 0 ? -l : 0, bersih: bulat_(n + Math.min(0, l), 0) };
}
function rekapPajak_(masa) {
  var K = 0, M = 0, o = {}; DB.all('Pajak').forEach(function (r) { if (r.Masa !== masa || r.Status === 'Batal') return; if (r.Arah === 'Setor') { o[r.Jenis] = r; return; } if (r.Arah === 'Keluaran') K += r.Nilai; else M += r.Nilai; });
  var lalu = DB.satu('Pajak', function (r) { return r.Arah === 'Setor' && r.Jenis === 'PPN' && r.Masa === bulanLalu_(masa) && r.Status !== 'Batal'; }), kom = lalu ? num_(lalu.Kompensasi) : 0, pay = DB.cari('Payroll_H', function (r) { return r.Periode === masa && ['Disetujui', 'Dibayar'].indexOf(r.Status) > -1; }), pph = pphMasa_(masa);
  return { masa: masa, keluaran: bulat_(K, 0), masukan: bulat_(M, 0), kompensasi: kom, ppn: bulat_(K - M - kom, 0), pph: pph.bersih, pphKom: pph.kom, bpjs: bulat_(jumlah_(pay, 'Total_BPJS') + jumlah_(pay, 'Total_BPJS_Persh'), 0), setor: { PPN: o.PPN ? ambil_(o.PPN, 'Nilai Kompensasi NTPN Tgl_Setor') : null, 'PPh 21': o['PPh 21'] ? ambil_(o['PPh 21'], 'Nilai NTPN Tgl_Setor') : null, BPJS: o.BPJS ? ambil_(o.BPJS, 'Nilai NTPN Tgl_Setor') : null } };
}
function daftarPajak_(ctx, p) {
  var b = bulanDaftar_(hariIni_(), 12), m = bulanSah_(p.masa) ? p.masa : ''; return { rekap: b.map(rekapPajak_).filter(function (r) { return r.keluaran || r.masukan || r.pph || r.bpjs || r.kompensasi || r.setor.PPN; }).reverse(), faktur: ringkas_(DB.cari('Pajak', function (r) { return r.Arah !== 'Setor' && r.Status !== 'Batal' && (m ? r.Masa === m : r.Masa >= b[0]); }).reverse(), 'Pajak_ID Masa Arah Ref_Tipe Ref_ID Ref_No Lawan_ID No_Faktur Tgl_Faktur DPP Nilai Status Diubah_Pada') };
}
function simpanFaktur_(ctx, p) {
  var r = DB.get('Pajak', p.Pajak_ID); if (!r || r.Arah === 'Setor') throw galat_('TIDAK_ADA', 'Data pajak tidak ditemukan.'); cekVersi_(r, p.ver); var no = String(p.No_Faktur || '').trim(); if (no && no.replace(/\D/g, '').length < 13) throw tolak_('No_Faktur', 'Nomor faktur pajak minimal 13 angka.'); if (no && DB.satu('Pajak', function (x) { return x.No_Faktur === no && x.Pajak_ID !== r.Pajak_ID && x.Status !== 'Batal'; })) throw tolak_('No_Faktur', 'Nomor faktur ini sudah dipakai.');
  var l = Object.assign({}, r); audit_(ctx, 'Ubah', 'Faktur pajak', r.Ref_No, l, DB.ubah('Pajak', r.Pajak_ID, { No_Faktur: no, Tgl_Faktur: tglSah_(p.Tgl_Faktur) ? p.Tgl_Faktur : '' }, ctx)); return true;
}
function setorPajak_(ctx, p) {
  var J = p.Jenis, m = p.Masa, t = cekPeriode_(cekTanggalDok_(p.Tanggal)); if (['PPN', 'PPh 21', 'BPJS'].indexOf(J) < 0) throw tolak_('Jenis', 'Pilih jenis setoran.'); if (!bulanSah_(m) || m > t.slice(0, 7)) throw tolak_('Masa', 'Masa tidak valid.'); var r = rekapPajak_(m); if (r.setor[J]) throw galat_('KONFLIK', J + ' masa ' + bulanTeks_(m) + ' sudah dicatat.');
  var n = J === 'PPN' ? r.ppn : J === 'PPh 21' ? r.pph : r.bpjs, id = 'STR-' + J.replace(/\W/g, '') + '-' + m, no = id, baris, kom = 0; if (J !== 'PPN' && n <= 0) throw galat_('VALIDATION', 'Tidak ada ' + J + ' yang harus disetor untuk ' + bulanTeks_(m) + '.'); if (J === 'PPN' && !r.keluaran && !r.masukan) throw galat_('VALIDATION', 'Belum ada PPN di masa ini.');
  if (J === 'PPN') { if (n < 0) { kom = -n; n = 0; } baris = [['2-1210', r.keluaran], ['1-1410', -(r.keluaran - n)]]; } else baris = [[J === 'BPJS' ? '2-1230' : '2-1220', n]];
  if (n > 0) { if (!p.Rekening) throw tolak_('Rekening', 'Pilih akun kas/bank.'); baris.push([akunKas_(p.Rekening), -n]); catatKas_(ctx, { Tanggal: t, Jenis: 'Keluar', Akun: p.Rekening, Kategori: J === 'BPJS' ? 'BPJS' : 'Pajak', Keterangan: 'Setoran ' + J + ' ' + bulanTeks_(m), Ref_Tipe: 'PAJAK', Ref_No: no, Nilai: n, Kode_Akun: baris[0][0] }); }
  catatJurnal_(ctx, { tgl: t, tipe: 'PAJAK', no: no, ket: (n > 0 ? 'Setoran ' : 'Kompensasi ') + J + ' ' + bulanTeks_(m), baris: baris });
  DB.tambah('Pajak', { Pajak_ID: id, Masa: m, Jenis: J, Arah: 'Setor', Ref_No: no, Nilai: n, Kompensasi: kom, NTPN: String(p.NTPN || '').trim().slice(0, 40), Tgl_Setor: t, Rekening: p.Rekening || '', Status: 'Disetor' }, ctx); audit_(ctx, 'Tambah', 'Setoran ' + J, m, null, { nilai: n, ntpn: p.NTPN || '' }); return { id: id, nilai: n, kompensasi: kom };
}

/* ===== Dasbor.gs ===== */
/* ============================================================================
 * Dasbor.gs — dashboard Direksi, Departemen, Staf + pencarian global
 * ========================================================================== */
function aksiDasbor_() {
  return {
    'dasbor.eksekutif': { f: 'eksekutif', fn: dasborEksekutif_ },
    'dasbor.departemen': { fn: dasborDepartemen_ },
    'dasbor.staf': { fn: dasborStaf_ },
    'cari.global': { fn: cariGlobal_ }
  };
}
function bulanDaftar_(sampai, n) { var y = +sampai.slice(0, 4), m = +sampai.slice(5, 7), o = []; for (var i = n - 1; i >= 0; i--) { var a = y, b = m - i; while (b < 1) { b += 12; a--; } o.push(a + '-' + pad_(b, 2)); } return o; }
function perBulan_(rows, bulan, tgl, nilai) { var m = {}; bulan.forEach(function (b) { m[b] = 0; }); rows.forEach(function (r) { var k = String(r[tgl]).slice(0, 7); if (m[k] !== undefined) m[k] += num_(typeof nilai === 'function' ? nilai(r) : nilai ? r[nilai] : 1); }); return bulan.map(function (b) { return bulat_(m[b], 0); }); }
function idr_(r) { return r.Total_Nilai * (r.Kurs || 1); }
var SO_SAH = ['Disetujui', 'Diproduksi', 'Sebagian Dikirim', 'Dikirim', 'Selesai'];
function tepatKirim_(P) { var so = peta_(DB.all('Sales_Order_H'), 'SO_ID'), t = 0, n = 0; DB.all('Delivery_Order_H').forEach(function (d) { if (d.Status !== 'Terkirim' || !P.isi(d.Tgl_Kirim)) return; n++; var s = so[d.SO_ID]; if (s && d.Tgl_Kirim <= s.Tgl_Kirim_Janji) t++; }); return { n: n, tepat: t, persen: n ? bulat_(t / n * 100, 1) : null }; }
function kinerjaProject_(P) {
  var b = biayaProject_(), ap = peta_(DB.all('Customer'), 'Customer_ID'); return DB.cari('Project', function (r) { return r.Status !== 'Dibatalkan' && r.Status !== 'Draft' && (P.isi(r.Dibuat_Pada) || r.Status === 'Berjalan'); }).map(function (r) { var x = b[r.Project_ID] || { total: 0, target: 0, jadi: 0, material: 0, tenaga: 0, overhead: 0, lain: 0, pg: 0, rc: null, ev: 0 }, pg = x.pg, sel = r.Budget - x.total, eac = kendali_(r, x).eac; return { id: r.Project_ID, no: r.No_Project, nama: r.Nama_Project, customer: r.Customer_ID, kontrak: r.Nilai_Kontrak, budget: r.Budget, aktual: bulat_(x.total, 0), selisih: bulat_(sel, 0), progres: Math.round(pg * 100), material: x.material, tenaga: x.tenaga, overhead: x.overhead + x.lain, eac: eac, diperoleh: r.Nilai_Kontrak * x.ev, status: r.Status === 'Selesai' ? (sel < 0 ? 'Over Budget' : 'Selesai') : x.total > r.Budget ? 'Over Budget' : r.Budget && eac > r.Budget ? 'Berisiko' : 'Sesuai Rencana' }; });
}
function dasborEksekutif_(ctx, p) {
  var P = periode_(p, 364), lama = Math.max(1, selisihHari_(P.dari, P.sampai) + 1), L = periode_({ dari: tglTambah_(P.dari, -lama), sampai: tglTambah_(P.dari, -1) }), b12 = bulanDaftar_(P.sampai, 12), b6 = b12.slice(-6);
  var pr = kinerjaProject_(P), dapat = jumlah_(pr, 'diperoleh'), biaya = jumlah_(pr, 'aktual'), marjin = dapat > 0 ? bulat_((dapat - biaya) / dapat * 100, 1) : null, kas = DB.all('Kas_Bank'), arus = function (X) { return kas.reduce(function (s, k) { return s + (X.isi(k.Tanggal) ? (k.Jenis === 'Masuk' ? k.Nilai : -k.Nilai) : 0); }, 0); };
  var o1 = oee_(P), rata = function (o) { var m = jumlah_(o, 'menit'); return m ? bulat_(o.reduce(function (s, x) { return s + x.oee * x.menit; }, 0) / m, 1) : null; }, so = DB.cari('Sales_Order_H', function (r) { return SO_SAH.indexOf(r.Status) > -1; }), ar = DB.cari('AR_Invoice', function (r) { return r.Status !== 'Draft' && r.Status !== 'Dibatalkan'; }), dp = function (r) { return (r.Subtotal - (r.Diskon || 0)) * (r.Kurs || 1); };
  var masuk = perBulan_(kas.filter(function (k) { return k.Jenis === 'Masuk'; }), b12, 'Tanggal', 'Nilai'), keluar = perBulan_(kas.filter(function (k) { return k.Jenis === 'Keluar'; }), b12, 'Tanggal', 'Nilai'), kirim = tepatKirim_(P), kirimL = tepatKirim_(L), kini = arus(P), lalu = arus(L), top = pr.slice().sort(function (a, b) { return a.selisih - b.selisih; }).slice(0, 10);
  var mesinT = peta_(DB.all('Mesin'), 'Mesin_ID'), oeeBulan = b6.map(function (b) { return rata(oee_(periode_({ dari: b + '-01', sampai: b + '-31' }))) || 0; }), kirimBulan = b6.map(function (b) { return tepatKirim_(periode_({ dari: b + '-01', sampai: b + '-31' })).persen || 0; }), ol = rata(oee_(L));
  return {
    dari: P.dari, sampai: P.sampai, kpi: { marjin: marjin, dapat: bulat_(dapat, 0), kas: bulat_(kini, 0), kasLalu: bulat_(lalu, 0), kasBulan: b6.map(function (b, i) { return masuk[i + 6] - keluar[i + 6]; }), oee: rata(o1), oeeLalu: ol, oeeBulan: oeeBulan, kirim: kirim.persen, kirimLalu: kirimL.persen, kirimN: kirim.n, kirimBulan: kirimBulan },
    bulan: b12, sales: perBulan_(ar, b12, 'Tanggal', dp), order: perBulan_(so, b12, 'Tanggal', dp), biaya: { material: bulat_(jumlah_(pr, 'material'), 0), tenaga: bulat_(jumlah_(pr, 'tenaga'), 0), overhead: bulat_(jumlah_(pr, 'overhead'), 0) },
    oee: o1.map(function (x) { return { mesin: x.mesin, oee: x.oee, a: x.a, p: x.p, q: x.q, target: (mesinT[x.mesin] || {}).Target_OEE || 85 }; }), kas: { masuk: masuk.slice(6), keluar: keluar.slice(6), bulan: b6 }, proyek: top, proyekAktif: pr.length,
    laba: prop_('GL_MULAI') ? trenLaba_(P.sampai.slice(0, 7), 6) : null, sdm: ringkasSdm_()
  };
}
/* Dashboard departemen: 4 kartu + 2 grafik yang berbeda per departemen */
function dasborDepartemen_(ctx, p) {
  var d = ctx.u.Departemen, P = periode_(p, 29), t = hariIni_(), b6 = bulanDaftar_(t, 6), kotak = kotakApproval_(ctx), tua = kotak.filter(function (a) { return selisihHari_(a.Dibuat_Pada, t) > 2; }).length, bln = t.slice(0, 7), blnLalu = bulanDaftar_(t, 2)[0];
  var dok = { SALES: ['Sales_Order_H', 'Quotation_H'], SENG: ['Cost_Estimation'], PPIC: ['Work_Order_H', 'MPS'], PROD: ['Work_Order_H'], SCM: ['PO_H', 'GRN_H', 'Delivery_Order_H'], QC: ['QC_Inspection', 'NCR'], FIN: ['AP_Invoice', 'AR_Invoice'], HR: ['Cuti'], GA: ['Maintenance', 'ATK_Request'] }[d] || ['PR_H'], jml = function (b) { return dok.reduce(function (s, tb) { return s + DB.cari(tb, function (r) { return String(r.Tanggal || r.Dibuat_Pada).slice(0, 7) === b && (tb !== 'PR_H' || r.Departemen === d); }).length; }, 0); };
  var o = { dept: d, kotak: { n: kotak.length, tua: tua, rows: kotak.slice().sort(function (a, b) { return a.Dibuat_Pada < b.Dibuat_Pada ? -1 : 1; }).slice(0, 5).map(function (a) { return ambil_(a, 'Jenis_Dokumen Ref_ID Ref_No Pihak Nilai Pengaju_ID Dibuat_Pada Langkah Total_Langkah'); }) }, dokBulan: jml(bln), dokLalu: jml(blnLalu), dokTren: b6.map(jml), kpi: null, telat: { n: 0, ket: '' }, g1: null, g2: null };
  var f = { SCM: dbScm_, QC: dbQc_, PROD: dbProd_, PPIC: dbPpic_, SALES: dbSales_, SENG: dbSeng_, FIN: dbFin_, HR: dbHr_, GA: dbGa_ }[d]; if (f) f(o, P, b6, t); else dbUmum_(o, d, b6, t); return o;
}
function seri_(nama, data, warna) { return { nama: nama, data: data, warna: warna || '' }; }
function dbScm_(o, P, b6, t) {
  var po = DB.cari('PO_H', function (r) { return ['Draft', 'Ditolak', 'Dibatalkan'].indexOf(r.Status) < 0; }), kat = {}, it = peta_(DB.all('Item'), 'Item_ID'); DB.all('PO_D').forEach(function (d) { if (!d.Hapus) { var k = (it[d.Item_ID] || {}).Kategori === 'Consumable' ? 'c' : 'l'; kat[d.PO_ID] = kat[d.PO_ID] || { l: 0, c: 0 }; kat[d.PO_ID][k] += d.Jumlah; } });
  o.g1 = { judul: 'Nilai PO per Bulan', jenis: 'batang', satuan: 'rp', label: b6, seri: [seri_('Bahan Langsung', perBulan_(po, b6, 'Tanggal', function (r) { return (kat[r.PO_ID] || {}).l; })), seri_('Bahan Penunjang', perBulan_(po, b6, 'Tanggal', function (r) { return (kat[r.PO_ID] || {}).c; }), 'aksen')] };
  var v = tepatVendor_(periode_({}, 180)), n = jumlah_(v, 'n'), tp = jumlah_(v, 'tepat'); o.g2 = { judul: 'Ketepatan Kirim Vendor (6 bulan)', target: 85, baris: v.slice(0, 6).map(function (x) { return [x.nama, x.persen]; }) };
  o.kpi = { nama: 'Ketepatan Vendor', nilai: n ? bulat_(tp / n * 100, 1) : null, satuan: '%', ket: 'GRN tepat waktu, 6 bulan' }; var a = po.filter(function (r) { return ['Disetujui', 'Sebagian Diterima'].indexOf(r.Status) > -1 && r.Tgl_Kirim < t; }).length, st = stokMap_(), b = DB.cari('Item', function (i) { return i.Status !== 'Nonaktif' && i.Stok_Min > 0 && ((st[i.Item_ID] || {}).ada || 0) < i.Stok_Min; }).length; o.telat = { n: a, ket: a + ' PO lewat tanggal, ' + b + ' item di bawah minimum' };
}
function tepatVendor_(P) { var po = peta_(DB.all('PO_H'), 'PO_ID'), m = {}; DB.all('GRN_H').forEach(function (g) { if (!P.isi(g.Tanggal)) return; var x = m[g.Vendor_ID] = m[g.Vendor_ID] || { n: 0, tepat: 0 }, h = po[g.PO_ID]; x.n++; if (h && g.Tanggal <= h.Tgl_Kirim) x.tepat++; }); return Object.keys(m).map(function (k) { return { id: k, nama: (DB.get('Vendor', k) || {}).Nama_Vendor || k, n: m[k].n, tepat: m[k].tepat, persen: Math.round(m[k].tepat / m[k].n * 100) }; }).sort(function (a, b) { return b.persen - a.persen; }); }
function paretoDefect_(P) { var nm = {}, m = {}; konfigDaftar_('KODE_DEFECT').forEach(function (k) { nm[k[0]] = k[1]; }); DB.all('Production_Report').forEach(function (r) { if (P.isi(r.Tanggal) && r.Qty_Reject > 0) m[r.Kode_Defect] = (m[r.Kode_Defect] || 0) + r.Qty_Reject; }); return Object.keys(m).map(function (k) { return [nm[k] || k || 'Lainnya', m[k]]; }).sort(function (a, b) { return b[1] - a[1]; }); }
function dbQc_(o, P, b6, t) {
  var r = DB.all('Production_Report'), g = perBulan_(r, b6, 'Tanggal', 'Qty_Good'), j = perBulan_(r, b6, 'Tanggal', 'Qty_Reject'), rate = b6.map(function (b, i) { return g[i] + j[i] ? bulat_(j[i] / (g[i] + j[i]) * 100, 2) : 0; }); o.g1 = { judul: 'Tren Defect Rate', jenis: 'garis', satuan: '%', label: b6, seri: [seri_('Defect rate', rate, 'bahaya')] }; o.g2 = { judul: 'Pareto Jenis Defect (6 bulan)', pareto: paretoDefect_(periode_({}, 180)) };
  var q = DB.cari('QC_Inspection', function (x) { return x.Status === 'Selesai' && P.isi(x.Tanggal); }), ok = q.filter(function (x) { return x.Keputusan === 'Lulus'; }).length; o.kpi = { nama: 'Lulus Inspeksi Pertama', nilai: q.length ? bulat_(ok / q.length * 100, 1) : null, satuan: '%', ket: q.length + ' inspeksi, 30 hari' }; var n = DB.cari('QC_Inspection', function (x) { return x.Status === 'Menunggu' && x.Dibuat_Pada.slice(0, 10) < t; }).length, c = DB.cari('NCR', function (x) { return x.Status !== 'Selesai' && x.Status !== 'Dibatalkan'; }).length; o.telat = { n: n, ket: n + ' inspeksi tertunda, ' + c + ' NCR terbuka' };
}
function dbProd_(o, P, b6, t) {
  var r = DB.all('Production_Report'), oe = oee_(P), m = jumlah_(oe, 'menit'); o.g1 = { judul: 'Hasil Produksi per Bulan', jenis: 'batang', satuan: '', label: b6, seri: [seri_('Good', perBulan_(r, b6, 'Tanggal', 'Qty_Good')), seri_('Reject', perBulan_(r, b6, 'Tanggal', 'Qty_Reject'), 'bahaya')] }; o.g2 = { judul: 'OEE per Mesin (30 hari)', target: 85, baris: oe.slice(0, 7).map(function (x) { return [(DB.get('Mesin', x.mesin) || {}).Kode_Mesin, x.oee]; }) }; o.kpi = { nama: 'OEE Rata-rata', nilai: m ? bulat_(oe.reduce(function (s, x) { return s + x.oee * x.menit; }, 0) / m, 1) : null, satuan: '%', ket: 'Target 85%, 30 hari' }; telatWo_(o, t);
}
function telatWo_(o, t) { var w = DB.cari('Work_Order_H', function (x) { return ['Dijadwalkan', 'Berjalan'].indexOf(x.Status) > -1 && x.Tgl_Selesai_Rencana.slice(0, 10) < t; }).length; o.telat = { n: w, ket: 'Work Order lewat jadwal' }; }
function dbPpic_(o, P, b6, t) {
  var w = DB.cari('Work_Order_H', function (x) { return x.Status !== 'Dibatalkan'; }), k = DB.cari('Work_Order_H', function (x) { return x.Status === 'Selesai' && P.isi(x.Tgl_Selesai_Aktual); }), tp = k.filter(function (x) { return x.Tgl_Selesai_Aktual.slice(0, 10) <= x.Tgl_Selesai_Rencana.slice(0, 10); }).length; o.g1 = { judul: 'Work Order Dibuat vs Selesai', jenis: 'batang', satuan: '', label: b6, seri: [seri_('Dibuat', perBulan_(w, b6, 'Dibuat_Pada')), seri_('Selesai', perBulan_(w.filter(function (x) { return x.Tgl_Selesai_Aktual; }), b6, 'Tgl_Selesai_Aktual'), 'aksen')] };
  var pr = kinerjaProject_(periode_({}, 180)).filter(function (x) { return x.status !== 'Selesai'; }).slice(0, 7); o.g2 = { judul: 'Serapan Budget Project (%)', target: 90, balik: true, baris: pr.map(function (x) { return [x.no, x.budget ? Math.round(x.aktual / x.budget * 100) : 0]; }) }; o.kpi = { nama: 'WO Selesai Tepat Jadwal', nilai: k.length ? bulat_(tp / k.length * 100, 1) : null, satuan: '%', ket: k.length + ' WO, 30 hari' }; telatWo_(o, t);
}
function dbSales_(o, P, b6, t) {
  var so = DB.cari('Sales_Order_H', function (r) { return SO_SAH.indexOf(r.Status) > -1; }), q = DB.cari('Quotation_H', function (r) { return ['Menang', 'Kalah'].indexOf(r.Status) > -1 && periode_({}, 180).isi(r.Tanggal); }), mn = q.filter(function (r) { return r.Status === 'Menang'; }).length, l = DB.all('Leads'); o.g1 = { judul: 'Nilai Sales Order per Bulan', jenis: 'batang', satuan: 'rp', label: b6, seri: [seri_('Sales Order', perBulan_(so, b6, 'Tanggal', idr_)), seri_('Quotation', perBulan_(DB.cari('Quotation_H', function (r) { return ['Draft', 'Dibatalkan'].indexOf(r.Status) < 0; }), b6, 'Tanggal', idr_), 'aksen')] };
  var c = {}; so.forEach(function (r) { if (periode_({}, 180).isi(r.Tanggal)) c[r.Customer_ID] = (c[r.Customer_ID] || 0) + idr_(r); }); var top = Object.keys(c).map(function (k) { return [(DB.get('Customer', k) || {}).Nama_Customer, c[k]]; }).sort(function (a, b) { return b[1] - a[1]; }).slice(0, 6), mx = top.length ? top[0][1] : 1; o.g2 = { judul: 'Customer Teratas (6 bulan)', rp: true, baris: top.map(function (x) { return [x[0], Math.round(x[1] / mx * 100), x[1]]; }) };
  o.kpi = { nama: 'Rasio Menang Quotation', nilai: q.length ? bulat_(mn / q.length * 100, 1) : null, satuan: '%', ket: q.length + ' quotation ditutup, 6 bulan' }; var a = so.filter(function (r) { return ['Dikirim', 'Selesai'].indexOf(r.Status) < 0 && r.Tgl_Kirim_Janji < t; }).length; o.telat = { n: a, ket: 'SO lewat janji kirim · ' + l.filter(function (x) { return ['Menang', 'Kalah'].indexOf(x.Tahap) < 0; }).length + ' lead aktif' };
}
function dbSeng_(o, P, b6) { var e = DB.all('Cost_Estimation'), k = kelompok_(e, 'Kelayakan'); o.g1 = { judul: 'Estimasi Dibuat per Bulan', jenis: 'batang', satuan: '', label: b6, seri: [seri_('Estimasi', perBulan_(e, b6, 'Tanggal'))] }; o.g2 = { judul: 'Hasil Kelayakan', baris: Object.keys(k).map(function (x) { return [x, Math.round(k[x].length / e.length * 100)]; }) }; o.kpi = { nama: 'Margin Rata-rata', nilai: e.length ? bulat_(jumlah_(e, 'Margin_Persen') / e.length, 1) : null, satuan: '%', ket: e.length + ' estimasi' }; o.telat = { n: DB.cari('BOM_Header', function (b) { return b.Status === 'Draft'; }).length, ket: 'BOM masih draf' }; }
function dbFin_(o, P, b6, t) {
  var k = DB.all('Kas_Bank'); o.g1 = { judul: 'Kas Masuk vs Keluar', jenis: 'batang', satuan: 'rp', label: b6, seri: [seri_('Masuk', perBulan_(k.filter(function (x) { return x.Jenis === 'Masuk'; }), b6, 'Tanggal', 'Nilai')), seri_('Keluar', perBulan_(k.filter(function (x) { return x.Jenis === 'Keluar'; }), b6, 'Tanggal', 'Nilai'), 'aksen')] };
  var y = t.slice(0, 4), bg = DB.cari('Budget', function (b) { return b.Tahun === y && b.Status !== 'Nonaktif'; }).map(function (b) { var s = sisaBudget_(b.Cost_Center_ID, y); return [s.nama, s.nilai ? Math.round(s.pakai / s.nilai * 100) : 0]; }).sort(function (a, b) { return b[1] - a[1]; }).slice(0, 7); o.g2 = { judul: 'Serapan Budget ' + y + ' (%)', target: 90, balik: true, baris: bg };
  var ar = DB.cari('AR_Invoice', function (a) { return ['Terbit', 'Dibayar Sebagian'].indexOf(a.Status) > -1; }), lewat = ar.filter(function (a) { return a.Jatuh_Tempo < t; }), tot = ar.reduce(function (s, a) { return s + (a.Total_Nilai - a.Diterima) * (a.Kurs || 1); }, 0), tl = lewat.reduce(function (s, a) { return s + (a.Total_Nilai - a.Diterima) * (a.Kurs || 1); }, 0), ap = DB.cari('AP_Invoice', function (a) { return ['Siap Dibayar', 'Dibayar Sebagian', 'Menunggu Approval', 'Draft'].indexOf(a.Status) > -1 && a.Jatuh_Tempo < t; }).length; o.kpi = { nama: 'Piutang Lancar', nilai: tot ? bulat_((1 - tl / tot) * 100, 1) : null, satuan: '%', ket: rupiah_(tot) + ' belum diterima' }; o.telat = { n: lewat.length + ap, ket: lewat.length + ' piutang, ' + ap + ' hutang lewat tempo' };
}
/* {aktif, hadir, wajib, telat} hari ini; hari libur → wajib 0 */
function ringkasSdm_() {
  var t = hariIni_(), K = kShift_(), C = petaCuti_(t, t), o = { aktif: 0, wajib: 0, hadir: 0, telat: 0, cuti: 0 }; empAktif_().forEach(function (e) { if (!bekerja_(e.Employee_ID, t)) return; o.aktif++; var a = DB.get('Absensi', t + '|' + e.Employee_ID), hk = hariKerja_(K, shiftEmp_(K, e.Employee_ID, t), t); if (C[e.Employee_ID + '|' + t]) { o.cuti++; return; } if (hk) o.wajib++; if (a && a.Status === 'Hadir') { o.hadir++; if (a.Terlambat) o.telat++; } }); return o;
}
function dbHr_(o, P, b6, t) {
  var s = ringkasSdm_(), tr = trenAbsen_(empAktif_().map(function (e) { return e.Employee_ID; }), 6), k = DB.cari('Karyawan_Detail', function (d) { var e = DB.get('Employee', d.Employee_ID); return e && e.Status !== 'Nonaktif' && d.Akhir_Kontrak && !d.Tgl_Keluar && d.Akhir_Kontrak <= tglTambah_(t, 30); }).length, l = DB.cari('Absensi', function (a) { return a.Status_Lembur === 'Menunggu'; }).length;
  o.g1 = { judul: 'Tingkat Kehadiran', jenis: 'garis', satuan: '%', label: tr.bulan, seri: [seri_('Kehadiran', tr.hadir)] }; o.g2 = { judul: 'Jam Lembur Disetujui', grafik: { jenis: 'batang', satuan: 'jam', label: tr.bulan, seri: [seri_('Jam lembur', tr.lembur, 'aksen')] } };
  o.kpi = { nama: 'Hadir Hari Ini', nilai: s.wajib ? bulat_(s.hadir / s.wajib * 100, 1) : null, satuan: '%', ket: s.wajib ? s.hadir + ' dari ' + s.wajib + ' orang, ' + s.telat + ' terlambat' : 'Hari libur · ' + s.aktif + ' karyawan aktif' }; o.telat = { nama: 'Perlu Ditindak', ke: l ? '#/absensi?t=lembur' : '#/sdm', n: l + k, ket: l + ' lembur belum diputuskan, ' + k + ' kontrak berakhir ≤ 30 hari' };
}
function dbGa_(o, P, b6, t) {
  var m = DB.cari('Maintenance', function (r) { return r.Status !== 'Ditolak'; }), sl = m.filter(function (r) { return r.Status === 'Selesai' && r.Jenis === 'Perbaikan' && P.isi(r.Selesai_Pada); }), cepat = sl.filter(function (r) { return selisihHari_(r.Tanggal, r.Selesai_Pada) <= 3; }).length, g = kelompok_(DB.cari('Aset', function (a) { return a.Status === 'Aktif'; }), 'Kondisi'), n = DB.cari('Aset', function (a) { return a.Status === 'Aktif'; }).length || 1;
  o.g1 = { judul: 'Laporan Kerusakan & Biaya', jenis: 'batang', satuan: '', label: b6, seri: [seri_('Masuk', perBulan_(m.filter(function (r) { return r.Jenis === 'Perbaikan'; }), b6, 'Tanggal')), seri_('Selesai', perBulan_(m.filter(function (r) { return r.Selesai_Pada && r.Jenis === 'Perbaikan'; }), b6, 'Selesai_Pada'), 'aksen')] }; o.g1.judul = 'Laporan Kerusakan per Bulan'; o.g2 = { judul: 'Biaya Pemeliharaan per Bulan', grafik: { jenis: 'batang', satuan: 'rp', label: b6, seri: [seri_('Biaya', perBulan_(m.filter(function (r) { return r.Selesai_Pada; }), b6, 'Selesai_Pada', 'Biaya'))] } }; void g; void n;
  o.kpi = { nama: 'Perbaikan Selesai ≤ 3 Hari', nilai: sl.length ? bulat_(cepat / sl.length * 100, 1) : null, satuan: '%', ket: sl.length + ' perbaikan, 30 hari' }; var bk = m.filter(function (r) { return ['Dilaporkan', 'Dikerjakan'].indexOf(r.Status) > -1; }).length, lw = m.filter(function (r) { return r.Status === 'Dijadwalkan' && r.Tgl_Jadwal < t; }).length, lg = DB.cari('Legalitas', function (r) { return r.Status !== 'Nonaktif' && r.Tgl_Berakhir && r.Tgl_Berakhir <= tglTambah_(t, r.Ingatkan_Hari || 60); }).length; o.telat = { nama: 'Perlu Ditindak', ke: lw ? '#/maintenance' : '#/legalitas', n: lw + lg, ket: bk + ' perbaikan terbuka, ' + lw + ' perawatan lewat jadwal, ' + lg + ' izin perlu diperpanjang' };
}
function dbUmum_(o, d, b6) { var r = DB.cari('PR_H', function (x) { return x.Departemen === d; }), ok = r.filter(function (x) { return ['Disetujui', 'Sebagian PO', 'Jadi PO'].indexOf(x.Status) > -1; }).length, k = kelompok_(r, 'Status'); o.g1 = { judul: 'Nilai PR per Bulan', jenis: 'batang', satuan: 'rp', label: b6, seri: [seri_('PR', perBulan_(r, b6, 'Tanggal', 'Total_Nilai'))] }; o.g2 = { judul: 'Status PR', baris: Object.keys(k).map(function (x) { return [x, Math.round(k[x].length / r.length * 100)]; }) }; o.kpi = { nama: 'PR Disetujui', nilai: r.length ? bulat_(ok / r.length * 100, 1) : null, satuan: '%', ket: r.length + ' PR' }; o.telat = { n: r.filter(function (x) { return x.Status === 'Ditolak'; }).length, ket: 'PR perlu diperbaiki' }; }

/* Dashboard staf: tugas hari ini, draf, dokumen ditolak */
function dasborStaf_(ctx) {
  var id = ctx.u.User_ID, draf = [], tolak = [], jalan = []; ['QUO', 'SO', 'BOM', 'PR', 'PO', 'NCR', 'AP', 'CAPA', 'JM', 'CUTI', 'ATK', 'PAY'].forEach(function (j) { var D = DOK[j], pk = skema_(D.h).pk; DB.all(D.h).forEach(function (r) { if (r.Dibuat_Oleh !== id) return; var o = { jenis: j, id: r[pk], no: r[D.no], pihak: pihak_(j, r), nilai: r.Total_Nilai || 0, tgl: r.Diubah_Pada, alasan: r.Alasan_Tolak || '' }; if (r.Status === 'Draft') draf.push(o); else if (r.Status === 'Ditolak') tolak.push(o); else if (r.Status === 'Menunggu Approval') jalan.push(o); }); });
  var urut = function (a, b) { return a.tgl < b.tgl ? 1 : -1; }; return { tugas: tugas_(ctx), draf: draf.sort(urut).slice(0, 10), tolak: tolak.sort(urut).slice(0, 10), jalan: jalan.sort(urut).slice(0, 10) };
}
function tugas_(ctx) {
  var t = [], h = hariIni_(), tb = function (f, hak, n, teks, link, ikon) { if (n > 0 && boleh_(ctx, f, hak)) t.push({ n: n, teks: teks, link: link, ikon: ikon }); }, n = function (tab, f) { return DB.cari(tab, f).length; };
  tb('quotation', 'U', n('Quotation_H', function (r) { return r.Status === 'Disetujui'; }), 'quotation disetujui, kirim ke customer', '#/quotation?status=Disetujui', 'send'); tb('so', 'T', n('Quotation_H', function (r) { return r.Status === 'Menang' && !DB.satu('Sales_Order_H', function (s) { return s.Quotation_ID === r.Quotation_ID; }); }), 'quotation menang belum jadi SO', '#/quotation?status=Menang', 'receipt_long');
  tb('mps', 'U', n('MPS', function (r) { return r.Status === 'Usulan'; }), 'usulan MPS menunggu dijadwalkan', '#/mps?status=Usulan', 'calendar_month'); tb('wo', 'T', n('MPS', function (r) { return r.Status === 'Dijadwalkan'; }), 'MPS siap dibuatkan Work Order', '#/mps?status=Dijadwalkan', 'precision_manufacturing'); tb('po', 'T', n('PR_H', function (r) { return r.Status === 'Disetujui' || r.Status === 'Sebagian PO'; }), 'PR disetujui siap dijadikan PO', '#/pr?status=Disetujui', 'shopping_cart');
  tb('grn', 'T', n('PO_H', function (r) { return ['Disetujui', 'Sebagian Diterima'].indexOf(r.Status) > -1 && r.Tgl_Kirim <= h; }), 'PO dijadwalkan tiba', '#/grn/baru', 'inventory'); tb('qc', 'TU', n('QC_Inspection', function (r) { return r.Status === 'Menunggu'; }), 'inspeksi menunggu', '#/qc?status=Menunggu', 'verified'); tb('ap', 'T', poSiapTagihJumlah_(ctx), 'PO sudah diterima, belum ditagihkan', '#/ap/baru', 'request_quote'); tb('ap', 'U', n('AP_Invoice', function (r) { return r.Status === 'Siap Dibayar'; }), 'invoice vendor siap dibayar', '#/ap?status=Siap Dibayar', 'payments'); tb('ar', 'U', n('AR_Invoice', function (r) { return r.Status === 'Draft'; }), 'invoice customer siap diterbitkan', '#/ar?status=Draft', 'receipt');
  var id = ctx.u.User_ID; tb('capa', 'L', n('CAPA_Tindakan', function (d) { return d.PIC_ID === id && !d.Hapus && d.Status !== 'Selesai' && (DB.get('CAPA', d.CAPA_ID) || {}).Status === 'Berjalan'; }), 'tindakan CAPA untuk Anda', '#/capa?status=Berjalan', 'healing'); tb('capa', 'U', n('CAPA', function (r) { return r.Status === 'Menunggu Verifikasi'; }), 'CAPA menunggu verifikasi', '#/capa?status=Menunggu Verifikasi', 'fact_check'); tb('kalibrasi', 'TU', n('Kalibrasi', function (r) { return r.Status !== 'Nonaktif' && r.Tgl_Berikut && r.Tgl_Berikut <= tglTambah_(h, 14); }), 'alat ukur perlu dikalibrasi', '#/kalibrasi', 'straighten');
  tb('kas', 'U', n('Payroll_H', function (r) { return r.Status === 'Disetujui'; }), 'payroll siap dibayar', '#/kas', 'payments'); if (ctx.u.Departemen === 'HR') { tb('absensi', 'L', n('Absensi', function (a) { return a.Status_Lembur === 'Menunggu'; }), 'lembur belum diputuskan', '#/absensi', 'schedule'); tb('payroll', 'TU', n('Payroll_H', function (r) { return ['Draft', 'Ditolak'].indexOf(r.Status) > -1; }), 'payroll belum diajukan', '#/payroll', 'payments'); }
  if (tanganiMtn_(ctx)) tb('maintenance', 'TU', n('Maintenance', function (m) { return m.Status === 'Dilaporkan' && tanganiMtn_(ctx, m); }), 'laporan kerusakan baru', '#/maintenance?status=Dilaporkan', 'build'); if (ctx.u.Departemen === 'GA') { tb('atk', 'TU', n('ATK_Request', function (r) { return ['Disetujui', 'Sebagian Diserahkan'].indexOf(r.Status) > -1; }), 'permintaan ATK siap diserahkan', '#/atk?status=Disetujui', 'inventory'); tb('legalitas', 'TU', n('Legalitas', function (r) { return r.Status !== 'Nonaktif' && r.Tgl_Berakhir && r.Tgl_Berakhir <= tglTambah_(h, 30); }), 'izin berakhir dalam 30 hari', '#/legalitas', 'gavel'); } return t;
}
function poSiapTagihJumlah_(ctx) { return boleh_(ctx, 'ap', 'T') ? poSiapTagih_().po.r.length : 0; }

/* Pencarian global (F-24): nomor dokumen, kode item, nama pelanggan/vendor, batch */
function cariGlobal_(ctx, p) {
  var q = String(p.q || '').trim().toLowerCase(), out = []; if (q.length < 2) return out; var cocok = function () { for (var i = 0; i < arguments.length; i++) if (String(arguments[i] || '').toLowerCase().indexOf(q) > -1) return true; return false; }, st = function (r) { return r.Status || ''; };
  ['SO', 'QUO', 'WO', 'PR', 'PO', 'GRN', 'DO', 'QC', 'NCR', 'AP', 'AR', 'BOM', 'CAPA', 'JM', 'PAY', 'ATK'].forEach(function (j) { var D = DOK[j]; if (!boleh_(ctx, D.fitur, 'L')) return; var pk = skema_(D.h).pk, s = j === 'PR' ? saringPr_(ctx) : j === 'ATK' ? function (r) { return lihatAtk_(ctx, r); } : null, n = 0, rows = DB.all(D.h); for (var i = rows.length - 1; i >= 0 && n < 6; i--) { var r = rows[i]; if (s && !s(r)) continue; var ph = pihak_(j, r); if (cocok(r[D.no], ph, r.No_Invoice_Vendor, r.No_PO_Customer)) { out.push({ jenis: D.nama, no: r[D.no], ket: ph, status: st(r), link: tautanDok_(j, r[pk]) }); n++; } } });
  if (boleh_(ctx, 'item', 'L')) DB.cari('Item', function (r) { return cocok(r.Kode_Item, r.Nama_Item); }).slice(0, 6).forEach(function (r) { out.push({ jenis: 'Item', no: r.Kode_Item, ket: r.Nama_Item, status: st(r), link: '#/item?cari=' + encodeURIComponent(r.Kode_Item) }); });
  if (boleh_(ctx, 'stok', 'L')) DB.cari('Batch', function (r) { return cocok(r.No_Batch); }).slice(0, 5).forEach(function (r) { out.push({ jenis: 'Batch', no: r.No_Batch, ket: (DB.get('Item', r.Item_ID) || {}).Nama_Item, status: r.Status_QC, link: '#/telusur?batch=' + encodeURIComponent(r.No_Batch) }); });
  if (boleh_(ctx, 'sdm', 'L')) DB.cari('Employee', function (r) { return cocok(r.NIK, r.Nama); }).slice(0, 5).forEach(function (r) { out.push({ jenis: 'Karyawan', no: r.Nama, ket: r.NIK + ' · ' + (DEPT[r.Departemen] || r.Departemen), status: st(r), link: '#/sdm/' + r.Employee_ID }); }); if (boleh_(ctx, 'aset', 'L')) DB.cari('Aset', function (r) { return cocok(r.Kode_Aset, r.Nama_Aset); }).slice(0, 5).forEach(function (r) { out.push({ jenis: 'Aset', no: r.Kode_Aset, ket: r.Nama_Aset, status: st(r), link: '#/aset/' + r.Aset_ID }); });
  if (boleh_(ctx, 'project', 'L')) DB.cari('Project', function (r) { return cocok(r.No_Project, r.Nama_Project); }).slice(0, 5).forEach(function (r) { out.push({ jenis: 'Project', no: r.No_Project, ket: r.Nama_Project, status: st(r), link: '#/project/' + r.Project_ID }); }); return out.slice(0, 40);
}

/* ===== Gaji.gs ===== */
/* ============================================================================
 * Gaji.gs — payroll bertahap: absensi → upah & lembur → BPJS → PPh 21 → slip.
 *
 * Dasar perhitungan bawaan (semua tarifnya bisa diubah di Pengaturan):
 *   Lembur  : PP 35/2021 pasal 31–32 (1/173 upah sebulan; 1,5× lalu 2×; hari libur 2×/3×/4×)
 *   PPh 21  : PP 58/2023 & PMK 168/2023 (TER tiap bulan, tarif Pasal 17 di masa pajak terakhir)
 *   BPJS    : JHT, JP (dengan batas upah), JKK, JKM, dan Kesehatan (dengan batas upah)
 * Hasil otomatis tetap perlu diperiksa HR sebelum diajukan.
 * ========================================================================== */
var PAYROLL_POTONG = 60;
function aksiGaji_() {
  return {
    'payroll.list': { f: 'payroll', fn: function () { return { rows: ringkas_(DB.all('Payroll_H').slice().sort(function (a, b) { return a.Periode < b.Periode ? 1 : -1; }), 'Payroll_ID No_Payroll Periode Karyawan Total_Bruto Total_Potongan Total_BPJS_Persh Total_Nilai Dibayar_Pada Status'), siap: DB.cari('Karyawan_Detail', function (d) { return d.Gaji_Pokok > 0 && (DB.get('Employee', d.Employee_ID) || {}).Status !== 'Nonaktif'; }).length, belum: empAktif_().filter(function (e) { return !(det_(e.Employee_ID).Gaji_Pokok > 0); }).length }; } },
    'payroll.get': { f: 'payroll', fn: ambilPayroll_ },
    'payroll.proses': { f: 'payroll', h: 'TU', tulis: true, fn: prosesPayroll_ },
    'payroll.ubahSlip': { f: 'payroll', h: 'TU', tulis: true, fn: ubahSlip_ },
    'payroll.ajukan': { f: 'payroll', h: 'TU', tulis: true, fn: ajukanPayroll_ },
    'payroll.batal': { f: 'payroll', h: 'UH', tulis: true, fn: function (ctx, p) { batalkan_(ctx, 'PAY', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval']); return true; } },
    'payroll.bayar': { f: ['payroll', 'kas'], h: 'U', tulis: true, fn: bayarPayroll_ },
    'payroll.slip': { fn: ambilSlip_ }
  };
}
/* ---------- Tarif ---------- */
function ptkp_(s) { var r = konfigDaftar_('PTKP').filter(function (x) { return x[0] === s; })[0]; return r ? { n: num_(r[1]), k: r[2] || 'A' } : null; }
function bpjs_() { var o = {}; konfigDaftar_('TARIF_BPJS').forEach(function (r) { o[r[0]] = { k: num_(r[1]), p: num_(r[2]), m: num_(r[3]) }; }); return o; }
function tarifTer_(kat, bruto) { var r = konfigDaftar_('TARIF_TER').filter(function (x) { return x[0] === kat; })[0]; if (!r) return 0; var b = r[1].split(','); for (var i = 0; i < b.length; i++) { var x = b[i].split(':'), batas = num_(x[0]); if (!batas || bruto <= batas) return num_(x[1]); } return 0; }
function pasal17_(pkp) { var t = 0, dari = 0; konfigDaftar_('TARIF_PASAL17').some(function (r) { var s = num_(r[0]) || Infinity; if (pkp <= dari) return true; t += (Math.min(pkp, s) - dari) * num_(r[1]) / 100; dari = s; return false; }); return Math.floor(t); }
/* Upah lembur satu hari. l = { m: menit, libur, hari: jumlah hari kerja seminggu } */
function upahLembur_(l, sejam) {
  var j = l.m / 60, a = l.libur ? (l.hari >= 6 ? [[7, 2], [1, 3], [99, 4]] : [[8, 2], [1, 3], [99, 4]]) : [[1, 1.5], [99, 2]], t = 0; a.forEach(function (x) { var q = Math.min(j, x[0]); if (q > 0) { t += q * x[1] * sejam; j -= q; } }); return t;
}
function rentangGaji_(per) { var c = num_(konfig_('PAYROLL_CUTOFF', 0)); return c > 0 && c < 28 ? { a: tglTambah_(bulanLalu_(per) + '-' + pad_(c, 2), 1), z: per + '-' + pad_(c, 2) } : { a: per + '-01', z: akhirBulan_(per) }; }

/* ---------- Hitung satu slip ---------- */
function hitungSlip_(X, e, d, lama) {
  var r = rekapEmp_(X.K, X.C, X.A, e, X.a, X.z), penuh = 0, th = X.per.slice(0, 4); for (var t = X.a; t <= X.z; t = tglTambah_(t, 1)) if (hariKerja_(X.K, shiftEmp_(X.K, e.Employee_ID, t), t)) penuh++; if (!X.absen) { r.Hadir = r.Hari_Kerja; r.Alpa = 0; r.Izin = 0; }
  var upah = d.Gaji_Pokok + d.Tunj_Tetap, rasio = penuh && r.Hari_Kerja < penuh ? r.Hari_Kerja / penuh : 1, pokok = Math.round(d.Gaji_Pokok * rasio), tetap = Math.round(d.Tunj_Tetap * rasio), harian = Math.round(d.Tunj_Harian * r.Hadir), sejam = upah / 173, lembur = Math.round(r.lembur.reduce(function (s, l) { return s + upahLembur_(l, sejam); }, 0)), potA = Math.min(pokok + tetap, Math.round(penuh ? upah / penuh * (r.Alpa + r.Izin) : 0)), bonus = num_(lama && lama.Bonus), potL = num_(lama && lama.Pot_Lain);
  var bruto = pokok + tetap + harian + lembur + bonus - potA, B = X.bpjs, dasar = function (k) { var b = B[k] || {}; return b.m ? Math.min(upah, b.m) : upah; }, kr = function (k, ikut) { return ikut && B[k] ? Math.round(dasar(k) * B[k].k / 100) : 0; }, ps = function (k, ikut) { return ikut && B[k] ? Math.round(dasar(k) * B[k].p / 100) : 0; };
  var jht = kr('JHT', d.Ikut_TK), jp = kr('JP', d.Ikut_JP), kes = kr('KES', d.Ikut_Kes), jkk = ps('JKK', d.Ikut_TK), jkm = ps('JKM', d.Ikut_TK), kesP = ps('KES', d.Ikut_Kes), persh = ps('JHT', d.Ikut_TK) + ps('JP', d.Ikut_JP) + jkk + jkm + kesP, bp = bruto + jkk + jkm + kesP, pk = ptkp_(d.Status_PTKP), pph = 0, trf = 0, akhir = X.per.slice(5) === '12' || d.Tgl_Keluar && d.Tgl_Keluar >= X.a && d.Tgl_Keluar <= X.z;
  if (X.pph && pk) {
    if (!akhir) { trf = tarifTer_(pk.k, bp); pph = Math.floor(bp * trf / 100); }
    else {                                                            // masa pajak terakhir: hitung ulang setahun, dikurangi yang sudah dipotong
      var l = X.tahun[e.Employee_ID] || { b: 0, i: 0, p: 0 }, aw = d.Tahun_Awal === th, by = l.b + bp + (aw ? d.Bruto_Awal : 0), iu = l.i + jht + jp + (aw ? d.Iuran_Awal : 0), sdh = l.p + (aw ? d.PPh_Awal : 0), mulai = d.Tgl_Masuk && d.Tgl_Masuk.slice(0, 4) === th ? +d.Tgl_Masuk.slice(5, 7) : 1, bl = +X.per.slice(5) - mulai + 1; pph = pasal17_(Math.max(0, Math.floor((by - Math.min(by * 0.05, 500000 * bl) - iu - pk.n) / 1000) * 1000)) - sdh;
    }
  }
  var pot = jht + jp + kes + pph + potL, g = []; if (pot > bruto) g.push('Total potongan melebihi gaji kotor'); if (X.pph && !pk) g.push('Status PTKP belum diisi'); if (r.Tunggu) g.push(r.Tunggu + ' lembur belum diputuskan');
  return { NIK: e.NIK, Nama: e.Nama, Departemen: e.Departemen, Jabatan: e.Jabatan, PTKP: d.Status_PTKP || '', Hari_Kerja: r.Hari_Kerja, Hadir: r.Hadir, Sakit: r.Sakit, Cuti: r.Cuti, Izin: r.Izin, Alpa: r.Alpa, Telat_Menit: r.Telat_Menit, Lembur_Menit: r.Lembur_Menit, Gaji_Pokok: pokok, Tunj_Tetap: tetap, Tunj_Harian: harian, Upah_Lembur: lembur, Bonus: bonus, Pot_Absen: potA, Bruto: bruto, JHT: jht, JP: jp, Kesehatan: kes, PPh21: pph, Pot_Lain: potL, Total_Potongan: pot, Neto: bruto - pot, BPJS_Persh: persh, Bruto_Pajak: bp, Tarif: trf, Galat: g.join('; ') };
}
function konteksGaji_(per, a, z) {
  var X = { per: per, a: a, z: z, K: kShift_(), C: petaCuti_(a, z), A: petaAbsen_(a, z), bpjs: bpjs_(), pph: konfig_('PPH21_METODE', 'TER') !== 'TIDAK', absen: konfig_('PAYROLL_PAKAI_ABSENSI', 'YA') !== 'TIDAK', tahun: {} };
  DB.all('Payroll_D').forEach(function (s) { if (s.Status !== 'Final' || s.Hapus || s.Periode.slice(0, 4) !== per.slice(0, 4) || s.Periode >= per) return; var o = X.tahun[s.Employee_ID] = X.tahun[s.Employee_ID] || { b: 0, i: 0, p: 0 }; o.b += s.Bruto_Pajak; o.i += s.JHT + s.JP; o.p += s.PPh21; }); return X;
}
/* Bertahap: tiap panggilan menghitung 60 karyawan, klien mengulang sampai selesai (aman untuk 300+ orang) */
function prosesPayroll_(ctx, p) {
  var per = p.periode; if (!bulanSah_(per) || per > hariIni_().slice(0, 7)) throw tolak_('periode', 'Pilih bulan yang sudah berjalan.'); var h = DB.satu('Payroll_H', function (r) { return r.Periode === per && r.Status !== 'Dibatalkan'; }), R = rentangGaji_(per); if (h && ['Draft', 'Ditolak'].indexOf(h.Status) < 0) throw galat_('KONFLIK', 'Payroll ' + bulanTeks_(per) + ' berstatus ' + h.Status + '.');
  var semua = DB.all('Employee').filter(function (e) { var d = det_(e.Employee_ID); return d.Gaji_Pokok > 0 && !(d.Tgl_Masuk && d.Tgl_Masuk > R.z) && !(d.Tgl_Keluar && d.Tgl_Keluar < R.a) && (e.Status !== 'Nonaktif' || d.Tgl_Keluar >= R.a); }); if (!semua.length) throw galat_('VALIDATION', 'Belum ada karyawan yang gajinya terisi. Lengkapi di menu Karyawan & Gaji.');
  if (!h) { var n = nomor_('PAY'); h = DB.tambah('Payroll_H', { Payroll_ID: n.id, No_Payroll: n.no, Periode: per, Tanggal: R.z > hariIni_() ? hariIni_() : R.z, Dari: R.a, Sampai: R.z, Departemen: 'HR', Status: 'Draft' }, ctx); audit_(ctx, 'Tambah', 'Payroll', n.no, null, { periode: per }); }
  else if (!p.mulai) DB.ubah('Payroll_H', h.Payroll_ID, { Dari: R.a, Sampai: R.z, Status: 'Draft', Alasan_Tolak: '' }, ctx);
  var i = num_(p.mulai), X = konteksGaji_(per, R.a, R.z), lama = {}; DB.all('Payroll_D').forEach(function (s) { if (s.Payroll_ID === h.Payroll_ID) lama[s.Employee_ID] = s; });
  semua.slice(i, i + PAYROLL_POTONG).forEach(function (e) { var l = lama[e.Employee_ID], s = hitungSlip_(X, e, det_(e.Employee_ID), l); s.Hapus = ''; if (l) DB.ubah('Payroll_D', l.Slip_ID, s); else { var pn = h.No_Payroll.split('/'); DB.tambah('Payroll_D', Object.assign({ Slip_ID: 'SLIP-' + per + '-' + e.Employee_ID, Payroll_ID: h.Payroll_ID, No_Slip: 'SLIP/' + ROMAWI[+per.slice(5) - 1] + '/' + per.slice(0, 4) + '/' + e.Employee_ID.replace('EMP-', ''), Periode: per, Tanggal: h.Tanggal, Employee_ID: e.Employee_ID, Status: 'Draft' }, s)); } });
  var next = i + PAYROLL_POTONG, selesai = next >= semua.length; if (selesai) { var ids = peta_(semua, 'Employee_ID'); Object.keys(lama).forEach(function (k) { if (!ids[k] && !lama[k].Hapus) DB.ubah('Payroll_D', lama[k].Slip_ID, { Hapus: 'Y' }); }); totalPayroll_(ctx, h.Payroll_ID); } return { id: h.Payroll_ID, selesai: selesai, mulai: next, diproses: Math.min(next, semua.length), total: semua.length };
}
function slipDari_(id) { return DB.cari('Payroll_D', function (s) { return s.Payroll_ID === id && !s.Hapus; }); }
function totalPayroll_(ctx, id) { var s = slipDari_(id); return DB.ubah('Payroll_H', id, { Karyawan: s.length, Total_Bruto: jumlah_(s, 'Bruto'), Total_Potongan: jumlah_(s, 'Total_Potongan'), Total_PPh: jumlah_(s, 'PPh21'), Total_BPJS: jumlah_(s, function (x) { return x.JHT + x.JP + x.Kesehatan; }), Total_BPJS_Persh: jumlah_(s, 'BPJS_Persh'), Total_Nilai: jumlah_(s, 'Neto') }, ctx); }
function ambilPayroll_(ctx, p) {
  var h = DB.get('Payroll_H', p.id); if (!h) throw galat_('TIDAK_ADA', 'Payroll tidak ditemukan.'); var s = slipDari_(p.id), g = {}, l = DB.satu('Payroll_H', function (r) { return r.Periode === bulanLalu_(h.Periode) && r.Status !== 'Dibatalkan'; }); s.forEach(function (x) { var o = g[x.Departemen] = g[x.Departemen] || { dept: x.Departemen, n: 0, bruto: 0, lembur: 0, neto: 0 }; o.n++; o.bruto += x.Bruto; o.lembur += x.Upah_Lembur; o.neto += x.Neto; });
  return { h: h, garis: linimasa_(p.id), lalu: l ? ambil_(l, 'Periode Karyawan Total_Bruto Total_Nilai') : null, dept: Object.keys(g).map(function (k) { return g[k]; }).sort(function (a, b) { return b.bruto - a.bruto; }), galat: s.filter(function (x) { return x.Galat; }).length, slip: ringkas_(s.sort(function (a, b) { return a.Nama < b.Nama ? -1 : 1; }), 'Slip_ID No_Slip Employee_ID NIK Nama Departemen Jabatan PTKP Hari_Kerja Hadir Sakit Cuti Izin Alpa Lembur_Menit Gaji_Pokok Tunj_Tetap Tunj_Harian Upah_Lembur Bonus Pot_Absen Bruto JHT JP Kesehatan PPh21 Pot_Lain Total_Potongan Neto BPJS_Persh Tarif Galat Catatan') };
}
function ubahSlip_(ctx, p) {
  var s = DB.get('Payroll_D', p.id), h = s ? DB.get('Payroll_H', s.Payroll_ID) : null; if (!h || s.Hapus) throw galat_('TIDAK_ADA', 'Slip tidak ditemukan.'); if (['Draft', 'Ditolak'].indexOf(h.Status) < 0) throw galat_('KONFLIK', 'Payroll berstatus ' + h.Status + ' tidak bisa diubah.'); var b = num_(p.Bonus), q = num_(p.Pot_Lain); if (b < 0) throw tolak_('Bonus', 'Tidak boleh negatif.'); if (q < 0) throw tolak_('Pot_Lain', 'Tidak boleh negatif.');
  var n = hitungSlip_(konteksGaji_(h.Periode, h.Dari, h.Sampai), DB.get('Employee', s.Employee_ID), det_(s.Employee_ID), { Bonus: b, Pot_Lain: q }); if (n.Total_Potongan > n.Bruto) throw tolak_('Pot_Lain', 'Total potongan ' + rupiah_(n.Total_Potongan) + ' melebihi gaji kotor ' + rupiah_(n.Bruto) + '.'); n.Catatan = String(p.Catatan || '').slice(0, 300); var l = Object.assign({}, s); DB.ubah('Payroll_D', p.id, n); audit_(ctx, 'Ubah', 'Slip gaji', s.No_Slip, ambil_(l, 'Bonus Pot_Lain Neto'), ambil_(n, 'Bonus Pot_Lain Neto')); totalPayroll_(ctx, h.Payroll_ID); return { neto: n.Neto };
}
function ajukanPayroll_(ctx, p) {
  var h = cekDraf_('PAY', p.id), s = slipDari_(p.id), g = s.filter(function (x) { return /melebihi|PTKP/.test(x.Galat); }), t = s.filter(function (x) { return /lembur/.test(x.Galat); }).length; if (!s.length) throw galat_('VALIDATION', 'Hitung payroll dahulu.'); if (g.length) throw galat_('VALIDATION', g.length + ' slip perlu diperbaiki: ' + g.slice(0, 3).map(function (x) { return x.Nama + ' (' + x.Galat + ')'; }).join(', ') + '.'); if (t && !p.abaikanLembur) throw galat_('BUDGET', t + ' karyawan punya lembur yang belum diputuskan. Lembur itu tidak ikut dibayar bila payroll diajukan sekarang.');
  if (h.Sampai > hariIni_()) { if (!p.abaikanLembur) throw galat_('BUDGET', 'Periode payroll baru berakhir ' + h.Sampai + '. Hari kerja yang belum lewat belum terhitung hadir.'); } return ajukan_(ctx, 'PAY', p.id, { catatan: s.length + ' karyawan, ' + bulanTeks_(h.Periode) });
}
function infoPayroll_(h) { var l = DB.satu('Payroll_H', function (r) { return r.Periode === bulanLalu_(h.Periode) && ['Disetujui', 'Dibayar'].indexOf(r.Status) > -1; }), i = [h.Karyawan + ' karyawan. Gaji kotor ' + rupiah_(h.Total_Bruto) + ', potongan ' + rupiah_(h.Total_Potongan) + ', BPJS ditanggung perusahaan ' + rupiah_(h.Total_BPJS_Persh) + '.']; if (l && l.Total_Bruto) { var d = (h.Total_Bruto - l.Total_Bruto) / l.Total_Bruto * 100; i.push('Gaji kotor ' + (d >= 0 ? 'naik ' : 'turun ') + angka_(bulat_(Math.abs(d), 1)) + '% dari bulan sebelumnya (' + l.Karyawan + ' karyawan).'); } return i; }
/* Payroll final → slip terkunci + jurnal beban gaji (HR → Finance) */
function payrollDisetujui_(ctx, h) {
  var s = slipDari_(h.Payroll_ID), pr = 0, um = 0; s.forEach(function (x) { DB.ubah('Payroll_D', x.Slip_ID, { Status: 'Final' }); if (x.Departemen === 'PROD' || x.Departemen === 'QC') pr += x.Bruto; else um += x.Bruto; });
  catatJurnal_(ctx, { tgl: h.Tanggal, tipe: 'PAY', no: h.No_Payroll, ket: 'Gaji ' + bulanTeks_(h.Periode), baris: [['5-1420', pr], ['6-1110', um], ['6-1120', h.Total_BPJS_Persh], ['2-1310', -h.Total_Nilai], ['2-1220', -h.Total_PPh], ['2-1230', -(h.Total_BPJS + h.Total_BPJS_Persh)], ['1-1230', -jumlah_(s, 'Pot_Lain')]] });
  DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'FIN' && u.Role_ID !== 'OPERATOR'; }).forEach(function (u) { lonceng_(u.User_ID, 'Payroll siap dibayar', bulanTeks_(h.Periode) + ' · ' + rupiah_(h.Total_Nilai), '#/kas', 'uang'); });
}
function bayarPayroll_(ctx, p) {
  var h = DB.get('Payroll_H', p.id); if (!h || h.Status !== 'Disetujui') throw galat_('KONFLIK', 'Hanya payroll yang sudah disetujui yang bisa dibayar.'); var t = cekPeriode_(cekTanggalDok_(p.Tanggal)); if (!p.Rekening) throw tolak_('Rekening', 'Pilih akun kas/bank.'); var no = nomor_('BKK').no;
  catatKas_(ctx, { Tanggal: t, Jenis: 'Keluar', Akun: p.Rekening, Kategori: 'Gaji', Keterangan: 'Gaji ' + bulanTeks_(h.Periode) + ' · ' + h.Karyawan + ' karyawan', Ref_Tipe: 'PAY', Ref_No: no, Nilai: h.Total_Nilai, Kode_Akun: '2-1310' }); catatJurnal_(ctx, { tgl: t, tipe: 'BKK', no: no, ket: 'Bayar gaji ' + bulanTeks_(h.Periode), baris: [['2-1310', h.Total_Nilai], [akunKas_(p.Rekening), -h.Total_Nilai]] });
  DB.ubah('Payroll_H', h.Payroll_ID, { Status: 'Dibayar', Dibayar_Pada: t, Rekening: p.Rekening }, ctx); audit_(ctx, 'Ubah', 'Payroll dibayar', h.No_Payroll, null, { nilai: h.Total_Nilai, rekening: p.Rekening }); var u = {}; DB.all('Users').forEach(function (x) { if (x.Status === 'Aktif' && x.Employee_ID) u[x.Employee_ID] = x; }); slipDari_(h.Payroll_ID).forEach(function (s) { if (u[s.Employee_ID]) notif_('SLIP_GAJI', { user: u[s.Employee_ID] }, { bulan: bulanTeks_(h.Periode) }, s.Slip_ID, '#/saya?t=slip'); }); return { no: no };
}
/* Slip sendiri boleh dibuka siapa pun; slip orang lain hanya lewat hak payroll */
function slipSaya_(emp) { var ok = {}; DB.all('Payroll_H').forEach(function (h) { if (['Disetujui', 'Dibayar'].indexOf(h.Status) > -1) ok[h.Payroll_ID] = h; }); return DB.cari('Payroll_D', function (s) { return s.Employee_ID === emp && s.Status === 'Final' && !s.Hapus && ok[s.Payroll_ID]; }).slice(-12).reverse().map(function (s) { return { id: s.Slip_ID, no: s.No_Slip, periode: s.Periode, neto: s.Neto, dibayar: ok[s.Payroll_ID].Dibayar_Pada }; }); }
function ambilSlip_(ctx, p) {
  var ids = Array.isArray(p.ids) ? p.ids.slice(0, 100) : [p.id], bl = {}; return ids.map(function (id) { var s = DB.get('Payroll_D', id), h = s ? DB.get('Payroll_H', s.Payroll_ID) : null, saya = s && s.Employee_ID === ctx.u.Employee_ID && s.Status === 'Final'; if (!h || s.Hapus || !saya && !boleh_(ctx, 'payroll', 'L')) throw galat_('FORBIDDEN', 'Slip gaji ini tidak bisa dibuka.'); var d = det_(s.Employee_ID), o = Object.assign({}, s); o.Bank = d.Bank ? d.Bank + ' ' + '•••' + String(d.No_Rekening || '').slice(-4) : ''; o.NPWP = d.NPWP || ''; o.Dari = h.Dari; o.Sampai = h.Sampai; o.Dibayar_Pada = h.Dibayar_Pada; o.verif = kodeVerif_('SLIP', s.Slip_ID); void bl; return o; });
}

/* ===== Kepegawaian.gs ===== */
/* ============================================================================
 * Kepegawaian.gs — data karyawan, shift & jadwal, absensi, cuti, KPI, training.
 *
 * Siapa melihat apa (diperiksa di server):
 *   HR, Direksi, Super Admin → semua karyawan · Manager → departemennya
 *   Staf & operator → data dirinya sendiri. Gaji pokok hanya lewat fitur sdm.
 * ========================================================================== */
function aksiKepegawaian_() {
  return {
    'sdm.list': { f: 'sdm', fn: daftarSdm_ },
    'sdm.get': { f: 'sdm', fn: ambilSdm_ },
    'sdm.simpan': { f: 'sdm', h: 'TU', tulis: true, fn: simpanSdm_ },
    'shift.list': { f: 'absensi', fn: function () { return { shift: DB.cari('Shift', function (s) { return s.Status !== 'Nonaktif'; }), libur: DB.cari('Libur', function (l) { return !l.Hapus; }).sort(function (a, b) { return a.Tanggal < b.Tanggal ? -1 : 1; }) }; } },
    'shift.simpan': { f: 'sdm', h: 'TU', tulis: true, fn: simpanShift_ },
    'shift.libur': { f: 'sdm', h: 'TU', tulis: true, fn: simpanLibur_ },
    'shift.jadwal': { f: 'absensi', fn: jadwalShift_ },
    'shift.jadwalSimpan': { f: 'absensi', h: 'U', tulis: true, fn: simpanJadwal_ },
    'absensi.hari': { f: 'absensi', fn: absenHari_ },
    'absensi.rekap': { f: 'absensi', fn: rekapAbsen_ },
    'absensi.saya': { f: 'absensi', fn: absenSaya_ },
    'absensi.catat': { f: 'absensi', h: 'T', tulis: true, fn: catatAbsen_ },
    'absensi.simpan': { f: 'absensi', h: 'TU', tulis: true, fn: koreksiAbsen_ },
    'absensi.lembur': { f: 'absensi', h: 'AU', tulis: true, fn: putusLembur_ },
    'absensi.impor': { f: 'absensi', h: 'TU', tulis: true, fn: imporAbsen_ },
    'cuti.list': { f: 'cuti', fn: daftarCuti_ },
    'cuti.get': { f: 'cuti', fn: function (ctx, p) { var o = bungkusDok_('CUTI', p.id); wajibLihatEmp_(ctx, o.h.Employee_ID, 'cuti', o.h.CUTI_ID || p.id); o.emp = empRingkas_(o.h.Employee_ID); o.saldo = saldoCuti_(o.h.Employee_ID, o.h.Tgl_Mulai.slice(0, 4)); return o; } },
    'cuti.simpan': { f: 'cuti', h: 'T', tulis: true, fn: simpanCuti_ },
    'cuti.batal': { f: 'cuti', h: 'T', tulis: true, fn: batalCuti_ },
    'kpi.list': { f: 'kpi', fn: daftarKpi_ },
    'kpi.siap': { f: 'kpi', h: 'TU', fn: siapKpi_ },
    'kpi.simpan': { f: 'kpi', h: 'TU', tulis: true, fn: simpanKpi_ },
    'training.list': { f: 'training', fn: daftarTraining_ },
    'training.simpan': { f: 'training', h: 'TU', tulis: true, fn: simpanTraining_ }
  };
}
/* ---------- Lingkup data ---------- */
function lingkup_(ctx, fitur) { var r = DB.get('Akses_Matrix', ctx.u.Role_ID + '|' + fitur); if (r && r.Lingkup === 'Semua' && ctx.u.Role_ID !== 'STAFF' && ctx.u.Role_ID !== 'OPERATOR' || ctx.u.Departemen === 'HR' && ctx.u.Role_ID !== 'OPERATOR') return 'semua'; return boleh_(ctx, fitur, 'UA') ? 'dept' : 'sendiri'; }
function bolehEmp_(ctx, emp, fitur) { var l = lingkup_(ctx, fitur); return l === 'semua' || !!emp && (emp.Employee_ID === ctx.u.Employee_ID || l === 'dept' && emp.Departemen === ctx.u.Departemen); }
function wajibLihatEmp_(ctx, id, fitur, ref) { if (!bolehEmp_(ctx, DB.get('Employee', id), fitur) && !(ref && terlibat_(ctx, ref))) throw galat_('FORBIDDEN', 'Data karyawan ini di luar wewenang Anda.'); }
function empAktif_() { return DB.cari('Employee', function (r) { return r.Status !== 'Nonaktif'; }).sort(function (a, b) { return a.Nama < b.Nama ? -1 : 1; }); }
function empRingkas_(id) { return ambil_(DB.get('Employee', id) || {}, 'Employee_ID NIK Nama Departemen Jabatan'); }
function empSaya_(ctx) { var e = ctx.u.Employee_ID ? DB.get('Employee', ctx.u.Employee_ID) : null; if (!e) throw galat_('VALIDATION', 'Akun Anda belum dihubungkan ke data karyawan. Minta HR atau Super Admin mengisi kolom Karyawan di data pengguna.'); return e; }
function det_(id) { return DB.get('Karyawan_Detail', id) || {}; }
function bekerja_(id, tgl) { var d = det_(id); return !(d.Tgl_Masuk && tgl < d.Tgl_Masuk || d.Tgl_Keluar && tgl > d.Tgl_Keluar); }

/* ---------- Karyawan ---------- */
var ISI_DETAIL = 'Status_Kerja Tgl_Masuk Tgl_Keluar Akhir_Kontrak Jenis_Kelamin Tgl_Lahir Alamat Kontak_Darurat NIK_KTP NPWP Status_PTKP No_BPJS_TK No_BPJS_Kes Ikut_TK Ikut_JP Ikut_Kes Bank No_Rekening Atas_Nama Gaji_Pokok Tunj_Tetap Tunj_Harian Shift_ID Jatah_Cuti Tahun_Awal Bruto_Awal Iuran_Awal PPh_Awal Catatan';
function daftarSdm_() {
  return ringkas_(DB.all('Employee').map(function (e) { var d = det_(e.Employee_ID), o = Object.assign({}, e); ['Status_Kerja', 'Tgl_Masuk', 'Akhir_Kontrak', 'Gaji_Pokok', 'Tunj_Tetap', 'Status_PTKP', 'Shift_ID'].forEach(function (k) { o[k] = d[k]; }); o.Lengkap = d.Gaji_Pokok > 0 && d.Tgl_Masuk && d.Status_PTKP ? 'Lengkap' : 'Belum Lengkap'; return o; }), 'Employee_ID NIK Nama Departemen Jabatan Status_Kerja Tgl_Masuk Akhir_Kontrak Gaji_Pokok Tunj_Tetap Status_PTKP Shift_ID Telepon Email Lengkap Status');
}
function ambilSdm_(ctx, p) {
  var e = DB.get('Employee', p.id); if (!e) throw galat_('TIDAK_ADA', 'Karyawan tidak ditemukan.'); var u = DB.satu('Users', function (x) { return x.Employee_ID === p.id; }), y = hariIni_().slice(0, 4);
  return { e: e, d: DB.get('Karyawan_Detail', p.id) || {}, user: u ? ambil_(u, 'User_ID Username Role_ID Status') : null, saldo: saldoCuti_(p.id, y), cuti: DB.cari('Cuti', function (c) { return c.Employee_ID === p.id; }).slice(-20).reverse().map(function (c) { return ambil_(c, 'Cuti_ID No_Cuti Jenis Tgl_Mulai Tgl_Selesai Jumlah_Hari Status'); }), kpi: DB.cari('KPI', function (k) { return k.Employee_ID === p.id; }).slice(-8).reverse().map(function (k) { return ambil_(k, 'KPI_ID Periode Nilai Predikat'); }), training: trainingEmp_(p.id) };
}
function simpanSdm_(ctx, p) {
  var h = p.e || {}, d = ambil_(p.d || {}, ISI_DETAIL), s = skema_('Karyawan_Detail'), id = p.id; wajibHak_(ctx, 'sdm', id ? 'U' : 'T'); h.Status = h.Status || 'Aktif';
  Object.keys(d).forEach(function (k) { if (s.tipe[k] === 'n') { d[k] = num_(d[k]); if (d[k] < 0) throw tolak_(k, 'Tidak boleh negatif.'); } else if (s.tipe[k] === 'b') d[k] = d[k] === true || d[k] === 'YA'; else d[k] = String(d[k] === null ? '' : d[k]).trim(); });
  if (d.Status_PTKP && !ptkp_(d.Status_PTKP)) throw tolak_('Status_PTKP', 'Pilih status PTKP.'); if (d.Akhir_Kontrak && d.Tgl_Masuk && d.Akhir_Kontrak < d.Tgl_Masuk) throw tolak_('Akhir_Kontrak', 'Tidak boleh sebelum tanggal masuk.'); if (d.NIK_KTP && !/^\d{16}$/.test(d.NIK_KTP)) throw tolak_('NIK_KTP', 'NIK KTP harus 16 angka.'); if (d.Shift_ID && !DB.get('Shift', d.Shift_ID)) throw tolak_('Shift_ID', 'Pilih shift.');
  var r = ambil_(h, MASTER.karyawan.isi); wajib_(r, MASTER.karyawan.wajib); if (!DEPT[r.Departemen]) throw tolak_('Departemen', 'Departemen tidak dikenal.'); r.NIK = String(r.NIK).trim().toUpperCase(); r.Tarif_Jam = num_(r.Tarif_Jam) || (d.Gaji_Pokok ? Math.round((d.Gaji_Pokok + num_(d.Tunj_Tetap)) / 173) : 0); if (r.Email && !emailSah_(r.Email)) throw tolak_('Email', 'Format email tidak benar.');
  if (DB.satu('Employee', function (x) { return x.NIK.toUpperCase() === r.NIK && x.Employee_ID !== id; })) throw tolak_('NIK', r.NIK + ' sudah dipakai.');
  if (id) { var l = DB.get('Employee', id); if (!l) throw galat_('TIDAK_ADA', 'Karyawan tidak ditemukan.'); cekVersi_(l, p.ver); l = Object.assign({}, l); audit_(ctx, 'Ubah', 'Karyawan', r.NIK, l, DB.ubah('Employee', id, r, ctx)); } else { id = idBaru_('EMP'); DB.tambah('Employee', Object.assign({ Employee_ID: id }, r), ctx); audit_(ctx, 'Tambah', 'Karyawan', r.NIK, null, r); }
  if (p.d) { d.Dokumen = lampiran_((p.d || {}).Dokumen); var a = DB.get('Karyawan_Detail', id); if (a) { a = Object.assign({}, a); audit_(ctx, 'Ubah', 'Data kepegawaian', r.NIK, a, DB.ubah('Karyawan_Detail', id, d, ctx)); } else { DB.tambah('Karyawan_Detail', Object.assign({ Employee_ID: id }, d), ctx); audit_(ctx, 'Tambah', 'Data kepegawaian', r.NIK); } } return { id: id };
}

/* ---------- Shift, jadwal mingguan, hari libur ---------- */
function simpanShift_(ctx, p) {
  var r = ambil_(p, 'Kode Nama Jam_Masuk Jam_Keluar Istirahat Toleransi Hari_Kerja Status'), id = p.Shift_ID; wajib_(r, { Kode: 'Kode', Nama: 'Nama', Jam_Masuk: 'Jam masuk', Jam_Keluar: 'Jam keluar' }); ['Jam_Masuk', 'Jam_Keluar'].forEach(function (k) { if (!/^\d{1,2}:\d{2}$/.test(r[k])) throw tolak_(k, 'Jam tidak valid.'); r[k] = pad_(r[k], 5); }); r.Kode = String(r.Kode).toUpperCase().slice(0, 8); r.Istirahat = Math.max(0, num_(r.Istirahat)); r.Toleransi = Math.max(0, num_(r.Toleransi)); r.Status = r.Status || 'Aktif';
  r.Hari_Kerja = String(r.Hari_Kerja || '').split(',').map(function (x) { return x.trim(); }).filter(function (x) { return /^[1-7]$/.test(x); }).sort().join(','); if (!r.Hari_Kerja) throw tolak_('Hari_Kerja', 'Pilih minimal satu hari kerja.'); if (DB.satu('Shift', function (x) { return x.Kode === r.Kode && x.Shift_ID !== id && x.Status !== 'Nonaktif'; })) throw tolak_('Kode', 'Kode sudah dipakai.');
  if (id) { var l = Object.assign({}, DB.get('Shift', id)); audit_(ctx, 'Ubah', 'Shift', r.Kode, l, DB.ubah('Shift', id, r, ctx)); return { id: id }; } id = idBaru_('SHF'); DB.tambah('Shift', Object.assign({ Shift_ID: id }, r), ctx); audit_(ctx, 'Tambah', 'Shift', r.Kode, null, r); return { id: id };
}
function simpanLibur_(ctx, p) { if (!tglSah_(p.Tanggal)) throw tolak_('Tanggal', 'Isi tanggal.'); var t = p.Tanggal.slice(0, 10), l = DB.get('Libur', t), isi = { Nama: String(p.Nama || '').slice(0, 100), Jenis: p.Jenis === 'Cuti Bersama' ? 'Cuti Bersama' : 'Libur', Hapus: p.hapus ? 'Y' : '' }; if (!p.hapus) wajib_(isi, { Nama: 'Nama hari libur' }); if (l) DB.ubah('Libur', t, isi); else DB.tambah('Libur', Object.assign({ Tanggal: t }, isi)); audit_(ctx, p.hapus ? 'Hapus' : 'Tambah', 'Hari libur', t, null, isi); return true; }
function senin_(t) { return tglTambah_(t, -((hariKe_(t) + 6) % 7)); }
/* Konteks shift: dihitung sekali per permintaan */
function kShift_() { var sh = DB.all('Shift'), j = {}; DB.all('Jadwal_Shift').forEach(function (r) { j[r.Minggu + '|' + r.Employee_ID] = r.Shift_ID; }); var lb = {}; DB.all('Libur').forEach(function (l) { if (!l.Hapus) lb[l.Tanggal] = l; }); return { shift: peta_(sh, 'Shift_ID'), jadwal: j, libur: lb, bawaan: sh.filter(function (s) { return s.Status !== 'Nonaktif'; })[0] || { Shift_ID: '', Kode: '-', Nama: 'Kerja', Jam_Masuk: '08:00', Jam_Keluar: '17:00', Istirahat: 60, Toleransi: 0, Hari_Kerja: '1,2,3,4,5' } }; }
function shiftEmp_(K, id, tgl) { return K.shift[K.jadwal[senin_(tgl) + '|' + id]] || K.shift[det_(id).Shift_ID] || K.bawaan; }
function hariKerja_(K, sh, tgl) { return !K.libur[tgl] && ('' + sh.Hari_Kerja).split(',').indexOf(String(hariKe_(tgl) || 7)) > -1; }
function jadwalShift_(ctx, p) {
  var m = senin_(tglSah_(p.minggu) ? p.minggu : hariIni_()), K = kShift_(); return { minggu: m, shift: DB.cari('Shift', function (s) { return s.Status !== 'Nonaktif'; }), rows: empAktif_().filter(function (e) { return bolehEmp_(ctx, e, 'absensi'); }).map(function (e) { return { id: e.Employee_ID, nik: e.NIK, nama: e.Nama, dept: e.Departemen, bawaan: det_(e.Employee_ID).Shift_ID || K.bawaan.Shift_ID, shift: K.jadwal[m + '|' + e.Employee_ID] || '', lalu: K.jadwal[tglTambah_(m, -7) + '|' + e.Employee_ID] || '' }; }) };
}
function simpanJadwal_(ctx, p) {
  var m = senin_(p.minggu), n = 0; if (!tglSah_(p.minggu)) throw galat_('VALIDATION', 'Minggu tidak valid.'); if (m < senin_(tglTambah_(hariIni_(), -7))) throw galat_('VALIDATION', 'Jadwal minggu yang sudah lama tidak bisa diubah.');
  Object.keys(p.isi || {}).forEach(function (id) { var s = p.isi[id], e = DB.get('Employee', id), k = m + '|' + id, l = DB.get('Jadwal_Shift', k); if (!e || !bolehEmp_(ctx, e, 'absensi')) throw galat_('FORBIDDEN', 'Ada karyawan di luar wewenang Anda.'); if (s && !DB.get('Shift', s)) throw galat_('VALIDATION', 'Shift tidak dikenal.'); if (l) { if (l.Shift_ID !== s) { DB.ubah('Jadwal_Shift', k, { Shift_ID: s }); n++; } } else if (s) { DB.tambah('Jadwal_Shift', { Jadwal_ID: k, Minggu: m, Employee_ID: id, Shift_ID: s }); n++; } }); if (n) audit_(ctx, 'Ubah', 'Jadwal shift', m, null, { jumlah: n }); return { jumlah: n };
}

/* ---------- Absensi ---------- */
function geserJam_(a, b) { var d = menitJam_(a) - menitJam_(b); return d > 720 ? d - 1440 : d < -720 ? d + 1440 : d; }        // aman untuk shift lewat tengah malam
function hitungAbsen_(K, sh, tgl, masuk, keluar) {
  var o = { Menit_Kerja: 0, Terlambat: 0, Pulang_Cepat: 0, Menit_Lembur: 0 }, kerja = hariKerja_(K, sh, tgl), blt = Math.max(1, num_(konfig_('LEMBUR_BULAT', 30))), bulat = function (m) { return Math.floor(m / blt) * blt; };
  if (kerja && masuk) { var t = geserJam_(masuk, sh.Jam_Masuk); o.Terlambat = t > sh.Toleransi ? t : 0; } if (!masuk || !keluar) return o; var lama = selisihMenit_(masuk, keluar); o.Menit_Kerja = Math.max(0, lama - (lama > 300 ? sh.Istirahat : 0));
  if (kerja) { var x = geserJam_(keluar, sh.Jam_Keluar); o.Pulang_Cepat = x < 0 ? -x : 0; o.Menit_Lembur = x > 0 ? bulat(x) : 0; } else o.Menit_Lembur = bulat(o.Menit_Kerja); return o;
}
function tulisAbsen_(ctx, K, e, tgl, isi) {
  var id = tgl + '|' + e.Employee_ID, l = DB.get('Absensi', id), sh = shiftEmp_(K, e.Employee_ID, tgl), r = Object.assign({ Tanggal: tgl, Employee_ID: e.Employee_ID, Shift_ID: sh.Shift_ID, Status: 'Hadir' }, l || {}, isi); Object.assign(r, r.Status === 'Hadir' ? hitungAbsen_(K, sh, tgl, r.Jam_Masuk, r.Jam_Keluar) : { Menit_Kerja: 0, Terlambat: 0, Pulang_Cepat: 0, Menit_Lembur: 0 });
  if (!l || l.Menit_Lembur !== r.Menit_Lembur) { r.Status_Lembur = r.Menit_Lembur > 0 ? 'Menunggu' : ''; r.Lembur_Setuju = 0; } delete r.__kosong; if (l) return DB.ubah('Absensi', id, r); return DB.tambah('Absensi', Object.assign({ Absen_ID: id }, r));
}
function jarakMeter_(a, b, c, d) { var r = Math.PI / 180, x = Math.sin((c - a) * r / 2), y = Math.sin((d - b) * r / 2), h = x * x + Math.cos(a * r) * Math.cos(c * r) * y * y; return 2 * 6371000 * Math.asin(Math.min(1, Math.sqrt(h))); }
/* Absen mandiri dari HP. Shift malam: jam keluar dini hari melengkapi absen tanggal kemarin. */
function catatAbsen_(ctx, p) {
  var e = empSaya_(ctx), wk = waktuKlien_(p.waktu), K = kShift_(), jenis = p.jenis === 'keluar' ? 'keluar' : 'masuk', tgl = wk.tgl, ket = '', pos = String(konfig_('ABSEN_LOKASI')).split(',').map(Number);
  if (pos.length >= 2 && pos[0]) { var L = p.lokasi || {}; if (!L.lat) throw galat_('VALIDATION', 'Aktifkan izin lokasi di HP Anda untuk absen.'); var j = jarakMeter_(pos[0], pos[1], Number(L.lat), Number(L.lng)); if (j > (pos[2] || 200) + Math.min(100, num_(L.akurasi))) throw galat_('VALIDATION', 'Anda berada ' + angka_(Math.round(j)) + ' m dari titik absen. Absen hanya bisa di area perusahaan.'); ket = Math.round(j) + ' m'; }
  if (!bekerja_(e.Employee_ID, tgl)) throw galat_('KONFLIK', 'Masa kerja Anda tidak mencakup tanggal ini.'); var a = DB.get('Absensi', tgl + '|' + e.Employee_ID);
  if (jenis === 'masuk') { if (a && a.Jam_Masuk) { if (p.kunci) return { tgl: tgl, masuk: a.Jam_Masuk, ulang: true }; throw galat_('KONFLIK', 'Anda sudah absen masuk pukul ' + a.Jam_Masuk + '.'); } a = tulisAbsen_(ctx, K, e, tgl, { Jam_Masuk: wk.jam, Status: 'Hadir', Sumber: 'Mandiri', Catatan: ket }); return { tgl: tgl, masuk: a.Jam_Masuk, telat: a.Terlambat }; }
  if (!a || !a.Jam_Masuk) { var k = tglTambah_(tgl, -1), b = DB.get('Absensi', k + '|' + e.Employee_ID); if (b && b.Jam_Masuk && !b.Jam_Keluar && selisihMenit_(b.Jam_Masuk, wk.jam) <= 960 && menitJam_(wk.jam) < menitJam_(b.Jam_Masuk)) { tgl = k; a = b; } } if (!a || !a.Jam_Masuk) throw galat_('KONFLIK', 'Anda belum absen masuk hari ini.');
  if (selisihMenit_(a.Jam_Masuk, wk.jam) < 1) throw galat_('KONFLIK', 'Jam keluar sama dengan jam masuk.'); a = tulisAbsen_(ctx, K, e, tgl, { Jam_Keluar: wk.jam }); return { tgl: tgl, masuk: a.Jam_Masuk, keluar: a.Jam_Keluar, kerja: a.Menit_Kerja, lembur: a.Menit_Lembur };
}
function koreksiAbsen_(ctx, p) {
  var e = DB.get('Employee', p.Employee_ID), t = cekTanggalDok_(p.Tanggal); if (!e) throw tolak_('Employee_ID', 'Pilih karyawan.'); if (lingkup_(ctx, 'absensi') === 'sendiri' || !bolehEmp_(ctx, e, 'absensi')) throw galat_('FORBIDDEN', 'Koreksi absensi dilakukan oleh atasan atau HR.'); if (ctx.u.Departemen !== 'HR' && ctx.u.Role_ID !== 'SUPERADMIN' && e.Employee_ID === ctx.u.Employee_ID) throw galat_('FORBIDDEN', 'Absensi Anda sendiri dikoreksi oleh HR.'); if (String(p.Catatan || '').trim().length < 3) throw tolak_('Catatan', 'Alasan koreksi wajib diisi.');
  kunciGaji_(t); ['Jam_Masuk', 'Jam_Keluar'].forEach(function (k) { if (p[k] && !/^\d{1,2}:\d{2}$/.test(p[k])) throw tolak_(k, 'Jam tidak valid.'); }); var st = ['Hadir', 'Sakit', 'Izin', 'Alpa', 'Dinas'].indexOf(p.Status) > -1 ? p.Status : 'Hadir'; if (st === 'Hadir' && !p.Jam_Masuk) throw tolak_('Jam_Masuk', 'Isi jam masuk.');
  var l = Object.assign({}, DB.get('Absensi', t + '|' + e.Employee_ID) || {}), r = tulisAbsen_(ctx, kShift_(), e, t, { Jam_Masuk: st === 'Hadir' ? pad_(p.Jam_Masuk, 5) : '', Jam_Keluar: st === 'Hadir' && p.Jam_Keluar ? pad_(p.Jam_Keluar, 5) : '', Status: st, Sumber: 'Koreksi', Catatan: String(p.Catatan).slice(0, 200) }); audit_(ctx, 'Ubah', 'Koreksi absensi', e.NIK + ' ' + t, l, r); return true;
}
function kunciGaji_(tgl) { var r = DB.satu('Payroll_H', function (x) { return tgl >= x.Dari && tgl <= x.Sampai && ['Menunggu Approval', 'Disetujui', 'Dibayar'].indexOf(x.Status) > -1; }); if (r) throw galat_('KONFLIK', 'Absensi tanggal ini sudah dipakai payroll ' + bulanTeks_(r.Periode) + '.'); }
function putusLembur_(ctx, p) {
  var n = 0; (p.ids || []).forEach(function (id) { var a = DB.get('Absensi', id), e = a ? DB.get('Employee', a.Employee_ID) : null; if (!a || !a.Menit_Lembur) return; if (!bolehEmp_(ctx, e, 'absensi') || lingkup_(ctx, 'absensi') === 'sendiri') throw galat_('FORBIDDEN', 'Lembur ini di luar wewenang Anda.'); if (e.Employee_ID === ctx.u.Employee_ID && ctx.u.Role_ID !== 'SUPERADMIN') throw galat_('FORBIDDEN', 'Lembur Anda sendiri diputuskan atasan atau HR.'); kunciGaji_(a.Tanggal); var m = p.menit === undefined || p.menit === '' ? a.Menit_Lembur : Math.min(a.Menit_Lembur, Math.max(0, num_(p.menit))); DB.ubah('Absensi', id, { Status_Lembur: p.setuju ? 'Disetujui' : 'Ditolak', Lembur_Setuju: p.setuju ? m : 0 }); n++; });
  if (!n) throw galat_('KONFLIK', 'Tidak ada lembur yang dipilih.'); audit_(ctx, p.setuju ? 'Approve' : 'Tolak', 'Lembur', n + ' catatan'); return { jumlah: n };
}
/* Impor dari mesin sidik jari: baris [NIK, tanggal, masuk, keluar] atau [NIK, tanggal jam] */
function imporAbsen_(ctx, p) {
  if (lingkup_(ctx, 'absensi') !== 'semua') throw galat_('FORBIDDEN', 'Impor absensi hanya untuk HR.'); var nik = {}; DB.all('Employee').forEach(function (e) { nik[e.NIK.toUpperCase()] = e; }); var g = {}, salah = [], jam = function (v) { var m = String(v || '').match(/(\d{1,2})[:.](\d{2})/); return m ? pad_(m[1], 2) + ':' + m[2] : ''; }, tg = function (v) { v = String(v || '').trim(); var m = v.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return m[0]; m = v.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/); return m ? m[3] + '-' + pad_(m[2], 2) + '-' + pad_(m[1], 2) : ''; };
  (p.baris || []).slice(0, 5000).forEach(function (b, i) { var e = nik[String(b[0] || '').trim().toUpperCase()], t = tg(b[1]), j = [jam(b[2]) || jam(String(b[1]).slice(10)), jam(b[3])].filter(String); if (!e) return salah.push('Baris ' + (i + 1) + ': NIK "' + String(b[0]).slice(0, 20) + '" tidak ada'); if (!t || t > hariIni_()) return salah.push('Baris ' + (i + 1) + ': tanggal tidak valid'); if (!j.length) return salah.push('Baris ' + (i + 1) + ': jam kosong'); var k = t + '|' + e.Employee_ID, x = g[k] = g[k] || { e: e, t: t, j: [] }; x.j = x.j.concat(j); });
  var ks = Object.keys(g), o = { siap: ks.length, salah: salah.slice(0, 30), jumlahSalah: salah.length }; if (!p.tulis) return o; var K = kShift_(), n = 0; ks.forEach(function (k) { var x = g[k], sh = shiftEmp_(K, x.e.Employee_ID, x.t), malam = menitJam_(sh.Jam_Keluar) < menitJam_(sh.Jam_Masuk), j = x.j.slice(); if (!malam) j.sort(); tulisAbsen_(ctx, K, x.e, x.t, { Jam_Masuk: j[0], Jam_Keluar: j.length > 1 ? j[j.length - 1] : '', Status: 'Hadir', Sumber: 'Impor' }); n++; }); audit_(ctx, 'Tambah', 'Impor absensi', '', null, { baris: n, salah: salah.length }); o.tulis = n; return o;
}
/* Status satu hari: absen → cuti disetujui → libur → belum/alpa */
function statusHari_(K, C, e, tgl, a) {
  if (!bekerja_(e.Employee_ID, tgl)) return ''; if (a) return a.Status; var c = C[e.Employee_ID + '|' + tgl]; if (c) return c; var sh = shiftEmp_(K, e.Employee_ID, tgl); if (!hariKerja_(K, sh, tgl)) return 'Libur'; var t = hariIni_(); if (tgl > t) return ''; if (tgl === t) return 'Belum Absen'; var m = konfig_('ABSEN_MULAI'); return m && tgl < m ? 'Hadir' : 'Alpa';
}
function petaCuti_(dari, sampai) { var m = {}, J = jenisCuti_(); DB.all('Cuti').forEach(function (c) { if (c.Status !== 'Disetujui' || c.Tgl_Selesai < dari || c.Tgl_Mulai > sampai) return; var j = J[c.Jenis] || {}, s = c.Jenis === 'SAKIT' ? 'Sakit' : !j.dibayar ? 'Izin' : c.Jenis === 'IZIN' ? 'Izin Dibayar' : 'Cuti'; for (var t = c.Tgl_Mulai < dari ? dari : c.Tgl_Mulai; t <= c.Tgl_Selesai && t <= sampai; t = tglTambah_(t, 1)) m[c.Employee_ID + '|' + t] = s; }); return m; }
function absenHari_(ctx, p) {
  var t = tglSah_(p.tanggal) ? p.tanggal.slice(0, 10) : hariIni_(), K = kShift_(), C = petaCuti_(t, t), n = { Hadir: 0, Telat: 0, Cuti: 0, Sakit: 0, Izin: 0, Alpa: 0, Belum: 0, Libur: 0 };
  var rows = empAktif_().filter(function (e) { return bolehEmp_(ctx, e, 'absensi'); }).map(function (e) { var a = DB.get('Absensi', t + '|' + e.Employee_ID), s = statusHari_(K, C, e, t, a), x = a || {}; if (!s) return null; if (s === 'Hadir' || s === 'Dinas') { n.Hadir++; if (x.Terlambat) n.Telat++; } else if (s === 'Belum Absen') n.Belum++; else if (s === 'Izin Dibayar') n.Izin++; else n[s] = (n[s] || 0) + 1; return { Absen_ID: x.Absen_ID || '', Employee_ID: e.Employee_ID, NIK: e.NIK, Nama: e.Nama, Departemen: e.Departemen, Shift: shiftEmp_(K, e.Employee_ID, t).Kode, Jam_Masuk: x.Jam_Masuk || '', Jam_Keluar: x.Jam_Keluar || '', Terlambat: x.Terlambat || 0, Menit_Kerja: x.Menit_Kerja || 0, Menit_Lembur: x.Menit_Lembur || 0, Status_Lembur: x.Status_Lembur || '', Status: s, Sumber: x.Sumber || '', Catatan: x.Catatan || '' }; }).filter(Boolean);
  var lb = DB.cari('Absensi', function (a) { return a.Status_Lembur === 'Menunggu' && bolehEmp_(ctx, DB.get('Employee', a.Employee_ID), 'absensi') && a.Employee_ID !== ctx.u.Employee_ID; }); return { tanggal: t, lingkup: lingkup_(ctx, 'absensi'), libur: (K.libur[t] || {}).Nama || '', n: n, rows: ringkas_(rows, 'Absen_ID Employee_ID NIK Nama Departemen Shift Jam_Masuk Jam_Keluar Terlambat Menit_Kerja Menit_Lembur Status_Lembur Status Sumber Catatan'), lembur: ringkas_(lb.map(function (a) { var e = DB.get('Employee', a.Employee_ID) || {}; return Object.assign({ Nama: e.Nama, Departemen: e.Departemen }, a); }), 'Absen_ID Tanggal Employee_ID Nama Departemen Jam_Masuk Jam_Keluar Menit_Lembur') };
}
/* Rekap per karyawan untuk satu rentang; dipakai layar rekap, payroll, KPI, dan arsip */
function rekapEmp_(K, C, A, e, dari, sampai) {
  var o = { Hari_Kerja: 0, Hadir: 0, Sakit: 0, Izin: 0, Cuti: 0, Alpa: 0, Telat_Kali: 0, Telat_Menit: 0, Lembur_Menit: 0, Tunggu: 0, lembur: [] };
  for (var t = dari; t <= sampai; t = tglTambah_(t, 1)) { var a = A[t + '|' + e.Employee_ID], sh = shiftEmp_(K, e.Employee_ID, t), hk = hariKerja_(K, sh, t), s = statusHari_(K, C, e, t, a); if (hk && bekerja_(e.Employee_ID, t)) o.Hari_Kerja++; if (s === 'Hadir' || s === 'Dinas') { if (hk) o.Hadir++; } else if (s === 'Sakit') o.Sakit++; else if (s === 'Izin') o.Izin++; else if (s === 'Cuti' || s === 'Izin Dibayar') { if (hk) o.Cuti++; } else if (s === 'Alpa') o.Alpa++; if (a) { if (a.Terlambat) { o.Telat_Kali++; o.Telat_Menit += a.Terlambat; } if (a.Lembur_Setuju > 0) { o.Lembur_Menit += a.Lembur_Setuju; o.lembur.push({ t: t, m: a.Lembur_Setuju, libur: !hk, hari: ('' + sh.Hari_Kerja).split(',').length }); } if (a.Status_Lembur === 'Menunggu') o.Tunggu++; } } return o;
}
function petaAbsen_(dari, sampai) { var m = {}; DB.all('Absensi').forEach(function (a) { if (a.Tanggal >= dari && a.Tanggal <= sampai) m[a.Absen_ID] = a; }); return m; }
function rekapAbsen_(ctx, p) {
  var b = bulanSah_(p.periode) ? p.periode : hariIni_().slice(0, 7), a = b + '-01', z = akhirBulan_(b), t = hariIni_(), ars = {}, ada = false; DB.all('Absensi_Rekap').forEach(function (r) { if (r.Periode === b) { ars[r.Employee_ID] = r; ada = true; } }); if (z > t) z = t; var K = kShift_(), C = petaCuti_(a, z), A = petaAbsen_(a, z);
  var rows = DB.all('Employee').filter(function (e) { return bolehEmp_(ctx, e, 'absensi') && (e.Status !== 'Nonaktif' || ars[e.Employee_ID]); }).map(function (e) { var r = ada ? ars[e.Employee_ID] : rekapEmp_(K, C, A, e, a, z); if (!r) return null; return Object.assign({ Employee_ID: e.Employee_ID, NIK: e.NIK, Nama: e.Nama, Departemen: e.Departemen, Persen: r.Hari_Kerja ? bulat_(r.Hadir / r.Hari_Kerja * 100, 1) : 0 }, ambil_(r, 'Hari_Kerja Hadir Sakit Izin Cuti Alpa Telat_Kali Telat_Menit Lembur_Menit')); }).filter(Boolean);
  var tr = trenAbsen_(rows.map(function (r) { return r.Employee_ID; }), 6); return { periode: b, rows: ringkas_(rows, 'Employee_ID NIK Nama Departemen Hari_Kerja Hadir Sakit Izin Cuti Alpa Telat_Kali Telat_Menit Lembur_Menit Persen'), tren: tr };
}
/* Tren bulanan: kehadiran (%) dan jam lembur. Bulan lama dari Absensi_Rekap, sisanya dihitung. */
function trenAbsen_(ids, n) {
  var bl = bulanDaftar_(hariIni_(), n), m = {}, S = {}, t = hariIni_(); ids.forEach(function (i) { S[i] = 1; }); bl.forEach(function (b) { m[b] = { k: 0, h: 0, l: 0 }; }); var ada = {}; DB.all('Absensi_Rekap').forEach(function (r) { if (!m[r.Periode] || !S[r.Employee_ID]) return; ada[r.Periode] = 1; m[r.Periode].k += r.Hari_Kerja; m[r.Periode].h += r.Hadir; m[r.Periode].l += r.Lembur_Menit; });
  var sisa = bl.filter(function (b) { return !ada[b]; }); if (sisa.length) { var K = kShift_(), mulai = String(konfig_('ABSEN_MULAI')).slice(0, 7), E = DB.all('Employee').filter(function (e) { return S[e.Employee_ID]; }), dari = sisa[0] + '-01', A = petaAbsen_(dari, t), C = petaCuti_(dari, t); sisa.forEach(function (b) { if (mulai && b < mulai) return; var z = akhirBulan_(b); if (z > t) z = tglTambah_(t, -1); if (z < b + '-01') return; E.forEach(function (e) { var r = rekapEmp_(K, C, A, e, b + '-01', z); m[b].k += r.Hari_Kerja; m[b].h += r.Hadir; m[b].l += r.Lembur_Menit; }); }); }
  return { bulan: bl, hadir: bl.map(function (b) { return m[b].k ? bulat_(m[b].h / m[b].k * 100, 1) : 0; }), lembur: bl.map(function (b) { return Math.round(m[b].l / 60); }) };
}
function absenSaya_(ctx, p) {
  var e = ctx.u.Employee_ID ? DB.get('Employee', ctx.u.Employee_ID) : null; if (!e) return { ada: false }; var b = bulanSah_(p.periode) ? p.periode : hariIni_().slice(0, 7), a = b + '-01', z = akhirBulan_(b), t = hariIni_(), K = kShift_(), C = petaCuti_(a, z), A = petaAbsen_(a, z), hari = [], d = det_(e.Employee_ID), kemarin = DB.get('Absensi', tglTambah_(t, -1) + '|' + e.Employee_ID);
  for (var x = a; x <= z; x = tglTambah_(x, 1)) { var r = A[x + '|' + e.Employee_ID]; hari.push([x, statusHari_(K, C, e, x, r), r ? r.Jam_Masuk : '', r ? r.Jam_Keluar : '', r ? r.Terlambat : 0, r ? r.Lembur_Setuju : 0, shiftEmp_(K, e.Employee_ID, x).Kode, (K.libur[x] || {}).Nama || '']); }
  var sh = shiftEmp_(K, e.Employee_ID, t), h = DB.get('Absensi', t + '|' + e.Employee_ID); if ((!h || !h.Jam_Masuk) && kemarin && kemarin.Jam_Masuk && !kemarin.Jam_Keluar) { var sk = shiftEmp_(K, e.Employee_ID, tglTambah_(t, -1)); if (menitJam_(sk.Jam_Keluar) < menitJam_(sk.Jam_Masuk)) { h = kemarin; sh = sk; } } var rk = rekapEmp_(K, C, A, e, a, z > t ? t : z); delete rk.lembur;
  return { ada: true, emp: empRingkas_(e.Employee_ID), periode: b, kini: h ? { tgl: h.Tanggal, masuk: h.Jam_Masuk, keluar: h.Jam_Keluar, telat: h.Terlambat, lembur: h.Menit_Lembur, status: h.Status } : null, shift: { kode: sh.Kode, nama: sh.Nama, masuk: sh.Jam_Masuk, keluar: sh.Jam_Keluar, kerja: hariKerja_(K, sh, t) }, lokasi: !!konfig_('ABSEN_LOKASI'), hari: hari, rekap: rk, saldo: saldoCuti_(e.Employee_ID, t.slice(0, 4)), cuti: DB.cari('Cuti', function (c) { return c.Employee_ID === e.Employee_ID; }).slice(-10).reverse().map(function (c) { return ambil_(c, 'Cuti_ID No_Cuti Jenis Tgl_Mulai Tgl_Selesai Jumlah_Hari Status Alasan_Tolak'); }), slip: slipSaya_(e.Employee_ID), kpi: DB.cari('KPI', function (k) { return k.Employee_ID === e.Employee_ID && k.Status === 'Final'; }).slice(-4).reverse().map(function (k) { return ambil_(k, 'Periode Nilai Predikat Rincian Catatan'); }), training: trainingEmp_(e.Employee_ID), kontrak: d.Akhir_Kontrak || '' };
}
/* Absensi lama dipindah ke spreadsheet arsip supaya tabel aktif tetap ringan (≤ ±2 bulan) */
function arsipAbsensi_() {
  var batas = bulanLalu_(hariIni_().slice(0, 7)) + '-01', cut = num_(konfig_('PAYROLL_CUTOFF', 0)); if (cut > 0) batas = bulanLalu_(batas.slice(0, 7)) + '-01'; var tua = DB.cari('Absensi', function (a) { return a.Tanggal < batas; }); if (!tua.length) return; var bl = {}; tua.forEach(function (a) { bl[a.Tanggal.slice(0, 7)] = 1; });
  kunci_(function () {
    var K = kShift_(); Object.keys(bl).forEach(function (b) { var a = b + '-01', z = akhirBulan_(b), C = petaCuti_(a, z), A = petaAbsen_(a, z); DB.all('Employee').forEach(function (e) { var r = rekapEmp_(K, C, A, e, a, z), id = b + '|' + e.Employee_ID; if (!r.Hari_Kerja || !r.Hadir && !r.Cuti && !r.Sakit && e.Status === 'Nonaktif') return; delete r.lembur; delete r.Tunggu; if (DB.get('Absensi_Rekap', id)) DB.ubah('Absensi_Rekap', id, r); else DB.tambah('Absensi_Rekap', Object.assign({ Rekap_ID: id, Periode: b, Employee_ID: e.Employee_ID }, r)); }); }); flush_();
    var kol = skema_('Absensi').kol, th = kelompok_(DB.cari('Absensi', function (a) { return a.Tanggal < batas; }), function (a) { return a.Tanggal.slice(0, 4); });
    Object.keys(th).forEach(function (y) { var k = 'SS_ABSENSI_' + y, id = prop_(k), ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('ARSIP_ABSENSI_' + y), sh; if (!id) { try { DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(prop_('FOLDER_ARSIP'))); } catch (e) { } setProp_(k, ss.getId()); } sh = ss.getSheetByName('Absensi') || ss.insertSheet('Absensi'); if (!sh.getLastRow()) sh.getRange(1, 1, 1, kol.length).setValues([kol]); tulisBawah_(sh, sh.getLastRow() + 1, kol, th[y].map(function (r) { return kol.map(function (c) { return keluar_(r[c], skema_('Absensi').tipe[c]); }); })); });
    tulisUlang_('Absensi', DB.cari('Absensi', function (a) { return a.Tanggal >= batas; }));
  });
}

/* ---------- Cuti & izin ---------- */
function jenisCuti_() { var o = {}; konfigDaftar_('JENIS_CUTI').forEach(function (k) { o[k[0]] = { nama: k[1] || k[0], kuota: /^ya$/i.test(k[2] || ''), dibayar: !/^tidak$/i.test(k[3] || '') }; }); return o; }
function hariCuti_(id, a, b) { var K = kShift_(), n = 0; for (var t = a; t <= b; t = tglTambah_(t, 1)) if (hariKerja_(K, shiftEmp_(K, id, t), t) && bekerja_(id, t)) n++; return n; }
/* Cuti bersama ikut mengurangi jatah cuti tahunan */
function saldoCuti_(id, th) {
  var J = jenisCuti_(), jatah = num_(det_(id).Jatah_Cuti) || num_(konfig_('JATAH_CUTI', 12)), pakai = 0, tunggu = 0, masuk = det_(id).Tgl_Masuk; DB.all('Cuti').forEach(function (c) { if (c.Employee_ID !== id || c.Tgl_Mulai.slice(0, 4) !== String(th) || !(J[c.Jenis] || {}).kuota) return; if (c.Status === 'Disetujui') pakai += c.Jumlah_Hari; else if (c.Status === 'Menunggu Approval') tunggu += c.Jumlah_Hari; });
  var cb = konfig_('CUTI_BERSAMA_POTONG', 'YA') === 'TIDAK' ? 0 : DB.cari('Libur', function (l) { return !l.Hapus && l.Jenis === 'Cuti Bersama' && l.Tanggal.slice(0, 4) === String(th) && !(masuk && l.Tanggal < masuk); }).length, hak = masuk && selisihHari_(masuk, th + '-12-31') < 365 ? 0 : jatah; return { tahun: String(th), jatah: hak, bersama: hak ? cb : 0, pakai: pakai, tunggu: tunggu, sisa: hak - (hak ? cb : 0) - pakai - tunggu };
}
function daftarCuti_(ctx, p) { var o = daftarDok_('Cuti', 'Cuti_ID No_Cuti Tanggal Employee_ID Jenis Tgl_Mulai Tgl_Selesai Jumlah_Hari Alasan Departemen Status', p, function (r) { return bolehEmp_(ctx, DB.get('Employee', r.Employee_ID), 'cuti'); }), n = {}, i = o.k.indexOf('Employee_ID'); o.r.forEach(function (r) { n[r[i]] = 1; }); o.nama = {}; Object.keys(n).forEach(function (k) { o.nama[k] = (DB.get('Employee', k) || {}).Nama || k; }); return o; }
function simpanCuti_(ctx, p) {
  var l = lingkup_(ctx, 'cuti'), e = p.Employee_ID && p.Employee_ID !== ctx.u.Employee_ID ? DB.get('Employee', p.Employee_ID) : empSaya_(ctx), J = jenisCuti_()[p.Jenis]; if (!e) throw tolak_('Employee_ID', 'Karyawan tidak ditemukan.'); if (e.Employee_ID !== ctx.u.Employee_ID && l !== 'semua') throw galat_('FORBIDDEN', 'Pengajuan untuk orang lain hanya bisa dibuat HR.');
  if (!J) throw tolak_('Jenis', 'Pilih jenis cuti.'); if (!tglSah_(p.Tgl_Mulai)) throw tolak_('Tgl_Mulai', 'Isi tanggal mulai.'); var a = p.Tgl_Mulai.slice(0, 10), b = tglSah_(p.Tgl_Selesai) ? p.Tgl_Selesai.slice(0, 10) : a; if (b < a) throw tolak_('Tgl_Selesai', 'Tidak boleh sebelum tanggal mulai.'); if (selisihHari_(a, b) > 120) throw tolak_('Tgl_Selesai', 'Maksimal 120 hari.'); if (a < tglTambah_(hariIni_(), -14) && l !== 'semua') throw tolak_('Tgl_Mulai', 'Pengajuan mundur maksimal 14 hari. Hubungi HR.'); if (J.kuota && a.slice(0, 4) !== b.slice(0, 4)) throw tolak_('Tgl_Selesai', 'Pisahkan pengajuan per tahun karena jatahnya berbeda.');
  if (String(p.Alasan || '').trim().length < 3) throw tolak_('Alasan', 'Alasan wajib diisi.'); kunciGaji_(a); kunciGaji_(b); var n = hariCuti_(e.Employee_ID, a, b); if (!n) throw tolak_('Tgl_Mulai', 'Rentang ini tidak berisi hari kerja.'); var tp = DB.satu('Cuti', function (c) { return c.Employee_ID === e.Employee_ID && ['Menunggu Approval', 'Disetujui'].indexOf(c.Status) > -1 && c.Tgl_Mulai <= b && c.Tgl_Selesai >= a; }); if (tp) throw tolak_('Tgl_Mulai', 'Bertabrakan dengan ' + tp.No_Cuti + ' (' + tp.Tgl_Mulai + ' s.d. ' + tp.Tgl_Selesai + ').');
  if (J.kuota) { var s = saldoCuti_(e.Employee_ID, a.slice(0, 4)); if (n > s.sisa) throw tolak_('Tgl_Selesai', 'Butuh ' + n + ' hari, sisa cuti ' + s.sisa + ' hari.'); } var no = nomor_('CUTI');
  DB.tambah('Cuti', { Cuti_ID: no.id, No_Cuti: no.no, Tanggal: hariIni_(), Employee_ID: e.Employee_ID, Jenis: p.Jenis, Tgl_Mulai: a, Tgl_Selesai: b, Jumlah_Hari: n, Alasan: String(p.Alasan).trim().slice(0, 500), Lampiran: lampiran_(p.Lampiran), Departemen: e.Departemen, Status: 'Draft' }, ctx); audit_(ctx, 'Tambah', 'Pengajuan cuti', no.no, null, { jenis: J.nama, hari: n }); return { id: no.id, no: no.no, hari: n, status: ajukan_(ctx, 'CUTI', no.id, { catatan: J.nama + ' ' + n + ' hari: ' + p.Alasan }).status };
}
function infoCuti_(h) { var J = jenisCuti_()[h.Jenis] || {}, i = [(J.nama || h.Jenis) + ', ' + h.Jumlah_Hari + ' hari kerja: ' + h.Tgl_Mulai + ' s.d. ' + h.Tgl_Selesai + '.'], e = DB.get('Employee', h.Employee_ID) || {}; if (J.kuota) { var s = saldoCuti_(h.Employee_ID, h.Tgl_Mulai.slice(0, 4)); i.push('Sisa cuti setelah ini ' + s.sisa + ' hari.'); } var b = DB.cari('Cuti', function (c) { return c.Cuti_ID !== h.Cuti_ID && c.Departemen === e.Departemen && c.Status === 'Disetujui' && c.Tgl_Mulai <= h.Tgl_Selesai && c.Tgl_Selesai >= h.Tgl_Mulai; }).length; if (b) i.push(b + ' orang lain di departemen ini juga cuti pada tanggal tersebut.'); return i; }
function cutiDisetujui_(ctx, r) { DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'HR' && u.Role_ID !== 'OPERATOR' && u.User_ID !== ctx.u.User_ID; }).forEach(function (u) { lonceng_(u.User_ID, 'Cuti disetujui', pihak_('CUTI', r) + ' · ' + r.Tgl_Mulai + ' s.d. ' + r.Tgl_Selesai, '#/cuti/' + r.Cuti_ID, 'info'); }); }
function batalCuti_(ctx, p) { var r = DB.get('Cuti', p.id); if (!r) throw galat_('TIDAK_ADA', 'Pengajuan tidak ditemukan.'); if (r.Employee_ID !== ctx.u.Employee_ID && lingkup_(ctx, 'cuti') !== 'semua') throw galat_('FORBIDDEN', 'Bukan pengajuan Anda.'); if (r.Status === 'Disetujui' && r.Tgl_Mulai <= hariIni_() && lingkup_(ctx, 'cuti') !== 'semua') throw galat_('KONFLIK', 'Cuti yang sudah berjalan dibatalkan lewat HR.'); kunciGaji_(r.Tgl_Mulai); batalkan_(ctx, 'CUTI', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Disetujui']); return true; }

/* ---------- KPI ---------- */
function predikat_(n) { return n >= 90 ? 'Sangat Baik' : n >= 75 ? 'Baik' : n >= 60 ? 'Cukup' : 'Perlu Pembinaan'; }
function daftarKpi_(ctx, p) { var l = lingkup_(ctx, 'kpi'); return ringkas_(DB.cari('KPI', function (k) { return bolehEmp_(ctx, DB.get('Employee', k.Employee_ID), 'kpi') && (l !== 'sendiri' || k.Status === 'Final'); }).slice().reverse().map(function (k) { var e = DB.get('Employee', k.Employee_ID) || {}; return Object.assign({ Nama: e.Nama, NIK: e.NIK, Jabatan: e.Jabatan }, k); }), 'KPI_ID Periode Employee_ID NIK Nama Jabatan Departemen Penilai_ID Rincian Nilai Predikat Status Catatan Diubah_Pada'); }
function siapKpi_(ctx, p) {                                           // indikator bawaan + kehadiran otomatis
  var e = DB.get('Employee', p.id), b = bulanSah_(p.periode) ? p.periode : bulanLalu_(hariIni_().slice(0, 7)); if (!e) throw galat_('TIDAK_ADA', 'Karyawan tidak ditemukan.'); if (!bolehEmp_(ctx, e, 'kpi') || lingkup_(ctx, 'kpi') === 'sendiri') throw galat_('FORBIDDEN', 'Karyawan ini di luar wewenang Anda.'); var T = konfigDaftar_('KPI_TEMPLAT'), pk = T.filter(function (x) { return x[0] === e.Departemen; }); if (!pk.length) pk = T.filter(function (x) { return x[0] === '*'; });
  var ars = DB.get('Absensi_Rekap', b + '|' + p.id), r = ars || rekapEmp_(kShift_(), petaCuti_(b + '-01', akhirBulan_(b)), petaAbsen_(b + '-01', akhirBulan_(b)), e, b + '-01', akhirBulan_(b) > hariIni_() ? hariIni_() : akhirBulan_(b)), h = r.Hari_Kerja ? bulat_((r.Hadir + r.Cuti) / r.Hari_Kerja * 100, 1) : 0; return { periode: b, emp: empRingkas_(p.id), rincian: pk.map(function (x) { return { i: x[1], b: num_(x[2]), t: num_(x[3]) || 100, r: x[4] === 'HADIR' ? h : '', auto: x[4] === 'HADIR' }; }) };
}
function simpanKpi_(ctx, p) {
  var e = DB.get('Employee', p.Employee_ID); if (!e) throw tolak_('Employee_ID', 'Pilih karyawan.'); if (!bolehEmp_(ctx, e, 'kpi') || lingkup_(ctx, 'kpi') === 'sendiri') throw galat_('FORBIDDEN', 'Karyawan ini di luar wewenang Anda.'); if (e.Employee_ID === ctx.u.Employee_ID) throw galat_('FORBIDDEN', 'Anda tidak bisa menilai diri sendiri.'); if (!bulanSah_(p.Periode)) throw tolak_('Periode', 'Isi periode.');
  var r = (p.Rincian || []).filter(function (x) { return String(x.i || '').trim(); }).map(function (x) { var t = num_(x.t) || 100, v = num_(x.r); if (x.r === '' || x.r === undefined || x.r === null) throw galat_('VALIDATION', 'Isi realisasi "' + x.i + '".'); if (v < 0) throw galat_('VALIDATION', 'Realisasi tidak boleh negatif.'); return { i: String(x.i).slice(0, 100), b: num_(x.b), t: t, r: v, n: bulat_(Math.min(120, v / t * 100), 1) }; }), b = r.reduce(function (s, x) { return s + x.b; }, 0); if (!r.length) throw galat_('VALIDATION', 'Isi minimal satu indikator.'); if (Math.abs(b - 100) > 0.01) throw galat_('VALIDATION', 'Total bobot ' + angka_(b) + '%. Harus 100%.');
  var n = bulat_(r.reduce(function (s, x) { return s + x.n * x.b / 100; }, 0), 1), o = { Periode: p.Periode, Employee_ID: e.Employee_ID, Departemen: e.Departemen, Penilai_ID: ctx.u.User_ID, Rincian: r, Nilai: n, Predikat: predikat_(n), Status: p.final ? 'Final' : 'Draft', Catatan: String(p.Catatan || '').slice(0, 1000) }, l = DB.satu('KPI', function (k) { return k.Employee_ID === e.Employee_ID && k.Periode === p.Periode; });
  if (l) { if (l.Status === 'Final' && ctx.u.Departemen !== 'HR' && ctx.u.Role_ID !== 'SUPERADMIN') throw galat_('KONFLIK', 'Penilaian ini sudah final. Hubungi HR untuk mengubah.'); var x = Object.assign({}, l); audit_(ctx, 'Ubah', 'KPI', e.NIK + ' ' + p.Periode, x, DB.ubah('KPI', l.KPI_ID, o, ctx)); } else { l = { KPI_ID: idBaru_('KPI') }; DB.tambah('KPI', Object.assign({ KPI_ID: l.KPI_ID }, o), ctx); audit_(ctx, 'Tambah', 'KPI', e.NIK + ' ' + p.Periode, null, { nilai: n }); } return { id: l.KPI_ID, nilai: n, predikat: o.Predikat };
}

/* ---------- Training & sertifikat ---------- */
function trainingEmp_(id) { var o = []; DB.all('Training').forEach(function (t) { (t.Peserta || []).forEach(function (x) { if (x.e === id && t.Status !== 'Dibatalkan') o.push({ id: t.Training_ID, nama: t.Nama_Training, tgl: t.Tgl_Mulai, hasil: x.s || t.Status, nilai: x.n || '', sampai: x.x || '', kondisi: x.x ? kondisiTempo_(x.x, 60) : '' }); }); }); return o.reverse(); }
function daftarTraining_(ctx) {
  var sm = lingkup_(ctx, 'training') === 'semua' || ctx.u.Role_ID === 'MANAGER', rows = DB.cari('Training', function (t) { return sm || (t.Peserta || []).some(function (x) { return x.e === ctx.u.Employee_ID; }); }).slice().reverse(), ex = []; if (sm) rows.forEach(function (t) { (t.Peserta || []).forEach(function (x) { if (!x.x) return; var e = DB.get('Employee', x.e) || {}; if (e.Status === 'Nonaktif' || lingkup_(ctx, 'training') !== 'semua' && e.Departemen !== ctx.u.Departemen) return; var k = kondisiTempo_(x.x, 60); if (k !== 'Berlaku') ex.push({ nama: e.Nama, dept: e.Departemen, training: t.Nama_Training, sampai: x.x, kondisi: k }); }); });
  return { rows: ringkas_(rows.map(function (t) { var o = Object.assign({}, t); o.Jumlah = (t.Peserta || []).length; o.Peserta = sm ? (t.Peserta || []).map(function (x) { return Object.assign({ nama: (DB.get('Employee', x.e) || {}).Nama || x.e }, x); }) : []; if (!sm) o.Biaya = 0; return o; }), 'Training_ID Nama_Training Jenis Penyelenggara Tgl_Mulai Tgl_Selesai Biaya Jumlah Peserta Lampiran Status Catatan Diubah_Pada'), habis: ex.sort(function (a, b) { return a.sampai < b.sampai ? -1 : 1; }) };
}
function simpanTraining_(ctx, p) {
  var r = ambil_(p, 'Nama_Training Jenis Penyelenggara Tgl_Mulai Tgl_Selesai Biaya Status Catatan'), id = p.Training_ID; wajib_(r, { Nama_Training: 'Nama training', Tgl_Mulai: 'Tanggal mulai' }); r.Tgl_Selesai = r.Tgl_Selesai || r.Tgl_Mulai; if (r.Tgl_Selesai < r.Tgl_Mulai) throw tolak_('Tgl_Selesai', 'Tidak boleh sebelum tanggal mulai.'); r.Biaya = Math.max(0, num_(r.Biaya)); r.Status = ['Rencana', 'Selesai', 'Dibatalkan'].indexOf(r.Status) > -1 ? r.Status : 'Rencana'; var ada = {}; r.Peserta = (p.Peserta || []).filter(function (x) { if (!x.e || ada[x.e] || !DB.get('Employee', x.e)) return false; ada[x.e] = 1; return true; }).map(function (x) { return { e: x.e, s: ['Lulus', 'Tidak Lulus', 'Tidak Hadir'].indexOf(x.s) > -1 ? x.s : '', n: x.n === undefined ? '' : String(x.n).slice(0, 10), x: tglSah_(x.x) ? x.x.slice(0, 10) : '' }; }); if (!r.Peserta.length) throw galat_('VALIDATION', 'Pilih minimal satu peserta.'); r.Lampiran = lampiran_(p.Lampiran);
  if (id) { var l = Object.assign({}, DB.get('Training', id)); cekVersi_(l, p.ver); audit_(ctx, 'Ubah', 'Training', r.Nama_Training, l, DB.ubah('Training', id, r, ctx)); return { id: id }; } id = idBaru_('TRN'); DB.tambah('Training', Object.assign({ Training_ID: id }, r), ctx); audit_(ctx, 'Tambah', 'Training', r.Nama_Training, null, { peserta: r.Peserta.length }); r.Peserta.forEach(function (x) { var u = DB.satu('Users', function (y) { return y.Employee_ID === x.e && y.Status === 'Aktif'; }); if (u) lonceng_(u.User_ID, 'Anda terdaftar di training', r.Nama_Training + ' · ' + r.Tgl_Mulai, '#/saya', 'info'); }); return { id: id };
}

/* ===== Keuangan.gs ===== */
/* ============================================================================
 * Keuangan.gs — AP (pencocokan 3 arah), AR, Kas & Bank, Budget
 * ========================================================================== */
function aksiKeuangan_() {
  return {
    'ap.list': { f: 'ap', fn: function (ctx, p) { return daftarDok_('AP_Invoice', 'AP_ID No_AP No_Invoice_Vendor Tanggal Jatuh_Tempo Vendor_ID PO_ID Total_Nilai Dibayar Status_Match Selisih_Nilai Status', p); } },
    'ap.get': { f: 'ap', fn: ambilAp_ },
    'ap.siap': { f: 'ap', fn: poSiapTagih_ },
    'ap.simpan': { f: 'ap', h: 'TU', tulis: true, fn: simpanAp_ },
    'ap.ajukan': { f: 'ap', h: 'TU', tulis: true, fn: ajukanAp_ },
    'ap.batal': { f: 'ap', h: 'UH', tulis: true, fn: function (ctx, p) { var a = DB.get('AP_Invoice', p.id), sudah = a && a.Status === 'Siap Dibayar'; if (sudah) a = Object.assign({}, a); batalkan_(ctx, 'AP', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Siap Dibayar']); if (sudah) jurnalAp_(ctx, a, -1); return true; } },
    'ap.bayar': { f: 'ap', h: 'U', tulis: true, fn: bayarAp_ },
    'ar.list': { f: 'ar', fn: function (ctx, p) { return daftarDok_('AR_Invoice', 'AR_ID No_AR Tanggal Jatuh_Tempo Customer_ID SO_ID DO_ID Total_Nilai Mata_Uang Kurs Diterima Status', p); } },
    'ar.get': { f: 'ar', fn: function (ctx, p) { return bungkusDok_('AR', p.id, { terima: DB.cari('AR_Receipt', function (x) { return x.AR_ID === p.id; }), so: ambil_(DB.get('Sales_Order_H', (DB.get('AR_Invoice', p.id) || {}).SO_ID) || {}, 'SO_ID No_SO No_PO_Customer'), do: ambil_(DB.get('Delivery_Order_H', (DB.get('AR_Invoice', p.id) || {}).DO_ID) || {}, 'DO_ID No_DO') }); } },
    'ar.terbit': { f: 'ar', h: 'U', tulis: true, fn: terbitAr_ },
    'ar.terima': { f: 'ar', h: 'U', tulis: true, fn: terimaAr_ },
    'kas.list': { f: 'kas', fn: function (ctx, p) { var P = periode_(p, 180), semua = DB.all('Kas_Bank'), saldo = {}; semua.forEach(function (k) { saldo[k.Akun] = (saldo[k.Akun] || 0) + (k.Jenis === 'Masuk' ? k.Nilai : -k.Nilai); }); var o = ringkas_(semua.filter(function (k) { return P.isi(k.Tanggal); }).reverse(), 'Kas_ID Tanggal Jenis Akun Kategori Keterangan Ref_No Nilai Kode_Akun Cost_Center_ID Project_ID Dibuat_Oleh'); o.saldo = saldo; o.kategori = KATEGORI_KAS; return o; } },
    'kas.simpan': { f: 'kas', h: 'TU', tulis: true, fn: simpanKas_ },
    'budget.list': { f: 'budget', fn: function (ctx, p) { var th = String(p.tahun || hariIni_().slice(0, 4)), sem = ['DIREKSI', 'SUPERADMIN'].indexOf(ctx.u.Role_ID) > -1 || ctx.u.Departemen === 'FIN'; return ringkas_(DB.cari('Budget', function (b) { var c = DB.get('Cost_Center', b.Cost_Center_ID) || {}; return b.Tahun === th && b.Status !== 'Nonaktif' && (sem || c.Departemen === ctx.u.Departemen); }).map(function (b) { var o = Object.assign({}, b), s = sisaBudget_(b.Cost_Center_ID, th) || {}; o.Terpakai = s.pakai || 0; o.Sisa = s.sisa; return o; }), 'Budget_ID Tahun Cost_Center_ID Nilai Terpakai Sisa Catatan Diubah_Pada'); } },
    'budget.simpan': { f: 'budget', h: 'TU', tulis: true, fn: simpanBudget_ },
    'budget.rincian': { f: 'budget', fn: rincianBudget_ },
    'budget.geser': { f: 'budget', h: 'TU', tulis: true, fn: geserBudget_ },
    'kas.payroll': { f: 'kas', fn: function () { return DB.cari('Payroll_H', function (r) { return r.Status === 'Disetujui'; }).map(function (r) { return ambil_(r, 'Payroll_ID No_Payroll Periode Karyawan Total_Nilai'); }); } }
  };
}
/* ---------- Budget ---------- */
function sisaBudget_(cc, tahun) {
  var th = String(tahun || hariIni_().slice(0, 4)), b = DB.satu('Budget', function (x) { return x.Cost_Center_ID === cc && x.Tahun === th && x.Status !== 'Nonaktif'; }); if (!b) return null; var c = DB.get('Cost_Center', cc) || {}, pakai = 0, hidup = function (s) { return ['Draft', 'Ditolak', 'Dibatalkan'].indexOf(s) < 0; };
  var pr = {}; DB.all('PR_H').forEach(function (r) { if (r.Cost_Center_ID === cc && r.Tanggal.slice(0, 4) === th && hidup(r.Status)) { pr[r.PR_ID] = 1; pakai += r.Total_Nilai; } });
  DB.all('PO_H').forEach(function (r) { if (r.Cost_Center_ID !== cc || r.Tanggal.slice(0, 4) !== th || !hidup(r.Status)) return; var dpp = r.Subtotal - r.Diskon; if (r.PR_ID && pr[r.PR_ID]) { var np = jumlah_(detail_('PO_D', 'PO_ID', r.PO_ID), function (d) { return d.PR_D_ID ? d.Qty * num_((DB.get('PR_D', d.PR_D_ID) || {}).Harga) : 0; }); pakai += dpp - np; } else pakai += dpp; });
  DB.all('Kas_Bank').forEach(function (k) { if (k.Cost_Center_ID === cc && k.Jenis === 'Keluar' && k.Tanggal.slice(0, 4) === th) pakai += k.Nilai; });          // pengeluaran langsung tanpa PO
  return { nama: c.Nama || cc, nilai: b.Nilai, pakai: bulat_(pakai, 0), sisa: bulat_(b.Nilai - pakai, 0) };
}
function simpanBudget_(ctx, p) {
  var r = ambil_(p, 'Tahun Cost_Center_ID Nilai Catatan'); wajib_(r, { Tahun: 'Tahun', Cost_Center_ID: 'Cost center', Nilai: 'Nilai' }); r.Nilai = num_(r.Nilai); r.Tahun = String(r.Tahun); if (r.Nilai < 0) throw tolak_('Nilai', 'Tidak boleh negatif.'); if (!DB.get('Cost_Center', r.Cost_Center_ID)) throw tolak_('Cost_Center_ID', 'Cost center tidak dikenal.');
  if (DB.satu('Budget', function (b) { return b.Tahun === r.Tahun && b.Cost_Center_ID === r.Cost_Center_ID && b.Budget_ID !== p.Budget_ID && b.Status !== 'Nonaktif'; })) throw tolak_('Cost_Center_ID', 'Budget cost center ini untuk tahun ' + r.Tahun + ' sudah ada.');
  if (p.Budget_ID) { wajibHak_(ctx, 'budget', 'U'); var l = Object.assign({}, DB.get('Budget', p.Budget_ID)); cekVersi_(l, p.ver); audit_(ctx, 'Ubah', 'Budget', r.Tahun, l, DB.ubah('Budget', p.Budget_ID, r, ctx)); return { id: p.Budget_ID }; }
  wajibHak_(ctx, 'budget', 'TU'); var id = idBaru_('BGT'); DB.tambah('Budget', Object.assign({ Budget_ID: id, Status: 'Aktif' }, r), ctx); audit_(ctx, 'Tambah', 'Budget', r.Tahun, null, r); return { id: id };
}
/* Rincian pemakaian budget: rencana per bulan, komitmen (PR/PO), realisasi (invoice & kas), proyeksi akhir tahun */
function rincianBudget_(ctx, p) {
  var th = String(p.tahun || hariIni_().slice(0, 4)), c = DB.get('Cost_Center', p.cc), b = c ? sisaBudget_(p.cc, th) : null; if (!b) throw galat_('TIDAK_ADA', 'Budget tidak ditemukan.'); if (['DIREKSI', 'SUPERADMIN'].indexOf(ctx.u.Role_ID) < 0 && ctx.u.Departemen !== 'FIN' && c.Departemen !== ctx.u.Departemen) throw galat_('FORBIDDEN', 'Budget ini milik departemen lain.');
  var bl = []; for (var i = 1; i <= 12; i++) bl.push(th + '-' + pad_(i, 2)); var real = {}, kom = {}, dok = [], po = {}, prPo = {}, hidup = function (s) { return ['Draft', 'Ditolak', 'Dibatalkan'].indexOf(s) < 0; }, t = function (m, k, n) { k = String(k).slice(0, 7); m[k] = (m[k] || 0) + n; };
  DB.all('PO_H').forEach(function (r) { if (r.Cost_Center_ID !== p.cc || r.Tanggal.slice(0, 4) !== th || !hidup(r.Status)) return; po[r.PO_ID] = r; if (r.PR_ID) prPo[r.PR_ID] = 1; t(kom, r.Tanggal, r.Subtotal - r.Diskon); dok.push({ jenis: 'PO', id: r.PO_ID, no: r.No_PO, tgl: r.Tanggal, ket: pihak_('PO', r), nilai: r.Subtotal - r.Diskon, status: r.Status }); });
  DB.all('PR_H').forEach(function (r) { if (r.Cost_Center_ID !== p.cc || r.Tanggal.slice(0, 4) !== th || !hidup(r.Status) || prPo[r.PR_ID]) return; t(kom, r.Tanggal, r.Total_Nilai); dok.push({ jenis: 'PR', id: r.PR_ID, no: r.No_PR, tgl: r.Tanggal, ket: r.Catatan || 'Belum jadi PO', nilai: r.Total_Nilai, status: r.Status }); });
  DB.all('AP_Invoice').forEach(function (a) { if (po[a.PO_ID] && ['Siap Dibayar', 'Dibayar Sebagian', 'Lunas'].indexOf(a.Status) > -1) t(real, a.Tanggal, a.Subtotal); });
  DB.all('Kas_Bank').forEach(function (k) { if (k.Cost_Center_ID !== p.cc || k.Jenis !== 'Keluar' || k.Tanggal.slice(0, 4) !== th) return; t(kom, k.Tanggal, k.Nilai); t(real, k.Tanggal, k.Nilai); dok.push({ jenis: 'Kas', id: '', no: k.Ref_No, tgl: k.Tanggal, ket: k.Keterangan, nilai: k.Nilai, status: 'Dibayar' }); });
  var h = hariIni_(), jalan = th < h.slice(0, 4) ? 12 : th > h.slice(0, 4) ? 0 : +h.slice(5, 7) - 1 + +h.slice(8, 10) / 30, r = jumlah_(Object.keys(real).map(function (k) { return { n: real[k] }; }), 'n');
  return { cc: c.Nama, tahun: th, nilai: b.nilai, pakai: b.pakai, sisa: b.sisa, realisasi: bulat_(r, 0), komitmen: bulat_(Math.max(0, b.pakai - r), 0), proyeksi: jalan > 0.5 ? bulat_(b.pakai / jalan * 12, 0) : null, bulan: bl, rencana: bl.map(function () { return Math.round(b.nilai / 12); }), perBulan: bl.map(function (x) { return Math.round(kom[x] || 0); }), dok: dok.sort(function (x, y) { return x.tgl < y.tgl ? 1 : -1; }).slice(0, 200), geser: DB.cari('Budget_Mutasi', function (m) { return m.Tahun === th && (m.Dari_CC === p.cc || m.Ke_CC === p.cc); }).slice(-30).reverse() };
}
function geserBudget_(ctx, p) {
  var th = String(p.Tahun || hariIni_().slice(0, 4)), n = num_(p.Nilai), cari = function (cc) { return DB.satu('Budget', function (b) { return b.Tahun === th && b.Cost_Center_ID === cc && b.Status !== 'Nonaktif'; }); }, a = cari(p.Dari_CC), b = cari(p.Ke_CC); if (!a) throw tolak_('Dari_CC', 'Budget asal belum ada.'); if (!b || p.Dari_CC === p.Ke_CC) throw tolak_('Ke_CC', 'Pilih cost center tujuan yang sudah punya budget.'); if (n <= 0) throw tolak_('Nilai', 'Harus lebih dari 0.'); if (String(p.Alasan || '').trim().length < 5) throw tolak_('Alasan', 'Tulis alasan minimal 5 huruf.');
  var s = sisaBudget_(p.Dari_CC, th).sisa; if (n > s) throw tolak_('Nilai', 'Sisa budget asal hanya ' + rupiah_(s) + '.'); DB.ubah('Budget', a.Budget_ID, { Nilai: a.Nilai - n }, ctx); DB.ubah('Budget', b.Budget_ID, { Nilai: b.Nilai + n }, ctx); var id = idBaru_('BGM'); DB.tambah('Budget_Mutasi', { Mutasi_ID: id, Tanggal: hariIni_(), Tahun: th, Dari_CC: p.Dari_CC, Ke_CC: p.Ke_CC, Nilai: n, Alasan: String(p.Alasan).slice(0, 300), Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }); audit_(ctx, 'Ubah', 'Geser budget', id, null, ambil_(p, 'Dari_CC Ke_CC Nilai Alasan')); return { id: id };
}
/* ---------- AP: pencocokan tiga arah PO × GRN × Invoice (F-16) ---------- */
function cocokkan_(poId, baris, kecualiAp) {
  var apId = {}, terima = {}, tagih = {}; DB.all('AP_Invoice').forEach(function (a) { if (a.PO_ID === poId && a.AP_ID !== kecualiAp && a.Status !== 'Dibatalkan') apId[a.AP_ID] = 1; });
  DB.all('AP_Invoice_D').forEach(function (d) { if (apId[d.AP_ID] && !d.Hapus) tagih[d.PO_D_ID] = (tagih[d.PO_D_ID] || 0) + d.Qty; }); var grn = peta_(DB.cari('GRN_H', function (g) { return g.PO_ID === poId; }), 'GRN_ID');
  DB.all('GRN_D').forEach(function (d) { if (!grn[d.GRN_ID]) return; var x = terima[d.PO_D_ID] = terima[d.PO_D_ID] || { terima: 0, tunggu: 0, tolak: 0 }; if (d.Status_QC === 'Menunggu') x.tunggu += d.Qty; else { x.terima += d.Qty - d.Qty_Tolak; x.tolak += d.Qty_Tolak; } });
  return baris.map(function (b) {
    var po = DB.get('PO_D', b.PO_D_ID) || {}, t = terima[b.PO_D_ID] || { terima: 0, tunggu: 0, tolak: 0 }, siap = bulat_(t.terima - (tagih[b.PO_D_ID] || 0), 3), hpo = bulat_(num_(po.Harga) * (1 - num_(po.Diskon_Persen) / 100)), sq = bulat_(b.Qty - siap, 3), sh = bulat_(b.Harga - hpo);
    return { id: b.PO_D_ID, item: po.Item_ID, poQty: po.Qty, poHarga: hpo, terima: t.terima, tunggu: t.tunggu, tolak: t.tolak, sudahTagih: tagih[b.PO_D_ID] || 0, qty: b.Qty, harga: b.Harga, selisihQty: sq > 1e-6 ? sq : 0, selisihHarga: sh > 0.01 ? sh : 0, cocok: sq <= 1e-6 && sh <= 0.01 };
  });
}
function nilaiSelisih_(m) { return bulat_(m.reduce(function (s, x) { return s + x.selisihQty * x.harga + x.selisihHarga * Math.max(0, x.qty - x.selisihQty); }, 0), 0); }
function poSiapTagih_() {
  var h = DB.cari('PO_H', function (r) { return ['Sebagian Diterima', 'Selesai', 'Disetujui'].indexOf(r.Status) > -1; }), siap = [], d = [];
  h.forEach(function (r) { var b = detail_('PO_D', 'PO_ID', r.PO_ID), m = cocokkan_(r.PO_ID, b.map(function (x) { return { PO_D_ID: x.Detail_ID, Qty: 0, Harga: 0 }; })), ada = false; m.forEach(function (x) { var s = x.terima - x.sudahTagih; if (s > 1e-6) { ada = true; d.push({ PO_ID: r.PO_ID, PO_D_ID: x.id, Item_ID: x.item, Siap: bulat_(s, 3), Harga: x.poHarga, Qty_PO: x.poQty }); } }); if (ada) siap.push(r); });
  return { po: ringkas_(siap, 'PO_ID No_PO Vendor_ID Tanggal Termin_Hari Total_Nilai'), d: ringkas_(d, 'PO_ID PO_D_ID Item_ID Siap Harga Qty_PO') };
}
function simpanAp_(ctx, p) {
  var h = p.h || {}, po = DB.get('PO_H', h.PO_ID); if (!po) throw tolak_('PO_ID', 'Pilih Purchase Order.'); wajib_(h, { No_Invoice_Vendor: 'Nomor invoice vendor', Tanggal: 'Tanggal invoice' }); cekTanggalDok_(h.Tanggal); var inv = String(h.No_Invoice_Vendor).trim();
  if (DB.satu('AP_Invoice', function (a) { return a.Vendor_ID === po.Vendor_ID && a.No_Invoice_Vendor.toUpperCase() === inv.toUpperCase() && a.AP_ID !== p.id && a.Status !== 'Dibatalkan'; })) throw tolak_('No_Invoice_Vendor', 'Invoice ' + inv + ' dari vendor ini sudah pernah dicatat.');
  var d = (p.d || []).filter(function (b) { return num_(b.Qty) > 0; }).map(function (b) { var x = DB.get('PO_D', b.PO_D_ID); if (!x || x.PO_ID !== po.PO_ID) throw galat_('VALIDATION', 'Baris tidak sesuai dengan PO.'); return { Detail_ID: b.Detail_ID, PO_D_ID: x.Detail_ID, Item_ID: x.Item_ID, Qty: num_(b.Qty), Harga: num_(b.Harga), Jumlah: bulat_(num_(b.Qty) * num_(b.Harga)) }; }); if (!d.length) throw galat_('VALIDATION', 'Isi minimal satu baris tagihan.');
  var m = cocokkan_(po.PO_ID, d, p.id), cocok = m.every(function (x) { return x.cocok; }), sub = bulat_(jumlah_(d, 'Jumlah')), pajak = h.Pajak === undefined || h.Pajak === '' ? bulat_(sub * ppn_() / 100, 0) : num_(h.Pajak);
  var row = simpanHeader_(ctx, 'AP', p.id, { No_Invoice_Vendor: inv, Tanggal: h.Tanggal, Jatuh_Tempo: h.Jatuh_Tempo || tglTambah_(h.Tanggal, po.Termin_Hari || 30), Vendor_ID: po.Vendor_ID, PO_ID: po.PO_ID, Subtotal: sub, Pajak: pajak, Total_Nilai: bulat_(sub + pajak), Status_Match: cocok ? 'Cocok' : 'Selisih', Selisih_Nilai: nilaiSelisih_(m), Departemen: 'FIN', Catatan: h.Catatan || '', Lampiran: lampiran_(h.Lampiran) }, p.ver);
  simpanDetail_('AP_Invoice_D', 'AP_ID', row.AP_ID, d); var o = { id: row.AP_ID, no: row.No_AP, status: row.Status, cocok: cocok }; if (p.ajukan && cocok) o.status = ajukanAp_(ctx, { id: o.id }).status; return o;
}
function ambilAp_(ctx, p) {
  var o = bungkusDok_('AP', p.id), a = o.h, g = DB.cari('GRN_H', function (x) { return x.PO_ID === a.PO_ID; }); o.po = DB.get('PO_H', a.PO_ID); o.cocok = cocokkan_(a.PO_ID, o.d, a.AP_ID); o.grn = g.map(function (x) { return ambil_(x, 'GRN_ID No_GRN Tanggal Status'); }); o.bayar = DB.cari('AP_Payment', function (x) { return x.AP_ID === p.id; });
  var t = hariIni_(), u = { b0: 0, b30: 0, b60: 0 }; DB.all('AP_Invoice').forEach(function (x) { if (x.Vendor_ID !== a.Vendor_ID || ['Lunas', 'Dibatalkan', 'Ditolak'].indexOf(x.Status) > -1) return; var s = x.Total_Nilai - x.Dibayar, h = selisihHari_(x.Tanggal, t); if (h <= 30) u.b0 += s; else if (h <= 60) u.b30 += s; else u.b60 += s; }); o.umur = u; return o;
}
function ajukanAp_(ctx, p) {
  var a = cekDraf_('AP', p.id), m = cocokkan_(a.PO_ID, detail_('AP_Invoice_D', 'AP_ID', a.AP_ID), a.AP_ID), cocok = m.every(function (x) { return x.cocok; }); DB.ubah('AP_Invoice', a.AP_ID, { Status_Match: cocok ? 'Cocok' : 'Selisih', Selisih_Nilai: nilaiSelisih_(m) }, ctx);
  if (!cocok) throw galat_('KONFLIK', 'Invoice belum cocok dengan PO dan penerimaan barang. Selesaikan selisihnya dahulu.'); return ajukan_(ctx, 'AP', a.AP_ID);
}
function catatKas_(ctx, o) { var id = 'KAS-' + o.Tanggal.slice(0, 4) + '-' + pad_(urut_('KAS-' + o.Tanggal.slice(0, 4)), 5); DB.tambah('Kas_Bank', Object.assign({ Kas_ID: id, Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }, o)); return id; }
function cekBayar_(p, sisa) { var n = num_(p.Nilai), t = cekPeriode_(cekTanggalDok_(p.Tanggal)); if (n <= 0) throw tolak_('Nilai', 'Isi nilai pembayaran.'); if (n > sisa + 0.5) throw tolak_('Nilai', 'Melebihi sisa tagihan ' + rupiah_(sisa) + '.'); if (!p.Rekening) throw tolak_('Rekening', 'Pilih akun kas/bank.'); return { n: n, t: t }; }
function bayarAp_(ctx, p) {
  var a = DB.get('AP_Invoice', p.id); if (!a) throw galat_('TIDAK_ADA', 'Invoice tidak ditemukan.'); if (['Siap Dibayar', 'Dibayar Sebagian'].indexOf(a.Status) < 0) throw galat_('KONFLIK', 'Invoice berstatus ' + a.Status + ', belum bisa dibayar.'); var x = cekBayar_(p, a.Total_Nilai - a.Dibayar), n = nomor_('BKK'), total = bulat_(a.Dibayar + x.n), v = DB.get('Vendor', a.Vendor_ID) || {};
  DB.tambah('AP_Payment', { Bayar_ID: n.id, No_Bayar: n.no, Tanggal: x.t, AP_ID: a.AP_ID, Nilai: x.n, Metode: p.Metode || 'Transfer', Rekening: p.Rekening, Bukti: lampiran_(p.Bukti), Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }); DB.ubah('AP_Invoice', a.AP_ID, { Dibayar: total, Status: total >= a.Total_Nilai - 0.5 ? 'Lunas' : 'Dibayar Sebagian' }, ctx);
  catatKas_(ctx, { Tanggal: x.t, Jenis: 'Keluar', Akun: p.Rekening, Kategori: 'Pembayaran Vendor', Keterangan: v.Nama_Vendor + ' · ' + a.No_Invoice_Vendor, Ref_Tipe: 'AP', Ref_No: n.no, Nilai: x.n, Kode_Akun: '2-1110' }); catatJurnal_(ctx, { tgl: x.t, tipe: 'BKK', no: n.no, ket: 'Bayar ' + a.No_Invoice_Vendor + ' · ' + v.Nama_Vendor, baris: [['2-1110', x.n], [akunKas_(p.Rekening), -x.n]] }); audit_(ctx, 'Tambah', 'Pembayaran AP', n.no, null, { invoice: a.No_AP, nilai: x.n }); return { no: n.no, status: DB.get('AP_Invoice', a.AP_ID).Status };
}
/* ---------- AR ---------- */
function arDariDo_(ctx, d, so) {
  var n = nomor_('INV'), c = DB.get('Customer', so.Customer_ID) || {}, i = 0, sub = 0; detail_('Delivery_Order_D', 'DO_ID', d.DO_ID).forEach(function (x) { var s = DB.get('Sales_Order_D', x.SO_D_ID), h = bulat_(s.Harga * (1 - s.Diskon_Persen / 100)), j = bulat_(x.Qty * h); sub += j; DB.tambah('AR_Invoice_D', { Detail_ID: n.id + '-' + pad_(++i, 2), AR_ID: n.id, Item_ID: x.Item_ID, Qty: x.Qty, Satuan: x.Satuan, Harga: h, Jumlah: j }); });
  var pajak = so.Subtotal - so.Diskon > 0 ? bulat_(sub * so.Pajak / (so.Subtotal - so.Diskon), 0) : 0; return DB.tambah('AR_Invoice', { AR_ID: n.id, No_AR: n.no, Tanggal: hariIni_(), Jatuh_Tempo: tglTambah_(hariIni_(), c.Termin_Hari || num_(konfig_('TERMIN_HARI', 30))), Customer_ID: so.Customer_ID, SO_ID: so.SO_ID, DO_ID: d.DO_ID, Subtotal: bulat_(sub), Pajak: pajak, Total_Nilai: bulat_(sub + pajak), Mata_Uang: so.Mata_Uang, Kurs: so.Kurs || 1, Status: 'Draft' }, ctx);
}
function terbitAr_(ctx, p) {
  var a = DB.get('AR_Invoice', p.id); if (!a || a.Status !== 'Draft') throw galat_('KONFLIK', 'Hanya invoice Draft yang bisa diterbitkan.'); var t = cekPeriode_(cekTanggalDok_(p.Tanggal || hariIni_())), jt = p.Jatuh_Tempo || a.Jatuh_Tempo; if (jt < t) throw tolak_('Jatuh_Tempo', 'Tidak boleh lebih awal dari tanggal invoice.');
  DB.ubah('AR_Invoice', a.AR_ID, { Status: 'Terbit', Tanggal: t, Jatuh_Tempo: jt, Catatan: p.Catatan || a.Catatan }, ctx); jurnalAr_(ctx, DB.get('AR_Invoice', a.AR_ID)); audit_(ctx, 'Ubah', 'Invoice terbit', a.No_AR); var c = DB.get('Customer', a.Customer_ID); if (c) notif_('INVOICE_TERBIT', { nama: c.PIC || c.Nama_Customer, email: c.Email, hp: c.Telepon }, { nomor: a.No_AR, nilai: (a.Mata_Uang === 'IDR' ? rupiah_(a.Total_Nilai) : a.Mata_Uang + ' ' + angka_(a.Total_Nilai)), tempo: jt, link: tautanCek_('AR', a.AR_ID) }, a.AR_ID); return { status: 'Terbit' };
}
function terimaAr_(ctx, p) {
  var a = DB.get('AR_Invoice', p.id); if (!a) throw galat_('TIDAK_ADA', 'Invoice tidak ditemukan.'); if (['Terbit', 'Dibayar Sebagian'].indexOf(a.Status) < 0) throw galat_('KONFLIK', 'Invoice berstatus ' + a.Status + '. Terbitkan dahulu.'); var x = cekBayar_(p, a.Total_Nilai - a.Diterima), n = nomor_('BKM'), total = bulat_(a.Diterima + x.n), c = DB.get('Customer', a.Customer_ID) || {};
  DB.tambah('AR_Receipt', { Terima_ID: n.id, No_Terima: n.no, Tanggal: x.t, AR_ID: a.AR_ID, Nilai: x.n, Metode: p.Metode || 'Transfer', Rekening: p.Rekening, Bukti: lampiran_(p.Bukti), Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }); DB.ubah('AR_Invoice', a.AR_ID, { Diterima: total, Status: total >= a.Total_Nilai - 0.5 ? 'Lunas' : 'Dibayar Sebagian' }, ctx);
  catatKas_(ctx, { Tanggal: x.t, Jenis: 'Masuk', Akun: p.Rekening, Kategori: 'Penerimaan Customer', Keterangan: c.Nama_Customer + ' · ' + a.No_AR, Ref_Tipe: 'AR', Ref_No: n.no, Nilai: bulat_(x.n * (a.Kurs || 1)), Kode_Akun: '1-1210' }); catatJurnal_(ctx, { tgl: x.t, tipe: 'BKM', no: n.no, ket: 'Terima ' + a.No_AR + ' · ' + c.Nama_Customer, baris: [[akunKas_(p.Rekening), bulat_(x.n * (a.Kurs || 1))], ['1-1210', -bulat_(x.n * (a.Kurs || 1))]] }); audit_(ctx, 'Tambah', 'Penerimaan AR', n.no, null, { invoice: a.No_AR, nilai: x.n }); segarkanSo_(ctx, a.SO_ID); return { no: n.no, status: DB.get('AR_Invoice', a.AR_ID).Status };
}
function simpanKas_(ctx, p) {
  wajib_(p, { Jenis: 'Jenis', Akun: 'Akun', Kategori: 'Kategori', Keterangan: 'Keterangan', Nilai: 'Nilai' }); var t = cekPeriode_(cekTanggalDok_(p.Tanggal)), n = num_(p.Nilai); if (['Masuk', 'Keluar'].indexOf(p.Jenis) < 0) throw tolak_('Jenis', 'Pilih Masuk atau Keluar.'); if (n <= 0) throw tolak_('Nilai', 'Harus lebih dari 0.');
  var lw = p.Kode_Akun || (KATEGORI_KAS.filter(function (k) { return k[0] === p.Kategori; })[0] || [])[1] || (p.Jenis === 'Masuk' ? '7-1190' : '6-1900'), ak = prop_('GL_MULAI') ? DB.get('Akun', lw) : null;
  if (prop_('GL_MULAI')) { if (!ak) throw tolak_('Kode_Akun', 'Akun lawan tidak dikenal.'); if (AKUN_KENDALI.indexOf(lw) > -1 || akunKasApa_(ak)) throw tolak_('Kode_Akun', ak.Nama_Akun + ' terisi otomatis. Untuk pindah antar kas/bank pakai Transfer Antarakun.'); }
  if (p.Project_ID && !DB.get('Project', p.Project_ID)) throw tolak_('Project_ID', 'Project tidak dikenal.'); if (p.Cost_Center_ID && !DB.get('Cost_Center', p.Cost_Center_ID)) throw tolak_('Cost_Center_ID', 'Cost center tidak dikenal.');
  var no = nomor_('KAS').no, id = catatKas_(ctx, { Tanggal: t, Jenis: p.Jenis, Akun: p.Akun, Kategori: p.Kategori, Keterangan: String(p.Keterangan).slice(0, 300), Ref_Tipe: 'KAS', Ref_No: no, Nilai: n, Kode_Akun: lw, Cost_Center_ID: p.Cost_Center_ID || '', Project_ID: p.Project_ID || '' }); catatJurnal_(ctx, { tgl: t, tipe: 'KAS', no: no, ket: String(p.Keterangan).slice(0, 200), cc: p.Cost_Center_ID, prj: p.Project_ID, baris: p.Jenis === 'Masuk' ? [[akunKas_(p.Akun), n], [lw, -n]] : [[lw, n], [akunKas_(p.Akun), -n]] }); if (p.Project_ID) cekBudgetProject_(ctx, p.Project_ID); audit_(ctx, 'Tambah', 'Kas & Bank', no, null, ambil_(p, 'Jenis Akun Kategori Keterangan Nilai')); return { id: id, no: no };
}

/* ===== Kinerja.gs ===== */
/* ============================================================================
 * Kinerja.gs — analitik OEE & downtime, CAPA (tindakan perbaikan dari NCR),
 * dan jadwal kalibrasi alat ukur.
 * ========================================================================== */
function aksiKinerja_() {
  return {
    'oee.analitik': { f: 'produksi', fn: analitikOee_ },
    'capa.list': { f: 'capa', fn: function (ctx, p) { return daftarDok_('CAPA', 'CAPA_ID No_CAPA Tanggal Sumber NCR_ID Judul Item_ID Tingkat PIC_ID Target_Selesai Tgl_Selesai Efektif Status', p); } },
    'capa.get': { f: 'capa', fn: ambilCapa_ },
    'capa.saran': { f: 'capa', fn: saranCapa_ },
    'capa.simpan': { f: 'capa', h: 'TU', tulis: true, fn: simpanCapa_ },
    'capa.ajukan': { f: 'capa', h: 'TU', tulis: true, fn: ajukanCapa_ },
    'capa.batal': { f: 'capa', h: 'UH', tulis: true, fn: function (ctx, p) { batalkan_(ctx, 'CAPA', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Berjalan']); return true; } },
    'capa.tindakan': { f: 'capa', h: 'L', tulis: true, fn: selesaiTindakan_ },
    'capa.verifikasi': { f: 'capa', h: 'UA', tulis: true, fn: verifikasiCapa_ },
    'kalibrasi.list': { f: 'kalibrasi', fn: function () { return ringkas_(DB.cari('Kalibrasi', function (r) { return r.Status !== 'Nonaktif'; }).map(function (r) { var o = Object.assign({}, r); o.Kondisi = kondisiTempo_(r.Tgl_Berikut, 30); return o; }), 'Kalibrasi_ID Kode_Alat Nama_Alat Merk No_Seri Lokasi Rentang_Ukur Interval_Bulan Tgl_Terakhir Tgl_Berikut Lembaga Hasil PIC_ID Catatan Kondisi Diubah_Pada'); } },
    'kalibrasi.get': { f: 'kalibrasi', fn: function (ctx, p) { var r = DB.get('Kalibrasi', p.id); if (!r) throw galat_('TIDAK_ADA', 'Alat tidak ditemukan.'); return { h: r, kondisi: kondisiTempo_(r.Tgl_Berikut, 30) }; } },
    'kalibrasi.simpan': { f: 'kalibrasi', h: 'TU', tulis: true, fn: simpanKalibrasi_ },
    'kalibrasi.catat': { f: 'kalibrasi', h: 'TU', tulis: true, fn: catatKalibrasi_ },
    'kalibrasi.hapus': { f: 'kalibrasi', h: 'UH', tulis: true, fn: function (ctx, p) { var r = DB.get('Kalibrasi', p.id); if (!r) throw galat_('TIDAK_ADA', 'Alat tidak ditemukan.'); DB.ubah('Kalibrasi', p.id, { Status: 'Nonaktif' }, ctx); audit_(ctx, 'Hapus', 'Alat ukur', r.Kode_Alat); return true; } }
  };
}
function kondisiTempo_(tgl, hari) { if (!tgl) return 'Belum Dijadwalkan'; var s = selisihHari_(hariIni_(), tgl); return s < 0 ? 'Lewat Tempo' : s <= hari ? 'Segera' : 'Berlaku'; }

/* ---------- OEE harian ----------
 * Hari yang datanya masih ada dihitung langsung; hari yang sudah diarsipkan dibaca dari OEE_Harian. */
function harianOee_(dari, sampai) {
  var ideal = {}, m = {}, wo = peta_(DB.all('Work_Order_H'), 'WO_ID'), ars = daftarArsip_()[0], batas = ars ? ars + '-12-31' : '', isi = function (t) { t = String(t).slice(0, 10); return t >= dari && t <= sampai && t > batas; }, x = function (t, id) { var k = t + '|' + id; return m[k] = m[k] || { Tanggal: t, Mesin_ID: id, Menit: 0, Down: 0, Ideal: 0, Good: 0, Reject: 0, Rusak: 0, Rusak_Kali: 0, log: 0 }; };
  DB.all('Routing').forEach(function (r) { if (!r.Hapus) ideal[r.Item_Produk_ID + '|' + r.Nama_Proses] = r.Menit_Per_Unit; });
  DB.all('Production_Report').forEach(function (r) { if (!isi(r.Tanggal) || !r.Mesin_ID) return; var o = x(r.Tanggal, r.Mesin_ID); o.Menit += r.Menit_Kerja; o.Down += r.Jam_Downtime * 60; o.Good += r.Qty_Good; o.Reject += r.Qty_Reject; o.Ideal += num_(ideal[(wo[r.WO_ID] || {}).Item_Produk_ID + '|' + r.Proses_Routing]) * (r.Qty_Good + r.Qty_Reject); });
  DB.all('Downtime_Log').forEach(function (r) { if (!isi(r.Tanggal) || !r.Mesin_ID) return; var o = x(r.Tanggal, r.Mesin_ID); o.log += r.Menit; if (r.Alasan === 'RUSAK') { o.Rusak += r.Menit; o.Rusak_Kali++; } });
  /* Berhenti yang sama sering dilaporkan dua kali (di Lapor Hasil dan Lapor Masalah), jadi dipakai yang terbesar per mesin per hari */
  Object.keys(m).forEach(function (k) { m[k].Down = Math.max(m[k].Down, m[k].log); delete m[k].log; });
  if (batas && dari <= batas) DB.all('OEE_Harian').forEach(function (r) { if (r.Tanggal >= dari && r.Tanggal <= sampai && r.Tanggal <= batas) m[r.OEE_ID] = r; }); return Object.keys(m).map(function (k) { return m[k]; });
}
function hitungOee_(rows) {
  var o = { menit: 0, down: 0, ideal: 0, good: 0, reject: 0, rusak: 0, kali: 0 }; rows.forEach(function (r) { var m = r.Menit || r.Down; o.menit += m; o.down += Math.min(r.Down, m);   /* mesin mati seharian tetap dihitung sebagai waktu hilang */
    o.ideal += r.Ideal; o.good += r.Good; o.reject += r.Reject; o.rusak += r.Rusak; o.kali += r.Rusak_Kali; });
  var jalan = Math.max(0, o.menit - o.down), a = o.menit ? jalan / o.menit : 0, p = jalan ? (o.ideal ? Math.min(1, o.ideal / jalan) : 1) : 0, q = o.good + o.reject ? o.good / (o.good + o.reject) : 0;
  return { oee: o.menit ? bulat_(a * p * q * 100, 1) : null, a: bulat_(a * 100, 1), p: bulat_(p * 100, 1), q: bulat_(q * 100, 1), menit: Math.round(o.menit), down: Math.round(o.down), good: o.good, reject: o.reject, rusak: Math.round(o.rusak), kali: o.kali, mtbf: o.kali ? bulat_(jalan / 60 / o.kali, 1) : null, mttr: o.kali ? Math.round(o.rusak / o.kali) : null, hilang: [Math.round(o.down), Math.round(jalan * (1 - p)), Math.round(jalan * p * (1 - q)), Math.round(jalan * p * q)] };
}
function analitikOee_(ctx, p) {
  var P = periode_(p, 29), n = selisihHari_(P.dari, P.sampai) + 1, L = { dari: tglTambah_(P.dari, -n), sampai: tglTambah_(P.dari, -1) }, saring = function (r) { return !p.mesin || r.Mesin_ID === p.mesin; }, h = harianOee_(P.dari, P.sampai).filter(saring), kini = hitungOee_(h), lalu = hitungOee_(harianOee_(L.dari, L.sampai).filter(saring));
  var kunci = n <= 45 ? function (t) { return t; } : n <= 200 ? function (t) { var d = hariKe_(t); return tglTambah_(t, -((d + 6) % 7)); } : function (t) { return t.slice(0, 7); }, lb = [], ada = {}; for (var i = 0; i < n; i++) { var k = kunci(tglTambah_(P.dari, i)); if (!ada[k]) { ada[k] = 1; lb.push(k); } }
  var g = kelompok_(h, function (r) { return kunci(r.Tanggal); }), al = {}, dt = DB.cari('Downtime_Log', function (r) { return P.isi(r.Tanggal) && saring(r); }), pj = {}, sf = {}, ps = {}; konfigDaftar_('ALASAN_DOWNTIME').forEach(function (a) { al[a[0]] = a[1]; });
  dt.forEach(function (r) { var a = al[r.Alasan] || r.Alasan; pj[a] = (pj[a] || 0) + r.Menit; sf[r.Shift] = (sf[r.Shift] || 0) + r.Menit; var q = ps[r.Mesin_ID] = ps[r.Mesin_ID] || {}; q[a] = (q[a] || 0) + r.Menit; });
  var mesin = kelompok_(h, 'Mesin_ID'); return {
    dari: P.dari, sampai: P.sampai, satuan: n <= 45 ? 'hari' : n <= 200 ? 'minggu' : 'bulan', kini: kini, lalu: { oee: lalu.oee, down: lalu.down, mtbf: lalu.mtbf, mttr: lalu.mttr }, label: lb, tren: lb.map(function (x) { return g[x] ? hitungOee_(g[x]).oee || 0 : 0; }), down: lb.map(function (x) { return g[x] ? hitungOee_(g[x]).down : 0; }),
    mesin: Object.keys(mesin).map(function (id) { var o = hitungOee_(mesin[id]), m = DB.get('Mesin', id) || {}, q = ps[id] || {}; o.id = id; o.target = m.Target_OEE || 85; o.utama = Object.keys(q).sort(function (a, b) { return q[b] - q[a]; })[0] || ''; return o; }).sort(function (a, b) { return (a.oee || 0) - (b.oee || 0); }),
    alasan: Object.keys(pj).map(function (k) { return [k, pj[k]]; }).sort(function (a, b) { return b[1] - a[1]; }), shift: Object.keys(sf).sort().map(function (k) { return ['Shift ' + k, sf[k]]; }), kejadian: ringkas_(dt.slice().sort(function (a, b) { return b.Menit - a.Menit; }).slice(0, 100), 'Downtime_ID Tanggal Shift Mesin_ID Alasan Jam_Mulai Jam_Selesai Menit Operator_ID Catatan')
  };
}
function isiOeeHarian_() {                                            // pemicu harian: 5 hari terakhir + hari lama yang belum ada
  var ada = {}; DB.all('OEE_Harian').forEach(function (r) { ada[r.Tanggal] = 1; }); var t = hariIni_(), akhir = Object.keys(ada).sort().pop(), dari = akhir ? (akhir < tglTambah_(t, -5) ? akhir : tglTambah_(t, -5)) : tglTambah_(t, -400), rows = harianOee_(dari, tglTambah_(t, -1)); if (!rows.length) return;
  kunci_(function () { rows.forEach(function (r) { var id = r.Tanggal + '|' + r.Mesin_ID, l = DB.get('OEE_Harian', id), o = {}; ['Menit', 'Down', 'Ideal', 'Good', 'Reject', 'Rusak', 'Rusak_Kali'].forEach(function (k) { o[k] = bulat_(r[k]); }); if (!l) DB.tambah('OEE_Harian', Object.assign({ OEE_ID: id, Tanggal: r.Tanggal, Mesin_ID: r.Mesin_ID }, o)); else if (Object.keys(o).some(function (k) { return o[k] !== l[k]; })) DB.ubah('OEE_Harian', id, o); }); });
}

/* ---------- CAPA ----------
 * Draft → persetujuan rencana → Berjalan (tindakan dikerjakan PIC) → Menunggu Verifikasi → Selesai */
function simpanCapa_(ctx, p) {
  var h = p.h || {}; wajib_(h, { Judul: 'Judul masalah', Deskripsi: 'Uraian masalah', PIC_ID: 'Penanggung jawab', Target_Selesai: 'Target selesai' }); if (!tglSah_(h.Target_Selesai)) throw tolak_('Target_Selesai', 'Tanggal tidak valid.'); if (!DB.get('Users', h.PIC_ID)) throw tolak_('PIC_ID', 'Pilih penanggung jawab.'); var ncr = h.NCR_ID ? DB.get('NCR', h.NCR_ID) : null; if (h.NCR_ID && !ncr) throw tolak_('NCR_ID', 'NCR tidak ditemukan.');
  var d = (p.d || []).filter(function (x) { return String(x.Tindakan || '').trim(); }).map(function (x, i) { if (!DB.get('Users', x.PIC_ID)) throw galat_('VALIDATION', 'Tindakan ' + (i + 1) + ': pilih pelaksana.'); if (!tglSah_(x.Target)) throw galat_('VALIDATION', 'Tindakan ' + (i + 1) + ': isi target tanggal.'); var l = p.id && x.Detail_ID ? DB.get('CAPA_Tindakan', x.Detail_ID) : null, sama = l && l.CAPA_ID === p.id && l.Status === 'Selesai' && l.Tindakan === String(x.Tindakan).trim(); return { Detail_ID: x.Detail_ID, Jenis: x.Jenis === 'Pencegahan' ? 'Pencegahan' : 'Perbaikan', Tindakan: String(x.Tindakan).trim().slice(0, 500), PIC_ID: x.PIC_ID, Target: String(x.Target).slice(0, 10), Status: sama ? 'Selesai' : 'Belum', Selesai_Pada: sama ? l.Selesai_Pada : '', Bukti: sama ? l.Bukti : [] }; });
  var r = simpanHeader_(ctx, 'CAPA', p.id, { Sumber: ncr ? 'NCR' : h.Sumber || 'Temuan Internal', NCR_ID: ncr ? ncr.NCR_ID : '', Judul: String(h.Judul).trim().slice(0, 200), Deskripsi: String(h.Deskripsi).slice(0, 2000), Item_ID: h.Item_ID || (ncr ? ncr.Item_ID : ''), Mesin_ID: h.Mesin_ID || '', Tingkat: ['Tinggi', 'Sedang', 'Rendah'].indexOf(h.Tingkat) > -1 ? h.Tingkat : 'Sedang', Mengapa: (Array.isArray(h.Mengapa) ? h.Mengapa : []).map(function (x) { return String(x || '').slice(0, 300); }).filter(String).slice(0, 5), Akar_Masalah: String(h.Akar_Masalah || '').slice(0, 1000), Kategori_Akar: h.Kategori_Akar || '', PIC_ID: h.PIC_ID, Target_Selesai: h.Target_Selesai, Departemen: 'QC', Catatan: h.Catatan || '', Lampiran: lampiran_(h.Lampiran) }, p.ver);
  simpanDetail_('CAPA_Tindakan', 'CAPA_ID', r.CAPA_ID, d); if (ncr && ncr.CAPA_ID !== r.CAPA_ID) DB.ubah('NCR', ncr.NCR_ID, { CAPA_ID: r.CAPA_ID }, ctx); var o = { id: r.CAPA_ID, no: r.No_CAPA, status: r.Status }; if (p.ajukan) o.status = ajukanCapa_(ctx, { id: o.id }).status; return o;
}
function ajukanCapa_(ctx, p) { var r = cekDraf_('CAPA', p.id), d = detail_('CAPA_Tindakan', 'CAPA_ID', p.id); if (String(r.Akar_Masalah).trim().length < 5) throw tolak_('Akar_Masalah', 'Tulis akar masalah sebelum mengajukan.'); if (!d.some(function (x) { return x.Jenis === 'Perbaikan'; })) throw galat_('VALIDATION', 'Tambahkan minimal satu tindakan perbaikan.'); if (d.every(function (x) { return x.Status === 'Selesai'; })) throw galat_('VALIDATION', 'Tambahkan tindakan baru. Semua tindakan yang ada sudah selesai dan dinilai belum efektif.'); return ajukan_(ctx, 'CAPA', p.id); }
function capaDisetujui_(ctx, r) { var k = {}; detail_('CAPA_Tindakan', 'CAPA_ID', r.CAPA_ID).forEach(function (d) { if (d.Status !== 'Selesai') k[d.PIC_ID] = (k[d.PIC_ID] || 0) + 1; }); Object.keys(k).forEach(function (u) { lonceng_(u, 'Tindakan CAPA untuk Anda', r.No_CAPA + ' · ' + r.Judul + ' · ' + k[u] + ' tindakan', '#/capa/' + r.CAPA_ID, 'mutu'); }); }
function selesaiTindakan_(ctx, p) {
  var d = DB.get('CAPA_Tindakan', p.id), r = d ? DB.get('CAPA', d.CAPA_ID) : null; if (!r || d.Hapus) throw galat_('TIDAK_ADA', 'Tindakan tidak ditemukan.'); if (d.PIC_ID !== ctx.u.User_ID && !boleh_(ctx, 'capa', 'U')) throw galat_('FORBIDDEN', 'Hanya pelaksana tindakan ini yang bisa menandai selesai.'); if (r.Status !== 'Berjalan') throw galat_('KONFLIK', r.No_CAPA + ' berstatus ' + r.Status + '.');
  DB.ubah('CAPA_Tindakan', d.Detail_ID, { Status: p.batal ? 'Belum' : 'Selesai', Selesai_Pada: p.batal ? '' : hariIni_(), Bukti: lampiran_(p.Lampiran || p.Bukti) }); audit_(ctx, 'Ubah', 'Tindakan CAPA', r.No_CAPA, null, { tindakan: d.Tindakan, selesai: !p.batal });
  if (detail_('CAPA_Tindakan', 'CAPA_ID', r.CAPA_ID).every(function (x) { return x.Status === 'Selesai'; })) { DB.ubah('CAPA', r.CAPA_ID, { Status: 'Menunggu Verifikasi', Tgl_Selesai: hariIni_() }, ctx); DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'QC' && u.Role_ID !== 'OPERATOR'; }).forEach(function (u) { lonceng_(u.User_ID, 'CAPA siap diverifikasi', r.No_CAPA + ' · ' + r.Judul, '#/capa/' + r.CAPA_ID, 'mutu'); }); } return { status: DB.get('CAPA', r.CAPA_ID).Status };
}
function verifikasiCapa_(ctx, p) {
  var r = DB.get('CAPA', p.id); if (!r || r.Status !== 'Menunggu Verifikasi') throw galat_('KONFLIK', 'CAPA belum siap diverifikasi.'); var c = String(p.catatan || '').trim(); if (c.length < 5) throw tolak_('catatan', 'Tulis hasil pemeriksaan.'); if (ctx.u.Role_ID !== 'SUPERADMIN' && detail_('CAPA_Tindakan', 'CAPA_ID', r.CAPA_ID).every(function (x) { return x.PIC_ID === ctx.u.User_ID; })) throw galat_('FORBIDDEN', 'Verifikasi harus dilakukan orang yang berbeda dari pelaksana.');
  DB.ubah('CAPA', r.CAPA_ID, { Status: p.efektif ? 'Selesai' : 'Draft', Efektif: p.efektif ? 'Ya' : 'Tidak', Hasil_Verifikasi: c.slice(0, 1000), Verifikator_ID: ctx.u.User_ID, Tgl_Verifikasi: hariIni_() }, ctx); audit_(ctx, 'Ubah', 'Verifikasi CAPA', r.No_CAPA, null, { efektif: !!p.efektif, hasil: c }); if (!p.efektif) lonceng_(r.PIC_ID, 'CAPA belum efektif', r.No_CAPA + ' perlu tindakan baru: ' + c.slice(0, 120), '#/capa/' + r.CAPA_ID, 'peringatan'); return { status: p.efektif ? 'Selesai' : 'Draft' };
}
function ambilCapa_(ctx, p) { var o = bungkusDok_('CAPA', p.id), n = o.h.NCR_ID ? DB.get('NCR', o.h.NCR_ID) : null; o.ncr = n ? ambil_(n, 'NCR_ID No_NCR Item_ID Kode_Defect Deskripsi_Masalah Qty_Bermasalah Status') : null; return o; }
/* Defect yang berulang pada item sama dalam 90 hari dan belum punya CAPA terbuka */
function saranCapa_() {
  var b = tglTambah_(hariIni_(), -90), g = {}, buka = {}; DB.all('CAPA').forEach(function (c) { if (['Selesai', 'Dibatalkan'].indexOf(c.Status) < 0 && c.Item_ID) buka[c.Item_ID] = 1; }); var nm = {}; konfigDaftar_('KODE_DEFECT').forEach(function (k) { nm[k[0]] = k[1]; });
  DB.all('NCR').forEach(function (n) { if (n.Tanggal < b || n.Status === 'Dibatalkan' || n.CAPA_ID) return; var k = n.Item_ID + '|' + n.Kode_Defect, x = g[k] = g[k] || { item: n.Item_ID, defect: nm[n.Kode_Defect] || n.Kode_Defect, kali: 0, qty: 0, nilai: 0 }; x.kali++; x.qty += n.Qty_Bermasalah; x.nilai += n.Total_Nilai; x.ncr = n.NCR_ID; x.no = n.No_NCR; });
  return Object.keys(g).map(function (k) { return g[k]; }).filter(function (x) { return x.kali >= 2 && !buka[x.item]; }).sort(function (a, c) { return c.kali - a.kali || c.nilai - a.nilai; }).slice(0, 5);
}

/* ---------- Kalibrasi ---------- */
function simpanKalibrasi_(ctx, p) {
  var r = ambil_(p, 'Kode_Alat Nama_Alat Merk No_Seri Lokasi Rentang_Ukur Interval_Bulan Tgl_Terakhir PIC_ID Catatan'), id = p.Kalibrasi_ID; wajib_(r, { Kode_Alat: 'Kode alat', Nama_Alat: 'Nama alat', Interval_Bulan: 'Interval' }); r.Interval_Bulan = num_(r.Interval_Bulan); if (r.Interval_Bulan < 1 || r.Interval_Bulan > 60) throw tolak_('Interval_Bulan', 'Isi 1 sampai 60 bulan.'); r.Kode_Alat = String(r.Kode_Alat).trim().toUpperCase(); if (DB.satu('Kalibrasi', function (x) { return x.Kode_Alat === r.Kode_Alat && x.Kalibrasi_ID !== id && x.Status !== 'Nonaktif'; })) throw tolak_('Kode_Alat', r.Kode_Alat + ' sudah dipakai.'); if (r.Tgl_Terakhir) cekTanggalDok_(r.Tgl_Terakhir);
  r.Tgl_Berikut = r.Tgl_Terakhir ? tambahBulan_(r.Tgl_Terakhir, r.Interval_Bulan) : ''; if (id) { var l = Object.assign({}, DB.get('Kalibrasi', id)); cekVersi_(l, p.ver); audit_(ctx, 'Ubah', 'Alat ukur', r.Kode_Alat, l, DB.ubah('Kalibrasi', id, r, ctx)); return { id: id }; }
  id = idBaru_('KAL'); DB.tambah('Kalibrasi', Object.assign({ Kalibrasi_ID: id, Status: 'Aktif', Riwayat: [] }, r), ctx); audit_(ctx, 'Tambah', 'Alat ukur', r.Kode_Alat, null, r); return { id: id };
}
function tambahBulan_(t, n) { var b = bulanLalu_(t.slice(0, 7), -n), a = akhirBulan_(b), d = b + '-' + t.slice(8, 10); return d > a ? a : d; }
function catatKalibrasi_(ctx, p) {
  var r = DB.get('Kalibrasi', p.id); if (!r) throw galat_('TIDAK_ADA', 'Alat tidak ditemukan.'); wajib_(p, { Tanggal: 'Tanggal', Hasil: 'Hasil' }); var t = cekTanggalDok_(p.Tanggal), h = p.Hasil === 'Tidak Layak' ? 'Tidak Layak' : 'Layak', s = lampiran_(p.Lampiran || p.Bukti), rw = (r.Riwayat || []).slice(-19); rw.push({ t: t, l: String(p.Lembaga || '').slice(0, 100), n: String(p.No_Sertifikat || '').slice(0, 60), h: h, s: s, o: ctx.u.Nama_Lengkap });
  DB.ubah('Kalibrasi', r.Kalibrasi_ID, { Tgl_Terakhir: t, Tgl_Berikut: h === 'Layak' ? tambahBulan_(t, r.Interval_Bulan) : t, Lembaga: p.Lembaga || r.Lembaga, Hasil: h, Riwayat: rw }, ctx); audit_(ctx, 'Tambah', 'Kalibrasi', r.Kode_Alat, null, { tanggal: t, hasil: h, sertifikat: p.No_Sertifikat || '' }); return { berikut: DB.get('Kalibrasi', r.Kalibrasi_ID).Tgl_Berikut };
}

/* ===== Laporan.gs ===== */
/* ============================================================================
 * Laporan.gs — katalog laporan. Setiap laporan mengembalikan bentuk yang sama:
 * { judul, ket, grafik:{jenis,label,seri,satuan}, kolom:[[kunci,judul,tipe]], baris:[[...]] }
 * tipe kolom: t teks · n angka · rp rupiah · p persen · d tanggal · item/vendor/customer/mesin/project/user = rujukan
 * ========================================================================== */
var LAPORAN = [
  ['umur_piutang', 'Umur Piutang', 'Keuangan', 'ar'], ['umur_hutang', 'Umur Hutang', 'Keuangan', 'ap'], ['arus_kas', 'Arus Kas Bulanan', 'Keuangan', 'kas'], ['budget', 'Realisasi Budget', 'Keuangan', 'budget'], ['laba_project', 'Biaya & Laba per Project', 'Keuangan', 'project'], ['biaya_produksi', 'Komposisi Biaya Produksi', 'Keuangan', 'wo'], ['laba_rugi', 'Laba Rugi Bulanan', 'Keuangan', 'gl'], ['beban', 'Beban per Akun', 'Keuangan', 'gl'],
  ['oee', 'OEE per Mesin', 'Produksi', 'produksi'], ['downtime', 'Downtime & Penyebab', 'Produksi', 'produksi'], ['hasil', 'Hasil Produksi Harian', 'Produksi', 'produksi'], ['wo_status', 'Work Order & Keterlambatan', 'Produksi', 'wo'],
  ['stok_nilai', 'Nilai Stok per Kategori', 'Rantai Pasok', 'stok'], ['po_bulan', 'Nilai PO per Vendor', 'Rantai Pasok', 'po'], ['vendor', 'Ketepatan Kirim Vendor', 'Rantai Pasok', 'grn'], ['mutasi', 'Mutasi Stok', 'Rantai Pasok', 'stok'],
  ['defect', 'Defect Rate Bulanan', 'Mutu', 'qc'], ['pareto', 'Pareto Jenis Defect', 'Mutu', 'qc'], ['ncr', 'Rekap NCR', 'Mutu', 'ncr'],
  ['tren_jual', 'Tren Penjualan', 'Penjualan', 'so'], ['per_customer', 'Penjualan per Customer', 'Penjualan', 'so'], ['pipeline', 'Pipeline Quotation', 'Penjualan', 'quotation'], ['kirim', 'Ketepatan Pengiriman', 'Penjualan', 'do'],
  ['oee_bulan', 'Tren OEE Bulanan', 'Produksi', 'produksi'], ['capa', 'Rekap CAPA', 'Mutu', 'capa'], ['kehadiran', 'Kehadiran & Lembur Bulanan', 'SDM & Umum', 'sdm'], ['payroll', 'Biaya Gaji per Departemen', 'SDM & Umum', 'payroll'], ['cuti', 'Rekap Cuti & Izin', 'SDM & Umum', 'sdm'], ['aset', 'Nilai Buku Aset', 'SDM & Umum', 'aset'], ['rawat', 'Biaya Pemeliharaan', 'SDM & Umum', 'aset']
];
function aksiLaporan_() {
  return {
    'laporan.daftar': { f: 'laporan', fn: function (ctx) { return LAPORAN.filter(function (l) { return boleh_(ctx, l[3], 'L'); }); } },
    'laporan.data': { f: 'laporan', fn: function (ctx, p) { var l = LAPORAN.filter(function (x) { return x[0] === p.jenis; })[0]; if (!l) throw galat_('TIDAK_ADA', 'Laporan tidak dikenal.'); wajibHak_(ctx, l[3], 'L'); var P = periode_(p, 180), o = LAP_FN_()[p.jenis](P, p); o.id = l[0]; o.judul = l[1]; o.dari = P.dari; o.sampai = P.sampai; return o; } },
    'laporan.ekspor': { f: 'laporan', tulis: true, fn: function (ctx, p) { audit_(ctx, 'Ekspor', String(p.modul || '').slice(0, 60), String(p.format || '').slice(0, 10), null, { baris: num_(p.baris), saring: String(p.saring || '').slice(0, 200) }); return true; } },
    'laporan.arsip': { f: 'laporan', fn: bacaArsip_ }
  };
}
function bulanRentang_(P) { var n = (+P.sampai.slice(0, 4) - +P.dari.slice(0, 4)) * 12 + (+P.sampai.slice(5, 7) - +P.dari.slice(5, 7)) + 1; return bulanDaftar_(P.sampai, Math.min(24, Math.max(1, n))); }
function umur_(rows, sisa, tempo) { var t = hariIni_(), b = [0, 0, 0, 0, 0]; rows.forEach(function (r) { var h = selisihHari_(r[tempo], t), i = h <= 0 ? 0 : h <= 30 ? 1 : h <= 60 ? 2 : h <= 90 ? 3 : 4; b[i] += sisa(r); r.__h = Math.max(0, h); }); return { jenis: 'batang', satuan: 'rp', label: ['Belum jatuh tempo', '1–30 hari', '31–60 hari', '61–90 hari', '> 90 hari'], seri: [seri_('Sisa tagihan', b.map(Math.round))] }; }
function LAP_FN_() {
  return {
    umur_piutang: function () { var s = function (r) { return (r.Total_Nilai - r.Diterima) * (r.Kurs || 1); }, rows = DB.cari('AR_Invoice', function (r) { return ['Terbit', 'Dibayar Sebagian'].indexOf(r.Status) > -1; }), g = umur_(rows, s, 'Jatuh_Tempo'); return { ket: 'Posisi hari ini', grafik: g, kolom: [['no', 'No Invoice', 't'], ['c', 'Customer', 'customer'], ['tgl', 'Tanggal', 'd'], ['jt', 'Jatuh Tempo', 'd'], ['h', 'Lewat (hari)', 'n'], ['nilai', 'Nilai', 'rp'], ['sisa', 'Sisa', 'rp']], baris: rows.sort(function (a, b) { return b.__h - a.__h; }).map(function (r) { return [r.No_AR, r.Customer_ID, r.Tanggal, r.Jatuh_Tempo, r.__h, idr_(r), Math.round(s(r))]; }) }; },
    umur_hutang: function () { var s = function (r) { return r.Total_Nilai - r.Dibayar; }, rows = DB.cari('AP_Invoice', function (r) { return ['Lunas', 'Dibatalkan', 'Ditolak'].indexOf(r.Status) < 0; }), g = umur_(rows, s, 'Jatuh_Tempo'); return { ket: 'Posisi hari ini', grafik: g, kolom: [['no', 'No Invoice Vendor', 't'], ['v', 'Vendor', 'vendor'], ['tgl', 'Tanggal', 'd'], ['jt', 'Jatuh Tempo', 'd'], ['h', 'Lewat (hari)', 'n'], ['nilai', 'Nilai', 'rp'], ['sisa', 'Sisa', 'rp'], ['s', 'Status', 't']], baris: rows.sort(function (a, b) { return b.__h - a.__h; }).map(function (r) { return [r.No_Invoice_Vendor, r.Vendor_ID, r.Tanggal, r.Jatuh_Tempo, r.__h, r.Total_Nilai, s(r), r.Status]; }) }; },
    arus_kas: function (P) { var b = bulanRentang_(P), k = DB.all('Kas_Bank'), m = perBulan_(k.filter(function (x) { return x.Jenis === 'Masuk'; }), b, 'Tanggal', 'Nilai'), c = perBulan_(k.filter(function (x) { return x.Jenis === 'Keluar'; }), b, 'Tanggal', 'Nilai'), s = k.reduce(function (t, x) { return t + (x.Tanggal.slice(0, 7) < b[0] ? (x.Jenis === 'Masuk' ? x.Nilai : -x.Nilai) : 0); }, 0); return { grafik: { jenis: 'area', satuan: 'rp', label: b, seri: [seri_('Masuk', m, 'aksen'), seri_('Keluar', c)] }, kolom: [['b', 'Bulan', 'b'], ['a', 'Saldo Awal', 'rp'], ['m', 'Masuk', 'rp'], ['k', 'Keluar', 'rp'], ['s', 'Saldo Akhir', 'rp']], baris: b.map(function (x, i) { var a = s; s += m[i] - c[i]; return [x, a, m[i], c[i], s]; }) }; },
    budget: function (P) { var y = P.sampai.slice(0, 4), r = DB.cari('Budget', function (b) { return b.Tahun === y && b.Status !== 'Nonaktif'; }).map(function (b) { return sisaBudget_(b.Cost_Center_ID, y); }); return { ket: 'Tahun ' + y, grafik: { jenis: 'batang', satuan: 'rp', label: r.map(function (x) { return x.nama; }), seri: [seri_('Budget', r.map(function (x) { return x.nilai; })), seri_('Terpakai', r.map(function (x) { return x.pakai; }), 'aksen')] }, kolom: [['c', 'Cost Center', 't'], ['b', 'Budget', 'rp'], ['p', 'Terpakai', 'rp'], ['s', 'Sisa', 'rp'], ['x', 'Serapan', 'p']], baris: r.map(function (x) { return [x.nama, x.nilai, x.pakai, x.sisa, x.nilai ? bulat_(x.pakai / x.nilai * 100, 1) : 0]; }) }; },
    laba_project: function (P) { var r = kinerjaProject_(P).sort(function (a, b) { return a.selisih - b.selisih; }), t = r.slice(0, 8); return { grafik: { jenis: 'batang', satuan: 'rp', label: t.map(function (x) { return x.no; }), seri: [seri_('Budget', t.map(function (x) { return x.budget; })), seri_('Aktual', t.map(function (x) { return x.aktual; }), 'aksen')] }, kolom: [['no', 'Project', 't'], ['n', 'Nama', 't'], ['c', 'Customer', 'customer'], ['k', 'Nilai Kontrak', 'rp'], ['b', 'Budget', 'rp'], ['a', 'Biaya Aktual', 'rp'], ['s', 'Selisih', 'rp'], ['p', 'Progres', 'p'], ['st', 'Status', 't']], baris: r.map(function (x) { return [x.no, x.nama, x.customer, x.kontrak, x.budget, x.aktual, x.selisih, x.progres, x.status]; }) }; },
    biaya_produksi: function (P) { var w = DB.cari('Work_Order_H', function (r) { return r.Tgl_Mulai_Aktual && P.isi(r.Tgl_Mulai_Aktual); }); return { grafik: { jenis: 'donat', satuan: 'rp', label: ['Material', 'Tenaga Kerja', 'Mesin & Overhead'], seri: [seri_('Biaya', [jumlah_(w, 'Biaya_Material_Aktual'), jumlah_(w, 'Biaya_Tenaga_Aktual'), jumlah_(w, 'Biaya_Overhead_Aktual')].map(Math.round))] }, kolom: [['no', 'Work Order', 't'], ['i', 'Produk', 'item'], ['q', 'Hasil', 'n'], ['m', 'Material', 'rp'], ['t', 'Tenaga', 'rp'], ['o', 'Overhead', 'rp'], ['x', 'Total', 'rp'], ['u', 'Per Unit', 'rp']], baris: w.slice().reverse().map(function (r) { var x = r.Biaya_Material_Aktual + r.Biaya_Tenaga_Aktual + r.Biaya_Overhead_Aktual; return [r.No_WO, r.Item_Produk_ID, r.Qty_Selesai, r.Biaya_Material_Aktual, r.Biaya_Tenaga_Aktual, r.Biaya_Overhead_Aktual, bulat_(x, 0), r.Qty_Selesai ? bulat_(x / r.Qty_Selesai, 0) : 0]; }) }; },
    oee: function (P) { var r = oee_(P); return { ket: 'OEE = Ketersediaan × Performa × Kualitas', grafik: { jenis: 'batangH', satuan: '%', target: 85, label: r.map(function (x) { return (DB.get('Mesin', x.mesin) || {}).Kode_Mesin; }), seri: [seri_('OEE', r.map(function (x) { return x.oee; }))] }, kolom: [['m', 'Mesin', 'mesin'], ['a', 'Ketersediaan', 'p'], ['p', 'Performa', 'p'], ['q', 'Kualitas', 'p'], ['o', 'OEE', 'p'], ['j', 'Jam Kerja', 'n'], ['d', 'Downtime (menit)', 'n'], ['g', 'Good', 'n'], ['r', 'Reject', 'n']], baris: r.map(function (x) { return [x.mesin, x.a, x.p, x.q, x.oee, bulat_(x.menit / 60, 1), x.down, x.good, x.reject]; }) }; },
    downtime: function (P) { var nm = {}, m = {}; konfigDaftar_('ALASAN_DOWNTIME').forEach(function (a) { nm[a[0]] = a[1]; }); var rows = DB.cari('Downtime_Log', function (r) { return P.isi(r.Tanggal); }); rows.forEach(function (r) { m[r.Alasan] = (m[r.Alasan] || 0) + r.Menit; }); var k = Object.keys(m).sort(function (a, b) { return m[b] - m[a]; }); return { grafik: { jenis: 'pareto', satuan: 'menit', label: k.map(function (x) { return nm[x] || x; }), seri: [seri_('Menit', k.map(function (x) { return m[x]; }))] }, kolom: [['t', 'Tanggal', 'd'], ['s', 'Shift', 't'], ['m', 'Mesin', 'mesin'], ['a', 'Penyebab', 't'], ['j', 'Mulai', 't'], ['k', 'Selesai', 't'], ['n', 'Menit', 'n'], ['o', 'Dilaporkan', 'user'], ['c', 'Catatan', 't']], baris: rows.slice().reverse().map(function (r) { return [r.Tanggal, r.Shift, r.Mesin_ID, nm[r.Alasan] || r.Alasan, r.Jam_Mulai, r.Jam_Selesai, r.Menit, r.Operator_ID, r.Catatan]; }) }; },
    hasil: function (P) { var rows = DB.cari('Production_Report', function (r) { return P.isi(r.Tanggal); }), b = bulanRentang_(P), wo = peta_(DB.all('Work_Order_H'), 'WO_ID'); return { grafik: { jenis: 'batang', satuan: '', label: b, seri: [seri_('Good', perBulan_(rows, b, 'Tanggal', 'Qty_Good')), seri_('Reject', perBulan_(rows, b, 'Tanggal', 'Qty_Reject'), 'bahaya')] }, kolom: [['t', 'Tanggal', 'd'], ['s', 'Shift', 't'], ['w', 'Work Order', 't'], ['i', 'Produk', 'item'], ['p', 'Proses', 't'], ['m', 'Mesin', 'mesin'], ['o', 'Operator', 'user'], ['g', 'Good', 'n'], ['r', 'Reject', 'n'], ['d', 'Downtime (jam)', 'n']], baris: rows.slice().reverse().slice(0, 3000).map(function (r) { var w = wo[r.WO_ID] || {}; return [r.Tanggal, r.Shift, w.No_WO, w.Item_Produk_ID, r.Proses_Routing, r.Mesin_ID, r.Operator_ID, r.Qty_Good, r.Qty_Reject, r.Jam_Downtime]; }) }; },
    wo_status: function (P) { var t = hariIni_(), rows = DB.cari('Work_Order_H', function (r) { return P.isi(r.Dibuat_Pada) || ['Dijadwalkan', 'Berjalan', 'Menunggu QC'].indexOf(r.Status) > -1; }), g = kelompok_(rows, 'Status'), k = Object.keys(g); return { grafik: { jenis: 'donat', satuan: '', label: k, seri: [seri_('WO', k.map(function (x) { return g[x].length; }))] }, kolom: [['n', 'Work Order', 't'], ['i', 'Produk', 'item'], ['m', 'Mesin', 'mesin'], ['q', 'Target', 'n'], ['s', 'Selesai', 'n'], ['r', 'Rencana Selesai', 'd'], ['a', 'Aktual Selesai', 'd'], ['h', 'Terlambat (hari)', 'n'], ['st', 'Status', 't']], baris: rows.slice().reverse().map(function (r) { var a = r.Tgl_Selesai_Aktual || (['Selesai', 'Dibatalkan'].indexOf(r.Status) < 0 ? t : r.Tgl_Selesai_Rencana); return [r.No_WO, r.Item_Produk_ID, r.Mesin_ID, r.Qty_Target, r.Qty_Selesai, r.Tgl_Selesai_Rencana.slice(0, 10), r.Tgl_Selesai_Aktual.slice(0, 10), Math.max(0, selisihHari_(r.Tgl_Selesai_Rencana, a)), r.Status]; }) }; },
    stok_nilai: function () { var st = stokMap_(), g = {}, rows = DB.all('Item').map(function (i) { var x = st[i.Item_ID] || { ada: 0, tahan: 0, nilai: 0 }; g[i.Kategori] = (g[i.Kategori] || 0) + x.nilai; return [i.Item_ID, i.Kategori, x.ada, x.tahan, i.Stok_Min, Math.round(x.nilai), i.Stok_Min > 0 && x.ada < i.Stok_Min ? 'Di bawah minimum' : 'Aman']; }), k = Object.keys(g); return { ket: 'Posisi hari ini', grafik: { jenis: 'batang', satuan: 'rp', label: k, seri: [seri_('Nilai stok', k.map(function (x) { return Math.round(g[x]); }))] }, kolom: [['i', 'Item', 'item'], ['k', 'Kategori', 't'], ['a', 'Siap Pakai', 'n'], ['t', 'Ditahan QC', 'n'], ['m', 'Minimum', 'n'], ['n', 'Nilai', 'rp'], ['s', 'Kondisi', 't']], baris: rows.sort(function (a, b) { return b[5] - a[5]; }) }; },
    po_bulan: function (P) { var rows = DB.cari('PO_H', function (r) { return P.isi(r.Tanggal) && ['Draft', 'Ditolak', 'Dibatalkan'].indexOf(r.Status) < 0; }), b = bulanRentang_(P), g = kelompok_(rows, 'Vendor_ID'); return { grafik: { jenis: 'batang', satuan: 'rp', label: b, seri: [seri_('Nilai PO', perBulan_(rows, b, 'Tanggal', 'Total_Nilai'))] }, kolom: [['v', 'Vendor', 'vendor'], ['n', 'Jumlah PO', 'n'], ['t', 'Total Nilai', 'rp'], ['r', 'Rata-rata', 'rp']], baris: Object.keys(g).map(function (v) { var t = jumlah_(g[v], 'Total_Nilai'); return [v, g[v].length, Math.round(t), Math.round(t / g[v].length)]; }).sort(function (a, b) { return b[2] - a[2]; }) }; },
    vendor: function (P) { var v = tepatVendor_(P); return { grafik: { jenis: 'batangH', satuan: '%', target: 85, label: v.map(function (x) { return x.nama; }), seri: [seri_('Tepat waktu', v.map(function (x) { return x.persen; }))] }, kolom: [['v', 'Vendor', 't'], ['n', 'Penerimaan', 'n'], ['t', 'Tepat Waktu', 'n'], ['p', 'Persentase', 'p']], baris: v.map(function (x) { return [x.nama, x.n, x.tepat, x.persen]; }) }; },
    mutasi: function (P) { var rows = ekor_('Stok_Mutasi', 5000).filter(function (r) { return P.isi(r.Tanggal); }), b = bulanRentang_(P); return { ket: 'Maksimal 5.000 mutasi terakhir', grafik: { jenis: 'batang', satuan: 'rp', label: b, seri: [seri_('Masuk', perBulan_(rows.filter(function (r) { return r.Nilai > 0; }), b, 'Tanggal', 'Nilai')), seri_('Keluar', perBulan_(rows.filter(function (r) { return r.Nilai < 0; }), b, 'Tanggal', function (r) { return -r.Nilai; }), 'aksen')] }, kolom: [['t', 'Tanggal', 'd'], ['i', 'Item', 'item'], ['b', 'Batch', 't'], ['j', 'Jenis', 't'], ['q', 'Qty', 'n'], ['r', 'Referensi', 't'], ['n', 'Nilai', 'rp'], ['o', 'Oleh', 'user']], baris: rows.slice().reverse().map(function (r) { return [r.Tanggal, r.Item_ID, r.No_Batch, r.Jenis, r.Qty, r.Ref_No, r.Nilai, r.Dibuat_Oleh]; }) }; },
    defect: function (P) { var b = bulanRentang_(P), r = DB.all('Production_Report'), g = perBulan_(r, b, 'Tanggal', 'Qty_Good'), j = perBulan_(r, b, 'Tanggal', 'Qty_Reject'), x = b.map(function (y, i) { return g[i] + j[i] ? bulat_(j[i] / (g[i] + j[i]) * 100, 2) : 0; }); return { grafik: { jenis: 'garis', satuan: '%', label: b, seri: [seri_('Defect rate', x, 'bahaya')] }, kolom: [['b', 'Bulan', 'b'], ['g', 'Good', 'n'], ['r', 'Reject', 'n'], ['x', 'Defect Rate', 'p']], baris: b.map(function (y, i) { return [y, g[i], j[i], x[i]]; }) }; },
    pareto: function (P) { var r = paretoDefect_(P), t = r.reduce(function (s, x) { return s + x[1]; }, 0), k = 0; return { grafik: { jenis: 'pareto', satuan: '', label: r.map(function (x) { return x[0]; }), seri: [seri_('Jumlah', r.map(function (x) { return x[1]; }))] }, kolom: [['j', 'Jenis Defect', 't'], ['q', 'Jumlah', 'n'], ['p', 'Porsi', 'p'], ['k', 'Kumulatif', 'p']], baris: r.map(function (x) { k += x[1]; return [x[0], x[1], bulat_(x[1] / t * 100, 1), bulat_(k / t * 100, 1)]; }) }; },
    ncr: function (P) { var rows = DB.cari('NCR', function (r) { return P.isi(r.Tanggal); }), g = kelompok_(rows, 'Keputusan'), k = Object.keys(g); return { grafik: { jenis: 'donat', satuan: '', label: k, seri: [seri_('NCR', k.map(function (x) { return g[x].length; }))] }, kolom: [['n', 'No NCR', 't'], ['t', 'Tanggal', 'd'], ['s', 'Sumber', 't'], ['i', 'Item', 'item'], ['q', 'Qty', 'n'], ['v', 'Nilai', 'rp'], ['k', 'Keputusan', 't'], ['st', 'Status', 't'], ['d', 'Masalah', 't']], baris: rows.slice().reverse().map(function (r) { return [r.No_NCR, r.Tanggal, r.Sumber, r.Item_ID, r.Qty_Bermasalah, r.Total_Nilai, r.Keputusan, r.Status, r.Deskripsi_Masalah]; }) }; },
    tren_jual: function (P) { var b = bulanRentang_(P), so = DB.cari('Sales_Order_H', function (r) { return SO_SAH.indexOf(r.Status) > -1; }), ar = DB.cari('AR_Invoice', function (r) { return ['Draft', 'Dibatalkan'].indexOf(r.Status) < 0; }), n = perBulan_(so, b, 'Tanggal'), a = perBulan_(so, b, 'Tanggal', idr_), c = perBulan_(ar, b, 'Tanggal', idr_); return { grafik: { jenis: 'garis', satuan: 'rp', label: b, seri: [seri_('Invoice terbit', c, 'aksen'), seri_('Order masuk', a)] }, kolom: [['b', 'Bulan', 'b'], ['n', 'Jumlah SO', 'n'], ['o', 'Order Masuk', 'rp'], ['i', 'Invoice Terbit', 'rp']], baris: b.map(function (x, i) { return [x, n[i], a[i], c[i]]; }) }; },
    per_customer: function (P) { var g = kelompok_(DB.cari('Sales_Order_H', function (r) { return SO_SAH.indexOf(r.Status) > -1 && P.isi(r.Tanggal); }), 'Customer_ID'), r = Object.keys(g).map(function (c) { return [c, g[c].length, Math.round(jumlah_(g[c], idr_))]; }).sort(function (a, b) { return b[2] - a[2]; }), t = r.slice(0, 8); return { grafik: { jenis: 'batangH', satuan: 'rp', label: t.map(function (x) { return (DB.get('Customer', x[0]) || {}).Nama_Customer; }), seri: [seri_('Nilai SO', t.map(function (x) { return x[2]; }))] }, kolom: [['c', 'Customer', 'customer'], ['n', 'Jumlah SO', 'n'], ['v', 'Nilai', 'rp']], baris: r }; },
    pipeline: function (P) { var rows = DB.cari('Quotation_H', function (r) { return P.isi(r.Tanggal); }), g = kelompok_(rows, 'Status'), k = Object.keys(g); return { grafik: { jenis: 'batang', satuan: 'rp', label: k, seri: [seri_('Nilai', k.map(function (x) { return Math.round(jumlah_(g[x], idr_)); }))] }, kolom: [['n', 'No Quotation', 't'], ['t', 'Tanggal', 'd'], ['c', 'Customer', 'customer'], ['v', 'Nilai', 'rp'], ['b', 'Berlaku Sampai', 'd'], ['s', 'Status', 't']], baris: rows.slice().reverse().map(function (r) { return [r.No_Quotation, r.Tanggal, r.Customer_ID, Math.round(idr_(r)), r.Berlaku_Sampai, r.Status]; }) }; },
    kirim: function (P) { var so = peta_(DB.all('Sales_Order_H'), 'SO_ID'), rows = DB.cari('Delivery_Order_H', function (r) { return r.Status === 'Terkirim' && P.isi(r.Tgl_Kirim); }), b = bulanRentang_(P), x = b.map(function (m) { return tepatKirim_(periode_({ dari: m + '-01', sampai: m + '-31' })).persen || 0; }); return { grafik: { jenis: 'garis', satuan: '%', label: b, seri: [seri_('Tepat waktu', x, 'aksen')] }, kolom: [['n', 'Surat Jalan', 't'], ['s', 'Sales Order', 't'], ['c', 'Customer', 'customer'], ['j', 'Janji Kirim', 'd'], ['k', 'Dikirim', 'd'], ['h', 'Terlambat (hari)', 'n']], baris: rows.slice().reverse().map(function (r) { var s = so[r.SO_ID] || {}; return [r.No_DO, s.No_SO, r.Customer_ID, s.Tgl_Kirim_Janji, r.Tgl_Kirim, Math.max(0, selisihHari_(s.Tgl_Kirim_Janji, r.Tgl_Kirim))]; }) }; },
    laba_rugi: function (P) { var b = bulanRentang_(P), r = b.map(function (x) { return labaRugi_(x); }), f = function (k, i) { var g = r[i].bagian.filter(function (y) { return y.tipe === k; })[0]; return g ? g.total[0] : 0; }; return { grafik: { jenis: 'batang', satuan: 'rp', label: b, seri: [seri_('Pendapatan', b.map(function (x, i) { return Math.round(f('PENDAPATAN', i)); })), seri_('Laba bersih', r.map(function (x) { return Math.round(x.bersih[0]); }), 'aksen')] }, kolom: [['b', 'Bulan', 'b'], ['p', 'Pendapatan', 'rp'], ['h', 'HPP', 'rp'], ['k', 'Laba Kotor', 'rp'], ['o', 'Beban Operasional', 'rp'], ['l', 'Lain-lain', 'rp'], ['n', 'Laba Bersih', 'rp'], ['m', 'Margin', 'p']], baris: b.map(function (x, i) { var p = f('PENDAPATAN', i); return [x, p, f('HPP', i), r[i].kotor[0], f('BEBAN', i), f('PENDAPATAN_LAIN', i) - f('BEBAN_LAIN', i), r[i].bersih[0], p ? bulat_(r[i].bersih[0] / p * 100, 1) : 0]; }) }; },
    beban: function (P) { var T = tipeAkun_(), s = saldoAkun_(P.dari.slice(0, 7), P.sampai.slice(0, 7)), r = Object.keys(s).filter(function (k) { return T[k] && /^(BEBAN|BEBAN_LAIN)$/.test(T[k].Tipe) && s[k]; }).map(function (k) { return [k, T[k].Nama_Akun, bulat_(s[k], 0)]; }).sort(function (a, b) { return b[2] - a[2]; }), t = jumlah_(r, function (x) { return x[2]; }) || 1; return { grafik: { jenis: 'batangH', satuan: 'rp', label: r.slice(0, 10).map(function (x) { return x[1]; }), seri: [seri_('Beban', r.slice(0, 10).map(function (x) { return x[2]; }))] }, kolom: [['k', 'Kode', 't'], ['n', 'Akun', 't'], ['v', 'Nilai', 'rp'], ['p', 'Porsi', 'p']], baris: r.map(function (x) { return x.concat([bulat_(x[2] / t * 100, 1)]); }) }; },
    oee_bulan: function (P) { var b = bulanRentang_(P), h = kelompok_(harianOee_(b[0] + '-01', akhirBulan_(b[b.length - 1])), function (r) { return r.Tanggal.slice(0, 7); }), o = b.map(function (x) { return hitungOee_(h[x] || []); }); return { grafik: { jenis: 'garis', satuan: '%', label: b, seri: [seri_('OEE', o.map(function (x) { return x.oee || 0; }))] }, kolom: [['b', 'Bulan', 'b'], ['o', 'OEE', 'p'], ['a', 'Ketersediaan', 'p'], ['p', 'Performa', 'p'], ['q', 'Kualitas', 'p'], ['d', 'Downtime (menit)', 'n'], ['k', 'Kerusakan', 'n'], ['f', 'MTBF (jam)', 'n'], ['r', 'MTTR (menit)', 'n']], baris: b.map(function (x, i) { var y = o[i]; return [x, y.oee || 0, y.a, y.p, y.q, y.down, y.kali, y.mtbf || 0, y.mttr || 0]; }) }; },
    capa: function (P) { var rows = DB.cari('CAPA', function (r) { return P.isi(r.Tanggal); }), g = kelompok_(rows, 'Status'), k = Object.keys(g), t = hariIni_(); return { grafik: { jenis: 'donat', satuan: '', label: k, seri: [seri_('CAPA', k.map(function (x) { return g[x].length; }))] }, kolom: [['n', 'No CAPA', 't'], ['t', 'Tanggal', 'd'], ['s', 'Sumber', 't'], ['j', 'Masalah', 't'], ['a', 'Akar Masalah', 't'], ['p', 'Penanggung Jawab', 'user'], ['x', 'Target', 'd'], ['h', 'Terlambat (hari)', 'n'], ['e', 'Efektif', 't'], ['st', 'Status', 't']], baris: rows.slice().reverse().map(function (r) { return [r.No_CAPA, r.Tanggal, r.Sumber, r.Judul, r.Akar_Masalah, r.PIC_ID, r.Target_Selesai, Math.max(0, selisihHari_(r.Target_Selesai, r.Tgl_Selesai || (r.Status === 'Selesai' ? r.Target_Selesai : t))), r.Efektif, r.Status]; }) }; },
    kehadiran: function (P) { var n = Math.min(12, bulanRentang_(P).length), tr = trenAbsen_(empAktif_().map(function (e) { return e.Employee_ID; }), n); return { ket: 'Persentase hadir dari hari kerja', grafik: { jenis: 'garis', satuan: '%', label: tr.bulan, seri: [seri_('Kehadiran', tr.hadir)] }, kolom: [['b', 'Bulan', 'b'], ['h', 'Kehadiran', 'p'], ['l', 'Jam Lembur', 'n']], baris: tr.bulan.map(function (b, i) { return [b, tr.hadir[i], tr.lembur[i]]; }) }; },
    payroll: function (P) { var ok = {}, b = bulanRentang_(P), g = {}, m = {}; DB.all('Payroll_H').forEach(function (h) { if (['Disetujui', 'Dibayar'].indexOf(h.Status) > -1 && b.indexOf(h.Periode) > -1) ok[h.Payroll_ID] = 1; }); b.forEach(function (x) { m[x] = 0; }); DB.all('Payroll_D').forEach(function (s) { if (!ok[s.Payroll_ID] || s.Hapus) return; var o = g[s.Departemen] = g[s.Departemen] || { n: {}, k: 0, l: 0, b: 0, t: 0 }; o.n[s.Employee_ID] = 1; o.k += s.Bruto; o.l += s.Upah_Lembur; o.b += s.BPJS_Persh; o.t += s.Bruto + s.BPJS_Persh; m[s.Periode] += s.Bruto + s.BPJS_Persh; }); return { ket: 'Payroll yang sudah disetujui, termasuk BPJS perusahaan', grafik: { jenis: 'batang', satuan: 'rp', label: b, seri: [seri_('Biaya gaji', b.map(function (x) { return Math.round(m[x]); }))] }, kolom: [['d', 'Departemen', 't'], ['n', 'Karyawan', 'n'], ['k', 'Gaji Kotor', 'rp'], ['l', 'Termasuk Lembur', 'rp'], ['b', 'BPJS Perusahaan', 'rp'], ['t', 'Total Biaya', 'rp']], baris: Object.keys(g).map(function (d) { var o = g[d]; return [DEPT[d] || d, Object.keys(o.n).length, o.k, o.l, o.b, o.t]; }).sort(function (x, y) { return y[5] - x[5]; }) }; },
    cuti: function (P) { var J = jenisCuti_(), rows = DB.cari('Cuti', function (r) { return P.isi(r.Tgl_Mulai) && r.Status === 'Disetujui'; }), g = kelompok_(rows, 'Jenis'), k = Object.keys(g); return { grafik: { jenis: 'batang', satuan: 'hari', label: k.map(function (x) { return (J[x] || {}).nama || x; }), seri: [seri_('Hari', k.map(function (x) { return jumlah_(g[x], 'Jumlah_Hari'); }))] }, kolom: [['n', 'Nomor', 't'], ['k', 'Karyawan', 't'], ['d', 'Departemen', 't'], ['j', 'Jenis', 't'], ['a', 'Mulai', 'd'], ['b', 'Selesai', 'd'], ['h', 'Hari Kerja', 'n']], baris: rows.slice().reverse().map(function (r) { return [r.No_Cuti, (DB.get('Employee', r.Employee_ID) || {}).Nama || r.Employee_ID, DEPT[r.Departemen] || r.Departemen, (J[r.Jenis] || {}).nama || r.Jenis, r.Tgl_Mulai, r.Tgl_Selesai, r.Jumlah_Hari]; }) }; },
    aset: function () { var rows = DB.cari('Aset', function (r) { return r.Status === 'Aktif'; }), g = kelompok_(rows, 'Kategori'), k = Object.keys(g), b = function (r) { return r.Nilai_Perolehan - r.Akumulasi; }; return { ket: 'Posisi hari ini', grafik: { jenis: 'batang', satuan: 'rp', label: k, seri: [seri_('Perolehan', k.map(function (x) { return Math.round(jumlah_(g[x], 'Nilai_Perolehan')); })), seri_('Nilai buku', k.map(function (x) { return Math.round(jumlah_(g[x], b)); }), 'aksen')] }, kolom: [['k', 'Kode', 't'], ['n', 'Nama Aset', 't'], ['c', 'Kategori', 't'], ['l', 'Lokasi', 't'], ['t', 'Perolehan', 'd'], ['p', 'Nilai Perolehan', 'rp'], ['a', 'Akumulasi Susut', 'rp'], ['b', 'Nilai Buku', 'rp'], ['d', 'Kondisi', 't']], baris: rows.map(function (r) { return [r.Kode_Aset, r.Nama_Aset, r.Kategori, r.Lokasi, r.Tgl_Perolehan, r.Nilai_Perolehan, r.Akumulasi, bulat_(b(r), 0), r.Kondisi]; }) }; },
    rawat: function (P) { var rows = DB.cari('Maintenance', function (r) { return r.Status === 'Selesai' && P.isi(r.Selesai_Pada); }), b = bulanRentang_(P); return { grafik: { jenis: 'batang', satuan: 'rp', label: b, seri: [seri_('Biaya', perBulan_(rows, b, 'Selesai_Pada', 'Biaya'))] }, kolom: [['n', 'Nomor', 't'], ['j', 'Jenis', 't'], ['u', 'Pekerjaan', 't'], ['l', 'Lokasi', 't'], ['a', 'Dilaporkan', 'd'], ['s', 'Selesai', 'd'], ['h', 'Lama (hari)', 'n'], ['t', 'Teknisi', 't'], ['b', 'Biaya', 'rp']], baris: rows.slice().reverse().map(function (r) { return [r.No_MTN, r.Jenis, r.Judul, r.Lokasi, r.Tanggal, r.Selesai_Pada.slice(0, 10), selisihHari_(r.Tanggal, r.Selesai_Pada), r.Teknisi, r.Biaya]; }) }; }
  };
}

/* ===== Master.gs ===== */
/* ============================================================================
 * Master.gs — master data, data referensi untuk pilihan di form, BOM & routing,
 * serta alat umum dokumen berheader–detail yang dipakai semua modul.
 * ========================================================================== */
var MASTER = {
  item: { t: 'Item', kode: 'ITM', unik: 'Kode_Item', label: 'Item', isi: 'Kode_Item Nama_Item Kategori Satuan Harga_Standar Harga_Jual Stok_Min Titik_Pesan_Ulang Lead_Time_Hari Vendor_Utama_ID Lokasi_Gudang Wajib_IQC Spesifikasi Status', wajib: { Kode_Item: 'Kode item', Nama_Item: 'Nama item', Kategori: 'Kategori', Satuan: 'Satuan' }, positif: 'Harga_Standar Harga_Jual Stok_Min Titik_Pesan_Ulang Lead_Time_Hari' },
  vendor: { t: 'Vendor', kode: 'VND', unik: 'Kode_Vendor', label: 'Vendor', isi: 'Kode_Vendor Nama_Vendor PIC Telepon Email Alamat NPWP Termin_Hari Status', wajib: { Kode_Vendor: 'Kode vendor', Nama_Vendor: 'Nama vendor' }, positif: 'Termin_Hari' },
  customer: { t: 'Customer', kode: 'CST', unik: 'Kode_Customer', label: 'Customer', isi: 'Kode_Customer Nama_Customer PIC Telepon Email Alamat NPWP Termin_Hari Limit_Kredit Status', wajib: { Kode_Customer: 'Kode customer', Nama_Customer: 'Nama customer' }, positif: 'Termin_Hari Limit_Kredit' },
  karyawan: { t: 'Employee', kode: 'EMP', unik: 'NIK', label: 'Karyawan', isi: 'NIK Nama Departemen Jabatan Telepon Email Tarif_Jam Status', wajib: { NIK: 'NIK', Nama: 'Nama', Departemen: 'Departemen' }, positif: 'Tarif_Jam' },
  mesin: { t: 'Mesin', kode: 'MSN', unik: 'Kode_Mesin', label: 'Mesin', isi: 'Kode_Mesin Nama_Mesin Lokasi Tarif_Jam Target_OEE Status', wajib: { Kode_Mesin: 'Kode mesin', Nama_Mesin: 'Nama mesin' }, positif: 'Tarif_Jam Target_OEE' },
  gudang: { t: 'Gudang', kode: 'GDG', unik: 'Kode_Gudang', label: 'Gudang', isi: 'Kode_Gudang Nama_Gudang Jenis Alamat Status', wajib: { Kode_Gudang: 'Kode gudang', Nama_Gudang: 'Nama gudang', Jenis: 'Jenis' }, positif: '' },
  cost_center: { t: 'Cost_Center', kode: 'CC', unik: 'Kode', label: 'Cost center', isi: 'Kode Nama Departemen Status', wajib: { Kode: 'Kode', Nama: 'Nama', Departemen: 'Departemen' }, positif: '' },
  standar_qc: { t: 'QC_Standar', kode: 'STD', unik: '', label: 'Standar mutu', isi: 'Item_ID Jenis Parameter Spesifikasi Status', wajib: { Item_ID: 'Item', Jenis: 'Jenis inspeksi', Parameter: 'Parameter', Spesifikasi: 'Spesifikasi' }, positif: '' }
};
function aksiMaster_() {
  var A = {
    'ref.semua': { fn: refSemua_ },
    'bom.list': { f: 'bom', fn: daftarBom_ },
    'bom.get': { f: 'bom', fn: ambilBom_ },
    'bom.simpan': { f: 'bom', h: 'TU', tulis: true, fn: simpanBom_ },
    'bom.ajukan': { f: 'bom', h: 'TU', tulis: true, fn: function (ctx, p) { cekDraf_('BOM', p.id); return ajukan_(ctx, 'BOM', p.id); } }
  };
  Object.keys(MASTER).forEach(function (k) {
    A[k + '.list'] = { f: k, fn: function (ctx) { return daftarMaster_(ctx, k); } };
    A[k + '.simpan'] = { f: k, h: 'TU', tulis: true, fn: function (ctx, p) { return simpanMaster_(ctx, k, p); } };
    A[k + '.hapus'] = { f: k, h: 'H', tulis: true, fn: function (ctx, p) { var M = MASTER[k], r = DB.get(M.t, p.id); if (!r) throw galat_('TIDAK_ADA', M.label + ' tidak ditemukan.'); DB.ubah(M.t, p.id, { Status: 'Nonaktif' }, ctx); audit_(ctx, 'Hapus', M.label, r[M.unik] || p.id); return true; } };
  });
  return A;
}
function daftarMaster_(ctx, k) {
  var M = MASTER[k], s = skema_(M.t), rows = DB.all(M.t);
  if (k === 'item') { var st = stokMap_(); rows = rows.map(function (r) { var o = Object.assign({}, r), x = st[r.Item_ID] || {}; o.Stok = x.ada || 0; o.Tahan = x.tahan || 0; return o; }); }
  return ringkas_(rows, s.pk + ' ' + M.isi + (k === 'item' ? ' Stok Tahan' : '') + ' Diubah_Pada');
}
function simpanMaster_(ctx, k, p) {
  var M = MASTER[k], s = skema_(M.t), r = ambil_(p, M.isi), id = p[s.pk] || p.id;
  wajibHak_(ctx, k, id ? 'U' : 'T'); wajib_(r, M.wajib); r.Status = r.Status || 'Aktif';
  Object.keys(r).forEach(function (c) { if (s.tipe[c] === 'n') r[c] = num_(r[c]); else if (s.tipe[c] === 'b') r[c] = r[c] === true || r[c] === 'YA'; else r[c] = String(r[c] === null ? '' : r[c]).trim(); });
  M.positif.split(' ').forEach(function (c) { if (c && num_(r[c]) < 0) throw tolak_(c, 'Tidak boleh negatif.'); });
  if (M.unik) { r[M.unik] = r[M.unik].toUpperCase(); if (DB.satu(M.t, function (x) { return String(x[M.unik]).toUpperCase() === r[M.unik] && x[s.pk] !== id; })) throw tolak_(M.unik, r[M.unik] + ' sudah dipakai.'); }
  if (r.Email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(r.Email)) throw tolak_('Email', 'Format email tidak benar.');
  if (id) { var lama = Object.assign({}, DB.get(M.t, id)); cekVersi_(lama, p.ver); audit_(ctx, 'Ubah', M.label, r[M.unik] || id, lama, DB.ubah(M.t, id, r, ctx)); }
  else { id = idBaru_(M.kode); var b = {}; b[s.pk] = id; DB.tambah(M.t, Object.assign(b, r), ctx); audit_(ctx, 'Tambah', M.label, r[M.unik] || id, null, r); }
  return { id: id };
}
/* Data pilihan untuk seluruh form — sekali ambil, disimpan klien */
function refSemua_(ctx) {
  var harga = boleh_(ctx, 'item', 'L'), st = stokMap_(), aktif = function (r) { return r.Status !== 'Nonaktif'; };
  var items = DB.all('Item').map(function (i) { var o = Object.assign({}, i), x = st[i.Item_ID] || {}; o.Stok = x.ada || 0; if (!harga) { o.Harga_Standar = 0; o.Harga_Jual = 0; } return o; });
  var bom = {}; DB.all('BOM_Header').forEach(function (b) { if (b.Status === 'Aktif') bom[b.Item_Produk_ID] = b.BOM_ID; });
  items.forEach(function (i) { i.BOM = bom[i.Item_ID] ? 1 : 0; });
  return {
    item: ringkas_(items, 'Item_ID Kode_Item Nama_Item Kategori Satuan Harga_Standar Harga_Jual Vendor_Utama_ID Lokasi_Gudang Wajib_IQC Status Stok BOM'),
    vendor: harga ? ringkas_(DB.all('Vendor'), 'Vendor_ID Kode_Vendor Nama_Vendor Termin_Hari Email Telepon Alamat PIC Status') : ringkas_(['grn', 'qc', 'stok'].some(function (f) { return boleh_(ctx, f, 'L'); }) ? DB.all('Vendor') : [], 'Vendor_ID Nama_Vendor Status'),
    customer: harga ? ringkas_(DB.all('Customer'), 'Customer_ID Kode_Customer Nama_Customer Termin_Hari Email Telepon Alamat PIC Status') : ringkas_([], 'Customer_ID Nama_Customer'),
    mesin: ringkas_(DB.all('Mesin'), 'Mesin_ID Kode_Mesin Nama_Mesin Status'),
    gudang: ringkas_(DB.all('Gudang'), 'Gudang_ID Kode_Gudang Nama_Gudang Jenis Status'),
    cost_center: harga ? ringkas_(DB.cari('Cost_Center', aktif), 'Cost_Center_ID Kode Nama Departemen Status') : ringkas_([], 'Cost_Center_ID Nama'),
    project: ringkas_(DB.all('Project'), 'Project_ID No_Project Nama_Project Customer_ID Status'),
    user: ringkas_(DB.all('Users'), 'User_ID Nama_Lengkap Role_ID Departemen Status'),
    karyawan: harga ? ringkas_(DB.cari('Employee', aktif), 'Employee_ID NIK Nama Departemen Jabatan') : ringkas_([], 'Employee_ID Nama')
  };
}

/* ---------- Alat umum dokumen header–detail ---------- */
function detail_(t, fk, id) { return DB.cari(t, function (r) { return r[fk] === id && !r.Hapus; }); }
function cekDraf_(jenis, id) {
  var D = DOK[jenis], r = DB.get(D.h, id); if (!r) throw galat_('TIDAK_ADA', D.nama + ' tidak ditemukan.');
  if (r.Status !== 'Draft' && r.Status !== 'Ditolak') throw galat_('KONFLIK', D.nama + ' ' + r[D.no] + ' berstatus ' + r.Status + ' sehingga tidak bisa diubah.');
  return r;
}
/* Simpan baris detail: baris lama dipakai ulang, baris yang dibuang ditandai (tanpa hapus keras) */
function simpanDetail_(t, fk, id, baris) {
  var s = skema_(t), semua = DB.cari(t, function (r) { return r[fk] === id; }), lama = {}, pakai = {}, no = semua.length;
  semua.forEach(function (r) { lama[r[s.pk]] = r; });
  baris.forEach(function (b) {
    var pk = b[s.pk], isi = Object.assign({}, b); delete isi[s.pk]; isi[fk] = id; isi.Hapus = '';
    if (pk && lama[pk]) { DB.ubah(t, pk, isi); pakai[pk] = 1; }
    else { isi[s.pk] = id + '-' + pad_(++no, 2); DB.tambah(t, isi); }
  });
  semua.forEach(function (r) { if (!pakai[r[s.pk]] && !r.Hapus) DB.ubah(t, r[s.pk], { Hapus: 'Y' }); });
}
/* Baris barang dari form → tervalidasi & terhitung */
function barisBarang_(d, isi, opsi) {
  opsi = opsi || {}; var out = (d || []).filter(function (b) { return b && b.Item_ID; }).map(function (b, i) {
    var it = DB.get('Item', b.Item_ID); if (!it) throw galat_('VALIDATION', 'Baris ' + (i + 1) + ': item tidak terdaftar di Master.');
    var o = ambil_(b, isi); o.Item_ID = it.Item_ID; o.Satuan = it.Satuan; o.Qty = num_(b.Qty); if (o.Qty <= 0) throw galat_('VALIDATION', 'Baris ' + (i + 1) + ' (' + it.Kode_Item + '): jumlah harus lebih dari 0.');
    if (!opsi.tanpaHarga) { o.Harga = num_(b.Harga); if (o.Harga < 0) throw galat_('VALIDATION', 'Baris ' + (i + 1) + ': harga tidak boleh negatif.'); o.Diskon_Persen = Math.min(100, Math.max(0, num_(b.Diskon_Persen))); o.Jumlah = bulat_(o.Qty * o.Harga * (1 - o.Diskon_Persen / 100)); }
    return o;
  });
  if (!out.length) throw galat_('VALIDATION', 'Tambahkan minimal satu baris item.');
  return out;
}
function hitungTotal_(d, ppn) {
  var kotor = d.reduce(function (s, b) { return s + b.Qty * b.Harga; }, 0), bersih = jumlah_(d, 'Jumlah'), pajak = bulat_(bersih * ppn / 100, 0);
  return { Subtotal: bulat_(kotor), Diskon: bulat_(kotor - bersih), Pajak: pajak, Total_Nilai: bulat_(bersih + pajak) };
}
function ppn_() { return num_(konfig_('PPN_PERSEN', 11)); }
/* Simpan header dokumen (buat baru atau ubah draf) */
function simpanHeader_(ctx, jenis, id, isi, ver) {
  var D = DOK[jenis], s = skema_(D.h);
  if (id) {
    wajibHak_(ctx, D.fitur, 'U'); var lama = Object.assign({}, cekDraf_(jenis, id)); cekVersi_(lama, ver);
    var b = DB.ubah(D.h, id, Object.assign({ Status: 'Draft' }, isi), ctx); audit_(ctx, 'Ubah', D.nama, b[D.no], lama, b); return b;
  }
  wajibHak_(ctx, D.fitur, 'T'); var n = nomor_(jenis === 'QUO' ? 'QUO' : jenis), o = Object.assign({ Tanggal: hariIni_(), Status: 'Draft' }, isi); o[s.pk] = n.id; o[D.no] = n.no;
  var baru = DB.tambah(D.h, o, ctx); audit_(ctx, 'Tambah', D.nama, n.no, null, isi); return baru;
}
function batalkan_(ctx, jenis, id, alasan, bolehDari) {
  var D = DOK[jenis], r = DB.get(D.h, id); if (!r) throw galat_('TIDAK_ADA', D.nama + ' tidak ditemukan.');
  if (bolehDari.indexOf(r.Status) < 0) throw galat_('KONFLIK', D.nama + ' berstatus ' + r.Status + ' tidak bisa dibatalkan.');
  if (String(alasan || '').trim().length < 3) throw tolak_('alasan', 'Alasan pembatalan wajib diisi.');
  DB.cari('Approval_Log', function (a) { return a.Ref_ID === id && (a.Status === 'Menunggu' || a.Status === 'Antri'); }).forEach(function (a) { DB.ubah('Approval_Log', a.Approval_ID, { Status: 'Dilewati' }); });
  DB.ubah(D.h, id, { Status: 'Dibatalkan', Alasan_Tolak: String(alasan).slice(0, 300) }, ctx); audit_(ctx, 'Hapus', D.nama, r[D.no], null, { alasan: alasan }); return DB.get(D.h, id);
}
/* Daftar dokumen: semua yang masih terbuka + yang terbaru dalam rentang tanggal */
var TUTUP = ['Selesai', 'Dibatalkan', 'Lunas', 'Kalah', 'Usang', 'Jadi PO', 'Ditolak'];
function daftarDok_(t, kolom, p, saring) {
  var P = periode_(p, 180), pk = skema_(t).pk, rows = DB.cari(t, function (r) { return (!saring || saring(r)) && (P.isi(r.Tanggal || r.Dibuat_Pada) || (!p.dari && TUTUP.indexOf(r.Status) < 0)); });
  rows.sort(function (a, b) { return a.Dibuat_Pada === b.Dibuat_Pada ? (a[pk] < b[pk] ? 1 : -1) : a.Dibuat_Pada < b.Dibuat_Pada ? 1 : -1; });
  var o = ringkas_(rows.slice(0, 2000), kolom + (skema_(t).jejak ? ' Dibuat_Oleh Dibuat_Pada' : '')); o.total = rows.length; return o;
}
function bungkusDok_(jenis, id, tambahan) {
  var D = DOK[jenis], h = DB.get(D.h, id); if (!h) throw galat_('TIDAK_ADA', D.nama + ' tidak ditemukan.');
  return Object.assign({ jenis: jenis, h: h, d: D.d ? detail_(D.d, D.fk, id) : [], garis: linimasa_(id), verif: kodeVerif_(jenis, id) }, tambahan || {});
}

/* ---------- BOM & Routing ---------- */
function daftarBom_() {
  return daftarDok_('BOM_Header', 'BOM_ID No_BOM Item_Produk_ID Revisi Tgl_Efektif Total_Nilai Status', { dari: '2000-01-01', sampai: '2999-12-31' });
}
function bomAktif_(itemId) { return DB.satu('BOM_Header', function (b) { return b.Item_Produk_ID === itemId && b.Status === 'Aktif'; }); }
function komponen_(itemId) { var b = bomAktif_(itemId); return b ? detail_('BOM_Detail', 'BOM_ID', b.BOM_ID).sort(function (x, y) { return x.Urutan_Proses - y.Urutan_Proses; }) : []; }
function routing_(itemId) { var b = bomAktif_(itemId); return b ? detail_('Routing', 'BOM_ID', b.BOM_ID).sort(function (x, y) { return x.Urutan - y.Urutan; }) : []; }
/* Biaya bergulung per unit: material (berjenjang) + mesin & tenaga dari routing */
function biayaUnit_(itemId, jejak) {
  jejak = jejak || {}; var it = DB.get('Item', itemId) || {}, k = komponen_(itemId); if (!k.length || jejak[itemId]) return { material: num_(it.Harga_Standar), tenaga: 0, mesin: 0 };
  jejak = Object.assign({}, jejak); jejak[itemId] = 1; var o = { material: 0, tenaga: 0, mesin: 0 }, tarif = num_(konfig_('TARIF_TENAGA_JAM', 45000));
  k.forEach(function (c) { var x = biayaUnit_(c.Item_Komponen_ID, jejak), q = c.Qty_Per_Unit * (1 + c.Scrap_Persen / 100); o.material += x.material * q; o.tenaga += x.tenaga * q; o.mesin += x.mesin * q; });
  routing_(itemId).forEach(function (r) { var jam = r.Menit_Per_Unit / 60, m = DB.get('Mesin', r.Mesin_ID) || {}; o.tenaga += jam * tarif; o.mesin += jam * num_(m.Tarif_Jam); });
  return { material: bulat_(o.material), tenaga: bulat_(o.tenaga), mesin: bulat_(o.mesin) };
}
function pohonBom_(itemId, level, jejak) {                            // untuk tampilan bertingkat
  var out = []; if (level > 6 || jejak[itemId]) return out; var j = Object.assign({}, jejak); j[itemId] = 1;
  komponen_(itemId).forEach(function (c) { out.push({ level: level, d: c }); out = out.concat(pohonBom_(c.Item_Komponen_ID, level + 1, j)); }); return out;
}
function ambilBom_(ctx, p) {
  var o = bungkusDok_('BOM', p.id); o.routing = detail_('Routing', 'BOM_ID', p.id).sort(function (a, b) { return a.Urutan - b.Urutan; });
  o.d.sort(function (a, b) { return a.Urutan_Proses - b.Urutan_Proses; });
  o.anak = {}; o.d.forEach(function (c) { var a = pohonBom_(c.Item_Komponen_ID, 2, {}); if (a.length) o.anak[c.Item_Komponen_ID] = a; });
  o.biaya = {}; o.d.forEach(function (c) { var b = biayaUnit_(c.Item_Komponen_ID); o.biaya[c.Item_Komponen_ID] = bulat_(b.material + b.tenaga + b.mesin); });
  o.revisi = DB.cari('BOM_Header', function (b) { return b.Item_Produk_ID === o.h.Item_Produk_ID; }).map(function (b) { return { id: b.BOM_ID, rev: b.Revisi, status: b.Status }; });
  return o;
}
function mengandung_(itemId, cari, j) { j = j || {}; if (itemId === cari) return true; if (j[itemId]) return false; j[itemId] = 1; return komponen_(itemId).some(function (c) { return mengandung_(c.Item_Komponen_ID, cari, j); }); }
function simpanBom_(ctx, p) {
  var h = p.h || {}, it = DB.get('Item', h.Item_Produk_ID); if (!it) throw tolak_('Item_Produk_ID', 'Pilih produk.');
  if (it.Kategori !== 'FG' && it.Kategori !== 'WIP') throw tolak_('Item_Produk_ID', 'BOM hanya untuk barang jadi (FG) atau setengah jadi (WIP).');
  var d = (p.d || []).filter(function (b) { return b.Item_Komponen_ID; }).map(function (b, i) {
    var k = DB.get('Item', b.Item_Komponen_ID); if (!k) throw galat_('VALIDATION', 'Komponen baris ' + (i + 1) + ' tidak terdaftar.');
    if (mengandung_(b.Item_Komponen_ID, it.Item_ID)) throw galat_('VALIDATION', k.Kode_Item + ' mengandung ' + it.Kode_Item + '. Komponen tidak boleh berputar ke produk induknya.');
    if (num_(b.Qty_Per_Unit) <= 0) throw galat_('VALIDATION', k.Kode_Item + ': qty per unit harus lebih dari 0.');
    return { BOM_Detail_ID: b.BOM_Detail_ID, Item_Produk_ID: it.Item_ID, Item_Komponen_ID: k.Item_ID, Qty_Per_Unit: num_(b.Qty_Per_Unit), Satuan: k.Satuan, Scrap_Persen: Math.max(0, num_(b.Scrap_Persen)), Urutan_Proses: num_(b.Urutan_Proses) || (i + 1) * 10, Catatan: b.Catatan || '' };
  });
  if (!d.length) throw galat_('VALIDATION', 'Tambahkan minimal satu komponen.');
  var rt = (p.routing || []).filter(function (r) { return r.Nama_Proses; }).map(function (r, i) { return { Routing_ID: r.Routing_ID, Item_Produk_ID: it.Item_ID, Urutan: num_(r.Urutan) || (i + 1) * 10, Nama_Proses: String(r.Nama_Proses).trim(), Mesin_ID: r.Mesin_ID || '', Menit_Per_Unit: Math.max(0, num_(r.Menit_Per_Unit)), Setup_Menit: Math.max(0, num_(r.Setup_Menit)) }; });
  var id = p.id, lama = id ? DB.get('BOM_Header', id) : null, total = d.reduce(function (s, c) { var b = biayaUnit_(c.Item_Komponen_ID); return s + (b.material + b.tenaga + b.mesin) * c.Qty_Per_Unit * (1 + c.Scrap_Persen / 100); }, 0);
  if (lama && lama.Status !== 'Draft' && lama.Status !== 'Ditolak') { id = ''; d.forEach(function (x) { delete x.BOM_Detail_ID; }); rt.forEach(function (x) { delete x.Routing_ID; }); }   // BOM aktif diubah → revisi baru
  var rev = id ? lama.Revisi : DB.cari('BOM_Header', function (b) { return b.Item_Produk_ID === it.Item_ID; }).reduce(function (m, b) { return Math.max(m, b.Revisi); }, 0) + 1;
  var row = simpanHeader_(ctx, 'BOM', id, { Item_Produk_ID: it.Item_ID, Revisi: rev, Tgl_Efektif: h.Tgl_Efektif || hariIni_(), Total_Nilai: bulat_(total), Departemen: ctx.u.Departemen, Catatan: h.Catatan || '' }, id ? p.ver : '');
  simpanDetail_('BOM_Detail', 'BOM_ID', row.BOM_ID, d); simpanDetail_('Routing', 'BOM_ID', row.BOM_ID, rt);
  var o = { id: row.BOM_ID, no: row.No_BOM, status: row.Status }; if (p.ajukan) o.status = ajukan_(ctx, 'BOM', row.BOM_ID).status; return o;
}
function bomDisetujui_(ctx, row) {
  DB.cari('BOM_Header', function (b) { return b.Item_Produk_ID === row.Item_Produk_ID && b.Status === 'Aktif' && b.BOM_ID !== row.BOM_ID; }).forEach(function (b) { DB.ubah('BOM_Header', b.BOM_ID, { Status: 'Usang' }, ctx); });
}

/* ===== Migrasi.gs ===== */
/* ============================================================================
 * Migrasi.gs — impor data awal & sinkronisasi dari spreadsheet lama.
 * Sumber hanya dibaca. Kolom dicocokkan lewat NAMA header. Aman diulang:
 * kunci sama = diperbarui, bukan ditambah dua kali. Selalu pindai dulu.
 * ========================================================================== */
var ALIAS_KOLOM = {
  Kode_Item: 'kode sku part partno kodebarang kodematerial', Nama_Item: 'nama namabarang deskripsi material description', Kategori: 'jenis tipe type category', Satuan: 'uom unit', Harga_Standar: 'harga hargabeli hpp cost', Harga_Jual: 'price', Stok_Min: 'stokminimum minstock min', Titik_Pesan_Ulang: 'rop reorderpoint', Lead_Time_Hari: 'leadtime', Vendor_Utama_ID: 'vendor supplier kodevendor', Lokasi_Gudang: 'gudang warehouse',
  Kode_Vendor: 'kode kodesupplier', Nama_Vendor: 'nama supplier namasupplier vendor', Kode_Customer: 'kode kodepelanggan', Nama_Customer: 'nama pelanggan customer namapelanggan', PIC: 'kontak contact', Telepon: 'hp telp phone nowa whatsapp', Alamat: 'address', Termin_Hari: 'top termin terms', NIK: 'nip idkaryawan', Nama: 'namakaryawan namalengkap', Departemen: 'dept divisi bagian', Jabatan: 'posisi', Kode_Mesin: 'kode', Nama_Mesin: 'nama mesin', Kode_Gudang: 'kode', Nama_Gudang: 'nama gudang', Kode: 'kodecc costcenter', Tarif_Jam: 'tarif upahjam', Gudang: 'warehouse lokasi', Batch: 'nobatch lot nolot', Qty: 'stok jumlah saldo quantity', Harga: 'hargasatuan hpp cost',
  Gaji_Pokok: 'gaji gapok gajipokoksebulan upah', Tunj_Tetap: 'tunjangan tunjangantetap', Tunj_Harian: 'uangmakan tunjanganharian transport', Status_PTKP: 'ptkp statuspajak', Status_Kerja: 'statuskaryawan statuskepegawaian', Tgl_Masuk: 'tanggalmasuk tanggalbergabung joindate', Akhir_Kontrak: 'tanggalakhirkontrak habiskontrak', No_Rekening: 'rekening norek', Atas_Nama: 'namarekening', NIK_KTP: 'ktp noktp nik16', No_BPJS_TK: 'bpjstk bpjsketenagakerjaan', No_BPJS_Kes: 'bpjskes bpjskesehatan', Jenis_Kelamin: 'gender jk lp', Tgl_Lahir: 'tanggallahir', Kode_Aset: 'kode noaset', Nama_Aset: 'nama aset', Tgl_Perolehan: 'tanggalperolehan tanggalbeli tglbeli', Nilai_Perolehan: 'hargabeli hargaperolehan nilai', Umur_Bulan: 'umur umurmanfaat', Nilai_Sisa: 'residu nilairesidu'
};
var TARGET_MIGRASI = { item: 'Item & Material', vendor: 'Vendor', customer: 'Customer', karyawan: 'Karyawan', mesin: 'Mesin', gudang: 'Gudang', cost_center: 'Cost Center', stok_awal: 'Stok Awal (per batch)', gaji: 'Data Gaji & Kepegawaian', aset: 'Aset Perusahaan' };
/* Jenis data yang bukan tabel master biasa: [kolom, kolom wajib] */
var MIGRASI_KHUSUS = {
  stok_awal: ['Kode_Item Gudang Batch Qty Harga', 'Kode_Item Qty'],
  gaji: ['NIK Gaji_Pokok Tunj_Tetap Tunj_Harian Status_PTKP Status_Kerja Tgl_Masuk Akhir_Kontrak Shift Jatah_Cuti Bank No_Rekening Atas_Nama NPWP NIK_KTP No_BPJS_TK No_BPJS_Kes Ikut_TK Ikut_JP Ikut_Kes Jenis_Kelamin Tgl_Lahir Tahun_Awal Bruto_Awal Iuran_Awal PPh_Awal', 'NIK Gaji_Pokok'],
  aset: ['Kode_Aset Nama_Aset Kategori Tgl_Perolehan Nilai_Perolehan Umur_Bulan Nilai_Sisa Lokasi Departemen Kondisi Catatan', 'Nama_Aset Kategori Tgl_Perolehan Nilai_Perolehan']
};
function aksiMigrasi_() {
  return {
    'migrasi.info': { f: 'pengaturan', fn: function () { return Object.keys(TARGET_MIGRASI).map(function (k) { return { kode: k, nama: TARGET_MIGRASI[k], kolom: kolomMigrasi_(k), wajib: wajibMigrasi_(k) }; }); } },
    'migrasi.pindai': { f: 'pengaturan', h: 'TU', cache: false, fn: function (ctx, p) { return migrasi_(ctx, p, false); } },
    'migrasi.jalankan': { f: 'pengaturan', h: 'TU', tulis: true, luar: true, fn: function (ctx, p) { var s = sumberMigrasi_(p); return kunci_(function () { var h = migrasi_(ctx, p, true, s); audit_(ctx, 'Tambah', 'Migrasi ' + TARGET_MIGRASI[p.target], '', null, { tambah: h.tambah, ubah: h.ubah, lewati: h.lewati }); return h; }); } }
  };
}
function kolomMigrasi_(k) { return MIGRASI_KHUSUS[k] ? MIGRASI_KHUSUS[k][0].split(' ') : MASTER[k].isi.split(' ').filter(function (c) { return c !== 'Status'; }); }
function wajibMigrasi_(k) { return MIGRASI_KHUSUS[k] ? MIGRASI_KHUSUS[k][1].split(' ') : Object.keys(MASTER[k].wajib); }
function sumberMigrasi_(p) {
  if (p.tempel) { var b = String(p.tempel).replace(/\r/g, '').split('\n').filter(function (x) { return x.trim(); }), pm = b[0].indexOf('\t') > -1 ? '\t' : b[0].indexOf(';') > -1 ? ';' : ','; return { sheets: [], sheet: 'Tempelan', data: b.slice(0, 5001).map(function (x) { return x.split(pm).map(function (s) { return s.trim().replace(/^"|"$/g, ''); }); }) }; }
  var m = String(p.url || '').match(/\/d\/([A-Za-z0-9_-]{20,})/), id = m ? m[1] : String(p.url || '').trim(); if (!id) throw tolak_('url', 'Tempel tautan spreadsheet lama atau data dari Excel.'); if (Object.keys(DB_NAMA).some(function (d) { return prop_('SS_' + d) === id; })) throw tolak_('url', 'Ini database QIS ONE sendiri. Masukkan spreadsheet LAMA.');
  var ss; try { ss = SpreadsheetApp.openById(id); } catch (e) { throw tolak_('url', 'Spreadsheet tidak bisa dibuka. Pastikan tautan benar dan dibagikan ke akun pemilik QIS ONE.'); }
  var nama = ss.getSheets().map(function (s) { return s.getName(); }), sh = ss.getSheetByName(p.sheet || nama[0]); if (!sh) throw tolak_('sheet', 'Tab tidak ditemukan.'); return { sheets: nama, sheet: sh.getName(), data: sh.getLastRow() ? sh.getDataRange().getValues().slice(0, 5001) : [] };
}
function polos_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function petaOtomatis_(head, kolom) { var o = {}, pakai = {}; kolom.forEach(function (k) { var i = head.findIndex(function (h, j) { return !pakai[j] && polos_(h) === polos_(k); }); if (i > -1) { o[k] = i; pakai[i] = 1; } }); kolom.forEach(function (k) { if (o[k] !== undefined) return; var al = (ALIAS_KOLOM[k] || '').split(' '), i = head.findIndex(function (h, j) { return !pakai[j] && polos_(h) && al.indexOf(polos_(h)) > -1; }); if (i > -1) { o[k] = i; pakai[i] = 1; } }); return o; }
function angkaBebas_(v) { if (typeof v === 'number') return v; var s = String(v || '').replace(/[^\d.,-]/g, ''); if (/,\d{1,2}$/.test(s) || /\.\d{3}(\.|,|$)/.test(s)) s = s.replace(/\./g, '').replace(',', '.'); else s = s.replace(/,/g, ''); return parseFloat(s) || 0; }
var KATEGORI_ALIAS = { raw: 'Raw', bahanbaku: 'Raw', rawmaterial: 'Raw', rm: 'Raw', wip: 'WIP', setengahjadi: 'WIP', fg: 'FG', barangjadi: 'FG', finishedgood: 'FG', finishedgoods: 'FG', consumable: 'Consumable', penunjang: 'Consumable', bahanpenunjang: 'Consumable', atk: 'ATK', alattulis: 'ATK', perlengkapankantor: 'ATK' };
function migrasi_(ctx, p, tulis, sumber) {
  if (!TARGET_MIGRASI[p.target]) throw tolak_('target', 'Pilih jenis data.'); var s = sumber || sumberMigrasi_(p), kolom = kolomMigrasi_(p.target), wj = wajibMigrasi_(p.target), head = (s.data[0] || []).map(String), peta = p.peta || petaOtomatis_(head, kolom), h = { sheets: s.sheets, sheet: s.sheet, header: head, peta: peta, tambah: 0, ubah: 0, lewati: 0, galat: [], contoh: [] }, sudah = {};
  var M = MASTER[p.target], sk = M ? skema_(M.t) : null, lama = {}; if (M) DB.all(M.t).forEach(function (r) { lama[String(r[M.unik]).toUpperCase()] = r; });
  var vendor = {}, gudang = {}, item = {}; DB.all('Vendor').forEach(function (r) { [r.Vendor_ID, r.Kode_Vendor, r.Nama_Vendor].forEach(function (x) { vendor[polos_(x)] = r.Vendor_ID; }); }); DB.all('Gudang').forEach(function (r) { [r.Gudang_ID, r.Kode_Gudang, r.Nama_Gudang].forEach(function (x) { gudang[polos_(x)] = r.Gudang_ID; }); }); DB.all('Item').forEach(function (r) { item[r.Kode_Item.toUpperCase()] = r; }); var salah = function (i, m) { if (h.galat.length < 50) h.galat.push('Baris ' + (i + 2) + ': ' + m); h.lewati++; };
  s.data.slice(1).forEach(function (b, i) {
    if (!b.some(function (x) { return x !== '' && x !== null; })) return; var o = {}; kolom.forEach(function (k) { if (peta[k] === undefined || peta[k] === '' || peta[k] === null) return; var v = b[peta[k]]; o[k] = v instanceof Date ? masuk_(v) : v; });
    var kosong = wj.filter(function (k) { return String(o[k] === undefined ? '' : o[k]).trim() === ''; }); if (kosong.length) return salah(i, kosong.join(', ') + ' kosong');
    if (p.target === 'gaji') return gajiAwal_(ctx, o, i, h, salah, tulis, sudah); if (p.target === 'aset') return asetAwal_(ctx, o, i, h, salah, tulis, sudah); if (!M) return stokAwal_(ctx, o, i, h, salah, item, gudang, tulis, sudah);
    kolom.forEach(function (k) { if (o[k] === undefined) return; if (sk.tipe[k] === 'n') o[k] = angkaBebas_(o[k]); else if (sk.tipe[k] === 'b') o[k] = /^(true|ya|1|y|yes)$/i.test(String(o[k])); else o[k] = String(o[k]).trim(); }); var kunci = String(o[M.unik]).toUpperCase(); o[M.unik] = kunci; if (sudah[kunci]) return salah(i, kunci + ' ganda di sumber'); sudah[kunci] = 1;
    if (o.Telepon) o.Telepon = hp08_(o.Telepon) || o.Telepon; if (o.Email) { o.Email = o.Email.toLowerCase(); if (!emailSah_(o.Email)) o.Email = ''; }
    if (o.Kategori !== undefined) { var kt = KATEGORI_ALIAS[polos_(o.Kategori)]; if (!kt) return salah(i, 'Kategori "' + o.Kategori + '" tidak dikenal (Raw, WIP, FG, Consumable, ATK)'); o.Kategori = kt; } if (o.Vendor_Utama_ID) o.Vendor_Utama_ID = vendor[polos_(o.Vendor_Utama_ID)] || ''; if (o.Lokasi_Gudang) o.Lokasi_Gudang = gudang[polos_(o.Lokasi_Gudang)] || ''; if (o.Satuan) o.Satuan = o.Satuan.toUpperCase();
    if (o.Departemen !== undefined) { var dp = Object.keys(DEPT).filter(function (d) { return polos_(d) === polos_(o.Departemen) || polos_(DEPT[d]) === polos_(o.Departemen); })[0]; if (!dp) return salah(i, 'Departemen "' + o.Departemen + '" tidak dikenal'); o.Departemen = dp; }
    if (h.contoh.length < 5) h.contoh.push(o); var ada = lama[kunci];
    if (ada) { var beda = {}, n = 0; kolom.forEach(function (k) { if (o[k] === undefined || o[k] === '' || k === M.unik) return; if (String(ada[k]) !== String(o[k])) { beda[k] = o[k]; n++; } }); if (!n) { h.lewati++; return; } h.ubah++; if (tulis) DB.ubah(M.t, ada[sk.pk], beda, ctx); }   // Status di QIS ONE tidak pernah ditimpa
    else { h.tambah++; if (tulis) { var x = { Status: 'Aktif' }; x[sk.pk] = idBaru_(M.kode); if (p.target === 'gudang' && !o.Jenis) o.Jenis = 'Bahan Baku'; DB.tambah(M.t, Object.assign(x, o), ctx); } }
  }); return h;
}
function tglBebas_(v) {                                                // 2026-01-31, 31/01/2026, 31-1-2026 → 2026-01-31
  v = String(v || '').trim(); var m = v.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/), t = m ? [m[1], m[2], m[3]] : (m = v.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})/)) ? [m[3], m[2], m[1]] : null; if (!t) return ''; t = t[0] + '-' + pad_(t[1], 2) + '-' + pad_(t[2], 2); return tglSah_(t) ? t : '';
}
/* Gaji & kepegawaian: dicocokkan lewat NIK, karyawannya harus sudah ada. Kolom kosong tidak menimpa isi lama. */
function gajiAwal_(ctx, o, i, h, salah, tulis, sudah) {
  var nik = String(o.NIK).trim().toUpperCase(), e = DB.satu('Employee', function (x) { return x.NIK.toUpperCase() === nik; }), s = skema_('Karyawan_Detail'), d = {}, g = ''; if (!e) return salah(i, 'NIK ' + nik + ' belum ada di data Karyawan'); if (sudah[nik]) return salah(i, nik + ' ganda di sumber'); sudah[nik] = 1;
  Object.keys(o).forEach(function (k) { var v = o[k]; if (k === 'NIK' || v === '' || v === null || v === undefined) return; if (k === 'Shift') { var sh = DB.satu('Shift', function (x) { return x.Status !== 'Nonaktif' && (polos_(x.Kode) === polos_(v) || polos_(x.Nama) === polos_(v)); }); if (!sh) g = 'shift "' + v + '" tidak dikenal'; else d.Shift_ID = sh.Shift_ID; return; }
    if (/^(Tgl_|Akhir_)/.test(k)) { d[k] = tglBebas_(v); if (!d[k]) g = k.replace(/_/g, ' ') + ' "' + v + '" bukan tanggal'; } else if (s.tipe[k] === 'n') { d[k] = angkaBebas_(v); if (d[k] < 0) g = k.replace(/_/g, ' ') + ' tidak boleh negatif'; } else if (s.tipe[k] === 'b') d[k] = /^(true|ya|1|y|yes|ikut)$/i.test(String(v)); else d[k] = String(v).trim(); });
  if (d.Status_PTKP) { d.Status_PTKP = d.Status_PTKP.toUpperCase().replace(/^(TK|K)\s*[\/-]?\s*(\d)$/, '$1/$2'); if (!ptkp_(d.Status_PTKP)) g = 'status PTKP "' + d.Status_PTKP + '" tidak dikenal (TK/0 sampai K/3)'; } if (d.Jenis_Kelamin) d.Jenis_Kelamin = /^(p|w|f)/i.test(d.Jenis_Kelamin) ? 'Perempuan' : 'Laki-laki'; if (d.NIK_KTP && !/^\d{16}$/.test(d.NIK_KTP)) g = 'NIK KTP harus 16 angka'; if (!(d.Gaji_Pokok > 0)) g = 'gaji pokok harus lebih dari 0'; if (g) return salah(i, nik + ': ' + g);
  if (h.contoh.length < 5) h.contoh.push(Object.assign({ NIK: nik, Nama: e.Nama }, d)); var a = DB.get('Karyawan_Detail', e.Employee_ID); if (a) { var beda = {}; Object.keys(d).forEach(function (k) { if (String(a[k]) !== String(d[k])) beda[k] = d[k]; }); if (!Object.keys(beda).length) { h.lewati++; return; } h.ubah++; if (tulis) DB.ubah('Karyawan_Detail', e.Employee_ID, beda, ctx); }
  else { h.tambah++; if (tulis) DB.tambah('Karyawan_Detail', Object.assign({ Employee_ID: e.Employee_ID, Status_Kerja: 'Tetap', Ikut_TK: true, Ikut_JP: true, Ikut_Kes: true }, d), ctx); }
  if (tulis && !e.Tarif_Jam) DB.ubah('Employee', e.Employee_ID, { Tarif_Jam: Math.round((d.Gaji_Pokok + num_(d.Tunj_Tetap)) / 173) }, ctx);
}
/* Aset yang sudah dimiliki: penyusutan sampai bulan lalu dihitung otomatis dan masuk saldo awal buku besar. */
function asetAwal_(ctx, o, i, h, salah, tulis, sudah) {
  var kt = konfigDaftar_('KATEGORI_ASET').filter(function (k) { return polos_(k[0]) === polos_(o.Kategori); })[0], t = tglBebas_(o.Tgl_Perolehan), n = angkaBebas_(o.Nilai_Perolehan), nm = String(o.Nama_Aset).trim(), kd = String(o.Kode_Aset || '').trim().toUpperCase(), kunci = kd || polos_(nm) + '|' + t, sisa = angkaBebas_(o.Nilai_Sisa); if (!kt) return salah(i, 'Kategori "' + o.Kategori + '" tidak ada di Konfigurasi'); if (!t || t > hariIni_()) return salah(i, 'tanggal perolehan tidak valid'); if (n <= 0 || sisa > n) return salah(i, 'nilai perolehan atau nilai sisa tidak valid');
  var dp = o.Departemen ? Object.keys(DEPT).filter(function (d) { return polos_(d) === polos_(o.Departemen) || polos_(DEPT[d]) === polos_(o.Departemen); })[0] : ''; if (o.Departemen && !dp) return salah(i, 'Departemen "' + o.Departemen + '" tidak dikenal');
  if (sudah[kunci] || DB.satu('Aset', function (a) { return kd ? a.Kode_Aset === kd : a.Tgl_Perolehan === t && polos_(a.Nama_Aset) === polos_(nm); })) { h.lewati++; return; } sudah[kunci] = 1; h.tambah++; var r = { Kode_Aset: kd, Nama_Aset: nm, Kategori: kt[0], Tgl_Perolehan: t, Nilai_Perolehan: n, Nilai_Sisa: sisa, Umur_Bulan: o.Umur_Bulan === undefined || o.Umur_Bulan === '' ? '' : angkaBebas_(o.Umur_Bulan), Lokasi: String(o.Lokasi || ''), Departemen: dp, Kondisi: ['Baik', 'Perlu Perbaikan', 'Rusak'].filter(function (x) { return polos_(x) === polos_(o.Kondisi); })[0] || 'Baik', Catatan: String(o.Catatan || ''), Perolehan: 'Saldo Awal' };
  if (h.contoh.length < 5) h.contoh.push(r); if (tulis) simpanAset_(ctx, r);
}
function stokAwal_(ctx, o, i, h, salah, item, gudang, tulis, sudah) {
  var it = item[String(o.Kode_Item).toUpperCase()], q = angkaBebas_(o.Qty); if (!it) return salah(i, 'Item ' + o.Kode_Item + ' belum ada di master'); if (q <= 0) return salah(i, 'Qty harus lebih dari 0'); var g = o.Gudang ? gudang[polos_(o.Gudang)] : it.Lokasi_Gudang || gudangBawaan_(it.Kategori); if (!g) return salah(i, 'Gudang "' + o.Gudang + '" tidak dikenal');
  var b = String(o.Batch || 'AWAL-' + it.Kode_Item).trim().toUpperCase(); if (DB.get('Batch', b) || sudah[b]) { h.lewati++; return; } sudah[b] = 1; h.tambah++; if (h.contoh.length < 5) h.contoh.push({ Kode_Item: it.Kode_Item, Batch: b, Qty: q }); if (!tulis) return; var hr = o.Harga === undefined || o.Harga === '' ? it.Harga_Standar : angkaBebas_(o.Harga);
  DB.tambah('Batch', { No_Batch: b, Item_ID: it.Item_ID, Asal_Tipe: 'ADJ', Asal_ID: 'STOK-AWAL', Tgl_Masuk: hariIni_(), Harga_Satuan: hr, Status_QC: 'Lulus', Catatan: 'Stok awal' }); mutasi_(ctx, { Jenis: 'Adjustment', Item_ID: it.Item_ID, Gudang_ID: g, No_Batch: b, Qty: q, Ref_Tipe: 'ADJ', Ref_No: 'STOK-AWAL', Harga: hr });
}

/* ===== Mutu.gs ===== */
/* ============================================================================
 * Mutu.gs — inspeksi IQC / IPQC / OQC, NCR, keputusan & tindakan otomatisnya
 * ========================================================================== */
var KEPUTUSAN_NCR = ['Rework', 'Reject', 'Terima dengan Konsesi', 'Retur Vendor'];
function aksiMutu_() {
  return {
    'qc.list': { f: 'qc', fn: function (ctx, p) { return daftarDok_('QC_Inspection', 'QC_ID No_QC Tanggal Jenis Ref_Tipe Ref_ID Item_ID No_Batch Qty_Lot Jml_Sampel Keputusan Qty_Bermasalah NCR_ID Inspector_ID Status', p); } },
    'qc.get': { f: 'qc', fn: ambilQc_ },
    'qc.buat': { f: 'qc', h: 'TU', tulis: true, fn: buatIpqc_ },
    'qc.simpan': { f: 'qc', h: 'TU', tulis: true, fn: simpanQc_ },
    'ncr.list': { f: 'ncr', fn: function (ctx, p) { return daftarDok_('NCR', 'NCR_ID No_NCR Tanggal Sumber Ref_Tipe Ref_No Item_ID No_Batch Qty_Bermasalah Total_Nilai Kode_Defect Keputusan Status Inspector_ID', p); } },
    'ncr.get': { f: 'ncr', fn: function (ctx, p) { var o = bungkusDok_('NCR', p.id), w = o.h.WO_Rework_ID ? DB.get('Work_Order_H', o.h.WO_Rework_ID) : null; o.rework = w ? ambil_(w, 'WO_ID No_WO Status') : null; var c = o.h.CAPA_ID ? DB.get('CAPA', o.h.CAPA_ID) : null; o.capa = c ? ambil_(c, 'CAPA_ID No_CAPA Judul Status') : null; return o; } },
    'ncr.ajukanUlang': { f: 'ncr', h: 'TU', tulis: true, fn: function (ctx, p) { cekDraf_('NCR', p.id); if (KEPUTUSAN_NCR.indexOf(p.keputusan) < 0) throw tolak_('keputusan', 'Pilih keputusan.'); DB.ubah('NCR', p.id, { Keputusan: p.keputusan, Deskripsi_Masalah: String(p.deskripsi || DB.get('NCR', p.id).Deskripsi_Masalah).slice(0, 2000) }, ctx); return ajukan_(ctx, 'NCR', p.id); } }
  };
}
function buatTugasQc_(ctx, o) {
  var n = nomor_('QC'), i = DB.get('Item', o.Item_ID) || {}, r = DB.tambah('QC_Inspection', Object.assign({ QC_ID: n.id, No_QC: n.no.replace('QC/', o.Jenis + '/'), Tanggal: hariIni_(), Keputusan: '', Status: 'Menunggu', Dibuat_Pada: kini_() }, o));
  DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'QC'; }).forEach(function (u) { lonceng_(u.User_ID, 'Inspeksi ' + o.Jenis + ' baru', (i.Kode_Item || '') + ' · ' + angka_(o.Qty_Lot) + ' ' + (i.Satuan || ''), '#/qc/' + n.id, 'mutu'); }); return r;
}
function buatIpqc_(ctx, p) {
  var w = cariWo_(p.wo); if (w.Status !== 'Berjalan') throw galat_('KONFLIK', 'IPQC hanya untuk Work Order yang sedang berjalan.'); var q = num_(p.lot) || w.Qty_Selesai || w.Qty_Target; if (q > w.Qty_Target) throw tolak_('lot', 'Jumlah lot melebihi target Work Order.');
  var r = buatTugasQc_(ctx, { Jenis: 'IPQC', Ref_Tipe: 'WO', Ref_ID: w.WO_ID, Ref_D_ID: 'PROSES', Item_ID: w.Item_Produk_ID, Qty_Lot: q }); audit_(ctx, 'Tambah', 'IPQC', r.No_QC); return { id: r.QC_ID, no: r.No_QC };
}
function ambilQc_(ctx, p) {
  var o = bungkusDok_('QC', p.id), q = o.h; if (!o.d.length) o.standar = DB.cari('QC_Standar', function (s) { return s.Item_ID === q.Item_ID && (s.Jenis === q.Jenis || s.Jenis === 'Semua') && s.Status !== 'Nonaktif'; }).map(function (s) { return { Parameter: s.Parameter, Spesifikasi: s.Spesifikasi }; });
  var ref = q.Ref_Tipe === 'GRN' ? DB.get('GRN_H', q.Ref_ID) : DB.get('Work_Order_H', q.Ref_ID); o.ref = ref ? { id: q.Ref_ID, tipe: q.Ref_Tipe, no: ref.No_GRN || ref.No_WO, vendor: ref.Vendor_ID || '', so: ref.SO_ID || '' } : null; o.ncr = q.NCR_ID ? ambil_(DB.get('NCR', q.NCR_ID) || {}, 'NCR_ID No_NCR Status Keputusan') : null; return o;
}
function simpanQc_(ctx, p) {
  var q = DB.get('QC_Inspection', p.id); if (!q) throw galat_('TIDAK_ADA', 'Inspeksi tidak ditemukan.'); if (q.Status === 'Selesai') throw galat_('KONFLIK', 'Inspeksi ' + q.No_QC + ' sudah selesai.');
  var d = (p.d || []).filter(function (x) { return String(x.Parameter || '').trim(); }).map(function (x) { return { Parameter: String(x.Parameter).trim(), Spesifikasi: String(x.Spesifikasi || ''), Nilai_Ukur: String(x.Nilai_Ukur || ''), Hasil: x.Hasil === 'Gagal' ? 'Gagal' : x.Hasil === 'Lulus' ? 'Lulus' : '' }; });
  if (!d.length) throw galat_('VALIDATION', 'Isi minimal satu parameter pemeriksaan.'); if (d.some(function (x) { return !x.Hasil; })) throw galat_('VALIDATION', 'Tandai Lulus atau Gagal untuk setiap parameter.');
  var kep = p.keputusan, sampel = num_(p.sampel), buruk = 0; if (['Lulus'].concat(KEPUTUSAN_NCR).indexOf(kep) < 0) throw tolak_('keputusan', 'Pilih keputusan inspeksi.'); if (sampel <= 0 || sampel > q.Qty_Lot) throw tolak_('sampel', 'Jumlah sampel 1 sampai ' + angka_(q.Qty_Lot) + '.'); if (kep === 'Lulus' && d.some(function (x) { return x.Hasil === 'Gagal'; })) throw tolak_('keputusan', 'Ada parameter gagal. Pilih Rework, Reject, Retur, atau Konsesi.');
  if (kep === 'Retur Vendor' && q.Jenis !== 'IQC') throw tolak_('keputusan', 'Retur vendor hanya untuk inspeksi barang masuk.'); if (kep === 'Rework' && q.Jenis === 'IQC') throw tolak_('keputusan', 'Barang dari vendor tidak bisa di-rework. Pilih Retur, Reject, atau Konsesi.');
  var foto = lampiran_(p.foto); if (kep !== 'Lulus') {
    if (!p.defect) throw tolak_('defect', 'Kode defect wajib dipilih.'); if (!foto.length) throw tolak_('foto', 'Lampirkan minimal satu foto.'); if (String(p.deskripsi || '').trim().length < 5) throw tolak_('deskripsi', 'Jelaskan masalahnya.');
    buruk = num_(p.bermasalah) || q.Qty_Lot; if (buruk <= 0 || buruk > q.Qty_Lot) throw tolak_('bermasalah', 'Jumlah bermasalah 1 sampai ' + angka_(q.Qty_Lot) + '.');
  }
  d.forEach(function (x, i) { DB.tambah('QC_Detail', Object.assign({ Detail_ID: q.QC_ID + '-' + pad_(i + 1, 2), QC_ID: q.QC_ID }, x)); });
  DB.ubah('QC_Inspection', q.QC_ID, { Tanggal: hariIni_(), Jml_Sampel: sampel, Keputusan: kep, Qty_Bermasalah: buruk, Inspector_ID: ctx.u.User_ID, Status: 'Selesai', Catatan: p.catatan || '' }); audit_(ctx, 'Ubah', 'Inspeksi ' + q.Jenis, q.No_QC, null, { keputusan: kep, bermasalah: buruk });
  var ncr = null, proses = q.Ref_D_ID === 'PROSES';                 // IPQC proses tidak memindahkan stok
  if (q.Jenis === 'IQC') ncr = iqcSelesai_(ctx, q, kep, buruk, p, foto); else if (!proses) ncr = oqcSelesai_(ctx, q, kep, buruk, p, foto); else if (kep !== 'Lulus') ncr = buatNcr_(ctx, q, kep, buruk, '', '', p, foto);
  return { id: q.QC_ID, ncr: ncr ? ncr.No_NCR : '', ncrId: ncr ? ncr.NCR_ID : '' };
}
function iqcSelesai_(ctx, q, kep, buruk, p, foto) {
  var g = DB.get('GRN_D', q.Ref_D_ID), ncr = null, batch = q.No_Batch;
  if (kep === 'Lulus') { DB.ubah('Batch', batch, { Status_QC: 'Lulus' }); DB.ubah('GRN_D', g.Detail_ID, { Status_QC: 'Lulus' }); }
  else {
    if (buruk < q.Qty_Lot) { batch = pisahBatch_(ctx, q.No_Batch, buruk, 'Hold', q.No_QC); DB.ubah('Batch', q.No_Batch, { Status_QC: 'Lulus' }); } else DB.ubah('Batch', batch, { Status_QC: 'Hold' });
    DB.ubah('GRN_D', g.Detail_ID, { Status_QC: buruk < q.Qty_Lot ? 'Sebagian' : 'Ditahan', Qty_Tolak: buruk }); ncr = buatNcr_(ctx, q, kep, buruk, batch, '', p, foto);
    DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'SCM' && u.Role_ID !== 'OPERATOR'; }).forEach(function (u) { notif_('NCR_TERBIT', { user: u }, { nomor: ncr.No_NCR, item: pihak_('NCR', ncr), qty: angka_(buruk), keputusan: kep }, ncr.NCR_ID, '#/ncr/' + ncr.NCR_ID); });
  }
  segarkanGrn_(ctx, q.Ref_ID); return ncr;
}
function segarkanGrn_(ctx, id) { var d = detail_('GRN_D', 'GRN_ID', id), s = d.some(function (x) { return x.Status_QC === 'Menunggu'; }) ? 'Menunggu QC' : d.every(function (x) { return x.Status_QC === 'Ditahan' || x.Status_QC === 'Ditolak'; }) ? 'Ditolak' : 'Selesai'; if (DB.get('GRN_H', id).Status !== s) DB.ubah('GRN_H', id, { Status: s }, ctx); }
/* Inspeksi akhir WO: bagian baik masuk gudang, bagian bermasalah ditahan menunggu keputusan NCR */
function oqcSelesai_(ctx, q, kep, buruk, p, foto) {
  var w = DB.get('Work_Order_H', q.Ref_ID), it = DB.get('Item', q.Item_ID), gd = it.Lokasi_Gudang || gudangBawaan_(it.Kategori), baik = bulat_(q.Qty_Lot - buruk, 3), asal = w, biaya; while (asal.WO_Asal_ID && DB.get('Work_Order_H', asal.WO_Asal_ID)) asal = DB.get('Work_Order_H', asal.WO_Asal_ID);
  biaya = asal.Qty_Selesai ? (asal.Biaya_Material_Aktual + asal.Biaya_Tenaga_Aktual + asal.Biaya_Overhead_Aktual) / asal.Qty_Selesai : 0; if (w !== asal && w.Qty_Selesai) biaya += (w.Biaya_Tenaga_Aktual + w.Biaya_Overhead_Aktual) / w.Qty_Selesai;
  var masuk = function (qty, status) { var b = batchOtomatis_(); DB.tambah('Batch', { No_Batch: b, Item_ID: it.Item_ID, Asal_Tipe: 'WO', Asal_ID: w.WO_ID, Tgl_Masuk: hariIni_(), Harga_Satuan: bulat_(biaya), Status_QC: status }); mutasi_(ctx, { Jenis: 'Masuk', Item_ID: it.Item_ID, Gudang_ID: gd, No_Batch: b, Qty: qty, Ref_Tipe: 'WO', Ref_No: w.No_WO, Harga: bulat_(biaya) }); return b; };
  var bBaik = baik > 0 ? masuk(baik, 'Lulus') : '', ncr = null, bBuruk = buruk > 0 ? masuk(buruk, 'Hold') : ''; DB.ubah('QC_Inspection', q.QC_ID, { No_Batch: bBaik || bBuruk });
  if (buruk > 0) ncr = buatNcr_(ctx, q, kep, buruk, bBuruk, gd, p, foto);
  tutupWip_(ctx, w); DB.ubah('Work_Order_H', w.WO_ID, { Status: 'Selesai' }, ctx); if (w.MPS_ID && !w.WO_Induk_ID && w.Jenis !== 'Rework' && DB.get('MPS', w.MPS_ID)) DB.ubah('MPS', w.MPS_ID, { Status: 'Selesai' }, ctx); if (w.SO_ID) segarkanSo_(ctx, w.SO_ID);
  if (baik > 0 && w.SO_ID && it.Kategori === 'FG') { var so = DB.get('Sales_Order_H', w.SO_ID) || {}; DB.cari('Users', function (u) { return u.Status === 'Aktif' && (u.Departemen === 'SCM' && u.Role_ID !== 'OPERATOR' || u.User_ID === so.Sales_PIC); }).forEach(function (u) { lonceng_(u.User_ID, 'Barang siap dikirim', so.No_SO + ' · ' + it.Kode_Item + ' · ' + angka_(baik) + ' ' + it.Satuan, '#/do/baru?so=' + w.SO_ID, 'kirim'); }); }
  return ncr;
}
function buatNcr_(ctx, q, kep, qty, batch, gudang, p, foto) {
  var n = nomor_('NCR'), it = DB.get('Item', q.Item_ID), ref = q.Ref_Tipe === 'GRN' ? DB.get('GRN_H', q.Ref_ID).No_GRN : DB.get('Work_Order_H', q.Ref_ID).No_WO, harga = batch ? num_(DB.get('Batch', batch).Harga_Satuan) : num_(it.Harga_Standar);
  var r = DB.tambah('NCR', { NCR_ID: n.id, No_NCR: n.no, Tanggal: hariIni_(), Sumber: q.Jenis, Ref_Tipe: q.Ref_Tipe, Ref_ID: q.Ref_ID, Ref_No: ref, Item_ID: q.Item_ID, No_Batch: batch, Gudang_ID: gudang, Qty_Bermasalah: qty, Total_Nilai: bulat_(qty * harga, 0), Kode_Defect: p.defect, Deskripsi_Masalah: String(p.deskripsi).slice(0, 2000), Foto_URL: foto, Keputusan: kep, QC_ID: q.QC_ID, Departemen: 'QC', Status: 'Draft', Inspector_ID: ctx.u.User_ID }, ctx);
  DB.ubah('QC_Inspection', q.QC_ID, { NCR_ID: n.id }); audit_(ctx, 'Tambah', 'NCR', n.no, null, { keputusan: kep, qty: qty }); ajukan_(ctx, 'NCR', n.id); return r;
}
/* NCR disetujui → jalankan keputusannya */
function ncrDisetujui_(ctx, r) {
  var b = r.No_Batch, patch = { Status: 'Selesai', Approver_ID: ctx.u.User_ID, Tgl_Selesai: hariIni_() }, keluar = function (jenis, akun) { DB.cari('Stok_Saldo', function (s) { return s.No_Batch === b && s.Qty > 0; }).map(function (s) { return { g: s.Gudang_ID, q: s.Qty }; }).forEach(function (s) { mutasi_(ctx, { Jenis: jenis, Item_ID: r.Item_ID, Gudang_ID: s.g, No_Batch: b, Qty: -s.q, Ref_Tipe: 'NCR', Ref_No: r.No_NCR, Akun: akun }); }); };
  var gd = r.Ref_Tipe === 'GRN' ? DB.satu('GRN_D', function (d) { return d.QC_ID === r.QC_ID; }) : null;
  if (r.Keputusan === 'Terima dengan Konsesi') { if (b) DB.ubah('Batch', b, { Status_QC: 'Konsesi' }); if (gd) DB.ubah('GRN_D', gd.Detail_ID, { Status_QC: 'Konsesi', Qty_Tolak: 0 }); }
  else if (r.Keputusan === 'Reject') { if (b) { keluar('Reject', r.Ref_Tipe === 'GRN' ? '2-1120' : '5-1210'); DB.ubah('Batch', b, { Status_QC: 'Ditolak' }); } if (gd) DB.ubah('GRN_D', gd.Detail_ID, { Status_QC: gd.Qty_Tolak < gd.Qty ? 'Sebagian' : 'Ditolak' }); }
  else if (r.Keputusan === 'Retur Vendor') { keluar('Keluar', '2-1120'); DB.ubah('Batch', b, { Status_QC: 'Diretur' }); if (gd) { DB.ubah('GRN_D', gd.Detail_ID, { Status_QC: gd.Qty_Tolak < gd.Qty ? 'Sebagian' : 'Ditolak' }); var d = DB.get('PO_D', gd.PO_D_ID); DB.ubah('PO_D', d.Detail_ID, { Qty_Terima: Math.max(0, bulat_(d.Qty_Terima - r.Qty_Bermasalah, 3)) }); segarkanPo_(ctx, d.PO_ID); } }
  else if (r.Keputusan === 'Rework') {
    var w = DB.get('Work_Order_H', r.Ref_ID), nilaiRw = 0; if (b) { nilaiRw = jumlah_(DB.cari('Stok_Saldo', function (s) { return s.No_Batch === b && s.Qty > 0; }), 'Qty') * num_((DB.get('Batch', b) || {}).Harga_Satuan); keluar('Keluar', '1-1350'); DB.ubah('Batch', b, { Status_QC: 'Rework' }); }
    var x = buatWo_(ctx, { Jenis: 'Rework', WO_Asal_ID: w.WO_ID, NCR_ID: r.NCR_ID, Item_Produk_ID: r.Item_ID, Mesin_ID: w.Mesin_ID, Qty_Target: r.Qty_Bermasalah, SO_ID: w.SO_ID, Project_ID: w.Project_ID, Tgl_Mulai_Rencana: hariIni_() + ' 07:00', Tgl_Selesai_Rencana: tglTambah_(hariIni_(), 2) + ' 17:00', Prioritas: 'Tinggi', Catatan: 'Rework dari ' + w.No_WO + ' (' + r.No_NCR + ')' }, []); DB.ubah('Work_Order_H', x.WO_ID, { Status: 'Dijadwalkan', Nilai_WIP: bulat_(nilaiRw) }, ctx); patch.WO_Rework_ID = x.WO_ID;
    DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'PROD'; }).forEach(function (u) { lonceng_(u.User_ID, 'Perintah rework ' + x.No_WO, r.No_NCR + ' · ' + angka_(r.Qty_Bermasalah), '#/wo/' + x.WO_ID, 'mutu'); });
  }
  DB.ubah('NCR', r.NCR_ID, patch, ctx); if (gd) segarkanGrn_(ctx, gd.GRN_ID);
}

/* ===== Notifikasi.gs ===== */
/* ============================================================================
 * Notifikasi.gs — lonceng dalam aplikasi, antrean WhatsApp (Fonnte) & email,
 * broadcast ber-batch, dan CRM kontak. Pengiriman selalu lewat antrean:
 * pengguna tidak pernah menunggu WhatsApp atau email terkirim.
 * ========================================================================== */
/* Kejadian: [label, wa, email, subjek, pesan] — bisa diubah lewat Pengaturan → Notifikasi */
var KEJADIAN = {
  APPROVAL_MINTA: ['Permintaan persetujuan', true, true, 'Perlu persetujuan: {dokumen} {nomor}', 'Halo {nama},\n{dokumen} *{nomor}* ({pihak}) senilai {nilai} dari {pengaju} menunggu persetujuan Anda (langkah {langkah}).\n{link}'],
  APPROVAL_HASIL: ['Hasil persetujuan', false, true, '{dokumen} {nomor} {hasil}', 'Halo {nama},\n{dokumen} *{nomor}* telah *{hasil}* oleh {oleh}.\nCatatan: {catatan}\n{link}'],
  STOK_MINIMUM: ['Stok mencapai titik pesan ulang', true, true, 'Stok menipis: {daftar}', 'Halo {nama},\nStok berikut mencapai titik pesan ulang: {daftar}.\nDraf PR {nomor} sudah dibuat.\n{link}'],
  COST_OVERRUN: ['Biaya proyek mendekati atau melewati budget', true, true, 'Biaya {project} sudah {persen} dari budget', 'Halo {nama},\nBiaya aktual {project}: {aktual} dari budget {budget} ({persen}).\n{link}'],
  NCR_TERBIT: ['NCR barang masuk terbit', true, true, 'NCR {nomor}: {item}', 'Halo {nama},\nQC menahan {qty} {item}. Usulan keputusan: {keputusan}.\n{link}'],
  JATUH_TEMPO: ['Pengingat jatuh tempo AP/AR (internal)', false, true, 'Jatuh tempo: {jumlah} tagihan', 'Halo {nama},\n{daftar}\n{link}'],
  PO_DISETUJUI: ['PO disetujui (ke vendor)', false, false, 'Purchase Order {nomor}', 'Yth. {nama},\nPurchase Order *{nomor}* senilai {nilai} telah kami terbitkan. Mohon dikirim sebelum {tanggal}.\nCek keaslian: {link}\n— {perusahaan}'],
  BARANG_DIKIRIM: ['Barang dikirim (ke customer)', false, false, 'Pesanan {so} dikirim', 'Yth. {nama},\nPesanan {so} sudah kami kirim dengan Surat Jalan *{nomor}*.\nCek keaslian: {link}\n— {perusahaan}'],
  INVOICE_TERBIT: ['Invoice terbit (ke customer)', false, false, 'Invoice {nomor}', 'Yth. {nama},\nInvoice *{nomor}* sebesar {nilai} telah terbit, jatuh tempo {tempo}.\nCek keaslian: {link}\n— {perusahaan}'],
  TAGIHAN_CUSTOMER: ['Pengingat jatuh tempo (ke customer)', false, false, 'Pengingat invoice {nomor}', 'Yth. {nama},\nInvoice *{nomor}* sebesar {nilai} jatuh tempo pada {tempo}. Abaikan pesan ini bila sudah dibayar.\n— {perusahaan}'],
  SLIP_GAJI: ['Slip gaji tersedia (ke karyawan)', false, true, 'Slip gaji {bulan}', 'Halo {nama},\nSlip gaji {bulan} sudah tersedia. Buka QIS ONE, menu Kehadiran Saya, lalu Slip Gaji.\n{link}'],
  KERUSAKAN: ['Laporan kerusakan masuk', true, true, 'Kerusakan: {judul}', 'Halo {nama},\n{pelapor} melaporkan *{judul}* di {lokasi} (prioritas {prioritas}). Nomor {nomor}.\n{link}'],
  PENGINGAT: ['Pengingat kontrak, izin, kalibrasi, dan perawatan', false, true, '{jumlah} hal perlu perhatian', 'Halo {nama},\n{daftar}\n{link}']
};
function aksiNotifikasi_() {
  return {
    'notif.cek': { cache: false, fn: function (ctx) { CacheService.getScriptCache().put('on_' + ctx.u.User_ID, kini_(), 240); var b = badge_(ctx); b.v = versi_('data'); return b; } },
    'notif.list': { cache: false, fn: function (ctx) { return DB.cari('Notif_InApp', function (n) { return n.User_ID === ctx.u.User_ID; }).slice(-60).reverse().map(function (n) { return ambil_(n, 'Notif_ID Judul Isi Tautan Jenis Dibaca Dibuat_Pada'); }); } },
    'notif.baca': { tulis: true, fn: function (ctx, p) { var n = 0; DB.cari('Notif_InApp', function (x) { return x.User_ID === ctx.u.User_ID && !x.Dibaca && (p.semua || x.Notif_ID === p.id); }).forEach(function (x) { DB.ubah('Notif_InApp', x.Notif_ID, { Dibaca: true }); n++; }); return n; } },
    'notif.kuras': { tulis: true, luar: true, fn: function () { var c = CacheService.getScriptCache(); if (c.get('kuras')) return 0; c.put('kuras', '1', 20); return prosesAntrean_(); } },
    'notif.setelan': { f: 'pengaturan', cache: false, fn: setelanNotif_ },
    'notif.simpanSetelan': { f: 'pengaturan', h: 'U', tulis: true, fn: simpanSetelanNotif_ },
    'notif.antrean': { f: 'pengaturan', cache: false, fn: function () { return ringkas_(DB.all('Notif_Queue').slice(-300).reverse(), 'Antrian_ID Kanal Tujuan Nama_Penerima Subjek Event Status Percobaan Respon Dibuat_Pada Dikirim_Pada'); } },
    'notif.ulangi': { f: 'pengaturan', h: 'U', tulis: true, fn: function (ctx, p) { DB.ubah('Notif_Queue', p.id, { Status: 'Antri', Percobaan: 0 }); setProp_('ANTRIAN_ADA', '1'); _NQ++; return true; } },
    'notif.tes': { f: 'pengaturan', h: 'U', tulis: true, luar: true, fn: tesNotif_ },
    'rahasia.simpan': { f: 'pengaturan', h: 'U', tulis: true, fn: simpanRahasia_ },
    'crm.list': { f: 'crm', cache: false, fn: function () { return ringkas_(DB.all('CRM_Kontak'), 'Kontak_ID Nama Perusahaan Email No_WA Segmen Sumber Tag Status_WA Opt_Out Catatan Jumlah_Pesan Terakhir_Dihubungi Diubah_Pada'); } },
    'crm.get': { f: 'crm', cache: false, fn: function (ctx, p) { return { h: DB.get('CRM_Kontak', p.id), riwayat: DB.cari('CRM_Interaksi', function (i) { return i.Kontak_ID === p.id; }).slice(-50).reverse() }; } },
    'crm.sinkron': { f: 'crm', h: 'TU', tulis: true, fn: sinkronCrm_ },
    'crm.simpan': { f: 'crm', h: 'TU', tulis: true, fn: simpanKontak_ },
    'crm.interaksi': { f: 'crm', h: 'TU', tulis: true, fn: function (ctx, p) { wajib_(p, { id: 'Kontak', Kanal: 'Kanal', Ringkasan: 'Ringkasan' }); DB.tambah('CRM_Interaksi', { Interaksi_ID: idBaru_('INT'), Kontak_ID: p.id, Kanal: p.Kanal, Arah: p.Arah || 'Keluar', Ringkasan: String(p.Ringkasan).slice(0, 1000), Oleh: ctx.u.User_ID, Tanggal: kini_() }); DB.ubah('CRM_Kontak', p.id, { Terakhir_Dihubungi: kini_() }); return true; } },
    'crm.cekWa': { f: 'crm', h: 'TU', tulis: true, luar: true, fn: cekNomorWa_ },
    'blast.list': { f: 'blast', cache: false, fn: function () { return ringkas_(DB.all('Blast_WA').slice().reverse(), 'Blast_ID Judul Pesan Sasaran Total Terkirim Gagal Ukuran_Batch Jeda_Detik Status Dibuat_Oleh Tanggal'); } },
    'blast.buat': { f: 'blast', h: 'T', tulis: true, fn: buatBlast_ },
    'blast.henti': { f: 'blast', h: 'TU', tulis: true, fn: function (ctx, p) { DB.cari('Notif_Queue', function (a) { return a.Blast_ID === p.id && a.Status === 'Antri'; }).forEach(function (a) { DB.ubah('Notif_Queue', a.Antrian_ID, { Status: 'Batal' }); }); DB.ubah('Blast_WA', p.id, { Status: 'Dihentikan', Selesai_Pada: kini_() }); audit_(ctx, 'Ubah', 'Broadcast dihentikan', p.id); return true; } }
  };
}
/* ---------- Nomor telepon: 08… saat disimpan, 62… saat dikirim ---------- */
function hp08_(v) { var n = String(v || '').replace(/[^\d]/g, ''); if (n.indexOf('62') === 0) n = '0' + n.slice(2); else if (n.charAt(0) === '8') n = '0' + n; return n; }
function hp62_(v) { var n = hp08_(v); return n ? '62' + n.slice(1) : ''; }
function hpSah_(v) { return /^08\d{7,12}$/.test(hp08_(v)); }
function emailSah_(v) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(v || '').trim()); }
function kejadian_(k) { var d = KEJADIAN[k], m = {}; try { m = JSON.parse(konfig_('NOTIF_MATRIKS', '{}'))[k] || {}; } catch (e) { } return { label: d[0], wa: m.wa === undefined ? d[1] : m.wa, email: m.email === undefined ? d[2] : m.email, subjek: m.subjek || d[3], pesan: m.pesan || d[4] }; }
function isiTemplat_(t, v) { return String(t).replace(/\{(\w+)\}/g, function (m, k) { return v[k] === undefined ? '' : v[k]; }).replace(/\n{3,}/g, '\n\n').trim(); }
function lonceng_(uid, judul, isi, tautan, jenis) { DB.tambah('Notif_InApp', { Notif_ID: 'NTF-' + Date.now().toString(36) + acak_(4), User_ID: uid, Judul: judul, Isi: isi || '', Tautan: tautan || '', Jenis: jenis || 'info', Dibaca: false, Dibuat_Pada: kini_() }); }
function notif_(event, ke, vars, ref, tautan) {
  try {
    var k = kejadian_(event), u = ke.user, nama = u ? u.Nama_Lengkap : ke.nama, app = String(konfig_('APP_URL')).replace(/[#?].*$/, '').replace(/\/+$/, ''), v = Object.assign({ perusahaan: konfig_('NAMA_PERUSAHAAN'), nama: nama, link: '' }, vars); if (tautan && app) v.link = app + '/' + tautan;
    if (u) lonceng_(u.User_ID, isiTemplat_(k.subjek, v), isiTemplat_(k.pesan, Object.assign({}, v, { link: '' })).replace(/\*/g, '').split('\n').slice(1).join(' ').slice(0, 240), tautan, { APPROVAL_MINTA: 'approval', APPROVAL_HASIL: 'approval', STOK_MINIMUM: 'peringatan', COST_OVERRUN: 'bahaya', NCR_TERBIT: 'mutu', JATUH_TEMPO: 'uang', SLIP_GAJI: 'uang', KERUSAKAN: 'peringatan', PENGINGAT: 'peringatan' }[event]);
    if (k.wa && konfig_('NOTIF_WA_AKTIF') === 'YA' && hpSah_(u ? u.Telepon : ke.hp)) antre_('WA', hp62_(u ? u.Telepon : ke.hp), nama, '', isiTemplat_(k.pesan, v), event, ref);
    if (k.email && konfig_('NOTIF_EMAIL_AKTIF') === 'YA' && emailSah_(u ? u.Email : ke.email)) antre_('EMAIL', u ? u.Email : ke.email, nama, isiTemplat_(k.subjek, v), isiTemplat_(k.pesan, v), event, ref);
  } catch (e) { catatError_('Peringatan', 'Notifikasi ' + event, e.message, ''); }
}
function antre_(kanal, tujuan, nama, subjek, pesan, event, ref, blast) {
  DB.tambah('Notif_Queue', { Antrian_ID: 'ANT-' + pad_(urut_('ANT'), 6), Kanal: kanal, Tujuan: String(tujuan).trim(), Nama_Penerima: nama || '', Subjek: subjek, Pesan: pesan, Event: event, Ref_ID: ref || '', Blast_ID: blast || '', Status: 'Antri', Percobaan: 0, Dibuat_Pada: kini_() }); _NQ++; if (prop_('ANTRIAN_ADA') !== '1') setProp_('ANTRIAN_ADA', '1');
}
/* Ambil sebagian antrean (di dalam kunci) → kirim (di luar kunci) → catat hasil (di dalam kunci) */
function prosesAntrean_() {
  if (prop_('ANTRIAN_ADA') !== '1') return 0;
  var ambil = kunci_(function () {
    var basi = Utilities.formatDate(new Date(Date.now() - 600000), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'), batasBlast = {}, out = [];
    DB.cari('Notif_Queue', function (a) { return a.Status === 'Antri' || a.Status === 'Diproses' && a.Dikirim_Pada < basi; }).some(function (a) { if (a.Blast_ID) { var b = DB.get('Blast_WA', a.Blast_ID) || {}, n = batasBlast[a.Blast_ID] = (batasBlast[a.Blast_ID] || 0) + 1; if (n > (b.Ukuran_Batch || 10)) return false; } out.push(Object.assign({ jeda: a.Blast_ID ? (DB.get('Blast_WA', a.Blast_ID) || {}).Jeda_Detik : '' }, a)); DB.ubah('Notif_Queue', a.Antrian_ID, { Status: 'Diproses', Dikirim_Pada: kini_() }); return out.length >= 40; });
    if (!out.length) setProp_('ANTRIAN_ADA', '0'); return out;
  }); if (!ambil.length) return 0;
  var hasil = {}, wa = ambil.filter(function (a) { return a.Kanal === 'WA'; }), em = ambil.filter(function (a) { return a.Kanal === 'EMAIL'; }), perusahaan = konfig_('NAMA_PERUSAHAAN');
  if (wa.length) kirimFonnte_(wa, hasil);
  var g = kelompok_(em, 'Tujuan'); Object.keys(g).forEach(function (t) {                       // beberapa email ke orang yang sama digabung menjadi satu
    var r = g[t], s = r.length === 1 ? r[0].Subjek : r.length + ' pemberitahuan ' + APP_NAMA, isi = r.map(function (x) { return x.Pesan; }).join('\n\n———\n\n'), ok = '', gagal = '';
    try { if (MailApp.getRemainingDailyQuota() < 1) throw new Error('Kuota email harian habis'); MailApp.sendEmail({ to: t, subject: s, body: isi.replace(/\*/g, ''), htmlBody: badanEmail_(perusahaan, isi), name: perusahaan + ' · ' + APP_NAMA }); ok = 'Terkirim'; } catch (e) { gagal = e.message; } r.forEach(function (x) { hasil[x.Antrian_ID] = { ok: !!ok, r: gagal || ok }; });
  });
  kunci_(function () {
    var bl = {}; ambil.forEach(function (a) { var h = hasil[a.Antrian_ID] || { ok: false, r: 'Tidak diproses' }, n = a.Percobaan + 1; DB.ubah('Notif_Queue', a.Antrian_ID, { Status: h.ok ? 'Terkirim' : n >= 3 ? 'Gagal' : 'Antri', Percobaan: n, Respon: String(h.r).slice(0, 300), Dikirim_Pada: kini_() }); if (a.Blast_ID) { var b = bl[a.Blast_ID] = bl[a.Blast_ID] || { ok: 0, no: 0 }; if (h.ok) b.ok++; else if (n >= 3) b.no++; } });
    Object.keys(bl).forEach(function (id) { var b = DB.get('Blast_WA', id); if (!b) return; var t = b.Terkirim + bl[id].ok, f = b.Gagal + bl[id].no; DB.ubah('Blast_WA', id, { Terkirim: t, Gagal: f, Status: b.Status === 'Dihentikan' ? b.Status : t + f >= b.Total ? 'Selesai' : 'Berjalan', Selesai_Pada: t + f >= b.Total ? kini_() : '' }); });
    if (!DB.satu('Notif_Queue', function (a) { return a.Status === 'Antri' || a.Status === 'Diproses'; })) setProp_('ANTRIAN_ADA', '0');
  }); return ambil.length;
}
function badanEmail_(pt, isi) { var e = String(isi).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\*([^*\n]+)\*/g, '<b>$1</b>').replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" style="color:#0284C7">Buka di aplikasi</a>').replace(/\n/g, '<br>'); return '<div style="font-family:Arial,sans-serif;max-width:560px;margin:auto;border:1px solid #E2E8F0;border-radius:12px;overflow:hidden"><div style="background:#1E3A5F;color:#fff;padding:16px 24px;font-weight:bold">' + APP_NAMA + '</div><div style="padding:24px;color:#1A2332;font-size:14px;line-height:1.6">' + e + '</div><div style="padding:12px 24px;background:#F4F6F8;color:#64748B;font-size:12px">' + String(pt).replace(/</g, '&lt;') + '</div></div>'; }
function fonnte_(jalur, isi) { var tk = prop_('FONNTE_TOKEN'); if (!tk) throw new Error('Token Fonnte belum diisi di Pengaturan → Notifikasi'); var r = UrlFetchApp.fetch('https://api.fonnte.com/' + jalur, { method: 'post', headers: { Authorization: tk }, payload: isi, muteHttpExceptions: true }); try { return JSON.parse(r.getContentText()); } catch (e) { return { status: false, reason: 'HTTP ' + r.getResponseCode() }; } }
function kirimFonnte_(rows, hasil) {
  try { var r = fonnte_('send', { countryCode: '62', data: JSON.stringify(rows.map(function (a) { return { target: a.Tujuan, message: a.Pesan, delay: a.jeda || '2' }; })) }), ok = r.status === true; rows.forEach(function (a) { hasil[a.Antrian_ID] = { ok: ok, r: ok ? 'Terkirim ke Fonnte' : r.reason || 'Ditolak Fonnte' }; }); }
  catch (e) { rows.forEach(function (a) { hasil[a.Antrian_ID] = { ok: false, r: e.message }; }); }
}
function tesNotif_(ctx, p) {
  if (p.kanal === 'WA') { if (!hpSah_(p.tujuan)) throw tolak_('tujuan', 'Nomor WhatsApp tidak valid.'); var r = fonnteAman_('send', { target: hp62_(p.tujuan), countryCode: '62', message: 'Tes ' + APP_NAMA + ': WhatsApp tersambung.' }); if (!r.status) throw galat_('LUAR', 'Fonnte menolak: ' + (r.reason || 'periksa token dan perangkat')); return 'Pesan WhatsApp dikirim.'; }
  if (!emailSah_(p.tujuan)) throw tolak_('tujuan', 'Email tidak valid.'); try { MailApp.sendEmail({ to: p.tujuan, subject: 'Tes ' + APP_NAMA, body: 'Email dari ' + APP_NAMA + ' berhasil tersambung.' }); } catch (e) { throw galat_('LUAR', e.message); } return 'Email dikirim.';
}
function fonnteAman_(j, i) { try { return fonnte_(j, i); } catch (e) { throw galat_('LUAR', e.message); } }
function setelanNotif_() { return { wa: konfig_('NOTIF_WA_AKTIF') === 'YA', email: konfig_('NOTIF_EMAIL_AKTIF') === 'YA', token: samarkan_(prop_('FONNTE_TOKEN')), kejadian: Object.keys(KEJADIAN).map(function (k) { return Object.assign({ kode: k }, kejadian_(k)); }) }; }
function simpanSetelanNotif_(ctx, p) { var m = {}; (p.kejadian || []).forEach(function (k) { if (KEJADIAN[k.kode]) m[k.kode] = { wa: !!k.wa, email: !!k.email, subjek: String(k.subjek || '').slice(0, 200), pesan: String(k.pesan || '').slice(0, 1500) }; }); setKonfig_(ctx, 'NOTIF_MATRIKS', JSON.stringify(m)); setKonfig_(ctx, 'NOTIF_WA_AKTIF', p.wa ? 'YA' : 'TIDAK'); setKonfig_(ctx, 'NOTIF_EMAIL_AKTIF', p.email ? 'YA' : 'TIDAK'); audit_(ctx, 'Ubah', 'Setelan notifikasi', '', null, { wa: !!p.wa, email: !!p.email }); return true; }
var RAHASIA_BOLEH = ['FONNTE_TOKEN'];                                 // hanya kunci ini yang bisa diisi dari dashboard
function simpanRahasia_(ctx, p) { if (RAHASIA_BOLEH.indexOf(p.kunci) < 0) throw galat_('FORBIDDEN', 'Kunci ini tidak bisa diubah dari dashboard.'); var v = String(p.nilai || '').trim(); if (!v) throw tolak_('nilai', 'Token kosong. Tidak ada yang diubah.'); if (v === '__HAPUS__') hapusProp_(p.kunci); else setProp_(p.kunci, v); audit_(ctx, 'Ubah', 'Rahasia', p.kunci); return samarkan_(v === '__HAPUS__' ? '' : v); }

/* ---------- CRM kontak ---------- */
function sinkronCrm_(ctx) {
  var ada = {}, n = { tambah: 0, ubah: 0 }; DB.all('CRM_Kontak').forEach(function (k) { if (k.Ref_ID) ada[k.Ref_ID] = k; });
  var tb = function (ref, sumber, nama, pt, email, hp, aktif) { hp = hpSah_(hp) ? hp08_(hp) : ''; email = emailSah_(email) ? String(email).toLowerCase().trim() : ''; if (!hp && !email) return; var k = ada[ref], isi = { Nama: nama || pt, Perusahaan: pt, Email: email, No_WA: hp }; if (!k) { if (!aktif) return; DB.tambah('CRM_Kontak', Object.assign({ Kontak_ID: idBaru_('KTK'), Segmen: sumber, Sumber: sumber, Ref_ID: ref, Opt_Out: false }, isi), ctx); n.tambah++; } else if (['Nama', 'Perusahaan', 'Email', 'No_WA'].some(function (f) { return k[f] !== isi[f]; })) { if (k.No_WA !== hp) isi.Status_WA = ''; DB.ubah('CRM_Kontak', k.Kontak_ID, isi, ctx); n.ubah++; } };
  DB.all('Customer').forEach(function (r) { tb(r.Customer_ID, 'Customer', r.PIC, r.Nama_Customer, r.Email, r.Telepon, r.Status === 'Aktif'); }); DB.all('Vendor').forEach(function (r) { tb(r.Vendor_ID, 'Vendor', r.PIC, r.Nama_Vendor, r.Email, r.Telepon, r.Status === 'Aktif'); });
  DB.all('Employee').forEach(function (r) { tb(r.Employee_ID, 'Karyawan', r.Nama, '', r.Email, r.Telepon, r.Status === 'Aktif'); }); DB.all('Leads').forEach(function (r) { tb(r.Lead_ID, 'Lead', r.Kontak, r.Perusahaan, r.Email, r.Telepon, r.Tahap !== 'Kalah'); }); audit_(ctx, 'Ubah', 'Sinkron CRM', '', null, n); return n;
}
function simpanKontak_(ctx, p) {
  var r = ambil_(p, 'Nama Perusahaan Email No_WA Segmen Tag Opt_Out Catatan'); wajib_(r, { Nama: 'Nama' }); if (r.No_WA && !hpSah_(r.No_WA)) throw tolak_('No_WA', 'Nomor WhatsApp tidak valid.'); if (r.Email && !emailSah_(r.Email)) throw tolak_('Email', 'Format email tidak benar.'); r.No_WA = hp08_(r.No_WA); r.Opt_Out = r.Opt_Out === true || r.Opt_Out === 'YA'; r.Segmen = r.Segmen || 'Lainnya';
  if (p.Kontak_ID) { var l = DB.get('CRM_Kontak', p.Kontak_ID); cekVersi_(l, p.ver); if (l.No_WA !== r.No_WA) r.Status_WA = ''; DB.ubah('CRM_Kontak', p.Kontak_ID, r, ctx); return { id: p.Kontak_ID }; } if (r.No_WA && DB.satu('CRM_Kontak', function (k) { return k.No_WA === r.No_WA; })) throw tolak_('No_WA', 'Nomor ini sudah ada di kontak.'); var id = idBaru_('KTK'); DB.tambah('CRM_Kontak', Object.assign({ Kontak_ID: id, Sumber: 'Manual' }, r), ctx); return { id: id };
}
function cekNomorWa_(ctx) {
  var k = DB.cari('CRM_Kontak', function (x) { return x.No_WA && !x.Status_WA; }).slice(0, 50); if (!k.length) return { dicek: 0, sisa: 0 }; var r = fonnteAman_('validate', { target: k.map(function (x) { return hp62_(x.No_WA); }).join(','), countryCode: '62' }); if (!r.status) throw galat_('LUAR', 'Fonnte menolak: ' + (r.reason || 'periksa token'));
  var ok = {}; (r.registered || []).forEach(function (n) { ok[hp62_(n)] = 1; }); return kunci_(function () { k.forEach(function (x) { DB.ubah('CRM_Kontak', x.Kontak_ID, { Status_WA: ok[hp62_(x.No_WA)] ? 'Terdaftar' : 'Tidak Terdaftar', Cek_WA_Pada: kini_() }); }); return { dicek: k.length, sisa: DB.cari('CRM_Kontak', function (x) { return x.No_WA && !x.Status_WA; }).length }; });
}
function buatBlast_(ctx, p) {
  wajib_(p, { Judul: 'Judul', Pesan: 'Pesan' }); if (konfig_('NOTIF_WA_AKTIF') !== 'YA') throw galat_('KONFLIK', 'WhatsApp belum diaktifkan di Pengaturan → Notifikasi.'); var seg = p.segmen || [], tag = String(p.tag || '').toLowerCase().trim(), sudah = {};
  var ke = DB.cari('CRM_Kontak', function (k) { if (k.Opt_Out || !hpSah_(k.No_WA) || k.Status_WA === 'Tidak Terdaftar' || sudah[k.No_WA]) return false; if (seg.length && seg.indexOf(k.Segmen) < 0) return false; if (tag && String(k.Tag).toLowerCase().split(/\s*,\s*/).indexOf(tag) < 0) return false; sudah[k.No_WA] = 1; return true; }); if (!ke.length) throw galat_('VALIDATION', 'Tidak ada kontak yang cocok. Kontak yang menolak pesan (opt-out) selalu dilewati.'); if (p.hitung) return { total: ke.length };
  var id = idBaru_('BLW'), ub = [10, 20, 50].indexOf(num_(p.Ukuran_Batch)) > -1 ? num_(p.Ukuran_Batch) : 10; DB.tambah('Blast_WA', { Blast_ID: id, Judul: p.Judul, Pesan: p.Pesan, Sasaran: (seg.join(', ') || 'Semua segmen') + (tag ? ' · tag ' + tag : ''), Total: ke.length, Ukuran_Batch: ub, Jeda_Detik: '3-8', Status: 'Berjalan', Dibuat_Oleh: ctx.u.User_ID, Tanggal: kini_() });
  ke.forEach(function (k) { antre_('WA', hp62_(k.No_WA), k.Nama, '', isiTemplat_(p.Pesan, { nama: k.Nama, perusahaan: k.Perusahaan }), 'BLAST', k.Kontak_ID, id); DB.ubah('CRM_Kontak', k.Kontak_ID, { Jumlah_Pesan: k.Jumlah_Pesan + 1, Terakhir_Dihubungi: kini_() }); DB.tambah('CRM_Interaksi', { Interaksi_ID: idBaru_('INT'), Kontak_ID: k.Kontak_ID, Kanal: 'WhatsApp', Arah: 'Keluar', Ringkasan: 'Broadcast: ' + p.Judul, Ref_ID: id, Oleh: ctx.u.User_ID, Tanggal: kini_() }); }); audit_(ctx, 'Tambah', 'Broadcast WA', id, null, { judul: p.Judul, total: ke.length }); return { id: id, total: ke.length };
}

/* ===== Pasokan.gs ===== */
/* ============================================================================
 * Pasokan.gs — PR, PO, GRN, Stok (ledger per batch), Traceability, Surat Jalan
 * Sumber kebenaran stok = Stok_Mutasi (hanya ditambah). Stok_Saldo = ringkasannya,
 * diperbarui di kunci yang sama dan dicocokkan ulang setiap malam (rekonsiliasiStok_).
 * ========================================================================== */
function aksiPasokan_() {
  return {
    'pr.list': { f: 'pr', fn: function (ctx, p) { return daftarDok_('PR_H', 'PR_ID No_PR Tanggal Departemen Cost_Center_ID Project_ID Sumber Tgl_Butuh Total_Nilai Status', p, saringPr_(ctx)); } },
    'pr.get': { f: 'pr', fn: function (ctx, p) { var h = DB.get('PR_H', p.id); if (h && !saringPr_(ctx)(h)) throw galat_('FORBIDDEN', 'PR ini milik departemen lain.'); return bungkusDok_('PR', p.id, { po: DB.cari('PO_H', function (x) { return x.PR_ID === p.id; }).map(function (x) { return ambil_(x, 'PO_ID No_PO Vendor_ID Total_Nilai Status'); }), budget: h && h.Cost_Center_ID ? sisaBudget_(h.Cost_Center_ID) : null }); } },
    'pr.simpan': { f: 'pr', h: 'TU', tulis: true, fn: simpanPr_ },
    'pr.ajukan': { f: 'pr', h: 'TU', tulis: true, fn: ajukanPr_ },
    'pr.batal': { f: 'pr', h: 'UH', tulis: true, fn: function (ctx, p) { if (!saringPr_(ctx)(DB.get('PR_H', p.id) || {})) throw galat_('FORBIDDEN', 'PR ini milik departemen lain.'); batalkan_(ctx, 'PR', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Disetujui']); return true; } },
    'po.list': { f: 'po', fn: function (ctx, p) { return daftarDok_('PO_H', 'PO_ID No_PO Tanggal Vendor_ID PR_ID Project_ID Cost_Center_ID Tgl_Kirim Total_Nilai Status', p); } },
    'po.get': { f: 'po', fn: ambilPo_ },
    'po.dariPr': { f: 'po', h: 'T', tulis: true, fn: poDariPr_ },
    'po.simpan': { f: 'po', h: 'TU', tulis: true, fn: simpanPo_ },
    'po.ajukan': { f: 'po', h: 'TU', tulis: true, fn: ajukanPo_ },
    'po.batal': { f: 'po', h: 'UH', tulis: true, fn: batalPo_ },
    'grn.list': { f: 'grn', fn: function (ctx, p) { return daftarDok_('GRN_H', 'GRN_ID No_GRN Tanggal PO_ID Vendor_ID Gudang_ID No_SJ_Vendor Status', p); } },
    'grn.get': { f: 'grn', fn: function (ctx, p) { return bungkusDok_('GRN', p.id, { po: ambil_(DB.get('PO_H', (DB.get('GRN_H', p.id) || {}).PO_ID) || {}, 'PO_ID No_PO') }); } },
    'grn.siap': { f: 'grn', fn: poSiapTerima_ },
    'grn.simpan': { f: 'grn', h: 'T', tulis: true, fn: simpanGrn_ },
    'stok.list': { f: 'stok', fn: daftarStok_ },
    'stok.detail': { f: 'stok', fn: detailStok_ },
    'stok.telusur': { f: ['stok', 'qc', 'wo'], fn: function (ctx, p) { return telusur_(p.batch); } },
    'stok.sesuaikan': { f: 'stok', h: 'TU', tulis: true, fn: sesuaikanStok_ },
    'stok.pindah': { f: 'stok', h: 'TU', tulis: true, fn: pindahStok_ },
    'stok.mutasi': { f: 'stok', fn: function (ctx, p) { return ringkas_(ekor_('Stok_Mutasi', 1500).reverse(), 'Mutasi_ID Tanggal Item_ID Gudang_ID Jenis Qty No_Batch Ref_Tipe Ref_No Nilai Catatan Dibuat_Oleh Dibuat_Pada'); } },
    'do.list': { f: 'do', fn: function (ctx, p) { return daftarDok_('Delivery_Order_H', 'DO_ID No_DO Tanggal SO_ID Customer_ID Tgl_Kirim Kendaraan Pengemudi Status', p); } },
    'do.get': { f: 'do', fn: function (ctx, p) { return bungkusDok_('DO', p.id, { so: ambil_(DB.get('Sales_Order_H', (DB.get('Delivery_Order_H', p.id) || {}).SO_ID) || {}, 'SO_ID No_SO Tgl_Kirim_Janji No_PO_Customer') }); } },
    'do.siap': { f: 'do', fn: soSiapKirim_ },
    'do.simpan': { f: 'do', h: 'TU', tulis: true, fn: simpanDo_ },
    'do.kirim': { f: 'do', h: 'U', tulis: true, fn: kirimDo_ },
    'do.batal': { f: 'do', h: 'UH', tulis: true, fn: function (ctx, p) { batalkan_(ctx, 'DO', p.id, p.alasan, ['Draft']); return true; } }
  };
}

/* ---------- Purchase Requisition ---------- */
function saringPr_(ctx) { var bebas = ['DIREKSI', 'SUPERADMIN'].indexOf(ctx.u.Role_ID) > -1 || ['SCM', 'FIN', 'PPIC'].indexOf(ctx.u.Departemen) > -1; return function (r) { return bebas || r.Departemen === ctx.u.Departemen || r.Dibuat_Oleh === ctx.u.User_ID; }; }
function buatPr_(ctx, h, baris) {
  var n = nomor_('PR'), total = 0; baris.forEach(function (b, i) {
    var it = DB.get('Item', b.Item_ID), harga = b.Harga === undefined ? it.Harga_Standar : num_(b.Harga), j = bulat_(b.Qty * harga); total += j;
    DB.tambah('PR_D', { Detail_ID: n.id + '-' + pad_(i + 1, 2), PR_ID: n.id, Item_ID: it.Item_ID, Qty: b.Qty, Satuan: it.Satuan, Harga: harga, Jumlah: j, Vendor_ID: b.Vendor_ID || it.Vendor_Utama_ID || '' });
  });
  var r = DB.tambah('PR_H', Object.assign({ PR_ID: n.id, No_PR: n.no, Tanggal: hariIni_(), Total_Nilai: bulat_(total), Status: 'Draft', Lampiran: [] }, h), ctx); audit_(ctx, 'Tambah', 'PR', n.no, null, { sumber: h.Sumber, nilai: total }); return r;
}
function simpanPr_(ctx, p) {
  var h = p.h || {}; if (!tglSah_(h.Tgl_Butuh)) throw tolak_('Tgl_Butuh', 'Tanggal butuh wajib diisi.');
  if (h.Cost_Center_ID && !DB.get('Cost_Center', h.Cost_Center_ID)) throw tolak_('Cost_Center_ID', 'Cost center tidak dikenal.');
  var d = barisBarang_(p.d, 'Detail_ID Vendor_ID').map(function (b) { delete b.Diskon_Persen; b.Jumlah = bulat_(b.Qty * b.Harga); return b; }), total = bulat_(jumlah_(d, 'Jumlah')); if (total <= 0) throw galat_('VALIDATION', 'Total nilai PR harus lebih dari 0.');
  var lama = p.id ? DB.get('PR_H', p.id) : null; if (lama && !saringPr_(ctx)(lama)) throw galat_('FORBIDDEN', 'PR ini milik departemen lain.');
  var row = simpanHeader_(ctx, 'PR', p.id, { Tanggal: cekTanggalDok_(h.Tanggal), Departemen: lama ? lama.Departemen : ctx.u.Departemen, Cost_Center_ID: h.Cost_Center_ID || '', Project_ID: h.Project_ID || '', Sumber: lama ? lama.Sumber : 'Manual', Tgl_Butuh: h.Tgl_Butuh, Total_Nilai: total, Catatan: h.Catatan || '', Lampiran: lampiran_(h.Lampiran) }, p.ver);
  simpanDetail_('PR_D', 'PR_ID', row.PR_ID, d); var o = { id: row.PR_ID, no: row.No_PR, status: row.Status }; if (p.ajukan) o.status = ajukanPr_(ctx, { id: o.id, lewatBudget: p.lewatBudget, catatan: p.catatanBudget }).status; return o;
}
/* Validasi budget (PRD 5.3): melewati sisa → ditolak, kecuali diajukan ke Direksi dengan catatan */
function cekBudget_(cc, nilai, p) {
  if (!cc) return false; var s = sisaBudget_(cc); if (!s || nilai <= s.sisa) return false;
  if (!p.lewatBudget) throw galat_('BUDGET', 'Nilai ' + rupiah_(nilai) + ' melebihi sisa budget ' + s.nama + ' (' + rupiah_(s.sisa) + ').', { sisa: s.sisa });
  if (String(p.catatan || '').trim().length < 5) throw tolak_('catatanBudget', 'Tulis alasan permintaan di luar budget untuk Direksi.'); return true;
}
function ajukanPr_(ctx, p) {
  var r = cekDraf_('PR', p.id), lewat = cekBudget_(r.Cost_Center_ID, r.Total_Nilai, p); DB.ubah('PR_H', p.id, { Lewat_Budget: lewat }, ctx);
  return ajukan_(ctx, 'PR', p.id, { belakang: lewat ? ['DIREKSI@*'] : [], catatan: lewat ? 'Di luar budget: ' + p.catatan : '' });
}

/* ---------- Purchase Order ---------- */
function poDariPr_(ctx, p) {
  var pr = DB.get('PR_H', p.pr); if (!pr || ['Disetujui', 'Sebagian PO'].indexOf(pr.Status) < 0) throw galat_('KONFLIK', 'PR belum disetujui atau sudah selesai diproses.');
  var pilih = (p.d || []).map(function (x) { var d = DB.get('PR_D', x.id); if (!d || d.PR_ID !== p.pr) throw galat_('VALIDATION', 'Baris PR tidak cocok.'); var q = num_(x.Qty), v = DB.get('Vendor', x.Vendor_ID), it = DB.get('Item', d.Item_ID); if (q <= 0) return null; if (q > d.Qty - d.Qty_PO + 1e-6) throw galat_('VALIDATION', it.Kode_Item + ': jumlah melebihi sisa PR (' + angka_(d.Qty - d.Qty_PO) + ').'); if (!v || v.Status !== 'Aktif') throw galat_('VALIDATION', it.Kode_Item + ': pilih vendor yang aktif.'); return { d: d, q: q, harga: x.Harga === undefined ? d.Harga : num_(x.Harga), v: v }; }).filter(function (x) { return x; });
  if (!pilih.length) throw galat_('VALIDATION', 'Pilih minimal satu baris.'); var hasil = [], g = kelompok_(pilih, function (x) { return x.v.Vendor_ID; });
  Object.keys(g).forEach(function (vid) {
    var v = g[vid][0].v, d = g[vid].map(function (x) { return { PR_D_ID: x.d.Detail_ID, Item_ID: x.d.Item_ID, Qty: x.q, Satuan: x.d.Satuan, Harga: x.harga, Diskon_Persen: 0, Jumlah: bulat_(x.q * x.harga) }; });
    var row = simpanHeader_(ctx, 'PO', '', Object.assign({ Vendor_ID: vid, PR_ID: pr.PR_ID, Project_ID: pr.Project_ID, Cost_Center_ID: pr.Cost_Center_ID, Tgl_Kirim: pr.Tgl_Butuh < hariIni_() ? hariIni_() : pr.Tgl_Butuh, Termin_Hari: v.Termin_Hari || num_(konfig_('TERMIN_HARI', 30)), Departemen: 'SCM', Lampiran: [] }, hitungTotal_(d, ppn_())));
    simpanDetail_('PO_D', 'PO_ID', row.PO_ID, d); g[vid].forEach(function (x) { DB.ubah('PR_D', x.d.Detail_ID, { Qty_PO: bulat_(x.d.Qty_PO + x.q, 3) }); });
    var st = 'Draft'; if (p.ajukan) st = ajukanPo_(ctx, { id: row.PO_ID, lewatBudget: true, catatan: p.catatan || 'Sesuai PR ' + pr.No_PR }).status; hasil.push({ id: row.PO_ID, no: row.No_PO, status: st });
  });
  segarkanPr_(ctx, pr.PR_ID); return { po: hasil };
}
function segarkanPr_(ctx, id) { var r = DB.get('PR_H', id); if (!r || ['Disetujui', 'Sebagian PO', 'Jadi PO'].indexOf(r.Status) < 0) return; var d = detail_('PR_D', 'PR_ID', id), s = d.every(function (x) { return x.Qty_PO >= x.Qty - 1e-6; }) ? 'Jadi PO' : d.some(function (x) { return x.Qty_PO > 0; }) ? 'Sebagian PO' : 'Disetujui'; if (s !== r.Status) DB.ubah('PR_H', id, { Status: s }, ctx); }
function simpanPo_(ctx, p) {
  var h = p.h || {}, v = DB.get('Vendor', h.Vendor_ID); if (!v || v.Status !== 'Aktif') throw tolak_('Vendor_ID', 'Pilih vendor yang aktif.'); if (!tglSah_(h.Tgl_Kirim)) throw tolak_('Tgl_Kirim', 'Tanggal kirim wajib diisi.');
  var lama = p.id ? cekDraf_('PO', p.id) : null, dl = lama ? peta_(detail_('PO_D', 'PO_ID', p.id), 'Detail_ID') : {}, d = barisBarang_(p.d, 'Detail_ID PR_D_ID');
  d.forEach(function (b) { b.PR_D_ID = b.Detail_ID && dl[b.Detail_ID] ? dl[b.Detail_ID].PR_D_ID : ''; });
  var isi = Object.assign({ Tanggal: cekTanggalDok_(h.Tanggal), Vendor_ID: h.Vendor_ID, Project_ID: h.Project_ID || '', Cost_Center_ID: h.Cost_Center_ID || '', Tgl_Kirim: h.Tgl_Kirim, Termin_Hari: num_(h.Termin_Hari) || v.Termin_Hari, Departemen: 'SCM', Catatan: h.Catatan || '', Lampiran: lampiran_(h.Lampiran) }, hitungTotal_(d, ppn_())); if (isi.Total_Nilai <= 0) throw galat_('VALIDATION', 'Total nilai PO harus lebih dari 0.');
  Object.keys(dl).forEach(function (k) { var a = dl[k], b = d.filter(function (x) { return x.Detail_ID === k; })[0]; if (!a.PR_D_ID) return; var pd = DB.get('PR_D', a.PR_D_ID), q = b ? b.Qty : 0; if (q > pd.Qty - pd.Qty_PO + a.Qty + 1e-6) throw galat_('VALIDATION', DB.get('Item', a.Item_ID).Kode_Item + ': jumlah melebihi sisa PR (' + angka_(pd.Qty - pd.Qty_PO + a.Qty) + ').'); DB.ubah('PR_D', a.PR_D_ID, { Qty_PO: bulat_(pd.Qty_PO - a.Qty + q, 3) }); });
  var row = simpanHeader_(ctx, 'PO', p.id, isi, p.ver); simpanDetail_('PO_D', 'PO_ID', row.PO_ID, d); if (row.PR_ID) segarkanPr_(ctx, row.PR_ID);
  var o = { id: row.PO_ID, no: row.No_PO, status: row.Status }; if (p.ajukan) o.status = ajukanPo_(ctx, { id: o.id, lewatBudget: p.lewatBudget, catatan: p.catatanBudget }).status; return o;
}
function ajukanPo_(ctx, p) {
  var r = cekDraf_('PO', p.id), nilaiPr = 0, adaPr = false, dpp = r.Subtotal - r.Diskon; detail_('PO_D', 'PO_ID', p.id).forEach(function (d) { if (!d.PR_D_ID) return; adaPr = true; nilaiPr += d.Qty * DB.get('PR_D', d.PR_D_ID).Harga; });
  var lebih = adaPr && dpp > nilaiPr * 1.0001, lewat = adaPr && !lebih ? false : cekBudget_(r.Cost_Center_ID, adaPr ? dpp - nilaiPr : dpp, p), pr = DB.get('PR_H', r.PR_ID);
  DB.ubah('PO_H', p.id, { Lewat_PR: lebih, Lewat_Budget: lewat }, ctx);
  return ajukan_(ctx, 'PO', p.id, { depan: lebih && pr ? ['MANAGER@' + pr.Departemen] : [], belakang: lewat ? ['DIREKSI@*'] : [], catatan: lebih ? 'Nilai PO ' + rupiah_(dpp) + ' melebihi nilai PR ' + rupiah_(nilaiPr) + '.' : '' });
}
function poDisetujui_(ctx, po) { var v = DB.get('Vendor', po.Vendor_ID); if (v) notif_('PO_DISETUJUI', { nama: v.PIC || v.Nama_Vendor, email: v.Email, hp: v.Telepon }, { nomor: po.No_PO, nilai: rupiah_(po.Total_Nilai), tanggal: po.Tgl_Kirim, link: tautanCek_('PO', po.PO_ID) }, po.PO_ID); }
function batalPo_(ctx, p) {
  var d = detail_('PO_D', 'PO_ID', p.id); if (d.some(function (x) { return x.Qty_Terima > 0; })) throw galat_('KONFLIK', 'Sebagian barang PO ini sudah diterima, tidak bisa dibatalkan.');
  var r = batalkan_(ctx, 'PO', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Disetujui']); d.forEach(function (x) { if (x.PR_D_ID) { var pd = DB.get('PR_D', x.PR_D_ID); DB.ubah('PR_D', x.PR_D_ID, { Qty_PO: Math.max(0, bulat_(pd.Qty_PO - x.Qty, 3)) }); } }); if (r.PR_ID) segarkanPr_(ctx, r.PR_ID); return true;
}
function ambilPo_(ctx, p) {
  var o = bungkusDok_('PO', p.id); o.grn = DB.cari('GRN_H', function (g) { return g.PO_ID === p.id; }).map(function (g) { return ambil_(g, 'GRN_ID No_GRN Tanggal Status'); }); o.ap = boleh_(ctx, 'ap', 'L') ? DB.cari('AP_Invoice', function (g) { return g.PO_ID === p.id && g.Status !== 'Dibatalkan'; }).map(function (g) { return ambil_(g, 'AP_ID No_AP No_Invoice_Vendor Total_Nilai Status'); }) : []; o.pr = o.h.PR_ID ? ambil_(DB.get('PR_H', o.h.PR_ID) || {}, 'PR_ID No_PR') : null; return o;
}

/* ---------- Penerimaan Barang ---------- */
function poSiapTerima_() {
  var h = DB.cari('PO_H', function (r) { return r.Status === 'Disetujui' || r.Status === 'Sebagian Diterima'; }), ids = {}; h.forEach(function (r) { ids[r.PO_ID] = 1; });
  return { po: ringkas_(h, 'PO_ID No_PO Vendor_ID Tanggal Tgl_Kirim Status'), d: ringkas_(DB.cari('PO_D', function (d) { return ids[d.PO_ID] && !d.Hapus && d.Qty > d.Qty_Terima + 1e-6; }), 'Detail_ID PO_ID Item_ID Qty Qty_Terima Satuan') };
}
function simpanGrn_(ctx, p) {
  var h = p.h || {}, po = DB.get('PO_H', h.PO_ID); if (!po || ['Disetujui', 'Sebagian Diterima'].indexOf(po.Status) < 0) throw tolak_('PO_ID', 'Pilih PO yang sudah disetujui.'); if (!String(h.No_SJ_Vendor || '').trim()) throw tolak_('No_SJ_Vendor', 'Nomor surat jalan vendor wajib diisi.');
  var n = nomor_('GRN'), i = 0, adaIqc = false, batchBaru = {};
  (p.d || []).forEach(function (x) {
    var q = num_(x.Qty); if (q <= 0) return; var d = DB.get('PO_D', x.PO_D_ID); if (!d || d.PO_ID !== po.PO_ID) throw galat_('VALIDATION', 'Baris tidak sesuai dengan PO.'); var it = DB.get('Item', d.Item_ID), gd = x.Gudang_ID || h.Gudang_ID || it.Lokasi_Gudang || gudangBawaan_(it.Kategori);
    if (q > d.Qty - d.Qty_Terima + 1e-6) throw galat_('VALIDATION', it.Kode_Item + ': jumlah diterima (' + angka_(q) + ') melebihi sisa PO (' + angka_(d.Qty - d.Qty_Terima) + ').'); if (!DB.get('Gudang', gd)) throw tolak_('Gudang_ID', 'Pilih gudang penerimaan.');
    var batch = String(x.No_Batch || '').trim().toUpperCase() || batchOtomatis_(); if (DB.get('Batch', batch) || batchBaru[batch]) throw galat_('VALIDATION', 'Nomor batch ' + batch + ' sudah dipakai.'); batchBaru[batch] = 1;
    var iqc = !!it.Wajib_IQC, did = n.id + '-' + pad_(++i, 2), harga = bulat_(d.Harga * (1 - d.Diskon_Persen / 100)); if (iqc) adaIqc = true;
    DB.tambah('GRN_D', { Detail_ID: did, GRN_ID: n.id, PO_D_ID: d.Detail_ID, Item_ID: it.Item_ID, Qty: q, Satuan: it.Satuan, No_Batch: batch, Harga: harga, Status_QC: iqc ? 'Menunggu' : 'Tidak Perlu' });
    DB.tambah('Batch', { No_Batch: batch, Item_ID: it.Item_ID, Asal_Tipe: 'GRN', Asal_ID: n.id, Vendor_ID: po.Vendor_ID, Tgl_Masuk: hariIni_(), Harga_Satuan: harga, Status_QC: iqc ? 'Menunggu QC' : 'Lulus' });
    mutasi_(ctx, { Jenis: 'Masuk', Item_ID: it.Item_ID, Gudang_ID: gd, No_Batch: batch, Qty: q, Ref_Tipe: 'GRN', Ref_No: n.no, Harga: harga }); DB.ubah('PO_D', d.Detail_ID, { Qty_Terima: bulat_(d.Qty_Terima + q, 3) });
    if (iqc) { var t = buatTugasQc_(ctx, { Jenis: 'IQC', Ref_Tipe: 'GRN', Ref_ID: n.id, Ref_D_ID: did, Item_ID: it.Item_ID, No_Batch: batch, Qty_Lot: q }); DB.ubah('GRN_D', did, { QC_ID: t.QC_ID }); }
  });
  if (!i) throw galat_('VALIDATION', 'Isi jumlah minimal satu barang yang diterima.');
  DB.tambah('GRN_H', { GRN_ID: n.id, No_GRN: n.no, Tanggal: hariIni_(), PO_ID: po.PO_ID, Vendor_ID: po.Vendor_ID, Gudang_ID: h.Gudang_ID || '', No_SJ_Vendor: String(h.No_SJ_Vendor).trim(), Status: adaIqc ? 'Menunggu QC' : 'Selesai', Catatan: h.Catatan || '', Lampiran: lampiran_(h.Lampiran) }, ctx);
  segarkanPo_(ctx, po.PO_ID); audit_(ctx, 'Tambah', 'GRN', n.no, null, { po: po.No_PO, baris: i }); return { id: n.id, no: n.no, iqc: adaIqc };
}
function segarkanPo_(ctx, id) { var d = detail_('PO_D', 'PO_ID', id), r = DB.get('PO_H', id); if (['Disetujui', 'Sebagian Diterima', 'Selesai'].indexOf(r.Status) < 0) return; var s = d.every(function (x) { return x.Qty_Terima >= x.Qty - 1e-6; }) ? 'Selesai' : d.some(function (x) { return x.Qty_Terima > 0; }) ? 'Sebagian Diterima' : 'Disetujui'; if (s !== r.Status) DB.ubah('PO_H', id, { Status: s }, ctx); }
function batchOtomatis_() { var b; do { b = 'B-' + hariIni_().slice(0, 4) + '-' + pad_(urut_('BATCH-' + hariIni_().slice(0, 4)), 4); } while (DB.get('Batch', b)); return b; }
function gudangBawaan_(kategori) { var j = { Raw: 'Bahan Baku', Consumable: 'Bahan Baku', WIP: 'WIP', FG: 'Barang Jadi', ATK: 'Umum' }[kategori], g = DB.satu('Gudang', function (x) { return x.Status !== 'Nonaktif' && x.Jenis === j; }) || DB.satu('Gudang', function (x) { return x.Status !== 'Nonaktif'; }); if (!g) throw galat_('VALIDATION', 'Belum ada gudang aktif. Tambahkan gudang di Master Data.'); return g.Gudang_ID; }

/* ---------- Mesin stok ---------- */
function batchSiap_(b) { return !!b && (b.Status_QC === 'Lulus' || b.Status_QC === 'Konsesi'); }
function mutasi_(ctx, m) {
  var id = m.Item_ID + '|' + m.Gudang_ID + '|' + m.No_Batch, s = DB.get('Stok_Saldo', id), it = DB.get('Item', m.Item_ID), sisa = bulat_((s ? s.Qty : 0) + m.Qty, 4);
  if (sisa < 0) throw galat_('STOK', 'Stok ' + it.Kode_Item + ' (' + it.Nama_Item + ') di ' + (DB.get('Gudang', m.Gudang_ID) || {}).Nama_Gudang + ' hanya tersisa ' + angka_(s ? s.Qty : 0) + ' ' + it.Satuan + ', tidak cukup untuk ' + angka_(-m.Qty) + ' ' + it.Satuan + '.');
  if (s) DB.ubah('Stok_Saldo', id, { Qty: sisa }); else DB.tambah('Stok_Saldo', { Saldo_ID: id, Item_ID: m.Item_ID, Gudang_ID: m.Gudang_ID, No_Batch: m.No_Batch, Qty: sisa, Tgl_Masuk: hariIni_() });
  var harga = m.Harga === undefined ? num_((DB.get('Batch', m.No_Batch) || {}).Harga_Satuan) : m.Harga;
  DB.catat('Stok_Mutasi', { Mutasi_ID: 'MUT-' + pad_(urut_('MUT'), 6), Tanggal: hariIni_(), Item_ID: m.Item_ID, Gudang_ID: m.Gudang_ID, Jenis: m.Jenis, Qty: m.Qty, Satuan: it.Satuan, No_Batch: m.No_Batch, Ref_Tipe: m.Ref_Tipe, Ref_No: m.Ref_No, Harga_Satuan: harga, Nilai: bulat_(harga * m.Qty), Catatan: m.Catatan || '', Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() });
  jurnalStok_(ctx, m, it, bulat_(harga * m.Qty));
}
/* {item: {ada, tahan, nilai}} — "ada" hanya batch yang lulus QC */
function stokMap_() {
  var b = peta_(DB.all('Batch'), 'No_Batch'), m = {}; DB.all('Stok_Saldo').forEach(function (s) { if (!s.Qty) return; var x = m[s.Item_ID] = m[s.Item_ID] || { ada: 0, tahan: 0, nilai: 0 }, t = b[s.No_Batch]; if (batchSiap_(t)) x.ada += s.Qty; else x.tahan += s.Qty; x.nilai += s.Qty * num_(t && t.Harga_Satuan); });
  Object.keys(m).forEach(function (k) { m[k].ada = bulat_(m[k].ada, 4); m[k].tahan = bulat_(m[k].tahan, 4); }); return m;
}
function saldoSiap_(itemId) { return DB.cari('Stok_Saldo', function (s) { return s.Item_ID === itemId && s.Qty > 0 && batchSiap_(DB.get('Batch', s.No_Batch)); }).sort(function (a, b) { return a.Tgl_Masuk < b.Tgl_Masuk ? -1 : a.Tgl_Masuk > b.Tgl_Masuk ? 1 : a.No_Batch < b.No_Batch ? -1 : 1; }); }
function keluarFifo_(ctx, itemId, qty, tipe, no) {
  var perlu = bulat_(qty, 4), out = [], nilai = 0, it = DB.get('Item', itemId), rows = saldoSiap_(itemId).map(function (s) { return { g: s.Gudang_ID, b: s.No_Batch, q: s.Qty }; });
  rows.some(function (s) { if (perlu <= 1e-9) return true; var q = Math.min(perlu, s.q), h = num_(DB.get('Batch', s.b).Harga_Satuan); mutasi_(ctx, { Jenis: 'Keluar', Item_ID: itemId, Gudang_ID: s.g, No_Batch: s.b, Qty: -q, Ref_Tipe: tipe, Ref_No: no, Harga: h }); out.push({ b: s.b, q: q }); nilai += q * h; perlu = bulat_(perlu - q, 4); return false; });
  if (perlu > 1e-6) throw galat_('STOK', 'Stok ' + it.Kode_Item + ' (' + it.Nama_Item + ') yang siap pakai kurang ' + angka_(perlu) + ' ' + it.Satuan + '.'); return { batch: out, nilai: nilai };
}
/* Pisahkan sebagian batch (mis. yang ditahan QC) menjadi sub-batch */
function pisahBatch_(ctx, batch, qty, status, no) {
  var b = DB.get('Batch', batch), baru = batch + '-T', i = 1; while (DB.get('Batch', baru)) baru = batch + '-T' + (++i);
  DB.tambah('Batch', { No_Batch: baru, Item_ID: b.Item_ID, Asal_Tipe: b.Asal_Tipe, Asal_ID: b.Asal_ID, Vendor_ID: b.Vendor_ID, Tgl_Masuk: b.Tgl_Masuk, Harga_Satuan: b.Harga_Satuan, Status_QC: status, Catatan: 'Dipisah dari ' + batch });
  var perlu = qty; DB.cari('Stok_Saldo', function (s) { return s.No_Batch === batch && s.Qty > 0; }).map(function (s) { return { g: s.Gudang_ID, q: s.Qty }; }).forEach(function (s) { var q = Math.min(perlu, s.q); if (q <= 0) return; mutasi_(ctx, { Jenis: 'Transfer', Item_ID: b.Item_ID, Gudang_ID: s.g, No_Batch: batch, Qty: -q, Ref_Tipe: 'QC', Ref_No: no }); mutasi_(ctx, { Jenis: 'Transfer', Item_ID: b.Item_ID, Gudang_ID: s.g, No_Batch: baru, Qty: q, Ref_Tipe: 'QC', Ref_No: no }); perlu -= q; }); return baru;
}
/* Stok ≤ titik pesan ulang → draf PR + alert (PRD 4.6) */
function cekTitikPesan_(ctx, items) {
  var st = stokMap_(), jalan = berjalan_(), baris = [], sudah = {};
  items.forEach(function (id) { if (sudah[id]) return; sudah[id] = 1; var it = DB.get('Item', id); if (!it || !it.Titik_Pesan_Ulang || it.Status === 'Nonaktif' || bomAktif_(id)) return; var x = st[id] || { ada: 0, tahan: 0 }, posisi = x.ada + x.tahan + (jalan[id] || 0); if (posisi > it.Titik_Pesan_Ulang) return; baris.push({ Item_ID: id, Qty: Math.ceil(Math.max(it.Titik_Pesan_Ulang * 2 - posisi, 1)), ada: x.ada, it: it }); });
  if (!baris.length) return; var lead = baris.reduce(function (m, b) { return Math.max(m, b.it.Lead_Time_Hari); }, 0), pr = buatPr_(ctx, { Sumber: 'Stok Minimum', Departemen: 'PPIC', Tgl_Butuh: tglTambah_(hariIni_(), lead || 7), Catatan: 'Dibuat otomatis: stok mencapai titik pesan ulang' }, baris);
  var daftar = baris.map(function (b) { return b.it.Kode_Item + ' sisa ' + angka_(b.ada) + ' ' + b.it.Satuan; }).join(', '); DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'SCM' && u.Role_ID !== 'OPERATOR'; }).forEach(function (u) { notif_('STOK_MINIMUM', { user: u }, { daftar: daftar, nomor: pr.No_PR }, pr.PR_ID, '#/pr/' + pr.PR_ID); });
}
function daftarStok_() {
  var b = peta_(DB.all('Batch'), 'No_Batch'), g = {}; DB.all('Stok_Saldo').forEach(function (s) { if (!s.Qty) return; var k = s.Gudang_ID + '|' + s.Item_ID, x = g[k] = g[k] || { Gudang_ID: s.Gudang_ID, Item_ID: s.Item_ID, Siap: 0, Tahan: 0, Nilai: 0, Batch: 0 }, t = b[s.No_Batch]; if (batchSiap_(t)) x.Siap += s.Qty; else x.Tahan += s.Qty; x.Nilai += s.Qty * num_(t && t.Harga_Satuan); x.Batch++; });
  var punya = {}, rows = Object.keys(g).map(function (k) { var x = g[k]; punya[x.Item_ID] = 1; x.Siap = bulat_(x.Siap, 3); x.Tahan = bulat_(x.Tahan, 3); x.Nilai = bulat_(x.Nilai, 0); return x; });
  DB.all('Item').forEach(function (i) { if (i.Status !== 'Nonaktif' && !punya[i.Item_ID] && i.Stok_Min > 0) rows.push({ Gudang_ID: i.Lokasi_Gudang || gudangBawaan_(i.Kategori), Item_ID: i.Item_ID, Siap: 0, Tahan: 0, Nilai: 0, Batch: 0 }); });
  var it = peta_(DB.all('Item'), 'Item_ID'), st = stokMap_(); rows.forEach(function (r) { r.Min = (it[r.Item_ID] || {}).Stok_Min || 0; r.Total = (st[r.Item_ID] || {}).ada || 0; }); return ringkas_(rows, 'Gudang_ID Item_ID Siap Tahan Nilai Batch Min Total');
}
function detailStok_(ctx, p) {
  var rows = DB.cari('Stok_Saldo', function (s) { return s.Item_ID === p.item && s.Qty > 0; }).map(function (s) { var b = DB.get('Batch', s.No_Batch) || {}, asal = b.Asal_Tipe === 'GRN' ? DB.get('GRN_H', b.Asal_ID) : b.Asal_Tipe === 'WO' ? DB.get('Work_Order_H', b.Asal_ID) : null; return { No_Batch: s.No_Batch, Gudang_ID: s.Gudang_ID, Qty: s.Qty, Tgl_Masuk: b.Tgl_Masuk, Status_QC: b.Status_QC, Harga: b.Harga_Satuan, Asal: asal ? asal.No_GRN || asal.No_WO : b.Asal_Tipe, Asal_Tipe: b.Asal_Tipe, Asal_ID: b.Asal_ID }; }).sort(function (a, b) { return a.Tgl_Masuk < b.Tgl_Masuk ? 1 : -1; });
  return { batch: rows, mutasi: ekor_('Stok_Mutasi', 1500).filter(function (m) { return m.Item_ID === p.item; }).slice(-30).reverse().map(function (m) { return ambil_(m, 'Tanggal Jenis Qty No_Batch Ref_Tipe Ref_No Dibuat_Pada Dibuat_Oleh'); }) };
}

/* ---------- Traceability dua arah (F-10) ---------- */
function telusur_(kode) {
  kode = String(kode || '').trim().toUpperCase(); var b = DB.get('Batch', kode); if (!b) throw galat_('TIDAK_ADA', 'Batch ' + kode + ' tidak ditemukan.'); var it = DB.get('Item', b.Item_ID);
  return { batch: kode, item: it.Item_ID, status: b.Status_QC, hulu: hulu_(kode, 0, {}), hilir: hilir_(kode, 0, {}) };
}
function infoBatch_(k) { var b = DB.get('Batch', k) || {}; return { batch: k, item: b.Item_ID, tgl: b.Tgl_Masuk, status: b.Status_QC }; }
function langkahWo_(w) {
  var r = DB.cari('Production_Report', function (x) { return x.WO_ID === w.WO_ID; }), m = {}, o = {}; r.forEach(function (x) { if (x.Mesin_ID) m[x.Mesin_ID] = 1; o[x.Operator_ID] = 1; }); var q = DB.cari('QC_Inspection', function (x) { return x.Ref_ID === w.WO_ID && x.Status === 'Selesai'; });
  return { wo: w.WO_ID, no: w.No_WO, tgl: (w.Tgl_Mulai_Aktual || w.Tgl_Mulai_Rencana || '').slice(0, 10), mesin: Object.keys(m), operator: Object.keys(o), tglProduksi: r.length ? r[r.length - 1].Tanggal : '', qc: q.map(function (x) { return { id: x.QC_ID, no: x.No_QC, hasil: x.Keputusan, tgl: x.Tanggal }; }) };
}
function hulu_(batch, dalam, j) {                                     // batch → asalnya
  var b = DB.get('Batch', batch), o = infoBatch_(batch); if (!b || dalam > 6 || j[batch]) return o; j[batch] = 1;
  if (b.Asal_Tipe === 'GRN') { var g = DB.get('GRN_H', b.Asal_ID), dg = DB.satu('GRN_D', function (d) { return d.GRN_ID === b.Asal_ID && batch.indexOf(d.No_Batch) === 0; }), q = dg && dg.QC_ID ? DB.get('QC_Inspection', dg.QC_ID) : null; o.grn = g ? { id: g.GRN_ID, no: g.No_GRN, tgl: g.Tanggal, vendor: g.Vendor_ID, po: (DB.get('PO_H', g.PO_ID) || {}).No_PO, qc: q ? { id: q.QC_ID, no: q.No_QC, hasil: q.Keputusan, tgl: q.Tanggal } : null } : null; }
  if (b.Asal_Tipe === 'WO') { var w = DB.get('Work_Order_H', b.Asal_ID); if (w) { o.produksi = langkahWo_(w); var asal = w; while (asal.WO_Asal_ID && DB.get('Work_Order_H', asal.WO_Asal_ID)) asal = DB.get('Work_Order_H', asal.WO_Asal_ID); o.bahan = []; detail_('Work_Order_D', 'WO_ID', asal.WO_ID).forEach(function (d) { (d.Batch_Terpakai || []).forEach(function (x) { var a = hulu_(x.b, dalam + 1, j); a.qty = x.q; o.bahan.push(a); }); }); } }
  return o;
}
function hilir_(batch, dalam, j) {                                    // batch → dipakai & dikirim ke mana
  var o = infoBatch_(batch); if (dalam > 6 || j[batch]) return o; j[batch] = 1; o.dipakai = []; o.kirim = [];
  DB.all('Work_Order_D').forEach(function (d) { if (!(d.Batch_Terpakai || []).some(function (x) { return x.b === batch; })) return; var w = DB.get('Work_Order_H', d.WO_ID); if (!w) return; var x = langkahWo_(w); x.item = w.Item_Produk_ID; x.hasil = DB.cari('Batch', function (b) { return b.Asal_Tipe === 'WO' && (b.Asal_ID === w.WO_ID || (DB.get('Work_Order_H', b.Asal_ID) || {}).WO_Asal_ID === w.WO_ID); }).map(function (b) { return hilir_(b.No_Batch, dalam + 1, j); }); o.dipakai.push(x); });
  DB.all('Delivery_Order_D').forEach(function (d) { if (!(d.Batch || []).some(function (x) { return x.b === batch; })) return; var h = DB.get('Delivery_Order_H', d.DO_ID); if (h) o.kirim.push({ id: h.DO_ID, no: h.No_DO, tgl: h.Tgl_Kirim || h.Tanggal, customer: h.Customer_ID, qty: d.Qty }); });
  return o;
}

/* ---------- Penyesuaian & pemindahan ---------- */
function sesuaikanStok_(ctx, p) {
  wajib_(p, { Item_ID: 'Item', Gudang_ID: 'Gudang', Qty: 'Jumlah', Catatan: 'Alasan' }); var it = DB.get('Item', p.Item_ID), q = num_(p.Qty); if (!it) throw tolak_('Item_ID', 'Item tidak ditemukan.'); if (!q) throw tolak_('Qty', 'Isi jumlah plus atau minus.'); if (!DB.get('Gudang', p.Gudang_ID)) throw tolak_('Gudang_ID', 'Pilih gudang.');
  var no = nomor_('ADJ').no, batch = String(p.No_Batch || '').trim().toUpperCase();
  if (q < 0 && !batch) throw tolak_('No_Batch', 'Pilih batch yang dikurangi.'); if (batch && !DB.get('Batch', batch) && q < 0) throw tolak_('No_Batch', 'Batch tidak ditemukan.'); if (batch && DB.get('Batch', batch) && DB.get('Batch', batch).Item_ID !== it.Item_ID) throw tolak_('No_Batch', 'Batch ini milik item lain.');
  if (q > 0 && !DB.get('Batch', batch)) { batch = batch || batchOtomatis_(); DB.tambah('Batch', { No_Batch: batch, Item_ID: it.Item_ID, Asal_Tipe: 'ADJ', Asal_ID: no, Tgl_Masuk: hariIni_(), Harga_Satuan: p.Harga === undefined || p.Harga === '' ? it.Harga_Standar : num_(p.Harga), Status_QC: 'Lulus' }); }
  mutasi_(ctx, { Jenis: 'Adjustment', Item_ID: it.Item_ID, Gudang_ID: p.Gudang_ID, No_Batch: batch, Qty: q, Ref_Tipe: 'ADJ', Ref_No: no, Catatan: p.Catatan }); audit_(ctx, 'Ubah', 'Penyesuaian stok', no, null, { item: it.Kode_Item, batch: batch, qty: q, alasan: p.Catatan }); if (q < 0) cekTitikPesan_(ctx, [it.Item_ID]); return { no: no, batch: batch };
}
function pindahStok_(ctx, p) {
  var s = DB.get('Stok_Saldo', p.Item_ID + '|' + p.Dari + '|' + p.No_Batch), q = num_(p.Qty); if (!s) throw galat_('TIDAK_ADA', 'Batch tidak ada di gudang asal.'); if (q <= 0) throw tolak_('Qty', 'Harus lebih dari 0.'); if (p.Dari === p.Ke || !DB.get('Gudang', p.Ke)) throw tolak_('Ke', 'Pilih gudang tujuan yang berbeda.');
  var no = nomor_('TRF').no; mutasi_(ctx, { Jenis: 'Transfer', Item_ID: p.Item_ID, Gudang_ID: p.Dari, No_Batch: p.No_Batch, Qty: -q, Ref_Tipe: 'TRF', Ref_No: no }); mutasi_(ctx, { Jenis: 'Transfer', Item_ID: p.Item_ID, Gudang_ID: p.Ke, No_Batch: p.No_Batch, Qty: q, Ref_Tipe: 'TRF', Ref_No: no }); audit_(ctx, 'Ubah', 'Transfer stok', no, null, p); return { no: no };
}
/* Cocokkan ringkasan dengan ledger; selisih dicatat sebagai error kritis */
function rekonsiliasiStok_() {
  var sh = sheet_('Stok_Mutasi'), n = sh.getLastRow(), k = skema_('Stok_Mutasi').kol, i = k.indexOf('Item_ID'), g = k.indexOf('Gudang_ID'), b = k.indexOf('No_Batch'), q = k.indexOf('Qty'), m = {}; if (n < 2) return 0;
  sh.getRange(2, 1, n - 1, k.length).getValues().forEach(function (r) { var id = r[i] + '|' + r[g] + '|' + r[b]; m[id] = (m[id] || 0) + num_(r[q]); });
  var beda = 0; DB.all('Stok_Saldo').forEach(function (s) { if (Math.abs((m[s.Saldo_ID] || 0) - s.Qty) > 0.001) { beda++; if (beda <= 5) catatError_('Kritis', 'Rekonsiliasi stok', s.Saldo_ID + ': ringkasan ' + s.Qty + ', ledger ' + bulat_(m[s.Saldo_ID] || 0, 3), ''); } }); return beda;
}

/* ---------- Surat Jalan ---------- */
function soSiapKirim_() {
  var st = stokMap_(), h = DB.cari('Sales_Order_H', function (s) { return ['Disetujui', 'Diproduksi', 'Sebagian Dikirim'].indexOf(s.Status) > -1; }), ids = {}; h.forEach(function (s) { ids[s.SO_ID] = 1; });
  return { so: ringkas_(h, 'SO_ID No_SO Customer_ID Tgl_Kirim_Janji Status'), d: ringkas_(DB.cari('Sales_Order_D', function (d) { return ids[d.SO_ID] && !d.Hapus && d.Qty > d.Qty_Kirim + 1e-6; }).map(function (d) { var o = Object.assign({}, d); o.Stok = (st[d.Item_ID] || {}).ada || 0; return o; }), 'Detail_ID SO_ID Item_ID Qty Qty_Kirim Satuan Stok') };
}
function simpanDo_(ctx, p) {
  var h = p.h || {}, so = DB.get('Sales_Order_H', h.SO_ID); if (!so || ['Disetujui', 'Diproduksi', 'Sebagian Dikirim'].indexOf(so.Status) < 0) throw tolak_('SO_ID', 'Pilih Sales Order yang siap dikirim.'); var st = stokMap_(), c = DB.get('Customer', so.Customer_ID) || {};
  var d = (p.d || []).filter(function (x) { return num_(x.Qty) > 0; }).map(function (x) { var s = DB.get('Sales_Order_D', x.SO_D_ID), q = num_(x.Qty); if (!s || s.SO_ID !== so.SO_ID) throw galat_('VALIDATION', 'Baris tidak sesuai dengan Sales Order.'); var it = DB.get('Item', s.Item_ID), ada = (st[s.Item_ID] || {}).ada || 0; if (q > s.Qty - s.Qty_Kirim + 1e-6) throw galat_('VALIDATION', it.Kode_Item + ': jumlah melebihi sisa order (' + angka_(s.Qty - s.Qty_Kirim) + ').'); if (q > ada + 1e-6) throw galat_('STOK', 'Stok ' + it.Kode_Item + ' yang lulus QC hanya ' + angka_(ada) + ' ' + it.Satuan + ', tidak cukup untuk ' + angka_(q) + '.'); return { Detail_ID: x.Detail_ID, SO_D_ID: s.Detail_ID, Item_ID: s.Item_ID, Qty: q, Satuan: s.Satuan, Batch: [] }; });
  if (!d.length) throw galat_('VALIDATION', 'Isi jumlah minimal satu barang.');
  var row = simpanHeader_(ctx, 'DO', p.id, { SO_ID: so.SO_ID, Customer_ID: so.Customer_ID, Kendaraan: h.Kendaraan || '', Pengemudi: h.Pengemudi || '', Alamat_Kirim: h.Alamat_Kirim || c.Alamat || '', Catatan: h.Catatan || '' }, p.ver); simpanDetail_('Delivery_Order_D', 'DO_ID', row.DO_ID, d);
  var o = { id: row.DO_ID, no: row.No_DO, status: 'Draft' }; if (p.kirim) o = Object.assign(o, kirimDo_(ctx, { id: o.id })); return o;
}
/* Kirim → stok keluar + draf AR Invoice (PRD 4.6) */
function kirimDo_(ctx, p) {
  wajibHak_(ctx, 'do', 'U'); var r = cekDraf_('DO', p.id), so = DB.get('Sales_Order_H', r.SO_ID), d = detail_('Delivery_Order_D', 'DO_ID', p.id);
  d.forEach(function (x) { var s = DB.get('Sales_Order_D', x.SO_D_ID), it = DB.get('Item', x.Item_ID); if (x.Qty > s.Qty - s.Qty_Kirim + 1e-6) throw galat_('VALIDATION', it.Kode_Item + ': jumlah melebihi sisa order.'); var k = keluarFifo_(ctx, x.Item_ID, x.Qty, 'DO', r.No_DO); DB.ubah('Delivery_Order_D', x.Detail_ID, { Batch: k.batch }); DB.ubah('Sales_Order_D', s.Detail_ID, { Qty_Kirim: bulat_(s.Qty_Kirim + x.Qty, 3) }); });
  DB.ubah('Delivery_Order_H', p.id, { Status: 'Terkirim', Tgl_Kirim: hariIni_() }, ctx); audit_(ctx, 'Ubah', 'Surat Jalan terkirim', r.No_DO); var ar = arDariDo_(ctx, DB.get('Delivery_Order_H', p.id), so); segarkanSo_(ctx, so.SO_ID); cekTitikPesan_(ctx, d.map(function (x) { return x.Item_ID; }));
  var c = DB.get('Customer', so.Customer_ID); if (c) notif_('BARANG_DIKIRIM', { nama: c.PIC || c.Nama_Customer, email: c.Email, hp: c.Telepon }, { nomor: r.No_DO, so: so.No_SO, link: tautanCek_('DO', p.id) }, p.id); return { status: 'Terkirim', ar: ar.No_AR, arId: ar.AR_ID };
}
function tautanCek_(jenis, id) { var u = String(konfig_('APP_URL')).replace(/[#?].*$/, '').replace(/\/+$/, ''); return u ? u + '/#/cek/' + kodeVerif_(jenis, id) : ''; }

/* ===== Penjualan.gs ===== */
/* ============================================================================
 * Penjualan.gs — Leads, Estimasi Biaya, Quotation, Sales Order, Project
 * ========================================================================== */
function aksiPenjualan_() {
  var K_QUO = 'Quotation_ID No_Quotation Tanggal Customer_ID Berlaku_Sampai Total_Nilai Mata_Uang Kurs Status Sales_PIC', K_SO = 'SO_ID No_SO Tanggal Customer_ID Project_ID Total_Nilai Mata_Uang Kurs Tgl_Kirim_Janji Status Sales_PIC';
  return {
    'lead.list': { f: 'lead', fn: function () { return ringkas_(DB.all('Leads').slice().reverse().slice(0, 1000), 'Lead_ID Tanggal Perusahaan Kontak Telepon Email Sumber Kebutuhan Nilai_Potensi Tahap PIC Catatan Diubah_Pada'); } },
    'lead.simpan': { f: 'lead', h: 'TU', tulis: true, fn: simpanLead_ },
    'estimasi.list': { f: 'estimasi', fn: function (ctx, p) { return daftarDok_('Cost_Estimation', 'Estimasi_ID No_Estimasi Tanggal Customer_ID Item_ID Qty Biaya_Material Biaya_Tenaga Biaya_Overhead HPP_Unit Margin_Persen Harga_Usulan Kelayakan Spesifikasi Status Diubah_Pada', p); } },
    'estimasi.simpan': { f: 'estimasi', h: 'TU', tulis: true, fn: simpanEstimasi_ },
    'estimasi.hitung': { f: 'estimasi', fn: function (ctx, p) { var b = biayaUnit_(p.item); return { material: b.material, tenaga: b.tenaga, mesin: b.mesin, bom: !!bomAktif_(p.item) }; } },
    'quotation.list': { f: 'quotation', fn: function (ctx, p) { return daftarDok_('Quotation_H', K_QUO, p); } },
    'quotation.get': { f: 'quotation', fn: function (ctx, p) { return bungkusDok_('QUO', p.id, { so: DB.cari('Sales_Order_H', function (s) { return s.Quotation_ID === p.id && s.Status !== 'Dibatalkan'; }).map(function (s) { return [s.SO_ID, s.No_SO]; }) }); } },
    'quotation.simpan': { f: 'quotation', h: 'TU', tulis: true, fn: simpanQuotation_ },
    'quotation.ajukan': { f: 'quotation', h: 'TU', tulis: true, fn: function (ctx, p) { cekDraf_('QUO', p.id); return ajukan_(ctx, 'QUO', p.id, p); } },
    'quotation.hasil': { f: 'quotation', h: 'U', tulis: true, fn: hasilQuotation_ },
    'quotation.batal': { f: 'quotation', h: 'UH', tulis: true, fn: function (ctx, p) { batalkan_(ctx, 'QUO', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Disetujui', 'Terkirim']); return true; } },
    'so.list': { f: 'so', fn: function (ctx, p) { return daftarDok_('Sales_Order_H', K_SO, p); } },
    'so.get': { f: 'so', fn: ambilSo_ },
    'so.simpan': { f: 'so', h: 'TU', tulis: true, fn: simpanSo_ },
    'so.ajukan': { f: 'so', h: 'TU', tulis: true, fn: function (ctx, p) { cekDraf_('SO', p.id); return ajukan_(ctx, 'SO', p.id, p); } },
    'so.batal': { f: 'so', h: 'UH', tulis: true, fn: batalSo_ },
    'project.list': { f: 'project', fn: daftarProject_ },
    'project.get': { f: 'project', fn: ambilProject_ },
    'project.simpan': { f: 'project', h: 'TU', tulis: true, fn: simpanProject_ }
  };
}
var TAHAP_LEAD = ['Baru', 'Dihubungi', 'Penawaran', 'Menang', 'Kalah'];
function simpanLead_(ctx, p) {
  var r = ambil_(p, 'Perusahaan Kontak Telepon Email Sumber Kebutuhan Nilai_Potensi Tahap PIC Catatan'); wajib_(r, { Perusahaan: 'Perusahaan' });
  r.Nilai_Potensi = Math.max(0, num_(r.Nilai_Potensi)); r.Tahap = TAHAP_LEAD.indexOf(r.Tahap) > -1 ? r.Tahap : 'Baru'; r.PIC = r.PIC || ctx.u.User_ID;
  if (p.Lead_ID) { var l = Object.assign({}, DB.get('Leads', p.Lead_ID)); cekVersi_(l, p.ver); audit_(ctx, 'Ubah', 'Lead', r.Perusahaan, l, DB.ubah('Leads', p.Lead_ID, r, ctx)); return { id: p.Lead_ID }; }
  var id = idBaru_('LED'); DB.tambah('Leads', Object.assign({ Lead_ID: id, Tanggal: hariIni_() }, r), ctx); audit_(ctx, 'Tambah', 'Lead', r.Perusahaan, null, r); return { id: id };
}
function simpanEstimasi_(ctx, p) {
  var r = ambil_(p, 'Customer_ID Item_ID Qty Biaya_Material Biaya_Tenaga Biaya_Overhead Margin_Persen Kelayakan Spesifikasi'); wajib_(r, { Item_ID: 'Item', Qty: 'Jumlah' });
  if (!DB.get('Item', r.Item_ID)) throw tolak_('Item_ID', 'Item tidak terdaftar.');
  ['Qty', 'Biaya_Material', 'Biaya_Tenaga', 'Biaya_Overhead', 'Margin_Persen'].forEach(function (k) { r[k] = num_(r[k]); if (r[k] < 0) throw tolak_(k, 'Tidak boleh negatif.'); }); if (r.Qty <= 0) throw tolak_('Qty', 'Harus lebih dari 0.'); if (r.Margin_Persen >= 100) throw tolak_('Margin_Persen', 'Margin harus di bawah 100%.');
  r.HPP_Unit = bulat_(r.Biaya_Material + r.Biaya_Tenaga + r.Biaya_Overhead); r.Harga_Usulan = bulat_(r.HPP_Unit / (1 - r.Margin_Persen / 100), 0); r.Kelayakan = r.Kelayakan || 'Layak'; r.Status = 'Selesai'; r.Departemen = ctx.u.Departemen;
  if (p.Estimasi_ID) { var l = Object.assign({}, DB.get('Cost_Estimation', p.Estimasi_ID)); cekVersi_(l, p.ver); audit_(ctx, 'Ubah', 'Estimasi', l.No_Estimasi, l, DB.ubah('Cost_Estimation', p.Estimasi_ID, r, ctx)); return { id: p.Estimasi_ID }; }
  var n = nomor_('EST'); DB.tambah('Cost_Estimation', Object.assign({ Estimasi_ID: n.id, No_Estimasi: n.no, Tanggal: hariIni_() }, r), ctx); audit_(ctx, 'Tambah', 'Estimasi', n.no, null, r); return { id: n.id, no: n.no };
}
function cekCustomer_(id) { var c = DB.get('Customer', id); if (!c) throw tolak_('Customer_ID', 'Pilih customer.'); if (c.Status !== 'Aktif') throw tolak_('Customer_ID', c.Nama_Customer + ' berstatus nonaktif.'); return c; }
function kurs_(h) { var m = h.Mata_Uang || 'IDR', k = m === 'IDR' ? 1 : num_(h.Kurs); if (m !== 'IDR' && k <= 0) throw tolak_('Kurs', 'Isi kurs ke Rupiah.'); return { Mata_Uang: m, Kurs: k }; }
function cekTanggalDok_(t) { if (t && !tglSah_(t)) throw tolak_('Tanggal', 'Tanggal tidak valid.'); if (t && t > hariIni_()) throw tolak_('Tanggal', 'Tanggal tidak boleh melebihi hari ini.'); return t || hariIni_(); }
function lampiran_(l) { return (Array.isArray(l) ? l : []).slice(0, 10).map(function (x) { return { id: String(x.id || ''), nama: String(x.nama || '').slice(0, 120) }; }).filter(function (x) { return DB.get('Berkas', x.id); }); }
function simpanQuotation_(ctx, p) {
  var h = p.h || {}; cekCustomer_(h.Customer_ID); var d = barisBarang_(p.d, 'Detail_ID'), tgl = cekTanggalDok_(h.Tanggal), sampai = h.Berlaku_Sampai || tglTambah_(tgl, 30);
  if (sampai < tgl) throw tolak_('Berlaku_Sampai', 'Tidak boleh lebih awal dari tanggal quotation.');
  var isi = Object.assign({ Tanggal: tgl, Customer_ID: h.Customer_ID, Lead_ID: h.Lead_ID || '', Estimasi_ID: h.Estimasi_ID || '', Berlaku_Sampai: sampai, Sales_PIC: h.Sales_PIC || ctx.u.User_ID, Departemen: ctx.u.Departemen, Catatan: h.Catatan || '', Lampiran: lampiran_(h.Lampiran) }, kurs_(h), hitungTotal_(d, ppn_()));
  var row = simpanHeader_(ctx, 'QUO', p.id, isi, p.ver); simpanDetail_('Quotation_D', 'Quotation_ID', row.Quotation_ID, d);
  var o = { id: row.Quotation_ID, no: row.No_Quotation, status: row.Status }; if (p.ajukan) o.status = ajukan_(ctx, 'QUO', o.id).status; return o;
}
function hasilQuotation_(ctx, p) {
  var q = DB.get('Quotation_H', p.id); if (!q) throw galat_('TIDAK_ADA', 'Quotation tidak ditemukan.');
  var boleh = { Terkirim: ['Disetujui'], Menang: ['Disetujui', 'Terkirim'], Kalah: ['Disetujui', 'Terkirim'] }[p.hasil]; if (!boleh || boleh.indexOf(q.Status) < 0) throw galat_('KONFLIK', 'Quotation berstatus ' + q.Status + ' tidak bisa ditandai ' + p.hasil + '.');
  DB.ubah('Quotation_H', p.id, p.hasil === 'Kalah' ? { Status: 'Kalah', Alasan_Tolak: String(p.catatan || '').slice(0, 500) } : { Status: p.hasil }, ctx); audit_(ctx, 'Ubah', 'Quotation ' + p.hasil, q.No_Quotation);
  if (q.Lead_ID && DB.get('Leads', q.Lead_ID)) DB.ubah('Leads', q.Lead_ID, { Tahap: p.hasil === 'Terkirim' ? 'Penawaran' : p.hasil }, ctx);
  return { status: p.hasil };
}
function simpanSo_(ctx, p) {
  var h = p.h || {}; cekCustomer_(h.Customer_ID); var tgl = cekTanggalDok_(h.Tanggal); if (!tglSah_(h.Tgl_Kirim_Janji)) throw tolak_('Tgl_Kirim_Janji', 'Tanggal kirim janji wajib diisi.');
  if (h.Tgl_Kirim_Janji < tgl) throw tolak_('Tgl_Kirim_Janji', 'Tanggal kirim tidak boleh lebih awal dari tanggal order.');
  var d = barisBarang_(p.d, 'Detail_ID'); if (h.Quotation_ID) { var q = DB.get('Quotation_H', h.Quotation_ID); if (!q || ['Menang', 'Disetujui', 'Terkirim'].indexOf(q.Status) < 0) throw tolak_('Quotation_ID', 'Quotation belum disetujui atau sudah ditutup.'); }
  var isi = Object.assign({ Tanggal: tgl, Customer_ID: h.Customer_ID, Quotation_ID: h.Quotation_ID || '', No_PO_Customer: h.No_PO_Customer || '', Tgl_Kirim_Janji: h.Tgl_Kirim_Janji, Sales_PIC: h.Sales_PIC || ctx.u.User_ID, Departemen: ctx.u.Departemen, Catatan: h.Catatan || '', Lampiran: lampiran_(h.Lampiran) }, kurs_(h), hitungTotal_(d, ppn_()));
  if (h.Project_ID) isi.Project_ID = h.Project_ID;
  var row = simpanHeader_(ctx, 'SO', p.id, isi, p.ver); simpanDetail_('Sales_Order_D', 'SO_ID', row.SO_ID, d);
  if (h.Quotation_ID && DB.get('Quotation_H', h.Quotation_ID).Status !== 'Menang') hasilQuotation_(ctx, { id: h.Quotation_ID, hasil: 'Menang' });
  var o = { id: row.SO_ID, no: row.No_SO, status: row.Status }; if (p.ajukan) o.status = ajukan_(ctx, 'SO', o.id).status; return o;
}
/* SO disetujui → draf Project + usulan MPS (PRD 4.6) */
function soDisetujui_(ctx, so) {
  var d = detail_('Sales_Order_D', 'SO_ID', so.SO_ID), c = DB.get('Customer', so.Customer_ID) || {}, pid = so.Project_ID, i1 = DB.get('Item', d[0].Item_ID) || {}, kurs = so.Kurs || 1;
  var rap = d.reduce(function (s, b) { var x = biayaUnit_(b.Item_ID); return s + (x.material + x.tenaga + x.mesin) * b.Qty; }, 0), dpp = (so.Subtotal - so.Diskon) * kurs;
  if (!pid) {
    var n = nomor_('PRJ'); pid = n.id;
    DB.tambah('Project', { Project_ID: pid, No_Project: n.no, Nama_Project: i1.Nama_Item + (d.length > 1 ? ' + ' + (d.length - 1) + ' item' : '') + ' — ' + c.Nama_Customer, SO_ID: so.SO_ID, Customer_ID: so.Customer_ID, PIC: '', Tgl_Mulai: hariIni_(), Tgl_Selesai: so.Tgl_Kirim_Janji, Nilai_Kontrak: bulat_(dpp), Budget: bulat_(rap > 0 ? rap * 1.05 : dpp * 0.75, 0), Status: 'Draft' }, ctx);
    DB.ubah('Sales_Order_H', so.SO_ID, { Project_ID: pid }, ctx); siapkanProject_(ctx, pid, rap);
  }
  d.forEach(function (b) {
    if (!bomAktif_(b.Item_ID)) return; var m = nomor_('MPS'), selesai = tglTambah_(so.Tgl_Kirim_Janji, -2); if (selesai < hariIni_()) selesai = hariIni_();
    var mulai = tglTambah_(selesai, -7); if (mulai < hariIni_()) mulai = hariIni_();
    DB.tambah('MPS', { MPS_ID: m.id, No_MPS: m.no, SO_ID: so.SO_ID, Project_ID: pid, Item_Produk_ID: b.Item_ID, Qty: b.Qty, Tgl_Mulai: mulai, Tgl_Selesai: selesai, Status: 'Usulan' }, ctx);
  });
  DB.cari('Users', function (u) { return u.Departemen === 'PPIC' && u.Status === 'Aktif'; }).forEach(function (u) { lonceng_(u.User_ID, 'SO baru siap dijadwalkan', so.No_SO + ' · ' + c.Nama_Customer, '#/mps', 'produksi'); });
}
function ambilSo_(ctx, p) {
  var o = bungkusDok_('SO', p.id); o.mps = DB.cari('MPS', function (m) { return m.SO_ID === p.id; }); o.wo = DB.cari('Work_Order_H', function (w) { return w.SO_ID === p.id; }).map(function (w) { return ambil_(w, 'WO_ID No_WO Item_Produk_ID Qty_Target Qty_Selesai Status'); });
  o.do = DB.cari('Delivery_Order_H', function (w) { return w.SO_ID === p.id; }).map(function (w) { return ambil_(w, 'DO_ID No_DO Tanggal Status'); }); o.ar = boleh_(ctx, 'ar', 'L') ? DB.cari('AR_Invoice', function (w) { return w.SO_ID === p.id; }).map(function (w) { return ambil_(w, 'AR_ID No_AR Total_Nilai Diterima Status'); }) : [];
  return o;
}
function batalSo_(ctx, p) {
  if (DB.satu('Work_Order_H', function (w) { return w.SO_ID === p.id && ['Berjalan', 'Menunggu QC', 'Selesai'].indexOf(w.Status) > -1; })) throw galat_('KONFLIK', 'Produksi untuk SO ini sudah berjalan. Selesaikan atau batalkan Work Order-nya dahulu.');
  batalkan_(ctx, 'SO', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Disetujui']);
  DB.cari('MPS', function (m) { return m.SO_ID === p.id && m.Status !== 'Selesai'; }).forEach(function (m) { DB.ubah('MPS', m.MPS_ID, { Status: 'Dibatalkan' }, ctx); });
  DB.cari('Work_Order_H', function (w) { return w.SO_ID === p.id && w.Status === 'Dijadwalkan'; }).forEach(function (w) { DB.ubah('Work_Order_H', w.WO_ID, { Status: 'Dibatalkan' }, ctx); });
  DB.cari('Project', function (x) { return x.SO_ID === p.id && x.Status !== 'Selesai'; }).forEach(function (x) { DB.ubah('Project', x.Project_ID, { Status: 'Dibatalkan' }, ctx); });
  return true;
}
/* Status SO mengikuti pengiriman & pembayaran */
function segarkanSo_(ctx, soId) {
  var so = DB.get('Sales_Order_H', soId); if (!so || ['Draft', 'Dibatalkan', 'Ditolak', 'Menunggu Approval'].indexOf(so.Status) > -1) return;
  var d = detail_('Sales_Order_D', 'SO_ID', soId), penuh = d.every(function (b) { return b.Qty_Kirim >= b.Qty - 1e-6; }), sebagian = d.some(function (b) { return b.Qty_Kirim > 0; }), ar = DB.cari('AR_Invoice', function (a) { return a.SO_ID === soId && a.Status !== 'Dibatalkan'; });
  var wo = DB.cari('Work_Order_H', function (w) { return w.SO_ID === soId; }), s = penuh ? (ar.length && ar.every(function (a) { return a.Status === 'Lunas'; }) ? 'Selesai' : 'Dikirim') : sebagian ? 'Sebagian Dikirim' : wo.some(function (w) { return ['Berjalan', 'Menunggu QC', 'Selesai'].indexOf(w.Status) > -1; }) ? 'Diproduksi' : 'Disetujui';
  if (s !== so.Status) DB.ubah('Sales_Order_H', soId, { Status: s }, ctx);
  if (so.Project_ID && DB.get('Project', so.Project_ID) && penuh && DB.get('Project', so.Project_ID).Status !== 'Selesai') DB.ubah('Project', so.Project_ID, { Status: 'Selesai' }, ctx);
}

/* ---------- Project & biaya aktual ---------- */
/* Nilai setengah jadi yang dibuat Work Order lain di project yang sama. Biayanya sudah tercatat di WO asalnya, jadi tidak dihitung dua kali. */
function bahanAntarWo_() {
  var P = {}, m = {}; DB.all('Work_Order_H').forEach(function (w) { P[w.WO_ID] = w.Project_ID; }); DB.all('Work_Order_D').forEach(function (d) { if (!P[d.WO_ID]) return; (d.Batch_Terpakai || []).forEach(function (x) { var b = DB.get('Batch', x.b); if (b && b.Asal_Tipe === 'WO' && b.Asal_ID !== d.WO_ID && P[b.Asal_ID] === P[d.WO_ID]) m[d.WO_ID] = (m[d.WO_ID] || 0) + x.q * b.Harga_Satuan; }); }); return m;
}
function biayaProject_(ringan) {                                      // {project: {material,tenaga,overhead,lain,total,target,jadi,pg,rc,ev}} — pg/rc = progres aktual/rencana 0–1; ev = nilai hasil 0–1
  var m = {}, baru = function (id) { return m[id] = m[id] || { material: 0, tenaga: 0, overhead: 0, lain: 0, target: 0, jadi: 0, mulai: 0, total: 0, pg: 0, rc: null, ev: 0 }; }, antar = bahanAntarWo_(); DB.all('Work_Order_H').forEach(function (w) {
    if (!w.Project_ID || w.Status === 'Dibatalkan') return; var x = baru(w.Project_ID);
    x.material += Math.max(0, w.Biaya_Material_Aktual - (antar[w.WO_ID] || 0)); x.tenaga += w.Biaya_Tenaga_Aktual; x.overhead += w.Biaya_Overhead_Aktual; 
    if (!w.WO_Induk_ID && w.Jenis !== 'Rework') { x.target += w.Qty_Target; if (w.Tgl_Mulai_Aktual) x.mulai += w.Qty_Target; x.jadi += Math.min(w.Qty_Target, w.Qty_Selesai); }
  });
  DB.all('Kas_Bank').forEach(function (k) { if (k.Project_ID) baru(k.Project_ID).lain += k.Jenis === 'Keluar' ? k.Nilai : -k.Nilai; }); Object.keys(m).forEach(function (id) { var x = m[id]; x.total = x.material + x.tenaga + x.overhead + x.lain; x.pg = x.target ? x.jadi / x.target : 0; }); if (ringan) return m;
  var w = kelompok_(DB.cari('WBS', function (r) { return !r.Hapus; }), 'Project_ID'), au = Object.keys(w).length ? progresSumber_() : {}, t = hariIni_(); Object.keys(w).forEach(function (id) { var x = baru(id), y = totalWbs_(w[id], au[id], t); x.pg = y.aktual / 100; x.rc = y.rencana / 100; }); 
  /* Bahan baku keluar di awal Work Order, jadi nilai hasilnya dihitung saat WO dimulai; sisanya mengikuti progres. Tanpa ini project berjalan selalu tampak boros. */
  var rm = {}; DB.all('Project_RAP').forEach(function (r) { if (!r.Hapus && r.Kategori === 'Material') rm[r.Project_ID] = (rm[r.Project_ID] || 0) + r.Nilai; });
  Object.keys(m).forEach(function (id) { var r = DB.get('Project', id), x = m[id], b = r ? r.Budget : 0, k = Math.min(rm[id] || 0, b); if (r && r.Status === 'Selesai') { x.pg = 1; x.rc = 1; x.ev = 1; return; } x.ev = k > 0 ? (k * (x.target ? x.mulai / x.target : x.pg) + (b - k) * x.pg) / b : x.pg; }); return m;
}
function daftarProject_(ctx, p) {
  var P = periode_(p, 365), b = biayaProject_(), rows = DB.cari('Project', function (r) { return P.isi(r.Dibuat_Pada) || (!p.dari && ['Selesai', 'Dibatalkan'].indexOf(r.Status) < 0); }).slice().reverse().map(function (r) { var x = b[r.Project_ID] || {}, o = Object.assign({}, r); o.Aktual = bulat_(x.total || 0, 0); o.Progres = Math.round((x.pg || 0) * 100); var k = kendali_(r, x.total === undefined ? { pg: 0, rc: null, ev: 0, total: 0 } : x); o.CPI = k.cpi === null ? '' : k.cpi; o.SPI = k.spi === null ? '' : k.spi; return o; });
  return ringkas_(rows, 'Project_ID No_Project Nama_Project SO_ID Customer_ID PIC Tgl_Mulai Tgl_Selesai Nilai_Kontrak Budget Aktual Progres CPI SPI Status Diubah_Pada');
}
function ambilProject_(ctx, p) {
  var r = DB.get('Project', p.id); if (!r) throw galat_('TIDAK_ADA', 'Project tidak ditemukan.'); var x = biayaProject_()[p.id] || { material: 0, tenaga: 0, overhead: 0, lain: 0, target: 0, jadi: 0, pg: 0, rc: null, ev: 0 };
  return lengkapiProject_(ctx, { h: r, biaya: x, wo: DB.cari('Work_Order_H', function (w) { return w.Project_ID === p.id; }).map(function (w) { return ambil_(w, 'WO_ID No_WO Jenis Item_Produk_ID Qty_Target Qty_Selesai Qty_Reject Status Biaya_Material_Aktual Biaya_Tenaga_Aktual Biaya_Overhead_Aktual'); }), po: boleh_(ctx, 'po', 'L') ? DB.cari('PO_H', function (w) { return w.Project_ID === p.id; }).map(function (w) { return ambil_(w, 'PO_ID No_PO Vendor_ID Total_Nilai Status'); }) : [] });
}
function simpanProject_(ctx, p) {
  var r = ambil_(p, 'Nama_Project Customer_ID PIC Tgl_Mulai Tgl_Selesai Nilai_Kontrak Budget Status Catatan'); wajib_(r, { Nama_Project: 'Nama project' }); r.Nilai_Kontrak = Math.max(0, num_(r.Nilai_Kontrak)); r.Budget = Math.max(0, num_(r.Budget));
  if (r.Tgl_Mulai && r.Tgl_Selesai && r.Tgl_Selesai < r.Tgl_Mulai) throw tolak_('Tgl_Selesai', 'Tidak boleh lebih awal dari tanggal mulai.');
  if (['Draft', 'Berjalan', 'Selesai', 'Dibatalkan'].indexOf(r.Status) < 0) r.Status = 'Draft';
  if (p.Project_ID) { var l = Object.assign({}, DB.get('Project', p.Project_ID)); cekVersi_(l, p.ver); if (r.Budget > l.Budget) r.Alert_Budget = ''; audit_(ctx, 'Ubah', 'Project', l.No_Project, l, DB.ubah('Project', p.Project_ID, r, ctx)); return { id: p.Project_ID }; }
  var n = nomor_('PRJ'); DB.tambah('Project', Object.assign({ Project_ID: n.id, No_Project: n.no }, r), ctx); audit_(ctx, 'Tambah', 'Project', n.no, null, r); return { id: n.id, no: n.no };
}
/* Peringatan biaya melewati batas budget (F-21), sekali per project per kenaikan budget */
function cekBudgetProject_(ctx, pid) {
  var r = DB.get('Project', pid); if (!r || !r.Budget || r.Alert_Budget) return; var x = biayaProject_(true)[pid]; if (!x) return; var batas = num_(konfig_('BATAS_ALERT_BUDGET', 90));
  if (x.total < r.Budget * batas / 100) return; DB.ubah('Project', pid, { Alert_Budget: kini_() }, ctx);
  DB.cari('Users', function (u) { return u.Status === 'Aktif' && (u.Role_ID === 'DIREKSI' || u.Role_ID === 'MANAGER' && (u.Departemen === 'FIN' || u.Departemen === 'PPIC')); }).forEach(function (u) { notif_('COST_OVERRUN', { user: u }, { project: r.No_Project + ' ' + r.Nama_Project, aktual: rupiah_(x.total), budget: rupiah_(r.Budget), persen: Math.round(x.total / r.Budget * 100) + '%' }, pid, '#/project/' + pid); });
}

/* ===== Perencanaan.gs ===== */
/* ============================================================================
 * Perencanaan.gs — MPS, MRP bertahap, dan Work Order
 * ========================================================================== */
function aksiPerencanaan_() {
  return {
    'mps.list': { f: 'mps', fn: function (ctx, p) { return daftarDok_('MPS', 'MPS_ID No_MPS SO_ID Project_ID Item_Produk_ID Qty Tgl_Mulai Tgl_Selesai Status Catatan Diubah_Pada', p); } },
    'mps.simpan': { f: 'mps', h: 'TU', tulis: true, fn: simpanMps_ },
    'mps.jadwalkan': { f: 'mps', h: 'U', tulis: true, fn: jadwalkanMps_ },
    'mrp.hasil': { f: 'mrp', fn: hasilMrp_ },
    'mrp.jalankan': { f: 'mrp', h: 'TU', tulis: true, fn: jalankanMrp_ },
    'mrp.buatPr': { f: 'mrp', h: 'TU', tulis: true, fn: prDariMrp_ },
    'wo.list': { f: 'wo', fn: function (ctx, p) { return daftarDok_('Work_Order_H', 'WO_ID No_WO Jenis SO_ID Project_ID Item_Produk_ID Mesin_ID Qty_Target Qty_Selesai Qty_Reject Tgl_Mulai_Rencana Tgl_Selesai_Rencana Tgl_Mulai_Aktual Tgl_Selesai_Aktual Status Prioritas', p); } },
    'wo.get': { f: 'wo', fn: ambilWo_ },
    'wo.simpan': { f: 'wo', h: 'TU', tulis: true, fn: simpanWo_ },
    'wo.dariMps': { f: 'wo', h: 'T', tulis: true, fn: woDariMps_ },
    'wo.mulai': { f: ['wo', 'produksi'], h: 'TU', tulis: true, fn: function (ctx, p) { mulaiWo_(ctx, p.id); return true; } },
    'wo.selesai': { f: 'wo', h: 'U', tulis: true, fn: tutupWo_ },
    'wo.batal': { f: 'wo', h: 'UH', tulis: true, fn: function (ctx, p) { var w = batalkan_(ctx, 'WO', p.id, p.alasan, ['Dijadwalkan', 'Draft', 'Ditolak', 'Menunggu Approval']); if (w.MPS_ID && !w.WO_Induk_ID && DB.get('MPS', w.MPS_ID)) DB.ubah('MPS', w.MPS_ID, { Status: 'Dijadwalkan' }, ctx); return true; } }
  };
}
function simpanMps_(ctx, p) {
  var r = ambil_(p, 'SO_ID Project_ID Item_Produk_ID Qty Tgl_Mulai Tgl_Selesai Catatan'); wajib_(r, { Item_Produk_ID: 'Produk', Qty: 'Jumlah', Tgl_Mulai: 'Tanggal mulai', Tgl_Selesai: 'Tanggal selesai' }); r.Qty = num_(r.Qty);
  if (r.Qty <= 0) throw tolak_('Qty', 'Harus lebih dari 0.'); if (r.Tgl_Selesai < r.Tgl_Mulai) throw tolak_('Tgl_Selesai', 'Tidak boleh lebih awal dari tanggal mulai.'); if (!bomAktif_(r.Item_Produk_ID)) throw tolak_('Item_Produk_ID', 'Produk ini belum punya BOM aktif.');
  if (p.MPS_ID) { var l = Object.assign({}, DB.get('MPS', p.MPS_ID)); cekVersi_(l, p.ver); if (['Usulan', 'Dijadwalkan'].indexOf(l.Status) < 0) throw galat_('KONFLIK', 'MPS berstatus ' + l.Status + ' tidak bisa diubah.'); audit_(ctx, 'Ubah', 'MPS', l.No_MPS, l, DB.ubah('MPS', p.MPS_ID, r, ctx)); return { id: p.MPS_ID }; }
  var n = nomor_('MPS'); DB.tambah('MPS', Object.assign({ MPS_ID: n.id, No_MPS: n.no, Status: 'Usulan' }, r), ctx); audit_(ctx, 'Tambah', 'MPS', n.no, null, r); return { id: n.id, no: n.no };
}
function jadwalkanMps_(ctx, p) {
  var n = 0; (p.ids || []).forEach(function (id) { var m = DB.get('MPS', id); if (!m || m.Status !== 'Usulan') return; DB.ubah('MPS', id, { Status: 'Dijadwalkan' }, ctx); audit_(ctx, 'Ubah', 'MPS dijadwalkan', m.No_MPS); if (m.Project_ID && (DB.get('Project', m.Project_ID) || {}).Status === 'Draft') DB.ubah('Project', m.Project_ID, { Status: 'Berjalan' }, ctx); n++; });
  if (!n) throw galat_('KONFLIK', 'Tidak ada MPS berstatus Usulan yang dipilih.'); return { jumlah: n };
}

/* ---------- MRP bertahap ----------
 * Tahap 1 menghitung kebutuhan bersih berjenjang (memakai stok & PO berjalan per level),
 * tahap berikutnya menulis hasil per potongan. Klien memanggil ulang sampai selesai. */
var MRP_POTONG = 200;
function kebutuhanMaterial_() {
  var st = stokMap_(), jalan = berjalan_(), sisaStok = {}, sisaPo = {}, out = {}, rute = {};
  var ada = function (i) { if (sisaStok[i] === undefined) { sisaStok[i] = (st[i] || {}).ada || 0; sisaPo[i] = jalan[i] || 0; } };
  var catat = function (i, q, tgl, prj) { var x = out[i] = out[i] || { butuh: 0, kurang: 0, tgl: tgl, prj: prj }; x.butuh += q; if (tgl < x.tgl) x.tgl = tgl; return x; };
  var butuh = function (i, q, tgl, prj, dalam) {
    if (q <= 0 || dalam > 8) return; ada(i); var x = catat(i, q, tgl, prj), s = Math.min(sisaStok[i], q); sisaStok[i] -= s; q -= s; var po = Math.min(sisaPo[i], q); sisaPo[i] -= po; q -= po; if (q <= 1e-9) return;
    var k = komponen_(i); if (!k.length) { x.kurang += q; return; }
    k.forEach(function (c) { butuh(c.Item_Komponen_ID, q * c.Qty_Per_Unit * (1 + c.Scrap_Persen / 100), tglTambah_(tgl, -1), prj, dalam + 1); });
  };
  DB.cari('MPS', function (m) { return m.Status === 'Dijadwalkan'; }).sort(function (a, b) { return a.Tgl_Mulai < b.Tgl_Mulai ? -1 : 1; }).forEach(function (m) {
    komponen_(m.Item_Produk_ID).forEach(function (c) { butuh(c.Item_Komponen_ID, m.Qty * c.Qty_Per_Unit * (1 + c.Scrap_Persen / 100), m.Tgl_Mulai, m.Project_ID, 1); });
  });
  DB.cari('Work_Order_H', function (w) { return w.Status === 'Dijadwalkan' && w.Jenis !== 'Rework'; }).forEach(function (w) {     // WO belum mulai: material belum diambil
    detail_('Work_Order_D', 'WO_ID', w.WO_ID).forEach(function (d) { butuh(d.Item_ID, d.Qty_Rencana, String(w.Tgl_Mulai_Rencana).slice(0, 10), w.Project_ID, 5); });
  });
  return Object.keys(out).map(function (i) { var x = out[i], it = DB.get('Item', i) || {}; return { i: i, b: bulat_(x.butuh, 3), s: bulat_((st[i] || {}).ada || 0, 3), p: bulat_(jalan[i] || 0, 3), k: bulat_(x.kurang, 3), t: x.tgl, o: tglTambah_(x.tgl, -num_(it.Lead_Time_Hari)), v: it.Vendor_Utama_ID || '', j: x.prj || '' }; }).sort(function (a, b) { return b.k > 0 ? 1 : a.k > 0 ? -1 : 0; });
}
/* Barang dalam perjalanan: sisa PO + PR yang belum jadi PO */
function berjalan_() {
  var m = {}, tambah = function (i, q) { if (q > 0) m[i] = (m[i] || 0) + q; };
  var po = peta_(DB.all('PO_H'), 'PO_ID'), pr = peta_(DB.all('PR_H'), 'PR_ID');
  DB.all('PO_D').forEach(function (d) { var h = po[d.PO_ID]; if (h && !d.Hapus && ['Menunggu Approval', 'Disetujui', 'Sebagian Diterima', 'Draft'].indexOf(h.Status) > -1) tambah(d.Item_ID, d.Qty - d.Qty_Terima); });
  DB.all('Work_Order_H').forEach(function (w) { if (w.WO_Induk_ID && ['Dijadwalkan', 'Berjalan', 'Menunggu QC'].indexOf(w.Status) > -1) tambah(w.Item_Produk_ID, w.Qty_Target); });   // setengah jadi yang sedang dibuat
  DB.all('PR_D').forEach(function (d) { var h = pr[d.PR_ID]; if (h && !d.Hapus && ['Draft', 'Menunggu Approval', 'Disetujui', 'Sebagian PO'].indexOf(h.Status) > -1) tambah(d.Item_ID, d.Qty - d.Qty_PO); });
  return m;
}
function jalankanMrp_(ctx, p) {
  var st = p.lanjut ? CacheX.get('mrp_state') : null;
  if (!st) { st = { run: 'RUN-' + Date.now().toString(36), n: 0, rows: kebutuhanMaterial_(), oleh: ctx.u.Nama_Lengkap }; DB.cari('MRP_Result', function (r) { return r.Status === 'Aktif'; }).forEach(function (r) { DB.ubah('MRP_Result', r.MRP_ID, { Status: 'Lama' }); }); }
  /* Baris hasil lama dipakai ulang supaya tabel tidak membengkak setiap kali MRP dijalankan */
  var bekas = DB.cari('MRP_Result', function (r) { return r.Status === 'Lama'; }), potong = st.rows.slice(st.n, st.n + (num_(p.potong) || MRP_POTONG));
  potong.forEach(function (x, i) {
    var o = { Run_ID: st.run, Item_ID: x.i, Qty_Kebutuhan: x.b, Qty_Stok: x.s, Qty_PO: x.p, Qty_Kurang: x.k, Tgl_Butuh: x.t, Tgl_Pesan: x.o, Vendor_ID: x.v, Project_ID: x.j, PR_ID: '', Status: 'Aktif', Dibuat_Pada: kini_() };
    if (bekas[i]) DB.ubah('MRP_Result', bekas[i].MRP_ID, o); else { o.MRP_ID = idBaru_('MRP'); DB.tambah('MRP_Result', o); }
  });
  st.n += potong.length; var selesai = st.n >= st.rows.length;
  if (selesai) { CacheService.getScriptCache().remove('mrp_state'); setProp_('MRP_TERAKHIR', kini_() + '|' + ctx.u.Nama_Lengkap); audit_(ctx, 'Tambah', 'MRP dijalankan', st.run, null, { item: st.rows.length }); }
  else CacheX.put('mrp_state', st, 3600);
  return { selesai: selesai, diproses: st.n, total: st.rows.length };
}
function hasilMrp_() {
  var t = String(prop_('MRP_TERAKHIR')).split('|'), o = ringkas_(DB.cari('MRP_Result', function (r) { return r.Status === 'Aktif'; }), 'MRP_ID Item_ID Qty_Kebutuhan Qty_Stok Qty_PO Qty_Kurang Tgl_Butuh Tgl_Pesan Vendor_ID Project_ID PR_ID'); o.terakhir = t[0]; o.oleh = t[1] || ''; o.jadwal = DB.cari('MPS', function (m) { return m.Status === 'Dijadwalkan'; }).length; return o;
}
function prDariMrp_(ctx, p) {
  var rows = (p.ids || []).map(function (id) { return DB.get('MRP_Result', id); }).filter(function (r) { return r && r.Status === 'Aktif' && r.Qty_Kurang > 0 && !r.PR_ID; });
  if (!rows.length) throw galat_('KONFLIK', 'Item terpilih tidak kekurangan atau sudah dibuatkan PR.');
  var butuh = rows.reduce(function (m, r) { return r.Tgl_Butuh < m ? r.Tgl_Butuh : m; }, rows[0].Tgl_Butuh), prj = rows.every(function (r) { return r.Project_ID === rows[0].Project_ID; }) ? rows[0].Project_ID : '';
  var pr = buatPr_(ctx, { Sumber: 'MRP', Tgl_Butuh: butuh < hariIni_() ? hariIni_() : butuh, Project_ID: prj, Departemen: 'PPIC', Catatan: 'Dibuat otomatis dari hasil MRP' }, rows.map(function (r) { return { Item_ID: r.Item_ID, Qty: Math.ceil(r.Qty_Kurang * 100) / 100, Vendor_ID: r.Vendor_ID }; }));
  rows.forEach(function (r) { DB.ubah('MRP_Result', r.MRP_ID, { PR_ID: pr.PR_ID }); });
  return { id: pr.PR_ID, no: pr.No_PR };
}

/* ---------- Work Order ---------- */
function buatWo_(ctx, isi, material) {
  var n = nomor_('WO'), it = DB.get('Item', isi.Item_Produk_ID), w = DB.tambah('Work_Order_H', Object.assign({ WO_ID: n.id, No_WO: n.no, Jenis: 'Normal', Prioritas: 'Normal', Status: 'Draft', Departemen: ctx.u.Departemen }, isi), ctx), i = 0;
  (material || komponen_(isi.Item_Produk_ID).map(function (c) { return { Item_ID: c.Item_Komponen_ID, Qty_Rencana: bulat_(isi.Qty_Target * c.Qty_Per_Unit * (1 + c.Scrap_Persen / 100), 3), Satuan: c.Satuan }; })).forEach(function (m) { DB.tambah('Work_Order_D', { Detail_ID: n.id + '-' + pad_(++i, 2), WO_ID: n.id, Item_ID: m.Item_ID, Qty_Rencana: m.Qty_Rencana, Satuan: m.Satuan, Batch_Terpakai: [] }); });
  var b = biayaUnit_(isi.Item_Produk_ID); DB.ubah('Work_Order_H', n.id, { Total_Nilai: bulat_((b.material + b.tenaga + b.mesin) * isi.Qty_Target, 0) });
  audit_(ctx, 'Tambah', 'Work Order', n.no, null, { item: it.Kode_Item, qty: isi.Qty_Target }); return w;
}
function mesinUtama_(itemId) { var r = routing_(itemId).filter(function (x) { return x.Mesin_ID; }); return r.length ? r[r.length - 1].Mesin_ID : ''; }
function simpanWo_(ctx, p) {
  var h = p.h || p, r = ambil_(h, 'Item_Produk_ID Mesin_ID Qty_Target Tgl_Mulai_Rencana Tgl_Selesai_Rencana Prioritas Catatan SO_ID Project_ID'); r.Qty_Target = num_(r.Qty_Target);
  wajib_(r, { Item_Produk_ID: 'Produk', Tgl_Mulai_Rencana: 'Mulai rencana', Tgl_Selesai_Rencana: 'Selesai rencana' }); if (r.Qty_Target <= 0) throw tolak_('Qty_Target', 'Harus lebih dari 0.');
  r.Tgl_Mulai_Rencana = String(r.Tgl_Mulai_Rencana).replace('T', ' ').slice(0, 16); r.Tgl_Selesai_Rencana = String(r.Tgl_Selesai_Rencana).replace('T', ' ').slice(0, 16); if (r.Tgl_Selesai_Rencana <= r.Tgl_Mulai_Rencana) throw tolak_('Tgl_Selesai_Rencana', 'Harus setelah waktu mulai.');
  if (p.id) {
    var w = DB.get('Work_Order_H', p.id); if (!w) throw galat_('TIDAK_ADA', 'Work Order tidak ditemukan.'); cekVersi_(w, p.ver); var l = Object.assign({}, w);
    if (['Draft', 'Dijadwalkan', 'Ditolak'].indexOf(w.Status) < 0) r = ambil_(r, 'Mesin_ID Tgl_Mulai_Rencana Tgl_Selesai_Rencana Prioritas Catatan');            // sudah berjalan: hanya jadwal & mesin
    else if (r.Qty_Target !== w.Qty_Target && w.Jenis !== 'Rework') detail_('Work_Order_D', 'WO_ID', p.id).forEach(function (d) { DB.ubah('Work_Order_D', d.Detail_ID, { Qty_Rencana: bulat_(d.Qty_Rencana / w.Qty_Target * r.Qty_Target, 3) }); });
    delete r.Item_Produk_ID; audit_(ctx, 'Ubah', 'Work Order', w.No_WO, l, DB.ubah('Work_Order_H', p.id, r, ctx)); return { id: p.id, no: w.No_WO };
  }
  wajibHak_(ctx, 'wo', 'T'); if (!bomAktif_(r.Item_Produk_ID)) throw tolak_('Item_Produk_ID', 'Produk ini belum punya BOM aktif.');
  r.Mesin_ID = r.Mesin_ID || mesinUtama_(r.Item_Produk_ID); var b = buatWo_(ctx, r); ajukan_(ctx, 'WO', b.WO_ID); return { id: b.WO_ID, no: b.No_WO };
}
/* MPS → WO barang jadi + WO barang setengah jadi yang stoknya kurang */
function woDariMps_(ctx, p) {
  var m = DB.get('MPS', p.id); if (!m) throw galat_('TIDAK_ADA', 'MPS tidak ditemukan.'); if (m.Status !== 'Dijadwalkan') throw galat_('KONFLIK', 'Jadwalkan MPS ini terlebih dahulu.');
  var st = stokMap_(), dibuat = [];
  var buat = function (item, qty, mulai, selesai, induk) {
    var w = buatWo_(ctx, { Item_Produk_ID: item, Mesin_ID: mesinUtama_(item), Qty_Target: bulat_(qty, 3), Tgl_Mulai_Rencana: mulai + ' 07:00', Tgl_Selesai_Rencana: selesai + ' 17:00', SO_ID: m.SO_ID, Project_ID: m.Project_ID, MPS_ID: m.MPS_ID, WO_Induk_ID: induk || '' }); dibuat.push(w.No_WO); ajukan_(ctx, 'WO', w.WO_ID);
    komponen_(item).forEach(function (c) { if (!bomAktif_(c.Item_Komponen_ID)) return; var butuh = qty * c.Qty_Per_Unit * (1 + c.Scrap_Persen / 100), ada = (st[c.Item_Komponen_ID] || {}).ada || 0, kurang = Math.ceil(butuh - ada); if (st[c.Item_Komponen_ID]) st[c.Item_Komponen_ID].ada = Math.max(0, ada - butuh); if (kurang > 0) { var s2 = tglTambah_(mulai, -1), m2 = tglTambah_(mulai, -3), h = hariIni_(); buat(c.Item_Komponen_ID, kurang, m2 < h ? h : m2, s2 < h ? h : s2, w.WO_ID); } });
    return w;
  };
  var utama = buat(m.Item_Produk_ID, m.Qty, m.Tgl_Mulai, m.Tgl_Selesai, ''); DB.ubah('MPS', m.MPS_ID, { Status: 'WO Dibuat' }, ctx);
  return { id: utama.WO_ID, no: utama.No_WO, jumlah: dibuat.length };
}
/* Mulai WO → material keluar gudang FIFO per batch (PRD 4.6) */
function mulaiWo_(ctx, id) {
  var w = DB.get('Work_Order_H', id); if (!w) throw galat_('TIDAK_ADA', 'Work Order tidak ditemukan.'); if (w.Status !== 'Dijadwalkan') throw galat_('KONFLIK', w.No_WO + ' berstatus ' + w.Status + '.');
  var d = detail_('Work_Order_D', 'WO_ID', id), st = stokMap_(), kurang = d.filter(function (x) { return ((st[x.Item_ID] || {}).ada || 0) < x.Qty_Rencana - 1e-6; }), biaya = 0;
  if (kurang.length) throw galat_('STOK', 'Material belum cukup untuk memulai ' + w.No_WO + ': ' + kurang.map(function (x) { var i = DB.get('Item', x.Item_ID); return i.Kode_Item + ' butuh ' + angka_(x.Qty_Rencana) + ', tersedia ' + angka_((st[x.Item_ID] || {}).ada || 0) + ' ' + i.Satuan; }).join('; ') + '.');
  d.forEach(function (x) { var pakai = keluarFifo_(ctx, x.Item_ID, x.Qty_Rencana, 'WO', w.No_WO); biaya += pakai.nilai; DB.ubah('Work_Order_D', x.Detail_ID, { Qty_Aktual: x.Qty_Rencana, Batch_Terpakai: pakai.batch }); });
  DB.ubah('Work_Order_H', id, { Status: 'Berjalan', Tgl_Mulai_Aktual: kini_(), Biaya_Material_Aktual: bulat_(biaya) }, ctx); audit_(ctx, 'Ubah', 'Work Order dimulai', w.No_WO);
  if (w.Project_ID && (DB.get('Project', w.Project_ID) || {}).Status === 'Draft') DB.ubah('Project', w.Project_ID, { Status: 'Berjalan' }, ctx);
  if (w.SO_ID) segarkanSo_(ctx, w.SO_ID); if (w.Project_ID) cekBudgetProject_(ctx, w.Project_ID); cekTitikPesan_(ctx, d.map(function (x) { return x.Item_ID; }));
}
/* Produksi WO selesai → tugas inspeksi akhir otomatis */
function tutupWo_(ctx, p) {
  var w = DB.get('Work_Order_H', p.id); if (!w) throw galat_('TIDAK_ADA', 'Work Order tidak ditemukan.'); if (w.Status !== 'Berjalan') throw galat_('KONFLIK', w.No_WO + ' berstatus ' + w.Status + '.'); if (w.Qty_Selesai <= 0) throw galat_('VALIDATION', 'Belum ada hasil produksi yang dilaporkan.');
  var it = DB.get('Item', w.Item_Produk_ID); DB.ubah('Work_Order_H', w.WO_ID, { Status: 'Menunggu QC', Tgl_Selesai_Aktual: kini_() }, ctx);
  var q = buatTugasQc_(ctx, { Jenis: it.Kategori === 'FG' ? 'OQC' : 'IPQC', Ref_Tipe: 'WO', Ref_ID: w.WO_ID, Item_ID: w.Item_Produk_ID, Qty_Lot: w.Qty_Selesai }); audit_(ctx, 'Ubah', 'Work Order selesai produksi', w.No_WO); return { qc: q.QC_ID };
}
function ambilWo_(ctx, p) {
  var o = bungkusDok_('WO', p.id), st = stokMap_(); o.routing = routing_(o.h.Item_Produk_ID); o.stok = {}; o.d.forEach(function (d) { o.stok[d.Item_ID] = (st[d.Item_ID] || {}).ada || 0; });
  o.laporan = DB.cari('Production_Report', function (r) { return r.WO_ID === p.id; }).slice(-100).reverse().map(function (r) { return ambil_(r, 'Report_ID Tanggal Shift Proses_Routing Mesin_ID Operator_ID Jam_Mulai Jam_Selesai Qty_Good Qty_Reject Kode_Defect Jam_Downtime Catatan'); });
  o.qc = DB.cari('QC_Inspection', function (q) { return q.Ref_ID === p.id; }).map(function (q) { return ambil_(q, 'QC_ID No_QC Jenis Qty_Lot Keputusan Status Tanggal No_Batch'); }); o.anak = DB.cari('Work_Order_H', function (w) { return w.WO_Induk_ID === p.id || w.WO_Asal_ID === p.id; }).map(function (w) { return ambil_(w, 'WO_ID No_WO Jenis Item_Produk_ID Qty_Target Qty_Selesai Status'); });
  return o;
}

/* ===== Produksi.gs ===== */
/* ============================================================================
 * Produksi.gs — data lantai pabrik, laporan hasil, downtime, papan mesin, OEE
 * ========================================================================== */
function aksiProduksi_() {
  return {
    'pabrik.data': { f: ['wo', 'produksi', 'qc', 'grn'], fn: dataPabrik_ },
    'pabrik.wo': { f: ['wo', 'produksi'], fn: function (ctx, p) { var w = cariWo_(p.kode); return kartuWo_(w); } },
    'produksi.lapor': { f: 'produksi', h: 'TU', tulis: true, fn: laporProduksi_ },
    'produksi.downtime': { f: 'produksi', h: 'TU', tulis: true, fn: laporDowntime_ },
    'produksi.pantau': { f: 'produksi', fn: pantau_ },
    'produksi.list': { f: 'produksi', fn: function (ctx, p) { var P = periode_(p, 30); return ringkas_(DB.cari('Production_Report', function (r) { return P.isi(r.Tanggal); }).slice().reverse().slice(0, 2000), 'Report_ID Tanggal Shift WO_ID Proses_Routing Mesin_ID Operator_ID Jam_Mulai Jam_Selesai Qty_Good Qty_Reject Kode_Defect Jam_Downtime Catatan Dibuat_Pada'); } },
    'downtime.list': { f: 'produksi', fn: function (ctx, p) { var P = periode_(p, 30); return ringkas_(DB.cari('Downtime_Log', function (r) { return P.isi(r.Tanggal); }).slice().reverse().slice(0, 2000), 'Downtime_ID Tanggal Shift Mesin_ID WO_ID Alasan Jam_Mulai Jam_Selesai Menit Operator_ID Catatan Foto Dibuat_Pada'); } }
  };
}
function menitJam_(j) { var p = String(j || '0:0').split(':'); return (+p[0] || 0) * 60 + (+p[1] || 0); }
function selisihMenit_(a, b) { var d = menitJam_(b) - menitJam_(a); return d < 0 ? d + 1440 : d; }
function shiftDari_(jam) { var m = menitJam_(jam), s = konfigDaftar_('SHIFT'), h = s[0] || ['1', '07:00', '15:00']; s.forEach(function (x) { var a = menitJam_(x[1]), b = menitJam_(x[2]); if (a < b ? m >= a && m < b : m >= a || m < b) h = x; }); return h; }
function waktuKlien_(t) { var n = Number(t), kini = Date.now(); if (!n || n > kini + 6e5 || n < kini - 4 * 864e5) n = kini; var s = Utilities.formatDate(new Date(n), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm'); return { tgl: s.slice(0, 10), jam: s.slice(11) }; }
function cariWo_(kode) {
  kode = String(kode || '').trim(); var m = kode.match(/WO-\d{4}-\d+/i); if (m) kode = m[0].toUpperCase();
  var w = DB.get('Work_Order_H', kode) || DB.satu('Work_Order_H', function (r) { return r.No_WO.toUpperCase() === kode.toUpperCase(); }); if (!w) throw galat_('TIDAK_ADA', 'Work Order "' + kode.slice(0, 40) + '" tidak ditemukan.'); return w;
}
function progresProses_(w) {
  var r = routing_(w.Item_Produk_ID), lap = DB.cari('Production_Report', function (x) { return x.WO_ID === w.WO_ID; }), rej = jumlah_(lap, 'Qty_Reject'); if (!r.length) r = [{ Nama_Proses: 'Produksi', Mesin_ID: w.Mesin_ID, Urutan: 10, Menit_Per_Unit: 0 }];
  return r.map(function (x, i) { var g = jumlah_(lap.filter(function (l) { return l.Proses_Routing === x.Nama_Proses; }), 'Qty_Good'); return { nama: x.Nama_Proses, mesin: x.Mesin_ID, good: g, sisa: Math.max(0, bulat_(w.Qty_Target - rej - g, 3)), akhir: i === r.length - 1 }; });
}
function kartuWo_(w) {
  var i = DB.get('Item', w.Item_Produk_ID) || {}, lap = DB.cari('Production_Report', function (x) { return x.WO_ID === w.WO_ID; }), st = stokMap_(), kurang = w.Status === 'Dijadwalkan' ? detail_('Work_Order_D', 'WO_ID', w.WO_ID).filter(function (d) { return ((st[d.Item_ID] || {}).ada || 0) < d.Qty_Rencana - 1e-6; }).length : 0;
  return { id: w.WO_ID, no: w.No_WO, item: w.Item_Produk_ID, nama: i.Nama_Item, satuan: i.Satuan, mesin: w.Mesin_ID, target: w.Qty_Target, jadi: w.Qty_Selesai, reject: w.Qty_Reject, status: w.Status, mulai: w.Tgl_Mulai_Rencana, selesai: w.Tgl_Selesai_Rencana, prioritas: w.Prioritas, jenis: w.Jenis, proses: progresProses_(w), kurang: kurang, terakhir: lap.length ? lap[lap.length - 1].Tanggal + ' ' + lap[lap.length - 1].Jam_Selesai : '' };
}
function dataPabrik_(ctx) {
  var t = hariIni_(), besok = tglTambah_(t, 1), w = DB.cari('Work_Order_H', function (r) { return r.Status === 'Berjalan' || r.Status === 'Dijadwalkan' && String(r.Tgl_Mulai_Rencana).slice(0, 10) <= besok; }).sort(function (a, b) { return a.Status !== b.Status ? (a.Status === 'Berjalan' ? -1 : 1) : a.Tgl_Mulai_Rencana < b.Tgl_Mulai_Rencana ? -1 : 1; }).slice(0, 60);
  var saya = DB.cari('Production_Report', function (r) { return r.Operator_ID === ctx.u.User_ID && r.Tanggal >= tglTambah_(t, -1); });
  var o = { wo: boleh_(ctx, 'wo', 'L') ? w.map(kartuWo_) : [], laporan: saya.slice(-20).reverse().map(function (r) { return ambil_(r, 'Report_ID Tanggal Shift WO_ID Proses_Routing Jam_Mulai Jam_Selesai Qty_Good Qty_Reject'); }), shift: konfig_('SHIFT'), qc: [], hari: t };
  if (boleh_(ctx, 'qc', 'T')) o.qc = DB.cari('QC_Inspection', function (q) { return q.Status === 'Menunggu'; }).map(function (q) { return ambil_(q, 'QC_ID No_QC Jenis Item_ID No_Batch Qty_Lot Tanggal Ref_ID'); });
  return o;
}
function laporProduksi_(ctx, p) {
  if (p.kunci) { var ada = DB.satu('Production_Report', function (r) { return r.Kunci_Klien === p.kunci; }); if (ada) return { id: ada.Report_ID, ulang: true }; }     // kiriman ulang dari antrean offline
  var w = cariWo_(p.wo), g = num_(p.good), rj = num_(p.reject), dt = num_(p.downtime), wk = waktuKlien_(p.waktu); if (g < 0 || rj < 0 || dt < 0) throw galat_('VALIDATION', 'Jumlah tidak boleh negatif.'); if (g + rj <= 0 && dt <= 0) throw tolak_('good', 'Isi jumlah hasil produksi.');
  if (rj > 0 && !p.defect) throw tolak_('defect', 'Pilih kode defect untuk barang reject.'); if (['Dijadwalkan', 'Berjalan'].indexOf(w.Status) < 0) throw galat_('KONFLIK', w.No_WO + ' berstatus ' + w.Status + ', tidak bisa dilaporkan lagi.');
  if (w.Status === 'Dijadwalkan') { mulaiWo_(ctx, w.WO_ID); w = DB.get('Work_Order_H', w.WO_ID); }
  var pr = progresProses_(w), x = pr.filter(function (a) { return a.nama === p.proses; })[0] || pr.filter(function (a) { return p.mesin && a.mesin === p.mesin; })[0] || pr[pr.length - 1]; if (g + rj > x.sisa + 1e-6) throw tolak_('good', 'Jumlah melebihi sisa target proses ' + x.nama + ' (' + angka_(x.sisa) + ').');
  var sh = shiftDari_(wk.jam), selesai = /^\d{1,2}:\d{2}$/.test(p.selesai || '') ? pad_(p.selesai, 5) : wk.jam, akhir = DB.cari('Production_Report', function (r) { return r.Operator_ID === ctx.u.User_ID && r.Tanggal === wk.tgl && r.Shift === sh[0]; }).slice(-1)[0], mulai = /^\d{1,2}:\d{2}$/.test(p.mulai || '') ? pad_(p.mulai, 5) : akhir ? akhir.Jam_Selesai : sh[1];
  var menit = selisihMenit_(mulai, selesai); if (menit > 720) throw tolak_('mulai', 'Jam selesai harus setelah jam mulai (maksimal 12 jam).'); if (dt * 60 > menit && menit > 0) throw tolak_('downtime', 'Downtime melebihi lama kerja (' + bulat_(menit / 60, 1) + ' jam).');
  var mesin = p.mesin || x.mesin || w.Mesin_ID, m = DB.get('Mesin', mesin) || {}, e = DB.get('Employee', ctx.u.Employee_ID) || {}, tenaga = menit / 60 * (e.Tarif_Jam || num_(konfig_('TARIF_TENAGA_JAM', 45000))), oh = menit / 60 * num_(m.Tarif_Jam);
  var id = 'LPR-' + wk.tgl.slice(0, 4) + '-' + pad_(urut_('LPR-' + wk.tgl.slice(0, 4)), 5);
  DB.tambah('Production_Report', { Report_ID: id, Tanggal: wk.tgl, Shift: sh[0], WO_ID: w.WO_ID, Proses_Routing: x.nama, Mesin_ID: mesin, Operator_ID: ctx.u.User_ID, Jam_Mulai: mulai, Jam_Selesai: selesai, Menit_Kerja: menit, Qty_Good: g, Qty_Reject: rj, Kode_Defect: rj > 0 ? p.defect : '', Jam_Downtime: dt, Biaya: bulat_(tenaga + oh, 0), Catatan: String(p.catatan || '').slice(0, 500), Kunci_Klien: p.kunci || '', Dibuat_Pada: kini_() });
  var jadi = w.Qty_Selesai + (x.akhir ? g : 0), reject = w.Qty_Reject + rj;
  DB.ubah('Work_Order_H', w.WO_ID, { Qty_Selesai: bulat_(jadi, 3), Qty_Reject: bulat_(reject, 3), Biaya_Tenaga_Aktual: bulat_(w.Biaya_Tenaga_Aktual + tenaga, 0), Biaya_Overhead_Aktual: bulat_(w.Biaya_Overhead_Aktual + oh, 0) }, ctx);
  jurnalWip_(ctx, w, bulat_(tenaga + oh, 0), '5-1410', 'Tenaga & mesin ' + w.No_WO);
  audit_(ctx, 'Tambah', 'Laporan produksi', w.No_WO, null, { proses: x.nama, good: g, reject: rj });
  if (jadi > 0 && jadi + reject >= w.Qty_Target - 1e-6) tutupWo_(ctx, { id: w.WO_ID }); if (w.Project_ID) cekBudgetProject_(ctx, w.Project_ID); return { id: id, wo: kartuWo_(DB.get('Work_Order_H', w.WO_ID)) };
}
function laporDowntime_(ctx, p) {
  if (p.kunci && DB.satu('Downtime_Log', function (r) { return r.Kunci_Klien === p.kunci; })) return { ulang: true };
  var al = konfigDaftar_('ALASAN_DOWNTIME').filter(function (a) { return a[0] === p.alasan; })[0], m = DB.get('Mesin', p.mesin), wk = waktuKlien_(p.waktu); if (!al) throw tolak_('alasan', 'Pilih alasan downtime.'); if (!m) throw tolak_('mesin', 'Pilih mesin.'); if (!/^\d{1,2}:\d{2}$/.test(p.mulai || '') || !/^\d{1,2}:\d{2}$/.test(p.selesai || '')) throw tolak_('mulai', 'Isi jam mulai dan selesai.');
  var menit = selisihMenit_(p.mulai, p.selesai); if (!menit || menit > 720) throw tolak_('selesai', 'Jam selesai harus setelah jam mulai (maksimal 12 jam).'); var id = 'DWT-' + wk.tgl.slice(0, 4) + '-' + pad_(urut_('DWT-' + wk.tgl.slice(0, 4)), 5);
  DB.tambah('Downtime_Log', { Downtime_ID: id, Tanggal: wk.tgl, Shift: shiftDari_(p.mulai)[0], Mesin_ID: m.Mesin_ID, WO_ID: p.wo || '', Alasan: al[0], Jam_Mulai: pad_(p.mulai, 5), Jam_Selesai: pad_(p.selesai, 5), Menit: menit, Foto: lampiran_(p.foto), Operator_ID: ctx.u.User_ID, Catatan: String(p.catatan || '').slice(0, 500), Kunci_Klien: p.kunci || '', Dibuat_Pada: kini_() });
  if (al[0] === 'RUSAK') DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'PROD' && u.Role_ID !== 'OPERATOR'; }).forEach(function (u) { lonceng_(u.User_ID, 'Mesin ' + m.Kode_Mesin + ' rusak', p.mulai + '–' + p.selesai + ' · ' + ctx.u.Nama_Lengkap, '#/produksi', 'bahaya'); });
  audit_(ctx, 'Tambah', 'Downtime', m.Kode_Mesin, null, { alasan: al[1], menit: menit }); return { id: id };
}
/* Papan produksi: jadwal mesin + umpan laporan + pareto downtime */
function pantau_(ctx, p) {
  var dari = tglSah_(p.dari) ? p.dari : hariIni_(), sampai = tglSah_(p.sampai) ? p.sampai : dari, P = periode_({ dari: dari, sampai: sampai });
  var w = DB.cari('Work_Order_H', function (r) { if (['Dibatalkan', 'Draft', 'Ditolak', 'Menunggu Approval'].indexOf(r.Status) > -1) return false; var a = (r.Tgl_Mulai_Aktual || r.Tgl_Mulai_Rencana).slice(0, 10), b = (r.Tgl_Selesai_Aktual || r.Tgl_Selesai_Rencana).slice(0, 10); if (r.Status === 'Berjalan' && b < hariIni_()) b = hariIni_(); return a <= sampai && b >= dari; });
  var lap = DB.cari('Production_Report', function (r) { return P.isi(r.Tanggal); }), dt = DB.cari('Downtime_Log', function (r) { return P.isi(r.Tanggal); });
  return { dari: dari, sampai: sampai, mesin: DB.cari('Mesin', function (m) { return m.Status !== 'Nonaktif'; }).map(function (m) { return m.Mesin_ID; }), wo: ringkas_(w, 'WO_ID No_WO Jenis Item_Produk_ID Mesin_ID Qty_Target Qty_Selesai Status Tgl_Mulai_Rencana Tgl_Selesai_Rencana Tgl_Mulai_Aktual Tgl_Selesai_Aktual'), laporan: ringkas_(lap.slice().reverse().slice(0, 300), 'Report_ID Tanggal Shift WO_ID Proses_Routing Mesin_ID Operator_ID Jam_Selesai Qty_Good Qty_Reject Kode_Defect Dibuat_Pada'), downtime: ringkas_(dt, 'Downtime_ID Tanggal Shift Mesin_ID Alasan Jam_Mulai Jam_Selesai Menit'), oee: oee_(P) };
}
/* OEE = Ketersediaan × Performa × Kualitas, dari laporan produksi & log downtime (perhitungan harian ada di Kinerja.gs) */
function oee_(P) {
  var g = kelompok_(harianOee_(P.dari, P.sampai), 'Mesin_ID');
  return Object.keys(g).map(function (id) { var o = hitungOee_(g[id]); return { mesin: id, a: o.a, p: o.p, q: o.q, oee: o.oee || 0, menit: o.menit, down: o.down, good: o.good, reject: o.reject }; }).sort(function (a, b) { return b.oee - a.oee; });
}

/* ===== Proyek.gs ===== */
/* ============================================================================
 * Proyek.gs — PMO lanjutan: struktur pekerjaan (WBS), kurva S, RAP per kategori,
 * dan kendali biaya (CPI, SPI, perkiraan biaya akhir). Biaya aktual tetap
 * berasal dari Work Order dan kas, tidak diketik ulang.
 * ========================================================================== */
function aksiProyek_() {
  return {
    'project.wbsSusun': { f: 'project', h: 'TU', tulis: true, fn: susunWbs_ },
    'project.wbsSimpan': { f: 'project', h: 'TU', tulis: true, fn: simpanWbs_ },
    'project.wbsProgres': { f: 'project', h: 'TU', tulis: true, fn: progresWbs_ },
    'project.wbsHapus': { f: 'project', h: 'U', tulis: true, fn: hapusWbs_ },
    'project.rapSimpan': { f: 'project', h: 'TU', tulis: true, fn: simpanRap_ },
    'project.rapUsul': { f: 'project', fn: usulRap_ }
  };
}
var KATEGORI_RAP = ['Material', 'Tenaga Kerja', 'Overhead', 'Biaya Langsung Lain'];
var SUMBER_WBS = { MANUAL: 'Diisi manual', PO: 'Otomatis: barang diterima', WO: 'Otomatis: hasil Work Order', QC: 'Otomatis: Work Order lulus QC', KIRIM: 'Otomatis: barang terkirim' };
function wbs_(pid) { return DB.cari('WBS', function (r) { return r.Project_ID === pid && !r.Hapus; }).sort(function (a, b) { return a.Urut - b.Urut || (a.Kode < b.Kode ? -1 : 1); }); }
/* Progres otomatis semua project, dihitung sekali: {project: {PO,WO,QC,KIRIM}} dalam 0–1 */
function progresSumber_() {
  var m = {}, x = function (p) { return m[p] = m[p] || { po: 0, tr: 0, tg: 0, jd: 0, wo: 0, qc: 0, so: 0, kr: 0 }; }, poP = {}, soP = {};
  DB.all('PO_H').forEach(function (r) { if (r.Project_ID && ['Draft', 'Ditolak', 'Dibatalkan'].indexOf(r.Status) < 0) poP[r.PO_ID] = r.Project_ID; }); DB.all('PO_D').forEach(function (d) { var p = poP[d.PO_ID]; if (!p || d.Hapus) return; var o = x(p), h = d.Harga || 1; o.po += d.Qty * h; o.tr += Math.min(d.Qty, d.Qty_Terima) * h; });
  DB.all('Work_Order_H').forEach(function (w) { if (!w.Project_ID || w.Status === 'Dibatalkan' || w.WO_Induk_ID || w.Jenis === 'Rework') return; var o = x(w.Project_ID); o.tg += w.Qty_Target; o.jd += Math.min(w.Qty_Target, w.Qty_Selesai); o.wo++; if (w.Status === 'Selesai') o.qc++; if (w.Tgl_Mulai_Aktual) o.mulai = 1; });
  DB.all('Sales_Order_H').forEach(function (s) { if (s.Project_ID) soP[s.SO_ID] = s.Project_ID; }); DB.all('Sales_Order_D').forEach(function (d) { var p = soP[d.SO_ID]; if (!p || d.Hapus) return; var o = x(p); o.so += d.Qty; o.kr += Math.min(d.Qty, d.Qty_Kirim); });
  Object.keys(m).forEach(function (p) { var o = m[p]; m[p] = { PO: o.po ? o.tr / o.po : o.mulai ? 1 : 0, WO: o.tg ? o.jd / o.tg : 0, QC: o.wo ? o.qc / o.wo : 0, KIRIM: o.so ? o.kr / o.so : 0 }; }); return m;
}
function progresTugas_(t, au) { return t.Sumber && t.Sumber !== 'MANUAL' ? Math.round(((au || {})[t.Sumber] || 0) * 100) : t.Progres; }
function rencanaTugas_(t, tgl) { if (!t.Tgl_Mulai || !t.Tgl_Selesai || tgl < t.Tgl_Mulai) return 0; if (tgl >= t.Tgl_Selesai) return 100; return (selisihHari_(t.Tgl_Mulai, tgl) + 1) / (selisihHari_(t.Tgl_Mulai, t.Tgl_Selesai) + 1) * 100; }
function daunWbs_(rows) { var induk = {}; rows.forEach(function (r) { if (r.Induk_ID) induk[r.Induk_ID] = 1; }); return rows.filter(function (r) { return !induk[r.WBS_ID]; }); }
/* {aktual, rencana} dalam persen tertimbang bobot */
function totalWbs_(rows, au, tgl) { var d = daunWbs_(rows), b = jumlah_(d, 'Bobot'), n = b ? function (r) { return r.Bobot / b; } : function () { return 1 / d.length; }; return { aktual: bulat_(d.reduce(function (s, r) { return s + n(r) * progresTugas_(r, au); }, 0), 1), rencana: bulat_(d.reduce(function (s, r) { return s + n(r) * rencanaTugas_(r, tgl); }, 0), 1) }; }

function susunWbs_(ctx, p) {
  var r = DB.get('Project', p.id); if (!r) throw galat_('TIDAK_ADA', 'Project tidak ditemukan.'); if (wbs_(p.id).length) throw galat_('KONFLIK', 'Project ini sudah punya WBS.'); if (!r.Tgl_Mulai || !r.Tgl_Selesai) throw galat_('VALIDATION', 'Isi tanggal mulai dan selesai project dahulu.');
  var L = Math.max(1, selisihHari_(r.Tgl_Mulai, r.Tgl_Selesai)), t = function (x) { return tglTambah_(r.Tgl_Mulai, Math.round(L * x)); };
  [['1', 'Engineering & BOM', 10, 0, 0.15, 'MANUAL'], ['2', 'Pengadaan material', 20, 0.08, 0.45, 'PO'], ['3', 'Produksi', 45, 0.3, 0.85, 'WO'], ['4', 'Pemeriksaan mutu', 10, 0.7, 0.92, 'QC'], ['5', 'Pengiriman & serah terima', 15, 0.88, 1, 'KIRIM']].forEach(function (x, i) { DB.tambah('WBS', { WBS_ID: idBaru_('WBS'), Project_ID: p.id, Kode: x[0], Nama: x[1], Urut: (i + 1) * 10, Bobot: x[2], Tgl_Mulai: t(x[3]), Tgl_Selesai: t(x[4]), Progres: 0, Sumber: x[5], PIC_ID: r.PIC || '', Status: 'Rencana' }, ctx); });
  audit_(ctx, 'Tambah', 'WBS standar', r.No_Project); return true;
}
function simpanWbs_(ctx, p) {
  var r = ambil_(p, 'Induk_ID Kode Nama Bobot Tgl_Mulai Tgl_Selesai Sumber PIC_ID Catatan'), pr = DB.get('Project', p.Project_ID); if (!pr) throw galat_('TIDAK_ADA', 'Project tidak ditemukan.'); wajib_(r, { Nama: 'Nama pekerjaan', Tgl_Mulai: 'Mulai', Tgl_Selesai: 'Selesai' }); if (r.Tgl_Selesai < r.Tgl_Mulai) throw tolak_('Tgl_Selesai', 'Tidak boleh lebih awal dari tanggal mulai.');
  r.Bobot = num_(r.Bobot); if (r.Bobot < 0 || r.Bobot > 100) throw tolak_('Bobot', 'Bobot 0 sampai 100.'); if (!SUMBER_WBS[r.Sumber]) r.Sumber = 'MANUAL'; var rows = wbs_(p.Project_ID), id = p.WBS_ID;
  if (r.Induk_ID) { var i = DB.get('WBS', r.Induk_ID); if (!i || i.Project_ID !== p.Project_ID || i.Induk_ID || i.WBS_ID === id) throw tolak_('Induk_ID', 'Pilih pekerjaan utama.'); if (id && rows.some(function (x) { return x.Induk_ID === id; })) throw tolak_('Induk_ID', 'Pekerjaan yang punya rincian tidak bisa dijadikan rincian.'); }
  var lain = daunWbs_(rows.filter(function (x) { return x.WBS_ID !== id; }).concat([Object.assign({ WBS_ID: id || '~' }, r)])), t = jumlah_(lain, 'Bobot'); if (t > 100.001) throw tolak_('Bobot', 'Total bobot menjadi ' + angka_(t) + '%. Maksimal 100%.');
  if (!r.Kode) { var sd = rows.filter(function (x) { return (x.Induk_ID || '') === (r.Induk_ID || ''); }).length + 1; r.Kode = r.Induk_ID ? DB.get('WBS', r.Induk_ID).Kode + '.' + sd : String(sd); }
  if (id) { var l = Object.assign({}, DB.get('WBS', id)); cekVersi_(l, p.ver); audit_(ctx, 'Ubah', 'WBS ' + pr.No_Project, r.Kode, l, DB.ubah('WBS', id, r, ctx)); }
  else { id = idBaru_('WBS'); var u = r.Induk_ID ? DB.get('WBS', r.Induk_ID).Urut + 0.01 * (rows.filter(function (x) { return x.Induk_ID === r.Induk_ID; }).length + 1) : (Math.floor(rows.reduce(function (m, x) { return Math.max(m, x.Urut); }, 0) / 10) + 1) * 10; DB.tambah('WBS', Object.assign({ WBS_ID: id, Project_ID: p.Project_ID, Urut: u, Progres: 0, Status: 'Rencana' }, r), ctx); audit_(ctx, 'Tambah', 'WBS ' + pr.No_Project, r.Kode, null, r); }
  return { id: id };
}
function progresWbs_(ctx, p) {
  var r = DB.get('WBS', p.id), n = num_(p.Progres), t = cekTanggalDok_(p.Tanggal); if (!r || r.Hapus) throw galat_('TIDAK_ADA', 'Pekerjaan tidak ditemukan.'); if (r.Sumber !== 'MANUAL') throw galat_('KONFLIK', 'Progres pekerjaan ini dihitung otomatis.'); if (n < 0 || n > 100) throw tolak_('Progres', 'Isi 0 sampai 100.'); if (daunWbs_(wbs_(r.Project_ID)).indexOf(r) < 0) throw galat_('KONFLIK', 'Isi progres di rincian pekerjaannya.');
  DB.ubah('WBS', r.WBS_ID, { Progres: n, Status: n >= 100 ? 'Selesai' : n > 0 ? 'Berjalan' : 'Rencana', Mulai_Aktual: n > 0 ? r.Mulai_Aktual || t : '', Selesai_Aktual: n >= 100 ? t : '' }, ctx); var tot = totalWbs_(wbs_(r.Project_ID), progresSumber_()[r.Project_ID], hariIni_());
  DB.tambah('WBS_Progres', { Log_ID: idBaru_('WPG'), WBS_ID: r.WBS_ID, Project_ID: r.Project_ID, Tanggal: t, Progres: n, Total: tot.aktual, Oleh: ctx.u.User_ID, Catatan: String(p.Catatan || '').slice(0, 300) }); audit_(ctx, 'Ubah', 'Progres WBS', r.Kode + ' ' + r.Nama, null, { progres: n }); return tot;
}
function hapusWbs_(ctx, p) { var r = DB.get('WBS', p.id); if (!r) throw galat_('TIDAK_ADA', 'Pekerjaan tidak ditemukan.'); if (wbs_(r.Project_ID).some(function (x) { return x.Induk_ID === r.WBS_ID; })) throw galat_('KONFLIK', 'Hapus rincian pekerjaannya dahulu.'); DB.ubah('WBS', r.WBS_ID, { Hapus: 'Y' }, ctx); audit_(ctx, 'Hapus', 'WBS', r.Kode + ' ' + r.Nama); return true; }
/* Progres otomatis dicatat harian supaya kurva S punya riwayat */
function catatProgresProject_() {
  kunci_(function () { var au = progresSumber_(), t = hariIni_(), akhir = {}; DB.all('WBS_Progres').forEach(function (r) { akhir[r.Project_ID] = r.Total; }); DB.cari('Project', function (r) { return r.Status === 'Berjalan'; }).forEach(function (r) { var w = wbs_(r.Project_ID); if (!w.length) return; var x = totalWbs_(w, au[r.Project_ID], t); if (x.aktual === akhir[r.Project_ID] || !x.aktual && akhir[r.Project_ID] === undefined) return; DB.tambah('WBS_Progres', { Log_ID: idBaru_('WPG'), Project_ID: r.Project_ID, Tanggal: t, Total: x.aktual, Catatan: 'Otomatis' }); }); });
}
function kurvaS_(r, rows, kini) {
  if (!rows.length) return null; var a = rows.reduce(function (m, x) { return x.Tgl_Mulai < m ? x.Tgl_Mulai : m; }, rows[0].Tgl_Mulai), b = rows.reduce(function (m, x) { return x.Tgl_Selesai > m ? x.Tgl_Selesai : m; }, rows[0].Tgl_Selesai), t = hariIni_(); if (kini.aktual < 100 && t > b && r.Status === 'Berjalan') b = t;
  var L = Math.max(1, selisihHari_(a, b)), n = Math.min(12, L), log = DB.cari('WBS_Progres', function (x) { return x.Project_ID === r.Project_ID; }).sort(function (x, y) { return x.Tanggal < y.Tanggal ? -1 : 1; }), lb = [], rc = [], ak = [];
  var titik = []; for (var i = 0; i <= n; i++) titik.push(Math.round(L * i / n)); var h = selisihHari_(a, t);   // titik terdekat digeser ke hari ini supaya garis aktual berhenti tepat di hari ini
  if (h > 0 && h < L) { var dk = 0; titik.forEach(function (x, j) { if (Math.abs(x - h) < Math.abs(titik[dk] - h)) dk = j; }); if (dk > 0 && dk < n) titik[dk] = h; else titik.splice(dk ? n : 1, 0, h); }
  for (i = 0; i < titik.length; i++) { var d = tglTambah_(a, titik[i]); lb.push(d); rc.push(totalWbs_(rows, null, d).rencana); if (d > t) { ak.push(null); continue; } var v = 0; log.forEach(function (x) { if (x.Tanggal <= d) v = x.Total; }); ak.push(d >= t ? kini.aktual : v); } return { label: lb, rencana: rc, aktual: ak };
}

/* ---------- RAP & kendali biaya ---------- */
function simpanRap_(ctx, p) {
  var r = DB.get('Project', p.Project_ID); if (!r) throw galat_('TIDAK_ADA', 'Project tidak ditemukan.'); var d = (p.d || []).filter(function (x) { return num_(x.Nilai) || x.Uraian; }).map(function (x, i) { if (KATEGORI_RAP.indexOf(x.Kategori) < 0) throw galat_('VALIDATION', 'Baris ' + (i + 1) + ': pilih kategori.'); if (num_(x.Nilai) <= 0) throw galat_('VALIDATION', 'Baris ' + (i + 1) + ': nilai harus lebih dari 0.'); return { RAP_ID: x.RAP_ID, Kategori: x.Kategori, Uraian: String(x.Uraian || x.Kategori).slice(0, 200), Nilai: bulat_(x.Nilai, 0) }; }); if (!d.length) throw galat_('VALIDATION', 'Isi minimal satu baris.');
  simpanDetail_('Project_RAP', 'Project_ID', p.Project_ID, d); var t = jumlah_(d, 'Nilai'), l = r.Budget; DB.ubah('Project', p.Project_ID, { Budget: t, Alert_Budget: t > l ? '' : r.Alert_Budget }, ctx); audit_(ctx, 'Ubah', 'RAP', r.No_Project, { Budget: l }, { Budget: t }); return { budget: t };
}
function usulRap_(ctx, p) {                                           // dari Sales Order × biaya BOM
  var r = DB.get('Project', p.id), o = { material: 0, tenaga: 0, mesin: 0 }; if (!r) throw galat_('TIDAK_ADA', 'Project tidak ditemukan.'); if (r.SO_ID) detail_('Sales_Order_D', 'SO_ID', r.SO_ID).forEach(function (d) { var b = biayaUnit_(d.Item_ID); o.material += b.material * d.Qty; o.tenaga += b.tenaga * d.Qty; o.mesin += b.mesin * d.Qty; });
  return [['Material', 'Bahan sesuai BOM', o.material], ['Tenaga Kerja', 'Jam kerja sesuai routing', o.tenaga], ['Overhead', 'Jam mesin sesuai routing', o.mesin]].filter(function (x) { return x[2] > 0; }).map(function (x) { return { Kategori: x[0], Uraian: x[1], Nilai: bulat_(x[2], 0) }; });
}
/* Project baru dari Sales Order langsung punya WBS standar dan RAP dari BOM */
function siapkanProject_(ctx, pid, rap) {
  if (!prop_('SS_HR_GA')) return; var r = DB.get('Project', pid); if (r.Tgl_Selesai > r.Tgl_Mulai) susunWbs_(ctx, { id: pid }); if (!(rap > 0)) return;
  var d = usulRap_(ctx, { id: pid }), t = jumlah_(d, 'Nilai'), c = r.Budget - t; if (c > 0) d.push({ Kategori: 'Biaya Langsung Lain', Uraian: 'Cadangan 5%', Nilai: c }); simpanDetail_('Project_RAP', 'Project_ID', pid, d);
}
/* CPI = nilai hasil ÷ biaya aktual · SPI = progres aktual ÷ progres rencana · EAC = perkiraan biaya saat selesai */
function kendali_(r, x) {
  var bac = r.Budget, ev = bac * x.ev, pv = x.rc === null ? null : bac * x.rc, ac = x.total, cpi = ac > 0 && ev > 0 ? ev / ac : null, spi = x.rc ? x.pg / x.rc : null, eac = cpi && bac ? Math.max(ac, bac / cpi) : null; if (r.Status === 'Selesai') eac = ac;
  return { bac: bac, ev: bulat_(ev, 0), pv: pv === null ? null : bulat_(pv, 0), ac: bulat_(ac, 0), cpi: cpi === null ? null : bulat_(cpi, 2), spi: spi === null ? null : bulat_(spi, 2), eac: eac === null ? null : bulat_(eac, 0), laba: eac === null ? null : bulat_(r.Nilai_Kontrak - eac, 0) };
}
function lengkapiProject_(ctx, o) {
  var r = o.h, rows = wbs_(r.Project_ID), au = progresSumber_()[r.Project_ID], t = hariIni_(); o.wbs = rows.map(function (w) { var y = ambil_(w, 'WBS_ID Induk_ID Kode Nama Bobot Tgl_Mulai Tgl_Selesai Mulai_Aktual Selesai_Aktual Sumber PIC_ID Catatan Diubah_Pada'); y.Progres = r.Status === 'Selesai' ? 100 : progresTugas_(w, au); y.Rencana = Math.round(rencanaTugas_(w, t)); return y; });
  o.wbs.forEach(function (w) { var a = o.wbs.filter(function (x) { return x.Induk_ID === w.WBS_ID; }); if (!a.length) return; w.induk = 1; var b = jumlah_(a, 'Bobot'); w.Bobot = b; w.Progres = Math.round(a.reduce(function (s, x) { return s + (b ? x.Bobot / b : 1 / a.length) * x.Progres; }, 0)); w.Rencana = Math.round(a.reduce(function (s, x) { return s + (b ? x.Bobot / b : 1 / a.length) * x.Rencana; }, 0)); });
  o.total = rows.length ? (r.Status === 'Selesai' ? { aktual: 100, rencana: 100 } : totalWbs_(rows, au, t)) : null; o.kurva = rows.length ? kurvaS_(r, daunWbs_(rows), o.total) : null; o.rap = DB.cari('Project_RAP', function (x) { return x.Project_ID === r.Project_ID && !x.Hapus; }).map(function (x) { return ambil_(x, 'RAP_ID Kategori Uraian Nilai'); }); o.evm = kendali_(r, o.biaya);
  o.kas = DB.cari('Kas_Bank', function (k) { return k.Project_ID === r.Project_ID; }).map(function (k) { return ambil_(k, 'Tanggal Kategori Keterangan Ref_No Jenis Nilai'); }).reverse().slice(0, 50); o.catatan = DB.cari('WBS_Progres', function (x) { return x.Project_ID === r.Project_ID && x.WBS_ID; }).slice(-15).reverse(); return o;
}

/* ===== Sistem.gs ===== */
/* ============================================================================
 * Sistem.gs — pemasangan sekali klik, pemicu waktu, berkas, konfigurasi,
 * audit log, kesehatan sistem, backup harian, arsip tahunan, verifikasi QR.
 *
 * YANG DIJALANKAN DARI EDITOR APPS SCRIPT:
 *   setupAplikasi()      → pasang / perbaiki (aman diulang)
 *   resetSandiAdmin()    → buat sandi baru untuk akun admin
 *   bersihkanCache()     → setelah mengedit data langsung di Google Sheets
 * ========================================================================== */
function setupAplikasi() {
  Logger.log('🚀 Memasang ' + APP_NAMA + ' v' + APP_VERSION + ' (2–4 menit, jangan ditutup)…');
  ['SESSION_SECRET', 'SANDI_PEPPER', 'QR_SECRET'].forEach(rahasia_);
  var P = PropertiesService.getScriptProperties(), root = prop_('FOLDER_ROOT') ? DriveApp.getFolderById(prop_('FOLDER_ROOT')) : DriveApp.createFolder(APP_NAMA.replace(/\s/g, '_') + '_FILES'); P.setProperty('FOLDER_ROOT', root.getId());
  [['SCM', '01_SCM'], ['QC', '02_QC'], ['FINANCE', '03_FINANCE'], ['SALES', '04_SALES'], ['PRODUKSI', '05_PRODUKSI'], ['HR', '06_HR'], ['GA', '07_GA'], ['ARSIP', '99_ARSIP']].forEach(function (f) { if (!prop_('FOLDER_' + f[0])) P.setProperty('FOLDER_' + f[0], root.createFolder(f[1]).getId()); });
  _PROP = null;
  Object.keys(DB_NAMA).forEach(function (d) {
    if (!prop_('SS_' + d)) { var s = SpreadsheetApp.create(DB_NAMA[d]); try { DriveApp.getFileById(s.getId()).moveTo(root); } catch (e) { } P.setProperty('SS_' + d, s.getId()); _PROP = null; }
    var ss = ss_(d); ss.setSpreadsheetTimeZone('Asia/Jakarta'); Object.keys(SKEMA).forEach(function (t) { if (SKEMA[t][0] === d) pastikanTabel_(ss, t); }); ss.getSheets().forEach(function (sh) { if (!SKEMA[sh.getName()] && /^(Sheet|Lembar)\s?1$/i.test(sh.getName()) && ss.getSheets().length > 1) ss.deleteSheet(sh); }); Logger.log('   ✔ ' + DB_NAMA[d]);
  });
  bersihkanCache(); _DB = {};                                          // kolom baru harus terbaca sebelum data awal diisi
  var sandi = kunci_(isiAwal_);
  pasangPemicu_();
  hangatkan_('setup');
  kunci_(function () { setProp_('SETUP_VERSI', APP_VERSION); });
  Logger.log('✅ Setup selesai. Folder: ' + root.getUrl());
  if (sandi) { Logger.log('🔐 AKUN ADMIN PERTAMA (catat sekarang, hanya tampil sekali)'); Logger.log('   Nama pengguna : admin'); Logger.log('   Kata sandi    : ' + sandi); Logger.log('   Anda diminta menggantinya saat pertama masuk.'); }
  else Logger.log('ℹ️ Akun admin sudah ada. Lupa sandi? Jalankan resetSandiAdmin.');
}
function pastikanTabel_(ss, t) {
  var s = skema_(t), sh = ss.getSheetByName(t) || ss.insertSheet(t), n = sh.getLastColumn(), head = n ? sh.getRange(1, 1, 1, n).getValues()[0].map(String) : [], baru = s.kol.filter(function (k) { return head.indexOf(k) < 0; }); if (!baru.length) return;
  var semua = head.filter(String).concat(baru); if (sh.getMaxColumns() < semua.length) sh.insertColumnsAfter(sh.getMaxColumns(), semua.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, semua.length).setValues([semua]).setFontWeight('bold').setBackground('#1E3A5F').setFontColor('#FFFFFF'); sh.setFrozenRows(1);
  baru.forEach(function (k) { sh.getRange(1, semua.indexOf(k) + 1, sh.getMaxRows(), 1).setNumberFormat(s.tipe[k] === 'n' ? '#,##0.###' : '@'); });       // teks tetap teks: nomor HP, tanggal, kode
  if (!head.length && sh.getMaxColumns() > semua.length) sh.deleteColumns(semua.length + 1, sh.getMaxColumns() - semua.length);
}
function isiAwal_() {
  ROLE_AWAL.forEach(function (r) { if (!DB.get('Roles', r[0])) DB.tambah('Roles', { Role_ID: r[0], Nama_Role: r[1], Mode: r[2], Dasbor: r[3], Keterangan: r[4], Status: 'Aktif' }); });
  FITUR.forEach(function (f) { ROLE_AWAL.forEach(function (r, i) { var id = r[0] + '|' + f[0]; if (!DB.get('Akses_Matrix', id)) DB.tambah('Akses_Matrix', { Akses_ID: id, Role_ID: r[0], Fitur: f[0], Hak: f[5][i], Lingkup: r[5] }); }); });
  var orang = ['absensi', 'cuti', 'kpi', 'training', 'maintenance', 'atk'], baku = ROLE_AWAL.map(function (r) { return r[0]; });          // role buatan sendiri: hak pribadi saja, sisanya diatur admin
  DB.all('Roles').forEach(function (r) { if (baku.indexOf(r.Role_ID) > -1) return; FITUR.forEach(function (f) { var id = r.Role_ID + '|' + f[0]; if (!DB.get('Akses_Matrix', id)) DB.tambah('Akses_Matrix', { Akses_ID: id, Role_ID: r.Role_ID, Fitur: f[0], Hak: orang.indexOf(f[0]) > -1 ? f[5][r.Mode === 'PABRIK' ? 4 : 3] : '', Lingkup: 'Departemen' }); }); });
  var punya = {}; DB.all('Approval_Rules').forEach(function (r) { punya[r.Jenis_Dokumen] = 1; });
  ATURAN_AWAL.forEach(function (a, i) { if (punya[a[0]]) return; DB.tambah('Approval_Rules', { Rule_ID: idBaru_('RUL'), Jenis_Dokumen: a[0], Kondisi_Field: 'Total_Nilai', Operator: a[1], Nilai_Batas: a[2], Urutan_1: a[3], Urutan_2: a[4], Urutan_3: a[5], Urut: i + 1, Aktif: true }); });
  CONFIG_AWAL.forEach(function (c) { if (!DB.get('Config', c[0])) DB.tambah('Config', { Kunci: c[0], Nilai: c[1], Keterangan: c[2] }); });
  if (!DB.all('Gudang').length) [['GD-RM', 'Gudang Bahan Baku', 'Bahan Baku'], ['GD-WIP', 'Gudang Setengah Jadi', 'WIP'], ['GD-FG', 'Gudang Barang Jadi', 'Barang Jadi']].forEach(function (g) { DB.tambah('Gudang', { Gudang_ID: idBaru_('GDG'), Kode_Gudang: g[0], Nama_Gudang: g[1], Jenis: g[2], Status: 'Aktif' }); });
  if (!DB.satu('Gudang', function (g) { return g.Jenis === 'Umum'; })) DB.tambah('Gudang', { Gudang_ID: idBaru_('GDG'), Kode_Gudang: DB.satu('Gudang', function (g) { return g.Kode_Gudang === 'GD-GA'; }) ? 'GD-UMUM' : 'GD-GA', Nama_Gudang: 'Gudang Umum & ATK', Jenis: 'Umum', Status: 'Aktif' });
  AKUN_AWAL.forEach(function (a) { if (!DB.get('Akun', a[0])) DB.tambah('Akun', { Kode_Akun: a[0], Nama_Akun: a[1], Tipe: a[2], Kelompok: a[3], Sistem: true, Status: 'Aktif' }); }); pastikanAkunKas_(null);
  if (!DB.all('Shift').length) [['NON', 'Non-shift (kantor)', '08:00', '17:00', 60, 10, '1,2,3,4,5'], ['S1', 'Shift 1', '07:00', '15:00', 60, 10, '1,2,3,4,5,6'], ['S2', 'Shift 2', '15:00', '23:00', 60, 10, '1,2,3,4,5,6'], ['S3', 'Shift 3', '23:00', '07:00', 60, 10, '1,2,3,4,5,6']].forEach(function (s) { DB.tambah('Shift', { Shift_ID: idBaru_('SHF'), Kode: s[0], Nama: s[1], Jam_Masuk: s[2], Jam_Keluar: s[3], Istirahat: s[4], Toleransi: s[5], Hari_Kerja: s[6], Status: 'Aktif' }); });
  if (!DB.all('Libur').length) LIBUR_AWAL.forEach(function (l) { DB.tambah('Libur', { Tanggal: l[0], Nama: l[1], Jenis: l[2] ? 'Cuti Bersama' : 'Libur' }); });
  if (!konfig_('ABSEN_MULAI')) DB.ubah('Config', 'ABSEN_MULAI', { Nilai: hariIni_() });
  if (DB.satu('Users', function (u) { return u.Role_ID === 'SUPERADMIN'; })) return '';
  var sandi = acak_(12) + '7a', salt = Utilities.getUuid(), email = ''; try { email = Session.getEffectiveUser().getEmail(); } catch (e) { }
  DB.tambah('Users', { User_ID: idBaru_('USR'), Username: 'admin', Nama_Lengkap: 'Super Admin', Email: email, Salt: salt, Password_Hash: hashSandi_(sandi, salt), Role_ID: 'SUPERADMIN', Departemen: 'IT', Status: 'Aktif', Harus_Ganti_Sandi: true, Sesi_Rev: 1 }); return sandi;
}
function resetSandiAdmin() {
  var sandi = acak_(12) + '7a', nama = kunci_(function () { var u = DB.satu('Users', function (x) { return x.Role_ID === 'SUPERADMIN'; }), salt = Utilities.getUuid(); if (!u) throw new Error('Akun admin belum ada. Jalankan setupAplikasi.'); DB.ubah('Users', u.User_ID, { Salt: salt, Password_Hash: hashSandi_(sandi, salt), Status: 'Aktif', Gagal_Login: 0, Kunci_Sampai: '', Harus_Ganti_Sandi: true, Sesi_Rev: num_(u.Sesi_Rev) + 1 }); return u.Username; });
  Logger.log('🔐 Sandi baru — nama pengguna: ' + nama + ' · kata sandi: ' + sandi);
}
/* ---------- Pemicu waktu ---------- */
function pemicuAda_() { try { var a = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); }); return a.indexOf('pemicuMenit') > -1 && a.indexOf('pemicuHarian') > -1 ? 1 : 0; } catch (e) { return -1; } }
function pasangPemicu_() {
  var ada = {}; ScriptApp.getProjectTriggers().forEach(function (t) { ada[t.getHandlerFunction()] = 1; });
  if (!ada.pemicuMenit) ScriptApp.newTrigger('pemicuMenit').timeBased().everyMinutes(1).create(); if (!ada.pemicuHarian) ScriptApp.newTrigger('pemicuHarian').timeBased().atHour(1).everyDays(1).inTimezone('Asia/Jakarta').create();
}
function pemicuMenit() { pindahError_(); prosesAntrean_(); if (konfig_('KEEP_WARM', 'YA') === 'YA') hangatkan_('tick'); }
function pemicuHarian() {
  [backupHarian_, pengingatJatuhTempo_, pengingatUmum_, rekonsiliasiStok_, isiOeeHarian_, catatProgresProject_, balikJurnal_, susutOtomatis_, arsipAbsensi_, pangkasSistem_, hitungKapasitas_].forEach(function (f) { try { f(); } catch (e) { catatError_('Kritis', 'Pemicu harian', f.name + ': ' + e.message, ''); } }); pindahError_();
}
function pindahError_() { var c = CacheService.getScriptCache(), a = c.get('err_antre'); if (!a) return; c.remove('err_antre'); a = JSON.parse(a); if (a.length) kunci_(function () { a.forEach(function (e) { DB.catat('Error_Log', e); }); }); }
function backupHarian_() {
  var f = DriveApp.getFolderById(prop_('FOLDER_ARSIP')), id = prop_('FOLDER_BACKUP'), b; if (!id) { b = f.createFolder('Backup_Harian'); PropertiesService.getScriptProperties().setProperty('FOLDER_BACKUP', b.getId()); _PROP = null; } else b = DriveApp.getFolderById(id);
  var t = hariIni_(); Object.keys(DB_NAMA).forEach(function (d) { DriveApp.getFileById(prop_('SS_' + d)).makeCopy(t + '_' + DB_NAMA[d], b); }); var batas = tglTambah_(t, -30), it = b.getFiles(); while (it.hasNext()) { var x = it.next(); if (x.getName().slice(0, 10) < batas) x.setTrashed(true); } kunci_(function () { setProp_('BACKUP_TERAKHIR', kini_()); });
}
function pengingatJatuhTempo_() {
  var t = hariIni_(), h3 = tglTambah_(t, 3), kena = function (r) { return r.Jatuh_Tempo === t || r.Jatuh_Tempo === h3 || r.Jatuh_Tempo < t && selisihHari_(r.Jatuh_Tempo, t) % 7 === 0; };
  kunci_(function () {
    var ap = DB.cari('AP_Invoice', function (r) { return ['Siap Dibayar', 'Dibayar Sebagian', 'Menunggu Approval', 'Draft'].indexOf(r.Status) > -1 && kena(r); }), ar = DB.cari('AR_Invoice', function (r) { return ['Terbit', 'Dibayar Sebagian'].indexOf(r.Status) > -1 && kena(r); });
    if (ap.length + ar.length) { var teks = ap.map(function (r) { return '• Hutang ' + r.No_Invoice_Vendor + ' (' + pihak_('AP', r) + ') ' + rupiah_(r.Total_Nilai - r.Dibayar) + ', tempo ' + r.Jatuh_Tempo; }).concat(ar.map(function (r) { return '• Piutang ' + r.No_AR + ' (' + pihak_('AR', r) + ') ' + angka_(r.Total_Nilai - r.Diterima) + ', tempo ' + r.Jatuh_Tempo; })).join('\n'); DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'FIN'; }).forEach(function (u) { notif_('JATUH_TEMPO', { user: u }, { jumlah: ap.length + ar.length, daftar: teks }, '', '#/ap'); }); }
    ar.forEach(function (r) { if (r.Jatuh_Tempo < t) return; var c = DB.get('Customer', r.Customer_ID) || {}; notif_('TAGIHAN_CUSTOMER', { nama: c.PIC || c.Nama_Customer, email: c.Email, hp: c.Telepon }, { nomor: r.No_AR, nilai: angka_(r.Total_Nilai - r.Diterima), tempo: r.Jatuh_Tempo }, r.AR_ID); });
  });
}
/* Tulis ulang satu tab dengan baris yang disimpan saja (hanya untuk antrean sistem & arsip) */
function tulisUlang_(t, simpan) {
  var s = skema_(t), sh = sheet_(t), n = sh.getLastRow(), head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String), rows = simpan.map(function (r) { return head.map(function (c) { return keluar_(r[c], s.tipe[c]); }); });
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows); if (n - 1 > rows.length) sh.getRange(rows.length + 2, 1, n - 1 - rows.length, head.length).clearContent(); SpreadsheetApp.flush(); naikkanVersi_(['tab_' + t, 'data']); flushProp_(); delete _DB[t];
}
function pangkasSistem_() {
  kunci_(function () { var b = tglTambah_(hariIni_(), -30), b2 = tglTambah_(hariIni_(), -60); [['Notif_Queue', function (r) { return r.Status === 'Antri' || r.Dibuat_Pada.slice(0, 10) >= b; }], ['Notif_InApp', function (r) { return r.Dibuat_Pada.slice(0, 10) >= b2; }]].forEach(function (x) { var a = DB.all(x[0]), s = a.filter(x[1]); if (s.length < a.length) tulisUlang_(x[0], s); }); });
}
function hitungKapasitas_() {
  var o = Object.keys(DB_NAMA).map(function (d) { var sel = 0, baris = 0; ss_(d).getSheets().forEach(function (s) { sel += s.getMaxRows() * s.getMaxColumns(); baris += Math.max(0, s.getLastRow() - 1); }); return { db: DB_NAMA[d], sel: sel, baris: baris }; }); kunci_(function () { setProp_('KAPASITAS', JSON.stringify({ t: kini_(), d: o })); }); return o;
}

/* ---------- Aksi ---------- */
function aksiSistem_() {
  return {
    'konfig.list': { f: 'pengaturan', cache: false, fn: function () { return DB.cari('Config', function (c) { return ['NOTIF_MATRIKS', 'NOTIF_WA_AKTIF', 'NOTIF_EMAIL_AKTIF'].indexOf(c.Kunci) < 0; }); } },
    'konfig.simpan': { f: 'pengaturan', h: 'U', tulis: true, fn: function (ctx, p) { var o = p.isi || {}, lama = {}; Object.keys(o).forEach(function (k) { if (!CONFIG_AWAL.some(function (c) { return c[0] === k; }) || k === 'NOTIF_MATRIKS') return; lama[k] = konfig_(k); setKonfig_(ctx, k, String(o[k]).trim()); }); if (o.AKUN_KAS !== undefined && prop_('SS_HR_GA')) pastikanAkunKas_(ctx); audit_(ctx, 'Ubah', 'Konfigurasi', '', lama, o); return true; } },
    'audit.list': { f: 'audit', cache: false, fn: function (ctx, p) { return ringkas_(ekor_('Audit_Log', 2000).slice().reverse(), 'Log_ID Waktu User_ID Nama_User Aksi Modul Ref_No Data_Sebelum Data_Sesudah'); } },
    'sistem.sehat': { f: 'pengaturan', cache: false, fn: kesehatan_ },
    'sistem.kapasitas': { f: 'pengaturan', h: 'U', tulis: true, luar: true, fn: function () { hitungKapasitas_(); return true; } },
    'sistem.pemicu': { f: 'pengaturan', h: 'U', tulis: true, luar: true, fn: function (ctx) { pasangPemicu_(); kunci_(function () { audit_(ctx, 'Ubah', 'Pemicu otomatis', 'dipasang'); }); return true; } },
    'sistem.pasang': { f: 'pengaturan', h: 'U', tulis: true, luar: true, fn: function (ctx) { setupAplikasi(); kunci_(function () { audit_(ctx, 'Ubah', 'Pembaruan aplikasi', 'v' + APP_VERSION); }); return { versi: APP_VERSION }; } },
    'sistem.cache': { f: 'pengaturan', h: 'U', tulis: true, luar: true, fn: function () { var l = LockService.getScriptLock(); l.waitLock(20000); try { return bersihkanCache(); } finally { l.releaseLock(); } } },
    'sistem.backup': { f: 'pengaturan', h: 'U', tulis: true, luar: true, fn: function (ctx) { backupHarian_(); kunci_(function () { audit_(ctx, 'Tambah', 'Backup', hariIni_()); }); return true; } },
    'sistem.arsip': { f: 'pengaturan', h: 'H', tulis: true, luar: true, fn: arsipkan_ },
    'berkas.unggah': { tulis: true, luar: true, fn: unggahBerkas_ },
    'berkas.ambil': { cache: false, fn: ambilBerkas_ },
    'dok.kirimEmail': { tulis: true, luar: true, fn: kirimDokumen_ },
    'publik.cek': { publik: true, cache: false, fn: cekKeaslian_ },
    'publik.info': { publik: true, fn: function () { return { nama: konfig_('NAMA_PERUSAHAAN'), versi: APP_VERSION }; } }
  };
}
function setKonfig_(ctx, k, v) { if (DB.get('Config', k)) DB.ubah('Config', k, { Nilai: v }); else DB.tambah('Config', { Kunci: k, Nilai: v }); }
function kesehatan_() {
  var kap = {}; try { kap = JSON.parse(prop_('KAPASITAS', '{}')); } catch (e) { } if (!kap.d) kap = { t: '', d: Object.keys(DB_NAMA).map(function (d) { return { db: DB_NAMA[d], sel: 0, baris: 0 }; }) };
  var u = DB.cari('Users', function (x) { return x.Status === 'Aktif'; }), on = CacheService.getScriptCache().getAll(u.map(function (x) { return 'on_' + x.User_ID; })), q = DB.all('Notif_Queue'), kuota = 0; try { kuota = MailApp.getRemainingDailyQuota(); } catch (e) { }
  var err = JSON.parse(CacheService.getScriptCache().get('err_antre') || '[]').concat([]), t0 = Date.now(), log = ekor_('Error_Log', 100).concat(err).slice(-60).reverse();
  return { kapasitas: kap, kuotaEmail: kuota, antrean: q.filter(function (a) { return a.Status === 'Antri' || a.Status === 'Diproses'; }).length, gagal: q.filter(function (a) { return a.Status === 'Gagal'; }).length, aktif: Object.keys(on).length, pengguna: u.length, error: log, backup: prop_('BACKUP_TERAKHIR'), mrp: prop_('MRP_TERAKHIR').split('|')[0], versi: APP_VERSION, pemicu: pemicuAda_(), arsip: daftarArsip_(), ms: Date.now() - t0 };
}

/* ---------- Berkas ---------- */
var MIME_BOLEH = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx' };
function unggahBerkas_(ctx, p) {
  var f = fitur_(p.fitur); if (!f || !boleh_(ctx, p.fitur, 'TU')) throw galat_('FORBIDDEN', 'Anda tidak bisa mengunggah berkas di sini.'); if (!MIME_BOLEH[p.mime]) throw galat_('VALIDATION', 'Format berkas harus jpg, png, pdf, xlsx, atau docx.');
  var data = String(p.b64 || ''); if (!data || data.length > 10 * 1024 * 1024 * 4 / 3) throw galat_('VALIDATION', 'Ukuran berkas maksimal 10 MB.'); var fd = { quotation: 'SALES', so: 'SALES', qc: 'QC', ncr: 'QC', capa: 'QC', kalibrasi: 'QC', ap: 'FINANCE', ar: 'FINANCE', kas: 'FINANCE', gl: 'FINANCE', pajak: 'FINANCE', produksi: 'PRODUKSI', sdm: 'HR', cuti: 'HR', payroll: 'HR', training: 'HR', aset: 'GA', maintenance: 'GA', atk: 'GA', legalitas: 'GA' }[p.fitur] || 'SCM'; if (!prop_('FOLDER_' + fd)) fd = 'SCM'; var nama = (String(p.ref || p.fitur).replace(/[^\w-]/g, '-') + '_' + hariIni_() + '_' + String(p.nama || 'berkas').replace(/[^\w. -]/g, '')).slice(0, 120);
  var bytes = Utilities.base64Decode(data), file = DriveApp.getFolderById(prop_('FOLDER_' + fd)).createFile(Utilities.newBlob(bytes, p.mime, nama)), fid = file.getId();
  return kunci_(function () { var id = idBaru_('BRK'); DB.tambah('Berkas', { Berkas_ID: id, File_ID: fid, Nama: String(p.nama || nama).slice(0, 120), Mime: p.mime, Ukuran: bytes.length, Fitur: p.fitur, Diunggah_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }); return { id: id, nama: String(p.nama || nama).slice(0, 120) }; });
}
function ambilBerkas_(ctx, p) {                                       // berkas Drive tetap privat; dikirim lewat API setelah izin diperiksa
  var b = DB.get('Berkas', p.id); if (!b) throw galat_('TIDAK_ADA', 'Berkas tidak ditemukan.'); if (b.Diunggah_Oleh !== ctx.u.User_ID && !(boleh_(ctx, b.Fitur, 'L') && (b.Fitur !== 'cuti' || lingkup_(ctx, 'cuti') === 'semua')) && !DB.all('Approval_Log').some(function (a) { return bolehPutus_(ctx, a) && a.Jenis_Dokumen && DOK[a.Jenis_Dokumen].fitur === b.Fitur; })) throw galat_('FORBIDDEN', 'Anda tidak memiliki izin membuka berkas ini.');
  var blob = DriveApp.getFileById(b.File_ID).getBlob(); return { nama: b.Nama, mime: b.Mime, b64: Utilities.base64Encode(blob.getBytes()) };
}
function kirimDokumen_(ctx, p) {                                      // PDF dibuat di peramban, dikirim sebagai lampiran
  var D = DOK[p.jenis]; if (!D) throw galat_('VALIDATION', 'Jenis dokumen tidak dikenal.'); wajibHak_(ctx, D.fitur, 'TU'); if (!emailSah_(p.email)) throw tolak_('email', 'Email tujuan tidak valid.'); var h = DB.get(D.h, p.id); if (!h) throw galat_('TIDAK_ADA', 'Dokumen tidak ditemukan.'); if (['Draft', 'Ditolak', 'Menunggu Approval', 'Dibatalkan'].indexOf(h.Status) > -1) throw galat_('KONFLIK', 'Dokumen berstatus ' + h.Status + ' belum boleh dikirim.'); if (String(p.pdf || '').length > 6e6) throw galat_('VALIDATION', 'PDF terlalu besar.');
  var pt = konfig_('NAMA_PERUSAHAAN'), no = h[D.no], pesan = String(p.pesan || '').slice(0, 2000) || 'Terlampir ' + D.nama + ' ' + no + ' dari ' + pt + '.'; try { MailApp.sendEmail({ to: p.email, subject: D.nama + ' ' + no + ' — ' + pt, body: pesan, htmlBody: badanEmail_(pt, pesan), name: pt, attachments: [Utilities.newBlob(Utilities.base64Decode(p.pdf), 'application/pdf', no.replace(/\//g, '-') + '.pdf')] }); } catch (e) { throw galat_('LUAR', 'Email gagal dikirim: ' + e.message); }
  kunci_(function () { audit_(ctx, 'Ekspor', D.nama + ' dikirim email', no, null, { ke: p.email }); if (p.jenis === 'QUO' && h.Status === 'Disetujui') hasilQuotation_(ctx, { id: p.id, hasil: 'Terkirim' }); }); return true;
}
/* Verifikasi publik dari QR: hanya memastikan keaslian, tanpa nilai atau rincian */
function cekKeaslian_(ctx, p) {
  var k = String(p.kode || '').split('.'), D = DOK[k[0]]; if (k.length !== 3 || !D || !samaAman_(kodeVerif_(k[0], k[1]), String(p.kode))) return { sah: false }; var h = DB.get(D.h, k[1]); if (!h) return { sah: false }; return { sah: true, perusahaan: konfig_('NAMA_PERUSAHAAN'), jenis: D.nama, no: h[D.no], tanggal: h.Tanggal || String(h.Dibuat_Pada).slice(0, 10), status: h.Status };
}

/* ---------- Arsip tahunan (F-23) ----------
 * 1) Salinan utuh semua spreadsheet disimpan sebagai ARSIP_{TAHUN}. Tidak ada data yang hilang.
 * 2) Rantai dokumen yang benar-benar tuntas dikeluarkan dari spreadsheet aktif agar tetap ringan.
 * Dijalankan bertahap; klien memanggil ulang sampai { selesai: true }. */
function daftarArsip_() { var o = []; if (!_PROP) prop_('X'); Object.keys(_PROP).forEach(function (k) { var m = k.match(/^ARSIP_(\d{4})$/); if (m) o.push(m[1]); }); return o.sort().reverse(); }
function arsipkan_(ctx, p) {
  var th = String(p.tahun || ''), kini = hariIni_().slice(0, 4), L = +p.langkah || 0, dbs = Object.keys(DB_NAMA); if (!/^\d{4}$/.test(th) || th >= kini) throw tolak_('tahun', 'Pilih tahun yang sudah lewat.');
  if (L < dbs.length) {
    var ars = JSON.parse(prop_('ARSIP_' + th, '{}')), d = dbs[L]; if (!ars[d]) { var fid = prop_('FOLDER_ARSIP_' + th), f; if (!fid) { f = DriveApp.getFolderById(prop_('FOLDER_ARSIP')).createFolder('ARSIP_' + th); PropertiesService.getScriptProperties().setProperty('FOLDER_ARSIP_' + th, f.getId()); _PROP = null; } else f = DriveApp.getFolderById(fid); var c = DriveApp.getFileById(prop_('SS_' + d)).makeCopy('ARSIP_' + th + '_' + DB_NAMA[d], f); ars[d] = c.getId(); PropertiesService.getScriptProperties().setProperty('ARSIP_' + th, JSON.stringify(ars)); _PROP = null; }
    return { selesai: false, langkah: L + 1, total: dbs.length + 4, ket: 'Menyalin ' + DB_NAMA[d] };
  }
  return kunci_(function () {
    var batas = th + '-12-31', lama = function (t) { return String(t).slice(0, 10) <= batas; }, buang = function (t, f) { var a = DB.all(t), s = a.filter(function (r) { return !f(r); }); if (s.length < a.length) tulisUlang_(t, s); return a.length - s.length; }, X = L - dbs.length, n = 0;
    if (X === 0) {                                                    // pembelian tuntas: PO selesai, tagihan lunas, batch habis
      var saldo = {}; DB.all('Stok_Saldo').forEach(function (s) { if (s.Qty > 0) saldo[s.No_Batch] = 1; }); var apBuka = {}, tagih = {}; DB.all('AP_Invoice').forEach(function (a) { if (['Lunas', 'Dibatalkan', 'Ditolak'].indexOf(a.Status) < 0) apBuka[a.PO_ID] = 1; if (a.Status === 'Lunas') tagih[a.PO_ID] = 1; }); var ncr = {}; DB.all('NCR').forEach(function (x) { if (['Selesai', 'Dibatalkan'].indexOf(x.Status) < 0) ncr[x.Ref_ID] = 1; });
      var po = {}, grn = {}, pr = {}, ap = {}; DB.all('PO_H').forEach(function (h) { if (lama(h.Tanggal) && !apBuka[h.PO_ID] && (['Dibatalkan', 'Ditolak'].indexOf(h.Status) > -1 || h.Status === 'Selesai' && tagih[h.PO_ID])) po[h.PO_ID] = 1; });
      var gd = kelompok_(DB.all('GRN_D'), 'GRN_ID'); DB.all('GRN_H').forEach(function (g) { if (!po[g.PO_ID]) return; if (!lama(g.Tanggal) || ncr[g.GRN_ID] || (gd[g.GRN_ID] || []).some(function (d) { return Object.keys(saldo).some(function (b) { return b.indexOf(d.No_Batch) === 0; }); })) delete po[g.PO_ID]; }); DB.all('GRN_H').forEach(function (g) { if (po[g.PO_ID]) grn[g.GRN_ID] = 1; }); DB.all('AP_Invoice').forEach(function (a) { if (po[a.PO_ID]) ap[a.AP_ID] = 1; }); var prBuka = {}; DB.all('PO_H').forEach(function (h) { if (!po[h.PO_ID]) prBuka[h.PR_ID] = 1; }); DB.all('PR_H').forEach(function (h) { if (lama(h.Tanggal) && ['Jadi PO', 'Ditolak', 'Dibatalkan'].indexOf(h.Status) > -1 && !prBuka[h.PR_ID]) pr[h.PR_ID] = 1; });
      n += buang('PO_H', function (r) { return po[r.PO_ID]; }) + buang('PO_D', function (r) { return po[r.PO_ID]; }) + buang('GRN_H', function (r) { return grn[r.GRN_ID]; }) + buang('GRN_D', function (r) { return grn[r.GRN_ID]; }) + buang('PR_H', function (r) { return pr[r.PR_ID]; }) + buang('PR_D', function (r) { return pr[r.PR_ID]; }) + buang('AP_Invoice', function (r) { return ap[r.AP_ID]; }) + buang('AP_Invoice_D', function (r) { return ap[r.AP_ID]; }) + buang('AP_Payment', function (r) { return ap[r.AP_ID]; });
    } else if (X === 1) {                                             // penjualan tuntas: SO selesai & lunas beserta WO-nya
      var so = {}, wo = {}; DB.all('Sales_Order_H').forEach(function (h) { if (lama(h.Tanggal) && ['Selesai', 'Dibatalkan'].indexOf(h.Status) > -1) so[h.SO_ID] = 1; }); DB.all('AR_Invoice').forEach(function (a) { if (so[a.SO_ID] && (a.Status !== 'Lunas' && a.Status !== 'Dibatalkan' || !lama(a.Tanggal))) delete so[a.SO_ID]; }); DB.all('Work_Order_H').forEach(function (w) { if (so[w.SO_ID] && ['Selesai', 'Dibatalkan'].indexOf(w.Status) < 0) delete so[w.SO_ID]; }); DB.all('Work_Order_H').forEach(function (w) { if (so[w.SO_ID]) wo[w.WO_ID] = 1; }); var F = function (k) { return function (r) { return so[r[k]]; }; }, W = function (r) { return wo[r.WO_ID]; }, dol = {}, arl = {}; DB.all('Delivery_Order_H').forEach(function (d) { if (so[d.SO_ID]) dol[d.DO_ID] = 1; }); DB.all('AR_Invoice').forEach(function (d) { if (so[d.SO_ID]) arl[d.AR_ID] = 1; });
      n += buang('Sales_Order_H', F('SO_ID')) + buang('Sales_Order_D', F('SO_ID')) + buang('Work_Order_H', W) + buang('Work_Order_D', W) + buang('Production_Report', W) + buang('MPS', F('SO_ID')) + (function () { var pj = {}; DB.all('Project').forEach(function (r) { if (so[r.SO_ID]) pj[r.Project_ID] = 1; }); return ['WBS', 'WBS_Progres', 'Project_RAP'].reduce(function (s, t) { return s + buang(t, function (r) { return pj[r.Project_ID]; }); }, 0); })() + buang('Project', F('SO_ID')) + buang('Delivery_Order_H', F('SO_ID')) + buang('Delivery_Order_D', function (r) { return dol[r.DO_ID]; }) + buang('AR_Invoice', F('SO_ID')) + buang('AR_Invoice_D', function (r) { return arl[r.AR_ID]; }) + buang('AR_Receipt', function (r) { return arl[r.AR_ID]; });
    } else if (X === 2) {                                             // kas & ledger stok: baris lama diganti satu baris saldo awal
      var kas = DB.all('Kas_Bank'), sal = {}, tahan = function (k) { return !!k.Project_ID && ['Draft', 'Berjalan'].indexOf((DB.get('Project', k.Project_ID) || {}).Status) > -1; };   // biaya project yang masih jalan tetap disimpan
      kas.forEach(function (k) { if (lama(k.Tanggal) && !tahan(k)) sal[k.Akun] = (sal[k.Akun] || 0) + (k.Jenis === 'Masuk' ? k.Nilai : -k.Nilai); }); if (Object.keys(sal).length) { var baru = Object.keys(sal).filter(function (a) { return Math.abs(sal[a]) > 0.01; }).map(function (a) { return { Kas_ID: 'SALDO-' + th + '-' + a.replace(/\W/g, ''), Tanggal: batas, Jenis: sal[a] >= 0 ? 'Masuk' : 'Keluar', Akun: a, Kategori: 'Saldo Awal', Keterangan: 'Saldo akhir ' + th, Ref_Tipe: 'SALDO', Ref_No: 'SALDO-' + th, Nilai: bulat_(Math.abs(sal[a])), Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }; }), sisa = kas.filter(function (k) { return !lama(k.Tanggal) || tahan(k); }); n += kas.length - sisa.length; tulisUlang_('Kas_Bank', baru.concat(sisa)); }
      var k2 = skema_('Stok_Mutasi').kol, sh = sheet_('Stok_Mutasi'), ln = sh.getLastRow(), mt = ln > 1 ? sh.getRange(2, 1, ln - 1, k2.length).getValues().map(function (r) { return keObjek_(k2, r.map(function (v, j) { return masuk_(v, skema_('Stok_Mutasi').tipe[k2[j]]); }), skema_('Stok_Mutasi')); }) : [], sm = {}; mt.forEach(function (m) { if (!lama(m.Tanggal)) return; var id = m.Item_ID + '|' + m.Gudang_ID + '|' + m.No_Batch; sm[id] = sm[id] || { q: 0, m: m }; sm[id].q += m.Qty; }); if (Object.keys(sm).length) { var aw = Object.keys(sm).filter(function (x) { return Math.abs(sm[x].q) > 1e-6; }).map(function (x) { var m = sm[x].m; return Object.assign({}, m, { Mutasi_ID: 'SALDO-' + th + '-' + m.No_Batch, Tanggal: batas, Jenis: 'Saldo Awal', Qty: bulat_(sm[x].q, 4), Ref_Tipe: 'SALDO', Ref_No: 'SALDO-' + th, Nilai: bulat_(sm[x].q * m.Harga_Satuan), Catatan: 'Saldo akhir ' + th }); }), ss2 = mt.filter(function (m) { return !lama(m.Tanggal); }); n += mt.length - ss2.length; tulisUlang_('Stok_Mutasi', aw.concat(ss2)); }
      n += buang('Stok_Saldo', function (s) { return Math.abs(s.Qty) < 1e-6 && s.Tgl_Masuk <= batas; });
    } else {                                                          // log & catatan sistem
      n += buang('Downtime_Log', function (r) { return lama(r.Tanggal); }) + buang('MRP_Result', function (r) { return r.Status !== 'Aktif' && lama(r.Dibuat_Pada); }) + arsipLanjut_(buang, lama, th); var kl = skema_('Audit_Log').kol, sa = sheet_('Audit_Log'), la = sa.getLastRow(), au = la > 1 ? sa.getRange(2, 1, la - 1, kl.length).getValues().map(function (r) { return keObjek_(kl, r.map(function (v) { return masuk_(v); }), skema_('Audit_Log')); }) : [], s3 = au.filter(function (r) { return !lama(r.Waktu); }); if (s3.length < au.length) { n += au.length - s3.length; tulisUlang_('Audit_Log', s3); }
      audit_(ctx, 'Tambah', 'Arsip tahunan', th); return { selesai: true, langkah: L + 1, total: dbs.length + 4, ket: 'Arsip ' + th + ' selesai', baris: n };
    }
    return { selesai: false, langkah: L + 1, total: dbs.length + 4, ket: ['Merapikan pembelian', 'Merapikan penjualan', 'Menutup saldo kas & stok'][X], baris: n };
  });
}
/* Tabel Fase 2: jurnal bulan tertutup, slip gaji, dan dokumen HR/GA yang sudah tuntas. Saldo akun & rekap absensi tetap disimpan. */
function arsipLanjut_(buang, lama, th) {
  var n = 0, tutup = function (s) { return ['Selesai', 'Dibatalkan', 'Ditolak', 'Diposting', 'Disetujui'].indexOf(s) > -1; }, buka = {}; if (!prop_('SS_HR_GA')) return 0; DB.all('CAPA').forEach(function (c) { if (!(tutup(c.Status) && lama(c.Tanggal))) buka[c.CAPA_ID] = 1; });
  var jm = {}, atk = {}; DB.all('Jurnal_Manual').forEach(function (r) { if (tutup(r.Status) && lama(r.Tanggal) && !r.Balik) jm[r.JM_ID] = 1; }); DB.all('ATK_Request').forEach(function (r) { if (tutup(r.Status) && r.Status !== 'Disetujui' && lama(r.Tanggal)) atk[r.ATK_ID] = 1; });
  n += buang('CAPA', function (r) { return !buka[r.CAPA_ID]; }) + buang('CAPA_Tindakan', function (r) { return !buka[r.CAPA_ID]; }) + buang('Jurnal_Manual', function (r) { return jm[r.JM_ID]; }) + buang('Jurnal_Manual_D', function (r) { return jm[r.JM_ID]; }) + buang('ATK_Request', function (r) { return atk[r.ATK_ID]; }) + buang('ATK_Detail', function (r) { return atk[r.ATK_ID]; }) + buang('Payroll_D', function (r) { return r.Periode.slice(0, 4) <= th && r.Status === 'Final'; }) + buang('Cuti', function (r) { return tutup(r.Status) && lama(r.Tgl_Selesai); }) + buang('Maintenance', function (r) { return tutup(r.Status) && lama(r.Tanggal); }) + buang('Jadwal_Shift', function (r) { return lama(tglTambah_(r.Minggu, 6)); }) + buang('Pajak', function (r) { return r.Masa.slice(0, 4) < th; });
  var s = skema_('Jurnal_GL'), sh = sheet_('Jurnal_GL'), l = sh.getLastRow(); if (l > 1) { var a = sh.getRange(2, 1, l - 1, s.kol.length).getValues().map(function (r) { return keObjek_(s.kol, r.map(function (v, j) { return masuk_(v, s.tipe[s.kol[j]]); }), s); }), si = a.filter(function (r) { return !lama(r.Tanggal); }); if (si.length < a.length) { n += a.length - si.length; tulisUlang_('Jurnal_GL', si); } } return n;
}
var ARSIP_TABEL = { Sales_Order_H: 'so', Purchase_Order: 'po', PO_H: 'po', PR_H: 'pr', GRN_H: 'grn', Work_Order_H: 'wo', Production_Report: 'produksi', Downtime_Log: 'produksi', QC_Inspection: 'qc', NCR: 'ncr', Delivery_Order_H: 'do', AP_Invoice: 'ap', AR_Invoice: 'ar', Kas_Bank: 'kas', Quotation_H: 'quotation', Project: 'project', Jurnal_GL: 'gl', Payroll_D: 'payroll', Cuti: 'sdm', Maintenance: 'aset', CAPA: 'capa' };
function bacaArsip_(ctx, p) {
  if (!p.tahun) return { tahun: daftarArsip_(), tabel: Object.keys(ARSIP_TABEL).filter(function (t) { return SKEMA[t] && boleh_(ctx, ARSIP_TABEL[t], 'L'); }) }; if (!ARSIP_TABEL[p.tabel] || !SKEMA[p.tabel]) throw galat_('VALIDATION', 'Tabel tidak dikenal.'); wajibHak_(ctx, ARSIP_TABEL[p.tabel], 'L'); var a = JSON.parse(prop_('ARSIP_' + p.tahun, '{}')), s = skema_(p.tabel); if (!a[s.db]) throw galat_('TIDAK_ADA', 'Arsip tahun ini belum ada.');
  var sh = SpreadsheetApp.openById(a[s.db]).getSheetByName(p.tabel), v = sh.getDataRange().getValues(), h = v[0].map(String), sr = p.tabel === 'PR_H' ? saringPr_(ctx) : null, tg = h.indexOf('Tanggal'); return { k: h, r: v.slice(1).map(function (r) { return r.map(function (x, j) { return masuk_(x, s.tipe[h[j]] === 'j' ? '' : s.tipe[h[j]]); }); }).filter(function (r) { if (tg > -1 && String(r[tg]).slice(0, 4) !== p.tahun) return false; if (!sr) return true; var o = {}; h.forEach(function (k, j) { o[k] = r[j]; }); return sr(o); }).reverse().slice(0, 3000) };
}

/* ===== Umum.gs ===== */
/* ============================================================================
 * Umum.gs — General Affairs: aset & penyusutan, maintenance dan lapor
 * kerusakan, permintaan ATK, legalitas, serta pengingat harian.
 * ========================================================================== */
function aksiUmum_() {
  return {
    'aset.list': { f: 'aset', fn: function () { return ringkas_(DB.all('Aset').slice().reverse().map(function (a) { var o = Object.assign({}, a); o.Nilai_Buku = bulat_(a.Nilai_Perolehan - a.Akumulasi, 0); return o; }), 'Aset_ID Kode_Aset Nama_Aset Kategori Lokasi Departemen PIC_ID Mesin_ID Tgl_Perolehan Nilai_Perolehan Akumulasi Nilai_Buku Susut_Terakhir Kondisi Status'); } },
    'aset.get': { f: 'aset', fn: ambilAset_ },
    'aset.simpan': { f: 'aset', h: 'TU', tulis: true, fn: simpanAset_ },
    'aset.susut': { f: ['aset', 'gl'], h: 'TU', tulis: true, fn: function (ctx, p) { return susutkan_(ctx, bulanSah_(p.periode) ? p.periode : bulanLalu_(hariIni_().slice(0, 7))); } },
    'aset.lepas': { f: 'aset', h: 'UH', tulis: true, fn: lepasAset_ },
    'maintenance.list': { f: 'maintenance', fn: daftarMtn_ },
    'maintenance.get': { f: 'maintenance', fn: ambilMtn_ },
    'maintenance.lapor': { f: 'maintenance', h: 'T', tulis: true, fn: laporRusak_ },
    'maintenance.jadwal': { f: 'maintenance', h: 'TU', tulis: true, fn: jadwalMtn_ },
    'maintenance.proses': { f: 'maintenance', h: 'TU', tulis: true, fn: prosesMtn_ },
    'atk.list': { f: 'atk', fn: function (ctx, p) { return daftarDok_('ATK_Request', 'ATK_ID No_ATK Tanggal Departemen Total_Nilai Diserahkan_Pada Status', p, function (r) { return lihatAtk_(ctx, r); }); } },
    'atk.get': { f: 'atk', fn: ambilAtk_ },
    'atk.simpan': { f: 'atk', h: 'T', tulis: true, fn: simpanAtk_ },
    'atk.ajukan': { f: 'atk', h: 'T', tulis: true, fn: function (ctx, p) { var r = cekDraf_('ATK', p.id); if (r.Dibuat_Oleh !== ctx.u.User_ID && !boleh_(ctx, 'atk', 'U')) throw galat_('FORBIDDEN', 'Bukan permintaan Anda.'); return ajukan_(ctx, 'ATK', p.id); } },
    'atk.batal': { f: 'atk', h: 'T', tulis: true, fn: function (ctx, p) { var r = DB.get('ATK_Request', p.id); if (!r || r.Dibuat_Oleh !== ctx.u.User_ID && !boleh_(ctx, 'atk', 'U')) throw galat_('FORBIDDEN', 'Bukan permintaan Anda.'); batalkan_(ctx, 'ATK', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Disetujui']); return true; } },
    'atk.serah': { f: 'atk', h: 'TU', tulis: true, fn: serahAtk_ },
    'legalitas.list': { f: 'legalitas', fn: function () { return ringkas_(DB.cari('Legalitas', function (r) { return r.Status !== 'Nonaktif'; }).map(function (r) { var o = Object.assign({}, r); o.Kondisi = r.Tgl_Berakhir ? kondisiTempo_(r.Tgl_Berakhir, r.Ingatkan_Hari || 60) : 'Tanpa Batas'; o.Berkas = (r.Dokumen || []).length; return o; }), 'Legal_ID Jenis Nama Nomor Instansi Tgl_Terbit Tgl_Berakhir Ingatkan_Hari PIC_ID Catatan Dokumen Berkas Kondisi Diubah_Pada'); } },
    'legalitas.simpan': { f: 'legalitas', h: 'TU', tulis: true, fn: simpanLegal_ },
    'legalitas.hapus': { f: 'legalitas', h: 'UH', tulis: true, fn: function (ctx, p) { var r = DB.get('Legalitas', p.id); if (!r) throw galat_('TIDAK_ADA', 'Dokumen tidak ditemukan.'); DB.ubah('Legalitas', p.id, { Status: 'Nonaktif' }, ctx); audit_(ctx, 'Hapus', 'Legalitas', r.Nama); return true; } }
  };
}
/* ---------- Aset ---------- */
function susutBulan_(a) { return a.Umur_Bulan > 0 ? bulat_((a.Nilai_Perolehan - a.Nilai_Sisa) / a.Umur_Bulan) : 0; }
function ambilAset_(ctx, p) {
  var a = DB.get('Aset', p.id); if (!a) throw galat_('TIDAK_ADA', 'Aset tidak ditemukan.'); return { h: a, buku: bulat_(a.Nilai_Perolehan - a.Akumulasi, 0), susut: susutBulan_(a), rawat: DB.cari('Maintenance', function (m) { return m.Aset_ID === p.id; }).slice(-20).reverse().map(function (m) { return ambil_(m, 'MTN_ID No_MTN Tanggal Jenis Judul Biaya Status'); }) };
}
function simpanAset_(ctx, p) {
  var r = ambil_(p, 'Kode_Aset Nama_Aset Kategori Lokasi Departemen PIC_ID Mesin_ID Kondisi Catatan'), id = p.Aset_ID, lama = id ? DB.get('Aset', id) : null; wajib_(r, { Nama_Aset: 'Nama aset', Kategori: 'Kategori' }); r.Kode_Aset = String(r.Kode_Aset || '').trim().toUpperCase(); if (r.Kode_Aset && DB.satu('Aset', function (x) { return x.Kode_Aset === r.Kode_Aset && x.Aset_ID !== id; })) throw tolak_('Kode_Aset', r.Kode_Aset + ' sudah dipakai.'); r.Foto = lampiran_(p.Foto); r.Kondisi = r.Kondisi || 'Baik';
  if (lama) { cekVersi_(lama, p.ver); if (!r.Kode_Aset) r.Kode_Aset = lama.Kode_Aset; var l = Object.assign({}, lama); audit_(ctx, 'Ubah', 'Aset', r.Kode_Aset, l, DB.ubah('Aset', id, r, ctx)); return { id: id }; }
  var n = num_(p.Nilai_Perolehan), t = tglSah_(p.Tgl_Perolehan) ? p.Tgl_Perolehan.slice(0, 10) : '', cara = ['Saldo Awal', 'Beli Tunai', 'Hutang'].indexOf(p.Perolehan) > -1 ? p.Perolehan : 'Saldo Awal'; if (!t) throw tolak_('Tgl_Perolehan', 'Isi tanggal perolehan.'); if (t > hariIni_()) throw tolak_('Tgl_Perolehan', 'Tidak boleh melebihi hari ini.'); if (n < 0) throw tolak_('Nilai_Perolehan', 'Tidak boleh negatif.');
  r.Nilai_Perolehan = n; r.Tgl_Perolehan = t; r.Nilai_Sisa = Math.max(0, num_(p.Nilai_Sisa)); if (r.Nilai_Sisa > n) throw tolak_('Nilai_Sisa', 'Tidak boleh melebihi nilai perolehan.'); r.Umur_Bulan = p.Umur_Bulan === undefined || p.Umur_Bulan === '' ? num_((konfigDaftar_('KATEGORI_ASET').filter(function (k) { return k[0] === r.Kategori; })[0] || [])[1]) : Math.max(0, num_(p.Umur_Bulan)); r.Perolehan = cara; id = idBaru_('AST'); r.Kode_Aset = r.Kode_Aset || id;
  if (cara === 'Saldo Awal') { var bl = hariIni_().slice(0, 7), lw = Math.max(0, (+bl.slice(0, 4) - +t.slice(0, 4)) * 12 + (+bl.slice(5) - +t.slice(5, 7))); r.Akumulasi = bulat_(Math.min(n - r.Nilai_Sisa, susutBulan_(r) * lw), 0); r.Susut_Terakhir = lw ? bulanLalu_(bl) : ''; if (n) catatJurnal_(ctx, { tipe: 'ASET', no: r.Kode_Aset, ket: 'Saldo awal aset ' + r.Nama_Aset, baris: [['1-2110', n], ['1-2190', -r.Akumulasi], ['3-1900', -(n - r.Akumulasi)]] }); }
  else if (n > 0) { cekPeriode_(t, 'Tgl_Perolehan'); if (cara === 'Beli Tunai') { if (!p.Rekening) throw tolak_('Rekening', 'Pilih akun kas/bank.'); wajibHak_(ctx, 'aset', 'T'); catatKas_(ctx, { Tanggal: t, Jenis: 'Keluar', Akun: p.Rekening, Kategori: 'Pembelian Aset', Keterangan: r.Nama_Aset, Ref_Tipe: 'ASET', Ref_No: r.Kode_Aset, Nilai: n, Kode_Akun: '1-2110' }); } catatJurnal_(ctx, { tgl: t, tipe: 'ASET', no: r.Kode_Aset, ket: 'Pembelian aset ' + r.Nama_Aset, baris: [['1-2110', n], [cara === 'Hutang' ? '2-1190' : akunKas_(p.Rekening), -n]] }); }
  DB.tambah('Aset', Object.assign({ Aset_ID: id, Status: 'Aktif' }, r), ctx); audit_(ctx, 'Tambah', 'Aset', r.Kode_Aset, null, r); return { id: id, kode: r.Kode_Aset };
}
/* Penyusutan garis lurus, satu jurnal per bulan. Aman diulang: bulan yang sudah disusutkan dilewati. */
function susutkan_(ctx, per) {
  if (per > hariIni_().slice(0, 7)) throw galat_('VALIDATION', 'Bulan belum berjalan.'); if (prop_('GL_MULAI') && statusPeriode_(per) === 'Ditutup') throw galat_('KONFLIK', 'Periode ' + bulanTeks_(per) + ' sudah ditutup.'); var pr = 0, um = 0, n = 0;
  DB.cari('Aset', function (a) { return a.Status === 'Aktif' && a.Umur_Bulan > 0 && a.Tgl_Perolehan.slice(0, 7) <= per && (a.Susut_Terakhir || '') < per; }).forEach(function (a) { var s = Math.min(susutBulan_(a), bulat_(a.Nilai_Perolehan - a.Nilai_Sisa - a.Akumulasi)); DB.ubah('Aset', a.Aset_ID, { Akumulasi: bulat_(a.Akumulasi + Math.max(0, s)), Susut_Terakhir: per }, ctx); if (s <= 0) return; n++; if (a.Departemen === 'PROD' || a.Mesin_ID) pr += s; else um += s; });
  if (n) { var no = 'SUSUT-' + per; catatJurnal_(ctx, { tgl: akhirBulan_(per) > hariIni_() ? hariIni_() : akhirBulan_(per), tipe: 'SUSUT', no: no, ket: 'Penyusutan aset ' + bulanTeks_(per), baris: [['5-1430', bulat_(pr)], ['6-1310', bulat_(um)], ['1-2190', -bulat_(pr + um)]] }); audit_(ctx && ctx.u ? ctx : null, 'Tambah', 'Penyusutan', per, null, { aset: n, nilai: bulat_(pr + um) }); } return { aset: n, nilai: bulat_(pr + um, 0), periode: per };
}
function lepasAset_(ctx, p) {
  var a = DB.get('Aset', p.id), t = cekPeriode_(cekTanggalDok_(p.Tanggal)), n = num_(p.Nilai); if (!a || a.Status !== 'Aktif') throw galat_('KONFLIK', 'Aset ini sudah dilepas.'); if (n < 0) throw tolak_('Nilai', 'Tidak boleh negatif.'); if (String(p.Alasan || '').trim().length < 3) throw tolak_('Alasan', 'Alasan wajib diisi.'); if (n > 0 && !p.Rekening) throw tolak_('Rekening', 'Pilih akun kas/bank penerima.');
  var buku = bulat_(a.Nilai_Perolehan - a.Akumulasi), br = [['1-2190', a.Akumulasi], ['1-2110', -a.Nilai_Perolehan], ['8-1220', buku - n]]; if (n > 0) { br.push([akunKas_(p.Rekening), n]); catatKas_(ctx, { Tanggal: t, Jenis: 'Masuk', Akun: p.Rekening, Kategori: 'Penjualan Aset', Keterangan: a.Nama_Aset, Ref_Tipe: 'ASET', Ref_No: a.Kode_Aset, Nilai: n, Kode_Akun: '1-2110' }); } if (a.Nilai_Perolehan) catatJurnal_(ctx, { tgl: t, tipe: 'ASET', no: a.Kode_Aset, ket: 'Pelepasan aset ' + a.Nama_Aset, baris: br });
  DB.ubah('Aset', a.Aset_ID, { Status: 'Dilepas', Tgl_Lepas: t, Nilai_Lepas: n, Catatan: (a.Catatan ? a.Catatan + ' · ' : '') + String(p.Alasan).slice(0, 200) }, ctx); audit_(ctx, 'Hapus', 'Aset dilepas', a.Kode_Aset, null, { nilai: n, buku: buku, alasan: p.Alasan }); return { selisih: bulat_(n - buku, 0) };
}

/* ---------- Maintenance & lapor kerusakan ---------- */
function tanganiMtn_(ctx, m) { return ctx.u.Role_ID === 'SUPERADMIN' || boleh_(ctx, 'maintenance', 'TU') && ctx.u.Role_ID !== 'OPERATOR' && (ctx.u.Departemen === 'GA' || ctx.u.Departemen === 'IT' || ctx.u.Departemen === 'PROD' && (!m || !!m.Mesin_ID)); }
function lihatMtn_(ctx, m) { return tanganiMtn_(ctx, m) || ctx.u.Role_ID === 'DIREKSI' || m.Pelapor_ID === ctx.u.User_ID; }
function daftarMtn_(ctx, p) { var o = daftarDok_('Maintenance', 'MTN_ID No_MTN Tanggal Jenis Aset_ID Mesin_ID Lokasi Judul Prioritas Pelapor_ID Teknisi Tgl_Jadwal Mulai_Pada Selesai_Pada Biaya Status', p, function (m) { return lihatMtn_(ctx, m); }), a = {}; DB.all('Aset').forEach(function (x) { a[x.Aset_ID] = x.Kode_Aset + ' — ' + x.Nama_Aset; }); var i = o.k.indexOf('Aset_ID'); o.aset = {}; o.r.forEach(function (r) { if (r[i]) o.aset[r[i]] = a[r[i]]; }); o.tangani = tanganiMtn_(ctx); o.pilihan = ringkas_(DB.cari('Aset', function (x) { return x.Status === 'Aktif'; }), 'Aset_ID Kode_Aset Nama_Aset Lokasi'); return o; }
function ambilMtn_(ctx, p) { var m = DB.get('Maintenance', p.id); if (!m) throw galat_('TIDAK_ADA', 'Laporan tidak ditemukan.'); if (!lihatMtn_(ctx, m)) throw galat_('FORBIDDEN', 'Laporan ini bukan milik Anda.'); var a = DB.get('Aset', m.Aset_ID); return { h: m, aset: a ? ambil_(a, 'Aset_ID Kode_Aset Nama_Aset Lokasi') : null, tangani: tanganiMtn_(ctx, m) }; }
function laporRusak_(ctx, p) {
  if (p.kunci) { var ada = DB.satu('Maintenance', function (r) { return r.Kunci_Klien === p.kunci; }); if (ada) return { id: ada.MTN_ID, no: ada.No_MTN, ulang: true }; } if (String(p.Judul || '').trim().length < 3) throw tolak_('Judul', 'Tulis apa yang rusak.'); if (!p.Lokasi && !p.Aset_ID && !p.Mesin_ID) throw tolak_('Lokasi', 'Isi lokasinya.'); var a = p.Aset_ID ? DB.get('Aset', p.Aset_ID) : null, n = nomor_('MTN'), pr = ['Tinggi', 'Normal', 'Rendah'].indexOf(p.Prioritas) > -1 ? p.Prioritas : 'Normal';
  DB.tambah('Maintenance', { MTN_ID: n.id, No_MTN: n.no, Tanggal: hariIni_(), Jenis: 'Perbaikan', Aset_ID: a ? a.Aset_ID : '', Mesin_ID: p.Mesin_ID && DB.get('Mesin', p.Mesin_ID) ? p.Mesin_ID : a ? a.Mesin_ID : '', Lokasi: String(p.Lokasi || (a ? a.Lokasi : '')).slice(0, 120), Judul: String(p.Judul).trim().slice(0, 150), Deskripsi: String(p.Deskripsi || '').slice(0, 1000), Prioritas: pr, Pelapor_ID: ctx.u.User_ID, Foto: lampiran_(p.foto || p.Lampiran), Status: 'Dilaporkan', Kunci_Klien: p.kunci || '' }, ctx); audit_(ctx, 'Tambah', 'Laporan kerusakan', n.no, null, { judul: p.Judul });
  DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Role_ID !== 'OPERATOR' && u.User_ID !== ctx.u.User_ID && (u.Departemen === 'GA' || p.Mesin_ID && u.Departemen === 'PROD'); }).forEach(function (u) { notif_('KERUSAKAN', { user: u }, { nomor: n.no, judul: p.Judul, lokasi: p.Lokasi || (a ? a.Nama_Aset : p.Mesin_ID ? (DB.get('Mesin', p.Mesin_ID) || {}).Kode_Mesin : '-'), pelapor: ctx.u.Nama_Lengkap, prioritas: pr }, n.id, '#/maintenance/' + n.id); }); return { id: n.id, no: n.no };
}
function jadwalMtn_(ctx, p) {
  if (!tanganiMtn_(ctx)) throw galat_('FORBIDDEN', 'Jadwal perawatan dibuat oleh GA atau Produksi.'); wajib_(p, { Judul: 'Pekerjaan', Tgl_Jadwal: 'Tanggal jadwal' }); if (!tglSah_(p.Tgl_Jadwal)) throw tolak_('Tgl_Jadwal', 'Tanggal tidak valid.'); var iv = Math.max(0, num_(p.Interval_Hari)), a = p.Aset_ID ? DB.get('Aset', p.Aset_ID) : null, n = nomor_('MTN');
  DB.tambah('Maintenance', { MTN_ID: n.id, No_MTN: n.no, Tanggal: hariIni_(), Jenis: 'Rutin', Aset_ID: a ? a.Aset_ID : '', Mesin_ID: p.Mesin_ID || (a ? a.Mesin_ID : ''), Lokasi: p.Lokasi || (a ? a.Lokasi : ''), Judul: String(p.Judul).slice(0, 150), Deskripsi: p.Deskripsi || '', Prioritas: 'Normal', Pelapor_ID: ctx.u.User_ID, Teknisi: p.Teknisi || '', Tgl_Jadwal: p.Tgl_Jadwal.slice(0, 10), Interval_Hari: iv, Foto: [], Status: 'Dijadwalkan' }, ctx); audit_(ctx, 'Tambah', 'Jadwal perawatan', n.no, null, { judul: p.Judul, interval: iv }); return { id: n.id, no: n.no };
}
function prosesMtn_(ctx, p) {
  var m = DB.get('Maintenance', p.id); if (!m) throw galat_('TIDAK_ADA', 'Laporan tidak ditemukan.'); if (!tanganiMtn_(ctx, m)) throw galat_('FORBIDDEN', 'Laporan ini ditangani GA' + (m.Mesin_ID ? ' atau Produksi' : '') + '.'); if (['Selesai', 'Ditolak'].indexOf(m.Status) > -1) throw galat_('KONFLIK', m.No_MTN + ' sudah ' + m.Status.toLowerCase() + '.'); var k = p.ke, l = Object.assign({}, m), u = {};
  if (k === 'Dikerjakan') u = { Status: k, Mulai_Pada: m.Mulai_Pada || kini_(), Teknisi: p.Teknisi || m.Teknisi || ctx.u.Nama_Lengkap }; else if (k === 'Ditolak') { if (String(p.Catatan || '').trim().length < 3) throw tolak_('Catatan', 'Alasan wajib diisi.'); u = { Status: k, Catatan: String(p.Catatan).slice(0, 300), Selesai_Pada: kini_() }; }
  else if (k === 'Selesai') {
    var b = num_(p.Biaya); if (b < 0) throw tolak_('Biaya', 'Tidak boleh negatif.'); if (String(p.Tindakan || '').trim().length < 3) throw tolak_('Tindakan', 'Tulis apa yang dikerjakan.'); if (b > 0 && p.Rekening) { catatKas_(ctx, { Tanggal: hariIni_(), Jenis: 'Keluar', Akun: p.Rekening, Kategori: 'Pemeliharaan', Keterangan: m.No_MTN + ' · ' + m.Judul, Ref_Tipe: 'MTN', Ref_No: m.No_MTN, Nilai: b, Kode_Akun: '6-1250', Cost_Center_ID: p.Cost_Center_ID || '' }); catatJurnal_(ctx, { tipe: 'MTN', no: m.No_MTN, ket: 'Pemeliharaan ' + m.Judul, cc: p.Cost_Center_ID, baris: [['6-1250', b], [akunKas_(p.Rekening), -b]] }); }
    u = { Status: k, Mulai_Pada: m.Mulai_Pada || kini_(), Selesai_Pada: kini_(), Tindakan: String(p.Tindakan).slice(0, 1000), Biaya: b, Teknisi: p.Teknisi || m.Teknisi || ctx.u.Nama_Lengkap }; if (p.Kondisi && m.Aset_ID && DB.get('Aset', m.Aset_ID)) DB.ubah('Aset', m.Aset_ID, { Kondisi: p.Kondisi }, ctx);
    if (m.Jenis === 'Rutin' && m.Interval_Hari > 0) { var n = nomor_('MTN'); DB.tambah('Maintenance', { MTN_ID: n.id, No_MTN: n.no, Tanggal: hariIni_(), Jenis: 'Rutin', Aset_ID: m.Aset_ID, Mesin_ID: m.Mesin_ID, Lokasi: m.Lokasi, Judul: m.Judul, Deskripsi: m.Deskripsi, Prioritas: 'Normal', Pelapor_ID: m.Pelapor_ID, Teknisi: m.Teknisi, Tgl_Jadwal: tglTambah_(hariIni_(), m.Interval_Hari), Interval_Hari: m.Interval_Hari, Foto: [], Status: 'Dijadwalkan' }, ctx); u.Catatan = 'Berikutnya ' + n.no + ' pada ' + tglTambah_(hariIni_(), m.Interval_Hari); }
  } else throw galat_('VALIDATION', 'Status tidak dikenal.'); DB.ubah('Maintenance', m.MTN_ID, u, ctx); audit_(ctx, 'Ubah', 'Maintenance', m.No_MTN, l, m); if (m.Pelapor_ID !== ctx.u.User_ID && m.Jenis === 'Perbaikan') lonceng_(m.Pelapor_ID, 'Laporan ' + m.No_MTN + ' ' + k.toLowerCase(), m.Judul + (u.Catatan ? ' · ' + u.Catatan : ''), '#/maintenance/' + m.MTN_ID, k === 'Selesai' ? 'sukses' : 'info'); return { status: k };
}

/* ---------- Permintaan ATK ---------- */
function lihatAtk_(ctx, r) { return ctx.u.Departemen === 'GA' || ['SUPERADMIN', 'DIREKSI'].indexOf(ctx.u.Role_ID) > -1 || r.Departemen === ctx.u.Departemen; }
function ambilAtk_(ctx, p) { var o = bungkusDok_('ATK', p.id), st = stokMap_(); if (!lihatAtk_(ctx, o.h) && !terlibat_(ctx, p.id)) throw galat_('FORBIDDEN', 'Permintaan departemen lain.'); o.stok = {}; o.d.forEach(function (d) { o.stok[d.Item_ID] = (st[d.Item_ID] || {}).ada || 0; }); o.serah = ctx.u.Role_ID === 'SUPERADMIN' || ctx.u.Departemen === 'GA' && ctx.u.Role_ID !== 'OPERATOR'; return o; }
function simpanAtk_(ctx, p) {
  var h = p.h || {}, l = p.id ? DB.get('ATK_Request', p.id) : null, d = barisBarang_(p.d, 'Detail_ID', { tanpaHarga: true }).map(function (b) { var i = DB.get('Item', b.Item_ID); if (['ATK', 'Consumable'].indexOf(i.Kategori) < 0) throw galat_('VALIDATION', i.Kode_Item + ' bukan barang ATK atau penunjang.'); b.Harga = i.Harga_Standar; b.Jumlah = bulat_(b.Qty * b.Harga); return b; }); if (l && l.Dibuat_Oleh !== ctx.u.User_ID && !boleh_(ctx, 'atk', 'U')) throw galat_('FORBIDDEN', 'Bukan permintaan Anda.');
  var isi = { Departemen: l ? l.Departemen : ctx.u.Departemen, Cost_Center_ID: h.Cost_Center_ID || '', Total_Nilai: bulat_(jumlah_(d, 'Jumlah'), 0), Catatan: String(h.Catatan || '').slice(0, 500) }, r; if (l) { cekDraf_('ATK', p.id); cekVersi_(l, p.ver); r = DB.ubah('ATK_Request', p.id, Object.assign({ Status: 'Draft' }, isi), ctx); } else r = simpanHeader_(ctx, 'ATK', '', isi); simpanDetail_('ATK_Detail', 'ATK_ID', r.ATK_ID, d); var o = { id: r.ATK_ID, no: r.No_ATK, status: r.Status }; if (p.ajukan) o.status = ajukan_(ctx, 'ATK', o.id).status; return o;
}
function atkDisetujui_(ctx, r) { DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Departemen === 'GA' && u.Role_ID !== 'OPERATOR' && u.User_ID !== ctx.u.User_ID; }).forEach(function (u) { lonceng_(u.User_ID, 'ATK siap diserahkan', r.No_ATK + ' · ' + (DEPT[r.Departemen] || r.Departemen), '#/atk/' + r.ATK_ID, 'stok'); }); }
/* Serahkan → stok keluar + jurnal beban. Yang stoknya kurang dibuatkan PR. */
function serahAtk_(ctx, p) {
  if (ctx.u.Departemen !== 'GA' && ctx.u.Role_ID !== 'SUPERADMIN') throw galat_('FORBIDDEN', 'Penyerahan dilakukan oleh GA.'); var r = DB.get('ATK_Request', p.id), st = stokMap_(), beri = 0, kurang = []; if (!r || ['Disetujui', 'Sebagian Diserahkan'].indexOf(r.Status) < 0) throw galat_('KONFLIK', 'Permintaan belum disetujui atau sudah selesai.');
  detail_('ATK_Detail', 'ATK_ID', r.ATK_ID).forEach(function (d) { var s = bulat_(d.Qty - d.Qty_Beri, 3), ada = (st[d.Item_ID] || {}).ada || 0, q = Math.min(s, ada); if (q > 0) { keluarFifo_(ctx, d.Item_ID, q, 'ATK', r.No_ATK); DB.ubah('ATK_Detail', d.Detail_ID, { Qty_Beri: bulat_(d.Qty_Beri + q, 3) }); beri += q; } if (s - q > 1e-6) kurang.push({ Item_ID: d.Item_ID, Qty: bulat_(s - q, 3), Harga: d.Harga }); });
  var pr = null; if (kurang.length && p.buatPr) pr = buatPr_(ctx, { Sumber: 'ATK', Tgl_Butuh: tglTambah_(hariIni_(), 7), Departemen: 'GA', Cost_Center_ID: r.Cost_Center_ID, Catatan: 'Kekurangan ' + r.No_ATK }, kurang); if (!beri && !pr) throw galat_('STOK', 'Stok semua barang di permintaan ini kosong.');
  var s2 = kurang.length ? (beri || r.Status === 'Sebagian Diserahkan' ? 'Sebagian Diserahkan' : 'Disetujui') : 'Selesai'; DB.ubah('ATK_Request', r.ATK_ID, { Status: s2, Diserahkan_Oleh: ctx.u.User_ID, Diserahkan_Pada: beri ? kini_() : r.Diserahkan_Pada }, ctx); audit_(ctx, 'Ubah', 'ATK diserahkan', r.No_ATK, null, { kurang: kurang.length }); if (beri) lonceng_(r.Dibuat_Oleh, 'ATK bisa diambil', r.No_ATK + (kurang.length ? ' · sebagian menyusul' : ''), '#/atk/' + r.ATK_ID, 'sukses'); return { status: s2, pr: pr ? pr.No_PR : '' };
}

/* ---------- Legalitas ---------- */
function simpanLegal_(ctx, p) {
  var r = ambil_(p, 'Jenis Nama Nomor Instansi Tgl_Terbit Tgl_Berakhir Ingatkan_Hari PIC_ID Catatan'), id = p.Legal_ID; wajib_(r, { Jenis: 'Jenis', Nama: 'Nama dokumen' }); if (r.Tgl_Terbit && r.Tgl_Berakhir && r.Tgl_Berakhir < r.Tgl_Terbit) throw tolak_('Tgl_Berakhir', 'Tidak boleh sebelum tanggal terbit.'); r.Ingatkan_Hari = num_(r.Ingatkan_Hari) || 60; r.Dokumen = lampiran_(p.Lampiran || p.Dokumen);
  if (id) { var l = Object.assign({}, DB.get('Legalitas', id)); cekVersi_(l, p.ver); if (!r.Dokumen.length) r.Dokumen = l.Dokumen; audit_(ctx, 'Ubah', 'Legalitas', r.Nama, l, DB.ubah('Legalitas', id, r, ctx)); return { id: id }; } id = idBaru_('LGL'); DB.tambah('Legalitas', Object.assign({ Legal_ID: id, Status: 'Aktif' }, r), ctx); audit_(ctx, 'Tambah', 'Legalitas', r.Nama, null, r); return { id: id };
}

/* ---------- Pengingat harian ---------- */
function pengingatUmum_() {
  var t = hariIni_(), kena = function (tgl, awal) { if (!tgl) return false; var s = selisihHari_(t, tgl); return s === awal || s === 30 && awal >= 30 || s === 7 || s === 1 || s === 0 || s < 0 && s % 7 === 0 && s > -60; }, k = { HR: [], GA: [], QC: [], PPIC: [] }, sisa = function (tgl) { var s = selisihHari_(t, tgl); return s < 0 ? 'lewat ' + -s + ' hari' : s === 0 ? 'hari ini' : s + ' hari lagi'; };
  DB.all('Karyawan_Detail').forEach(function (d) { var e = DB.get('Employee', d.Employee_ID); if (e && e.Status !== 'Nonaktif' && d.Akhir_Kontrak && !d.Tgl_Keluar && kena(d.Akhir_Kontrak, 60)) k.HR.push(['Kontrak ' + e.Nama + ' berakhir ' + sisa(d.Akhir_Kontrak), '#/sdm/' + e.Employee_ID]); });
  DB.all('Training').forEach(function (x) { if (x.Status === 'Dibatalkan') return; (x.Peserta || []).forEach(function (y) { var e = y.x && kena(y.x, 60) ? DB.get('Employee', y.e) : null; if (e && e.Status !== 'Nonaktif') k.HR.push(['Sertifikat ' + x.Nama_Training + ' — ' + e.Nama + ' ' + sisa(y.x), '#/training']); }); });
  DB.all('Legalitas').forEach(function (r) { if (r.Status !== 'Nonaktif' && kena(r.Tgl_Berakhir, r.Ingatkan_Hari || 60)) k.GA.push([r.Nama + ' berakhir ' + sisa(r.Tgl_Berakhir), '#/legalitas']); }); DB.all('Maintenance').forEach(function (m) { if (m.Status === 'Dijadwalkan' && m.Tgl_Jadwal && (m.Tgl_Jadwal === t || m.Tgl_Jadwal < t && selisihHari_(m.Tgl_Jadwal, t) % 7 === 0)) k.GA.push(['Perawatan ' + m.Judul + ' ' + sisa(m.Tgl_Jadwal), '#/maintenance/' + m.MTN_ID]); });
  DB.all('Kalibrasi').forEach(function (r) { if (r.Status !== 'Nonaktif' && kena(r.Tgl_Berikut, 30)) k.QC.push(['Kalibrasi ' + r.Kode_Alat + ' ' + sisa(r.Tgl_Berikut), '#/kalibrasi']); }); var P = {}; DB.all('CAPA').forEach(function (c) { if (c.Status !== 'Berjalan') return; detail_('CAPA_Tindakan', 'CAPA_ID', c.CAPA_ID).forEach(function (d) { if (d.Status !== 'Selesai' && kena(d.Target, 3)) (P[d.PIC_ID] = P[d.PIC_ID] || []).push([c.No_CAPA + ': ' + d.Tindakan.slice(0, 60) + ' ' + sisa(d.Target), '#/capa/' + c.CAPA_ID]); }); });
  DB.all('WBS').forEach(function (w) { var r = w.Hapus || w.Sumber !== 'MANUAL' || w.Progres >= 100 || !w.PIC_ID ? null : DB.get('Project', w.Project_ID); if (r && r.Status === 'Berjalan' && w.Tgl_Selesai && kena(w.Tgl_Selesai, 3)) (P[w.PIC_ID] = P[w.PIC_ID] || []).push([r.No_Project + ' · ' + w.Nama + ' ' + sisa(w.Tgl_Selesai), '#/project/' + r.Project_ID]); });
  kunci_(function () { DB.cari('Users', function (u) { return u.Status === 'Aktif' && u.Role_ID !== 'OPERATOR'; }).forEach(function (u) { var a = (k[u.Departemen] || []).concat(P[u.User_ID] || []); if (a.length) notif_('PENGINGAT', { user: u }, { jumlah: a.length, daftar: a.slice(0, 15).map(function (x) { return '• ' + x[0]; }).join('\n') }, '', a.length === 1 ? a[0][1] : a[0][1].replace(/\/[^\/]*$/, '')); }); });
}
/* Awal bulan: susutkan aset bulan lalu secara otomatis */
function susutOtomatis_() { var b = bulanLalu_(hariIni_().slice(0, 7)); if (prop_('SUSUT_AUTO') === b || !prop_('GL_MULAI') || !DB.all('Aset').length) return; kunci_(function () { if (statusPeriode_(b) !== 'Ditutup') susutkan_({ u: null }, b); setProp_('SUSUT_AUTO', b); }); }

  return { doPost: typeof doPost === 'function' ? doPost : null, doGet: typeof doGet === 'function' ? doGet : null, pemicuMenit: typeof pemicuMenit === 'function' ? pemicuMenit : null, pemicuHarian: typeof pemicuHarian === 'function' ? pemicuHarian : null,
    reset: function () { _DB = {}; _PEND = {}; _LOGQ = {}; _JRN = {}; _SSM = {}; _PROP = null; _PROP_UBAH = {}; _NQ = 0; _AKSI = null; _KUNCI = false; } };
};
