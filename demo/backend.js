/* demo/backend.js — DIBANGUN OTOMATIS oleh bangun-demo.js dari 16 berkas .gs (jangan diedit).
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
var APP_VERSION = '1.0.0';
var APP_NAMA = 'QIS ONE';
var SESI_JAM = 8;                 // F-01: sesi berakhir setelah 8 jam tidak aktif
var BATAS_GAGAL_LOGIN = 5;        // akun terkunci sementara
var MENIT_KUNCI = 15;

/* ---------- Spreadsheet (dipisah per domain, lihat PRD 4.1) ---------- */
var DB_NAMA = { MASTER: 'DB_MASTER', SALES: 'DB_SALES', PLAN: 'DB_PLAN', SCM: 'DB_SCM', PROD_QC: 'DB_PROD_QC', FINANCE: 'DB_FINANCE', SYSTEM: 'DB_SYSTEM' };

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
  MPS: ['PLAN', 'MPS_ID', 'No_MPS SO_ID Project_ID Item_Produk_ID Qty:n Tgl_Mulai Tgl_Selesai Status Catatan', { jejak: 1 }],
  MRP_Result: ['PLAN', 'MRP_ID', 'Run_ID Item_ID Qty_Kebutuhan:n Qty_Stok:n Qty_PO:n Qty_Kurang:n Tgl_Butuh Tgl_Pesan Vendor_ID Project_ID PR_ID Status Dibuat_Pada', {}],
  Work_Order_H: ['PLAN', 'WO_ID', 'No_WO Jenis SO_ID Project_ID MPS_ID WO_Induk_ID WO_Asal_ID NCR_ID Item_Produk_ID Mesin_ID Qty_Target:n Qty_Selesai:n Qty_Reject:n Tgl_Mulai_Rencana Tgl_Selesai_Rencana Tgl_Mulai_Aktual Tgl_Selesai_Aktual Status Alasan_Tolak Prioritas Biaya_Material_Aktual:n Biaya_Tenaga_Aktual:n Biaya_Overhead_Aktual:n Total_Nilai:n Departemen Catatan', { jejak: 1 }],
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
  /* DB_FINANCE */
  Budget: ['FINANCE', 'Budget_ID', 'Tahun Cost_Center_ID Nilai:n Catatan Status', { jejak: 1 }],
  AP_Invoice: ['FINANCE', 'AP_ID', 'No_AP No_Invoice_Vendor Tanggal Jatuh_Tempo Vendor_ID PO_ID Subtotal:n Pajak:n Total_Nilai:n Dibayar:n Status_Match Selisih_Nilai:n Status Alasan_Tolak Departemen Catatan Lampiran:j', { jejak: 1 }],
  AP_Invoice_D: ['FINANCE', 'Detail_ID', 'AP_ID PO_D_ID Item_ID Qty:n Harga:n Jumlah:n Hapus', {}],
  AP_Payment: ['FINANCE', 'Bayar_ID', 'No_Bayar Tanggal AP_ID Nilai:n Metode Rekening Bukti:j Dibuat_Oleh Dibuat_Pada', {}],
  AR_Invoice: ['FINANCE', 'AR_ID', 'No_AR Tanggal Jatuh_Tempo Customer_ID SO_ID DO_ID Subtotal:n Pajak:n Total_Nilai:n Mata_Uang Kurs:n Diterima:n Status Catatan', { jejak: 1 }],
  AR_Invoice_D: ['FINANCE', 'Detail_ID', 'AR_ID Item_ID Qty:n Satuan Harga:n Jumlah:n', {}],
  AR_Receipt: ['FINANCE', 'Terima_ID', 'No_Terima Tanggal AR_ID Nilai:n Metode Rekening Bukti:j Dibuat_Oleh Dibuat_Pada', {}],
  Kas_Bank: ['FINANCE', 'Kas_ID', 'Tanggal Jenis Akun Kategori Keterangan Ref_Tipe Ref_No Nilai:n Dibuat_Oleh Dibuat_Pada', {}],
  /* DB_SYSTEM */
  Users: ['SYSTEM', 'User_ID', 'Username Email Telepon Nama_Lengkap Password_Hash Salt Role_ID Departemen Employee_ID Status Login_Terakhir Gagal_Login:n Kunci_Sampai Harus_Ganti_Sandi:b Sesi_Rev:n', { jejak: 1 }],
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
  ['budget', 'Budget', 'Keuangan', ['FIN'], '*', ['LTUH', 'L', 'LUA', 'L', '']],
  ['ap', 'Hutang (AP)', 'Keuangan', ['FIN'], ['SCM'], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['ar', 'Piutang (AR)', 'Keuangan', ['FIN'], ['SALES'], ['LTUH', 'L', 'LUA', 'LTU', '']],
  ['kas', 'Kas & Bank', 'Keuangan', ['FIN'], [], ['LTUH', 'L', 'LUA', 'LTU', '']],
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
  AR: { nama: 'Invoice', h: 'AR_Invoice', d: 'AR_Invoice_D', fk: 'AR_ID', no: 'No_AR', fitur: 'ar', pihak: 'Customer_ID' }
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
  ['AP', '>=', 0, 'MANAGER@FIN', '', '']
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
  [aksiAuth_, aksiApproval_, aksiMaster_, aksiPenjualan_, aksiPerencanaan_, aksiPasokan_, aksiProduksi_, aksiMutu_, aksiKeuangan_, aksiDasbor_, aksiLaporan_, aksiNotifikasi_, aksiMigrasi_, aksiSistem_]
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
      ctx.u = u; ctx.hak = hakEfektif_(u);
      if (u.Harus_Ganti_Sandi && nama.indexOf('auth.') !== 0) throw galat_('GANTI_SANDI', 'Ganti kata sandi Anda terlebih dahulu.');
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
  var r = Object.assign({}, res); r.tokenBaru = buatToken_(sesi.u, sesi.r); return r;
}
/* Tulis aman diulang: permintaan dengan _kunci sama dijalankan paling banyak sekali. */
function tulisIdempoten_(ctx, a, p) {
  var idem = p._kunci ? 'idem_' + String(p._kunci).slice(0, 60) : ''; delete p._kunci;
  return kunci_(function () {
    if (idem) { var lama = CacheX.get(idem); if (lama) { lama.ulang = true; return lama; } }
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
    s.siap = { db: s[0], pk: s[1], kol: kol, tipe: tipe, jejak: !!o.jejak, log: !!o.log, diam: !!o.diam };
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
  var ubahTab = [], bumpData = false, tabel = Object.keys(_PEND), log = Object.keys(_LOGQ);
  try {
    tabel.forEach(function (t) {
      var p = _PEND[t], d = _DB[t], s = skema_(t), idx = Object.keys(p.ubah).map(Number).sort(function (a, b) { return a - b; });
      if (!idx.length && !p.tambah.length) return;
      ubahTab.push(t); if (!p.diam) bumpData = true;
      var sh = sheet_(t), baris = function (r) { return d.head.map(function (c) { return c ? keluar_(r[c], s.tipe[c]) : ''; }); }, i = 0;
      while (i < idx.length) {                                        // baris bersebelahan → satu setValues
        var a = idx[i], b = a; while (i + 1 < idx.length && idx[i + 1] - b <= 1) { i++; b = idx[i]; }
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
  try { _KUNCI = true; _DB = {}; _PROP = null; _PEND = {}; _LOGQ = {}; var r = fn(); flush_(); return r; }
  catch (e) { _PEND = {}; _LOGQ = {}; _DB = {}; _PROP_UBAH = {}; _PROP = null; _NQ = 0; throw e; }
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
function buatToken_(uid, rev) {
  var t = Date.now(), b = Utilities.base64EncodeWebSafe(JSON.stringify({ u: uid, r: Number(rev || 0), i: t, x: t + SESI_JAM * 3600e3 })).replace(/=+$/, '');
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
function hariIni_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'); }
function kini_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'); }
function tglTambah_(t, n) { var d = new Date(String(t).slice(0, 10) + 'T12:00:00+07:00'); return Utilities.formatDate(new Date(d.getTime() + n * 864e5), 'Asia/Jakarta', 'yyyy-MM-dd'); }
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
  ['Users', 'Akses_Matrix', 'Config', 'Item', 'Vendor', 'Customer', 'Project', 'Approval_Log', 'Work_Order_H', 'Stok_Saldo', 'Batch', 'PR_H', 'PO_H', 'Sales_Order_H'].forEach(function (t) { muat_(t); });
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
    notif_('APPROVAL_MINTA', { user: u }, { dokumen: DOK[jenis].nama, nomor: row[DOK[jenis].no], nilai: rupiah_(row.Total_Nilai), pihak: pihak_(jenis, row), pengaju: ctx.u.Nama_Lengkap, langkah: ke + '/' + total }, row[DOK[jenis].fk || 'NCR_ID'], '#/approval?id=' + row[DOK[jenis].fk || 'NCR_ID']);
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
  return { jenis: p.jenis, h: h, d: D.d ? detail_(D.d, D.fk, p.id) : [], garis: linimasa_(p.id), info: infoApproval_(p.jenis, h), bisa: DB.all('Approval_Log').some(function (a) { return a.Ref_ID === p.id && bolehPutus_(ctx, a); }) };
}
function infoApproval_(jenis, h) {                                    // peringatan yang perlu dilihat penyetuju
  var i = [];
  if (h.Lewat_Budget) i.push('Melebihi sisa budget cost center. Perlu persetujuan Direksi.');
  if (h.Lewat_PR) i.push('Nilai PO melebihi nilai PR yang disetujui.');
  if (jenis === 'NCR') i.push('Keputusan yang diusulkan: ' + h.Keputusan + '.');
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
function tautanDok_(jenis, id) { return '#/' + { QUO: 'quotation', SO: 'so', BOM: 'bom', WO: 'wo', PR: 'pr', PO: 'po', GRN: 'grn', DO: 'do', QC: 'qc', NCR: 'ncr', AP: 'ap', AR: 'ar' }[jenis] + '/' + id; }
/* Tindakan otomatis setelah persetujuan terakhir (PRD 4.6) */
function selesaiApproval_(ctx, jenis, row) {
  var f = { SO: soDisetujui_, BOM: bomDisetujui_, PO: poDisetujui_, NCR: ncrDisetujui_ }[jenis];
  if (f) f(ctx, row);
}

/* ===== Auth.gs ===== */
/* ============================================================================
 * Auth.gs — login, sesi, pengguna, role, dan matriks hak akses
 * ========================================================================== */
function aksiAuth_() {
  return {
    'auth.login': { publik: true, tulis: true, luar: true, fn: masukAkun_ },
    'auth.lupa': { publik: true, tulis: true, fn: lupaSandi_ },
    'auth.boot': { cache: false, fn: boot_ },
    'auth.gantiSandi': { tulis: true, fn: gantiSandi_ },
    'auth.keluarSemua': { tulis: true, fn: function (ctx) { DB.ubah('Users', ctx.u.User_ID, { Sesi_Rev: num_(ctx.u.Sesi_Rev) + 1 }, ctx); return true; } },
    'user.list': { f: 'pengaturan', fn: function () { return ringkas_(DB.all('Users').map(function (u) { var o = Object.assign({}, u); o.Terkunci = u.Kunci_Sampai && u.Kunci_Sampai > kini_() ? 1 : 0; return o; }), 'User_ID Username Nama_Lengkap Email Telepon Role_ID Departemen Employee_ID Status Login_Terakhir Terkunci Diubah_Pada'); } },
    'user.simpan': { f: 'pengaturan', h: 'TU', tulis: true, fn: simpanUser_ },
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
    if (u.Status !== 'Aktif') throw galat_('LOGIN', 'Akun Anda nonaktif. Hubungi Super Admin.');
    var baru = DB.ubah('Users', u.User_ID, { Login_Terakhir: kini_(), Gagal_Login: 0, Kunci_Sampai: '' }, null, true);
    audit_(ctx, 'Login', 'Masuk', u.Username);
    var pf = profil_(baru); return { token: buatToken_(u.User_ID, baru.Sesi_Rev), me: pf, awal: { EKSEKUTIF: [['dasbor.eksekutif', {}]], DEPARTEMEN: [['dasbor.departemen', {}]], STAF: [['dasbor.staf', {}]], PABRIK: [['pabrik.data', {}]], SISTEM: [['sistem.sehat', {}]] }[pf.dasbor] || [] };
  });
}
function lupaSandi_(ctx, p) {
  var un = String(p.username || '').trim().toLowerCase(); if (!un) throw tolak_('username', 'Isi nama pengguna dahulu.');
  var c = CacheService.getScriptCache(), k = 'lupa_' + hashPendek_(un); if (c.get(k)) return true; c.put(k, '1', 1800);
  var u = DB.satu('Users', function (r) { return r.Username.toLowerCase() === un || r.Email.toLowerCase() === un; });
  if (u) DB.all('Users').forEach(function (a) { if (a.Role_ID === 'SUPERADMIN' && a.Status === 'Aktif') lonceng_(a.User_ID, 'Permintaan reset sandi', u.Nama_Lengkap + ' (' + u.Username + ') lupa kata sandi.', '#/pengaturan?tab=pengguna&cari=' + u.Username, 'sistem'); });
  return true;                                                       // jawaban selalu sama
}
function profil_(u) {
  var r = DB.get('Roles', u.Role_ID) || {};
  return { id: u.User_ID, nama: u.Nama_Lengkap, username: u.Username, email: u.Email, role: u.Role_ID, roleNama: r.Nama_Role || u.Role_ID, mode: r.Mode || 'KANTOR', dasbor: r.Dasbor || 'STAF', dept: u.Departemen, deptNama: DEPT[u.Departemen] || u.Departemen, gantiSandi: !!u.Harus_Ganti_Sandi };
}
function boot_(ctx) {
  var u = ctx.u, k = {};
  ['NAMA_PERUSAHAAN', 'ALAMAT', 'TELEPON', 'EMAIL', 'NPWP', 'APP_URL', 'PPN_PERSEN', 'TERMIN_HARI', 'SHIFT', 'DAFTAR_SATUAN', 'KODE_DEFECT', 'ALASAN_DOWNTIME', 'AKUN_KAS'].forEach(function (x) { k[x] = konfig_(x); });
  return { me: profil_(u), hak: ctx.hak, kon: k, dept: DEPT, badge: badge_(ctx), hari: hariIni_() };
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
  if (id) {
    var lama = Object.assign({}, DB.get('Users', id)); cekVersi_(lama, p.ver);
    if (lama.Role_ID === 'SUPERADMIN' && (r.Role_ID !== 'SUPERADMIN' || r.Status !== 'Aktif') && DB.cari('Users', function (x) { return x.Role_ID === 'SUPERADMIN' && x.Status === 'Aktif'; }).length < 2) throw tolak_('Role_ID', 'Harus ada minimal satu Super Admin aktif.');
    if (r.Status !== 'Aktif' || r.Role_ID !== lama.Role_ID) r.Sesi_Rev = num_(lama.Sesi_Rev) + 1;      // sesi lama langsung berakhir
    audit_(ctx, 'Ubah', 'Pengguna', r.Username, lama, DB.ubah('Users', id, r, ctx));
  } else {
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
  var b = biayaProject_(), ap = peta_(DB.all('Customer'), 'Customer_ID'); return DB.cari('Project', function (r) { return r.Status !== 'Dibatalkan' && r.Status !== 'Draft' && (P.isi(r.Dibuat_Pada) || r.Status === 'Berjalan'); }).map(function (r) { var x = b[r.Project_ID] || { total: 0, target: 0, jadi: 0, material: 0, tenaga: 0, overhead: 0 }, pg = x.target ? x.jadi / x.target : 0, sel = r.Budget - x.total; return { id: r.Project_ID, no: r.No_Project, nama: r.Nama_Project, customer: r.Customer_ID, kontrak: r.Nilai_Kontrak, budget: r.Budget, aktual: bulat_(x.total, 0), selisih: bulat_(sel, 0), progres: Math.round(pg * 100), material: x.material, tenaga: x.tenaga, overhead: x.overhead, diperoleh: r.Nilai_Kontrak * pg, status: r.Status === 'Selesai' ? (sel < 0 ? 'Over Budget' : 'Selesai') : x.total > r.Budget ? 'Over Budget' : r.Budget && x.total > r.Budget * 0.9 && pg < 0.9 ? 'Berisiko' : 'Sesuai Rencana' }; });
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
    oee: o1.map(function (x) { return { mesin: x.mesin, oee: x.oee, a: x.a, p: x.p, q: x.q, target: (mesinT[x.mesin] || {}).Target_OEE || 85 }; }), kas: { masuk: masuk.slice(6), keluar: keluar.slice(6), bulan: b6 }, proyek: top, proyekAktif: pr.length
  };
}
/* Dashboard departemen: 4 kartu + 2 grafik yang berbeda per departemen */
function dasborDepartemen_(ctx, p) {
  var d = ctx.u.Departemen, P = periode_(p, 29), t = hariIni_(), b6 = bulanDaftar_(t, 6), kotak = kotakApproval_(ctx), tua = kotak.filter(function (a) { return selisihHari_(a.Dibuat_Pada, t) > 2; }).length, bln = t.slice(0, 7), blnLalu = bulanDaftar_(t, 2)[0];
  var dok = { SALES: ['Sales_Order_H', 'Quotation_H'], SENG: ['Cost_Estimation'], PPIC: ['Work_Order_H', 'MPS'], PROD: ['Work_Order_H'], SCM: ['PO_H', 'GRN_H', 'Delivery_Order_H'], QC: ['QC_Inspection', 'NCR'], FIN: ['AP_Invoice', 'AR_Invoice'] }[d] || ['PR_H'], jml = function (b) { return dok.reduce(function (s, tb) { return s + DB.cari(tb, function (r) { return String(r.Tanggal || r.Dibuat_Pada).slice(0, 7) === b && (tb !== 'PR_H' || r.Departemen === d); }).length; }, 0); };
  var o = { dept: d, kotak: { n: kotak.length, tua: tua, rows: kotak.slice().sort(function (a, b) { return a.Dibuat_Pada < b.Dibuat_Pada ? -1 : 1; }).slice(0, 5).map(function (a) { return ambil_(a, 'Jenis_Dokumen Ref_ID Ref_No Pihak Nilai Pengaju_ID Dibuat_Pada Langkah Total_Langkah'); }) }, dokBulan: jml(bln), dokLalu: jml(blnLalu), dokTren: b6.map(jml), kpi: null, telat: { n: 0, ket: '' }, g1: null, g2: null };
  var f = { SCM: dbScm_, QC: dbQc_, PROD: dbProd_, PPIC: dbPpic_, SALES: dbSales_, SENG: dbSeng_, FIN: dbFin_ }[d]; if (f) f(o, P, b6, t); else dbUmum_(o, d, b6, t); return o;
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
function dbUmum_(o, d, b6) { var r = DB.cari('PR_H', function (x) { return x.Departemen === d; }), ok = r.filter(function (x) { return ['Disetujui', 'Sebagian PO', 'Jadi PO'].indexOf(x.Status) > -1; }).length, k = kelompok_(r, 'Status'); o.g1 = { judul: 'Nilai PR per Bulan', jenis: 'batang', satuan: 'rp', label: b6, seri: [seri_('PR', perBulan_(r, b6, 'Tanggal', 'Total_Nilai'))] }; o.g2 = { judul: 'Status PR', baris: Object.keys(k).map(function (x) { return [x, Math.round(k[x].length / r.length * 100)]; }) }; o.kpi = { nama: 'PR Disetujui', nilai: r.length ? bulat_(ok / r.length * 100, 1) : null, satuan: '%', ket: r.length + ' PR' }; o.telat = { n: r.filter(function (x) { return x.Status === 'Ditolak'; }).length, ket: 'PR perlu diperbaiki' }; }

/* Dashboard staf: tugas hari ini, draf, dokumen ditolak */
function dasborStaf_(ctx) {
  var id = ctx.u.User_ID, draf = [], tolak = [], jalan = []; ['QUO', 'SO', 'BOM', 'PR', 'PO', 'NCR', 'AP'].forEach(function (j) { var D = DOK[j], pk = skema_(D.h).pk; DB.all(D.h).forEach(function (r) { if (r.Dibuat_Oleh !== id) return; var o = { jenis: j, id: r[pk], no: r[D.no], pihak: pihak_(j, r), nilai: r.Total_Nilai || 0, tgl: r.Diubah_Pada, alasan: r.Alasan_Tolak || '' }; if (r.Status === 'Draft') draf.push(o); else if (r.Status === 'Ditolak') tolak.push(o); else if (r.Status === 'Menunggu Approval') jalan.push(o); }); });
  var urut = function (a, b) { return a.tgl < b.tgl ? 1 : -1; }; return { tugas: tugas_(ctx), draf: draf.sort(urut).slice(0, 10), tolak: tolak.sort(urut).slice(0, 10), jalan: jalan.sort(urut).slice(0, 10) };
}
function tugas_(ctx) {
  var t = [], h = hariIni_(), tb = function (f, hak, n, teks, link, ikon) { if (n > 0 && boleh_(ctx, f, hak)) t.push({ n: n, teks: teks, link: link, ikon: ikon }); }, n = function (tab, f) { return DB.cari(tab, f).length; };
  tb('quotation', 'U', n('Quotation_H', function (r) { return r.Status === 'Disetujui'; }), 'quotation disetujui, kirim ke customer', '#/quotation?status=Disetujui', 'send'); tb('so', 'T', n('Quotation_H', function (r) { return r.Status === 'Menang' && !DB.satu('Sales_Order_H', function (s) { return s.Quotation_ID === r.Quotation_ID; }); }), 'quotation menang belum jadi SO', '#/quotation?status=Menang', 'receipt_long');
  tb('mps', 'U', n('MPS', function (r) { return r.Status === 'Usulan'; }), 'usulan MPS menunggu dijadwalkan', '#/mps?status=Usulan', 'calendar_month'); tb('wo', 'T', n('MPS', function (r) { return r.Status === 'Dijadwalkan'; }), 'MPS siap dibuatkan Work Order', '#/mps?status=Dijadwalkan', 'precision_manufacturing'); tb('po', 'T', n('PR_H', function (r) { return r.Status === 'Disetujui' || r.Status === 'Sebagian PO'; }), 'PR disetujui siap dijadikan PO', '#/pr?status=Disetujui', 'shopping_cart');
  tb('grn', 'T', n('PO_H', function (r) { return ['Disetujui', 'Sebagian Diterima'].indexOf(r.Status) > -1 && r.Tgl_Kirim <= h; }), 'PO dijadwalkan tiba', '#/grn/baru', 'inventory'); tb('qc', 'TU', n('QC_Inspection', function (r) { return r.Status === 'Menunggu'; }), 'inspeksi menunggu', '#/qc?status=Menunggu', 'verified'); tb('ap', 'T', poSiapTagihJumlah_(ctx), 'PO sudah diterima, belum ditagihkan', '#/ap/baru', 'request_quote'); tb('ap', 'U', n('AP_Invoice', function (r) { return r.Status === 'Siap Dibayar'; }), 'invoice vendor siap dibayar', '#/ap?status=Siap Dibayar', 'payments'); tb('ar', 'U', n('AR_Invoice', function (r) { return r.Status === 'Draft'; }), 'invoice customer siap diterbitkan', '#/ar?status=Draft', 'receipt'); return t;
}
function poSiapTagihJumlah_(ctx) { return boleh_(ctx, 'ap', 'T') ? poSiapTagih_().po.r.length : 0; }

/* Pencarian global (F-24): nomor dokumen, kode item, nama pelanggan/vendor, batch */
function cariGlobal_(ctx, p) {
  var q = String(p.q || '').trim().toLowerCase(), out = []; if (q.length < 2) return out; var cocok = function () { for (var i = 0; i < arguments.length; i++) if (String(arguments[i] || '').toLowerCase().indexOf(q) > -1) return true; return false; }, st = function (r) { return r.Status || ''; };
  ['SO', 'QUO', 'WO', 'PR', 'PO', 'GRN', 'DO', 'QC', 'NCR', 'AP', 'AR', 'BOM'].forEach(function (j) { var D = DOK[j]; if (!boleh_(ctx, D.fitur, 'L')) return; var pk = skema_(D.h).pk, s = j === 'PR' ? saringPr_(ctx) : null, n = 0, rows = DB.all(D.h); for (var i = rows.length - 1; i >= 0 && n < 6; i--) { var r = rows[i]; if (s && !s(r)) continue; var ph = pihak_(j, r); if (cocok(r[D.no], ph, r.No_Invoice_Vendor, r.No_PO_Customer)) { out.push({ jenis: D.nama, no: r[D.no], ket: ph, status: st(r), link: tautanDok_(j, r[pk]) }); n++; } } });
  if (boleh_(ctx, 'item', 'L')) DB.cari('Item', function (r) { return cocok(r.Kode_Item, r.Nama_Item); }).slice(0, 6).forEach(function (r) { out.push({ jenis: 'Item', no: r.Kode_Item, ket: r.Nama_Item, status: st(r), link: '#/item?cari=' + encodeURIComponent(r.Kode_Item) }); });
  if (boleh_(ctx, 'stok', 'L')) DB.cari('Batch', function (r) { return cocok(r.No_Batch); }).slice(0, 5).forEach(function (r) { out.push({ jenis: 'Batch', no: r.No_Batch, ket: (DB.get('Item', r.Item_ID) || {}).Nama_Item, status: r.Status_QC, link: '#/telusur?batch=' + encodeURIComponent(r.No_Batch) }); });
  if (boleh_(ctx, 'project', 'L')) DB.cari('Project', function (r) { return cocok(r.No_Project, r.Nama_Project); }).slice(0, 5).forEach(function (r) { out.push({ jenis: 'Project', no: r.No_Project, ket: r.Nama_Project, status: st(r), link: '#/project/' + r.Project_ID }); }); return out.slice(0, 40);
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
    'ap.batal': { f: 'ap', h: 'UH', tulis: true, fn: function (ctx, p) { batalkan_(ctx, 'AP', p.id, p.alasan, ['Draft', 'Ditolak', 'Menunggu Approval', 'Siap Dibayar']); return true; } },
    'ap.bayar': { f: 'ap', h: 'U', tulis: true, fn: bayarAp_ },
    'ar.list': { f: 'ar', fn: function (ctx, p) { return daftarDok_('AR_Invoice', 'AR_ID No_AR Tanggal Jatuh_Tempo Customer_ID SO_ID DO_ID Total_Nilai Mata_Uang Kurs Diterima Status', p); } },
    'ar.get': { f: 'ar', fn: function (ctx, p) { return bungkusDok_('AR', p.id, { terima: DB.cari('AR_Receipt', function (x) { return x.AR_ID === p.id; }), so: ambil_(DB.get('Sales_Order_H', (DB.get('AR_Invoice', p.id) || {}).SO_ID) || {}, 'SO_ID No_SO No_PO_Customer'), do: ambil_(DB.get('Delivery_Order_H', (DB.get('AR_Invoice', p.id) || {}).DO_ID) || {}, 'DO_ID No_DO') }); } },
    'ar.terbit': { f: 'ar', h: 'U', tulis: true, fn: terbitAr_ },
    'ar.terima': { f: 'ar', h: 'U', tulis: true, fn: terimaAr_ },
    'kas.list': { f: 'kas', fn: function (ctx, p) { var P = periode_(p, 180), semua = DB.all('Kas_Bank'), saldo = {}; semua.forEach(function (k) { saldo[k.Akun] = (saldo[k.Akun] || 0) + (k.Jenis === 'Masuk' ? k.Nilai : -k.Nilai); }); var o = ringkas_(semua.filter(function (k) { return P.isi(k.Tanggal); }).reverse(), 'Kas_ID Tanggal Jenis Akun Kategori Keterangan Ref_No Nilai Dibuat_Oleh'); o.saldo = saldo; return o; } },
    'kas.simpan': { f: 'kas', h: 'TU', tulis: true, fn: simpanKas_ },
    'budget.list': { f: 'budget', fn: function (ctx, p) { var th = String(p.tahun || hariIni_().slice(0, 4)), sem = ['DIREKSI', 'SUPERADMIN'].indexOf(ctx.u.Role_ID) > -1 || ctx.u.Departemen === 'FIN'; return ringkas_(DB.cari('Budget', function (b) { var c = DB.get('Cost_Center', b.Cost_Center_ID) || {}; return b.Tahun === th && b.Status !== 'Nonaktif' && (sem || c.Departemen === ctx.u.Departemen); }).map(function (b) { var o = Object.assign({}, b), s = sisaBudget_(b.Cost_Center_ID, th) || {}; o.Terpakai = s.pakai || 0; o.Sisa = s.sisa; return o; }), 'Budget_ID Tahun Cost_Center_ID Nilai Terpakai Sisa Catatan Diubah_Pada'); } },
    'budget.simpan': { f: 'budget', h: 'TU', tulis: true, fn: simpanBudget_ }
  };
}
/* ---------- Budget ---------- */
function sisaBudget_(cc, tahun) {
  var th = String(tahun || hariIni_().slice(0, 4)), b = DB.satu('Budget', function (x) { return x.Cost_Center_ID === cc && x.Tahun === th && x.Status !== 'Nonaktif'; }); if (!b) return null; var c = DB.get('Cost_Center', cc) || {}, pakai = 0, hidup = function (s) { return ['Draft', 'Ditolak', 'Dibatalkan'].indexOf(s) < 0; };
  var pr = {}; DB.all('PR_H').forEach(function (r) { if (r.Cost_Center_ID === cc && r.Tanggal.slice(0, 4) === th && hidup(r.Status)) { pr[r.PR_ID] = 1; pakai += r.Total_Nilai; } });
  DB.all('PO_H').forEach(function (r) { if (r.Cost_Center_ID !== cc || r.Tanggal.slice(0, 4) !== th || !hidup(r.Status)) return; var dpp = r.Subtotal - r.Diskon; if (r.PR_ID && pr[r.PR_ID]) { var np = jumlah_(detail_('PO_D', 'PO_ID', r.PO_ID), function (d) { return d.PR_D_ID ? d.Qty * num_((DB.get('PR_D', d.PR_D_ID) || {}).Harga) : 0; }); pakai += dpp - np; } else pakai += dpp; });
  return { nama: c.Nama || cc, nilai: b.Nilai, pakai: bulat_(pakai, 0), sisa: bulat_(b.Nilai - pakai, 0) };
}
function simpanBudget_(ctx, p) {
  var r = ambil_(p, 'Tahun Cost_Center_ID Nilai Catatan'); wajib_(r, { Tahun: 'Tahun', Cost_Center_ID: 'Cost center', Nilai: 'Nilai' }); r.Nilai = num_(r.Nilai); r.Tahun = String(r.Tahun); if (r.Nilai < 0) throw tolak_('Nilai', 'Tidak boleh negatif.'); if (!DB.get('Cost_Center', r.Cost_Center_ID)) throw tolak_('Cost_Center_ID', 'Cost center tidak dikenal.');
  if (DB.satu('Budget', function (b) { return b.Tahun === r.Tahun && b.Cost_Center_ID === r.Cost_Center_ID && b.Budget_ID !== p.Budget_ID && b.Status !== 'Nonaktif'; })) throw tolak_('Cost_Center_ID', 'Budget cost center ini untuk tahun ' + r.Tahun + ' sudah ada.');
  if (p.Budget_ID) { wajibHak_(ctx, 'budget', 'U'); var l = Object.assign({}, DB.get('Budget', p.Budget_ID)); cekVersi_(l, p.ver); audit_(ctx, 'Ubah', 'Budget', r.Tahun, l, DB.ubah('Budget', p.Budget_ID, r, ctx)); return { id: p.Budget_ID }; }
  wajibHak_(ctx, 'budget', 'TU'); var id = idBaru_('BGT'); DB.tambah('Budget', Object.assign({ Budget_ID: id, Status: 'Aktif' }, r), ctx); audit_(ctx, 'Tambah', 'Budget', r.Tahun, null, r); return { id: id };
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
function cekBayar_(p, sisa) { var n = num_(p.Nilai), t = cekTanggalDok_(p.Tanggal); if (n <= 0) throw tolak_('Nilai', 'Isi nilai pembayaran.'); if (n > sisa + 0.5) throw tolak_('Nilai', 'Melebihi sisa tagihan ' + rupiah_(sisa) + '.'); if (!p.Rekening) throw tolak_('Rekening', 'Pilih akun kas/bank.'); return { n: n, t: t }; }
function bayarAp_(ctx, p) {
  var a = DB.get('AP_Invoice', p.id); if (!a) throw galat_('TIDAK_ADA', 'Invoice tidak ditemukan.'); if (['Siap Dibayar', 'Dibayar Sebagian'].indexOf(a.Status) < 0) throw galat_('KONFLIK', 'Invoice berstatus ' + a.Status + ', belum bisa dibayar.'); var x = cekBayar_(p, a.Total_Nilai - a.Dibayar), n = nomor_('BKK'), total = bulat_(a.Dibayar + x.n), v = DB.get('Vendor', a.Vendor_ID) || {};
  DB.tambah('AP_Payment', { Bayar_ID: n.id, No_Bayar: n.no, Tanggal: x.t, AP_ID: a.AP_ID, Nilai: x.n, Metode: p.Metode || 'Transfer', Rekening: p.Rekening, Bukti: lampiran_(p.Bukti), Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }); DB.ubah('AP_Invoice', a.AP_ID, { Dibayar: total, Status: total >= a.Total_Nilai - 0.5 ? 'Lunas' : 'Dibayar Sebagian' }, ctx);
  catatKas_(ctx, { Tanggal: x.t, Jenis: 'Keluar', Akun: p.Rekening, Kategori: 'Pembayaran Vendor', Keterangan: v.Nama_Vendor + ' · ' + a.No_Invoice_Vendor, Ref_Tipe: 'AP', Ref_No: n.no, Nilai: x.n }); audit_(ctx, 'Tambah', 'Pembayaran AP', n.no, null, { invoice: a.No_AP, nilai: x.n }); return { no: n.no, status: DB.get('AP_Invoice', a.AP_ID).Status };
}
/* ---------- AR ---------- */
function arDariDo_(ctx, d, so) {
  var n = nomor_('INV'), c = DB.get('Customer', so.Customer_ID) || {}, i = 0, sub = 0; detail_('Delivery_Order_D', 'DO_ID', d.DO_ID).forEach(function (x) { var s = DB.get('Sales_Order_D', x.SO_D_ID), h = bulat_(s.Harga * (1 - s.Diskon_Persen / 100)), j = bulat_(x.Qty * h); sub += j; DB.tambah('AR_Invoice_D', { Detail_ID: n.id + '-' + pad_(++i, 2), AR_ID: n.id, Item_ID: x.Item_ID, Qty: x.Qty, Satuan: x.Satuan, Harga: h, Jumlah: j }); });
  var pajak = so.Subtotal - so.Diskon > 0 ? bulat_(sub * so.Pajak / (so.Subtotal - so.Diskon), 0) : 0; return DB.tambah('AR_Invoice', { AR_ID: n.id, No_AR: n.no, Tanggal: hariIni_(), Jatuh_Tempo: tglTambah_(hariIni_(), c.Termin_Hari || num_(konfig_('TERMIN_HARI', 30))), Customer_ID: so.Customer_ID, SO_ID: so.SO_ID, DO_ID: d.DO_ID, Subtotal: bulat_(sub), Pajak: pajak, Total_Nilai: bulat_(sub + pajak), Mata_Uang: so.Mata_Uang, Kurs: so.Kurs || 1, Status: 'Draft' }, ctx);
}
function terbitAr_(ctx, p) {
  var a = DB.get('AR_Invoice', p.id); if (!a || a.Status !== 'Draft') throw galat_('KONFLIK', 'Hanya invoice Draft yang bisa diterbitkan.'); var t = cekTanggalDok_(p.Tanggal || hariIni_()), jt = p.Jatuh_Tempo || a.Jatuh_Tempo; if (jt < t) throw tolak_('Jatuh_Tempo', 'Tidak boleh lebih awal dari tanggal invoice.');
  DB.ubah('AR_Invoice', a.AR_ID, { Status: 'Terbit', Tanggal: t, Jatuh_Tempo: jt, Catatan: p.Catatan || a.Catatan }, ctx); audit_(ctx, 'Ubah', 'Invoice terbit', a.No_AR); var c = DB.get('Customer', a.Customer_ID); if (c) notif_('INVOICE_TERBIT', { nama: c.PIC || c.Nama_Customer, email: c.Email, hp: c.Telepon }, { nomor: a.No_AR, nilai: (a.Mata_Uang === 'IDR' ? rupiah_(a.Total_Nilai) : a.Mata_Uang + ' ' + angka_(a.Total_Nilai)), tempo: jt, link: tautanCek_('AR', a.AR_ID) }, a.AR_ID); return { status: 'Terbit' };
}
function terimaAr_(ctx, p) {
  var a = DB.get('AR_Invoice', p.id); if (!a) throw galat_('TIDAK_ADA', 'Invoice tidak ditemukan.'); if (['Terbit', 'Dibayar Sebagian'].indexOf(a.Status) < 0) throw galat_('KONFLIK', 'Invoice berstatus ' + a.Status + '. Terbitkan dahulu.'); var x = cekBayar_(p, a.Total_Nilai - a.Diterima), n = nomor_('BKM'), total = bulat_(a.Diterima + x.n), c = DB.get('Customer', a.Customer_ID) || {};
  DB.tambah('AR_Receipt', { Terima_ID: n.id, No_Terima: n.no, Tanggal: x.t, AR_ID: a.AR_ID, Nilai: x.n, Metode: p.Metode || 'Transfer', Rekening: p.Rekening, Bukti: lampiran_(p.Bukti), Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }); DB.ubah('AR_Invoice', a.AR_ID, { Diterima: total, Status: total >= a.Total_Nilai - 0.5 ? 'Lunas' : 'Dibayar Sebagian' }, ctx);
  catatKas_(ctx, { Tanggal: x.t, Jenis: 'Masuk', Akun: p.Rekening, Kategori: 'Penerimaan Customer', Keterangan: c.Nama_Customer + ' · ' + a.No_AR, Ref_Tipe: 'AR', Ref_No: n.no, Nilai: bulat_(x.n * (a.Kurs || 1)) }); audit_(ctx, 'Tambah', 'Penerimaan AR', n.no, null, { invoice: a.No_AR, nilai: x.n }); segarkanSo_(ctx, a.SO_ID); return { no: n.no, status: DB.get('AR_Invoice', a.AR_ID).Status };
}
function simpanKas_(ctx, p) {
  wajib_(p, { Jenis: 'Jenis', Akun: 'Akun', Kategori: 'Kategori', Keterangan: 'Keterangan', Nilai: 'Nilai' }); var t = cekTanggalDok_(p.Tanggal), n = num_(p.Nilai); if (['Masuk', 'Keluar'].indexOf(p.Jenis) < 0) throw tolak_('Jenis', 'Pilih Masuk atau Keluar.'); if (n <= 0) throw tolak_('Nilai', 'Harus lebih dari 0.');
  var no = nomor_('KAS').no, id = catatKas_(ctx, { Tanggal: t, Jenis: p.Jenis, Akun: p.Akun, Kategori: p.Kategori, Keterangan: String(p.Keterangan).slice(0, 300), Ref_Tipe: 'KAS', Ref_No: no, Nilai: n }); audit_(ctx, 'Tambah', 'Kas & Bank', no, null, ambil_(p, 'Jenis Akun Kategori Keterangan Nilai')); return { id: id, no: no };
}

/* ===== Laporan.gs ===== */
/* ============================================================================
 * Laporan.gs — katalog laporan. Setiap laporan mengembalikan bentuk yang sama:
 * { judul, ket, grafik:{jenis,label,seri,satuan}, kolom:[[kunci,judul,tipe]], baris:[[...]] }
 * tipe kolom: t teks · n angka · rp rupiah · p persen · d tanggal · item/vendor/customer/mesin/project/user = rujukan
 * ========================================================================== */
var LAPORAN = [
  ['umur_piutang', 'Umur Piutang', 'Keuangan', 'ar'], ['umur_hutang', 'Umur Hutang', 'Keuangan', 'ap'], ['arus_kas', 'Arus Kas Bulanan', 'Keuangan', 'kas'], ['budget', 'Realisasi Budget', 'Keuangan', 'budget'], ['laba_project', 'Biaya & Laba per Project', 'Keuangan', 'project'], ['biaya_produksi', 'Komposisi Biaya Produksi', 'Keuangan', 'wo'],
  ['oee', 'OEE per Mesin', 'Produksi', 'produksi'], ['downtime', 'Downtime & Penyebab', 'Produksi', 'produksi'], ['hasil', 'Hasil Produksi Harian', 'Produksi', 'produksi'], ['wo_status', 'Work Order & Keterlambatan', 'Produksi', 'wo'],
  ['stok_nilai', 'Nilai Stok per Kategori', 'Rantai Pasok', 'stok'], ['po_bulan', 'Nilai PO per Vendor', 'Rantai Pasok', 'po'], ['vendor', 'Ketepatan Kirim Vendor', 'Rantai Pasok', 'grn'], ['mutasi', 'Mutasi Stok', 'Rantai Pasok', 'stok'],
  ['defect', 'Defect Rate Bulanan', 'Mutu', 'qc'], ['pareto', 'Pareto Jenis Defect', 'Mutu', 'qc'], ['ncr', 'Rekap NCR', 'Mutu', 'ncr'],
  ['tren_jual', 'Tren Penjualan', 'Penjualan', 'so'], ['per_customer', 'Penjualan per Customer', 'Penjualan', 'so'], ['pipeline', 'Pipeline Quotation', 'Penjualan', 'quotation'], ['kirim', 'Ketepatan Pengiriman', 'Penjualan', 'do']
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
    kirim: function (P) { var so = peta_(DB.all('Sales_Order_H'), 'SO_ID'), rows = DB.cari('Delivery_Order_H', function (r) { return r.Status === 'Terkirim' && P.isi(r.Tgl_Kirim); }), b = bulanRentang_(P), x = b.map(function (m) { return tepatKirim_(periode_({ dari: m + '-01', sampai: m + '-31' })).persen || 0; }); return { grafik: { jenis: 'garis', satuan: '%', label: b, seri: [seri_('Tepat waktu', x, 'aksen')] }, kolom: [['n', 'Surat Jalan', 't'], ['s', 'Sales Order', 't'], ['c', 'Customer', 'customer'], ['j', 'Janji Kirim', 'd'], ['k', 'Dikirim', 'd'], ['h', 'Terlambat (hari)', 'n']], baris: rows.slice().reverse().map(function (r) { var s = so[r.SO_ID] || {}; return [r.No_DO, s.No_SO, r.Customer_ID, s.Tgl_Kirim_Janji, r.Tgl_Kirim, Math.max(0, selisihHari_(s.Tgl_Kirim_Janji, r.Tgl_Kirim))]; }) }; }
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
  Kode_Vendor: 'kode kodesupplier', Nama_Vendor: 'nama supplier namasupplier vendor', Kode_Customer: 'kode kodepelanggan', Nama_Customer: 'nama pelanggan customer namapelanggan', PIC: 'kontak contact', Telepon: 'hp telp phone nowa whatsapp', Alamat: 'address', Termin_Hari: 'top termin terms', NIK: 'nip idkaryawan', Nama: 'namakaryawan namalengkap', Departemen: 'dept divisi bagian', Jabatan: 'posisi', Kode_Mesin: 'kode', Nama_Mesin: 'nama mesin', Kode_Gudang: 'kode', Nama_Gudang: 'nama gudang', Kode: 'kodecc costcenter', Tarif_Jam: 'tarif upahjam', Gudang: 'warehouse lokasi', Batch: 'nobatch lot nolot', Qty: 'stok jumlah saldo quantity', Harga: 'hargasatuan hpp cost'
};
var TARGET_MIGRASI = { item: 'Item & Material', vendor: 'Vendor', customer: 'Customer', karyawan: 'Karyawan', mesin: 'Mesin', gudang: 'Gudang', cost_center: 'Cost Center', stok_awal: 'Stok Awal (per batch)' };
function aksiMigrasi_() {
  return {
    'migrasi.info': { f: 'pengaturan', fn: function () { return Object.keys(TARGET_MIGRASI).map(function (k) { return { kode: k, nama: TARGET_MIGRASI[k], kolom: kolomMigrasi_(k), wajib: wajibMigrasi_(k) }; }); } },
    'migrasi.pindai': { f: 'pengaturan', h: 'TU', cache: false, fn: function (ctx, p) { return migrasi_(ctx, p, false); } },
    'migrasi.jalankan': { f: 'pengaturan', h: 'TU', tulis: true, luar: true, fn: function (ctx, p) { var s = sumberMigrasi_(p); return kunci_(function () { var h = migrasi_(ctx, p, true, s); audit_(ctx, 'Tambah', 'Migrasi ' + TARGET_MIGRASI[p.target], '', null, { tambah: h.tambah, ubah: h.ubah, lewati: h.lewati }); return h; }); } }
  };
}
function kolomMigrasi_(k) { return k === 'stok_awal' ? ['Kode_Item', 'Gudang', 'Batch', 'Qty', 'Harga'] : MASTER[k].isi.split(' ').filter(function (c) { return c !== 'Status'; }); }
function wajibMigrasi_(k) { return k === 'stok_awal' ? ['Kode_Item', 'Qty'] : Object.keys(MASTER[k].wajib); }
function sumberMigrasi_(p) {
  if (p.tempel) { var b = String(p.tempel).replace(/\r/g, '').split('\n').filter(function (x) { return x.trim(); }), pm = b[0].indexOf('\t') > -1 ? '\t' : b[0].indexOf(';') > -1 ? ';' : ','; return { sheets: [], sheet: 'Tempelan', data: b.slice(0, 5001).map(function (x) { return x.split(pm).map(function (s) { return s.trim().replace(/^"|"$/g, ''); }); }) }; }
  var m = String(p.url || '').match(/\/d\/([A-Za-z0-9_-]{20,})/), id = m ? m[1] : String(p.url || '').trim(); if (!id) throw tolak_('url', 'Tempel tautan spreadsheet lama atau data dari Excel.'); if (Object.keys(DB_NAMA).some(function (d) { return prop_('SS_' + d) === id; })) throw tolak_('url', 'Ini database QIS ONE sendiri. Masukkan spreadsheet LAMA.');
  var ss; try { ss = SpreadsheetApp.openById(id); } catch (e) { throw tolak_('url', 'Spreadsheet tidak bisa dibuka. Pastikan tautan benar dan dibagikan ke akun pemilik QIS ONE.'); }
  var nama = ss.getSheets().map(function (s) { return s.getName(); }), sh = ss.getSheetByName(p.sheet || nama[0]); if (!sh) throw tolak_('sheet', 'Tab tidak ditemukan.'); return { sheets: nama, sheet: sh.getName(), data: sh.getLastRow() ? sh.getDataRange().getValues().slice(0, 5001) : [] };
}
function polos_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function petaOtomatis_(head, kolom) { var o = {}, pakai = {}; kolom.forEach(function (k) { var i = head.findIndex(function (h, j) { return !pakai[j] && polos_(h) === polos_(k); }); if (i > -1) { o[k] = i; pakai[i] = 1; } }); kolom.forEach(function (k) { if (o[k] !== undefined) return; var al = (ALIAS_KOLOM[k] || '').split(' '), i = head.findIndex(function (h, j) { return !pakai[j] && polos_(h) && al.indexOf(polos_(h)) > -1; }); if (i > -1) { o[k] = i; pakai[i] = 1; } }); return o; }
function angkaBebas_(v) { if (typeof v === 'number') return v; var s = String(v || '').replace(/[^\d.,-]/g, ''); if (/,\d{1,2}$/.test(s) || /\.\d{3}(\.|,|$)/.test(s)) s = s.replace(/\./g, '').replace(',', '.'); else s = s.replace(/,/g, ''); return parseFloat(s) || 0; }
var KATEGORI_ALIAS = { raw: 'Raw', bahanbaku: 'Raw', rawmaterial: 'Raw', rm: 'Raw', wip: 'WIP', setengahjadi: 'WIP', fg: 'FG', barangjadi: 'FG', finishedgood: 'FG', finishedgoods: 'FG', consumable: 'Consumable', penunjang: 'Consumable', bahanpenunjang: 'Consumable' };
function migrasi_(ctx, p, tulis, sumber) {
  if (!TARGET_MIGRASI[p.target]) throw tolak_('target', 'Pilih jenis data.'); var s = sumber || sumberMigrasi_(p), kolom = kolomMigrasi_(p.target), wj = wajibMigrasi_(p.target), head = (s.data[0] || []).map(String), peta = p.peta || petaOtomatis_(head, kolom), h = { sheets: s.sheets, sheet: s.sheet, header: head, peta: peta, tambah: 0, ubah: 0, lewati: 0, galat: [], contoh: [] }, sudah = {};
  var M = MASTER[p.target], sk = M ? skema_(M.t) : null, lama = {}; if (M) DB.all(M.t).forEach(function (r) { lama[String(r[M.unik]).toUpperCase()] = r; });
  var vendor = {}, gudang = {}, item = {}; DB.all('Vendor').forEach(function (r) { [r.Vendor_ID, r.Kode_Vendor, r.Nama_Vendor].forEach(function (x) { vendor[polos_(x)] = r.Vendor_ID; }); }); DB.all('Gudang').forEach(function (r) { [r.Gudang_ID, r.Kode_Gudang, r.Nama_Gudang].forEach(function (x) { gudang[polos_(x)] = r.Gudang_ID; }); }); DB.all('Item').forEach(function (r) { item[r.Kode_Item.toUpperCase()] = r; }); var salah = function (i, m) { if (h.galat.length < 50) h.galat.push('Baris ' + (i + 2) + ': ' + m); h.lewati++; };
  s.data.slice(1).forEach(function (b, i) {
    if (!b.some(function (x) { return x !== '' && x !== null; })) return; var o = {}; kolom.forEach(function (k) { if (peta[k] === undefined || peta[k] === '' || peta[k] === null) return; var v = b[peta[k]]; o[k] = v instanceof Date ? masuk_(v) : v; });
    var kosong = wj.filter(function (k) { return String(o[k] === undefined ? '' : o[k]).trim() === ''; }); if (kosong.length) return salah(i, kosong.join(', ') + ' kosong');
    if (!M) return stokAwal_(ctx, o, i, h, salah, item, gudang, tulis, sudah);
    kolom.forEach(function (k) { if (o[k] === undefined) return; if (sk.tipe[k] === 'n') o[k] = angkaBebas_(o[k]); else if (sk.tipe[k] === 'b') o[k] = /^(true|ya|1|y|yes)$/i.test(String(o[k])); else o[k] = String(o[k]).trim(); }); var kunci = String(o[M.unik]).toUpperCase(); o[M.unik] = kunci; if (sudah[kunci]) return salah(i, kunci + ' ganda di sumber'); sudah[kunci] = 1;
    if (o.Telepon) o.Telepon = hp08_(o.Telepon) || o.Telepon; if (o.Email) { o.Email = o.Email.toLowerCase(); if (!emailSah_(o.Email)) o.Email = ''; }
    if (o.Kategori !== undefined) { var kt = KATEGORI_ALIAS[polos_(o.Kategori)]; if (!kt) return salah(i, 'Kategori "' + o.Kategori + '" tidak dikenal (Raw, WIP, FG, Consumable)'); o.Kategori = kt; } if (o.Vendor_Utama_ID) o.Vendor_Utama_ID = vendor[polos_(o.Vendor_Utama_ID)] || ''; if (o.Lokasi_Gudang) o.Lokasi_Gudang = gudang[polos_(o.Lokasi_Gudang)] || ''; if (o.Satuan) o.Satuan = o.Satuan.toUpperCase();
    if (o.Departemen !== undefined) { var dp = Object.keys(DEPT).filter(function (d) { return polos_(d) === polos_(o.Departemen) || polos_(DEPT[d]) === polos_(o.Departemen); })[0]; if (!dp) return salah(i, 'Departemen "' + o.Departemen + '" tidak dikenal'); o.Departemen = dp; }
    if (h.contoh.length < 5) h.contoh.push(o); var ada = lama[kunci];
    if (ada) { var beda = {}, n = 0; kolom.forEach(function (k) { if (o[k] === undefined || o[k] === '' || k === M.unik) return; if (String(ada[k]) !== String(o[k])) { beda[k] = o[k]; n++; } }); if (!n) { h.lewati++; return; } h.ubah++; if (tulis) DB.ubah(M.t, ada[sk.pk], beda, ctx); }   // Status di QIS ONE tidak pernah ditimpa
    else { h.tambah++; if (tulis) { var x = { Status: 'Aktif' }; x[sk.pk] = idBaru_(M.kode); if (p.target === 'gudang' && !o.Jenis) o.Jenis = 'Bahan Baku'; DB.tambah(M.t, Object.assign(x, o), ctx); } }
  }); return h;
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
    'ncr.get': { f: 'ncr', fn: function (ctx, p) { var o = bungkusDok_('NCR', p.id), w = o.h.WO_Rework_ID ? DB.get('Work_Order_H', o.h.WO_Rework_ID) : null; o.rework = w ? ambil_(w, 'WO_ID No_WO Status') : null; return o; } },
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
  DB.ubah('Work_Order_H', w.WO_ID, { Status: 'Selesai' }, ctx); if (w.MPS_ID && !w.WO_Induk_ID && w.Jenis !== 'Rework' && DB.get('MPS', w.MPS_ID)) DB.ubah('MPS', w.MPS_ID, { Status: 'Selesai' }, ctx); if (w.SO_ID) segarkanSo_(ctx, w.SO_ID);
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
  var b = r.No_Batch, patch = { Status: 'Selesai', Approver_ID: ctx.u.User_ID, Tgl_Selesai: hariIni_() }, keluar = function (jenis) { DB.cari('Stok_Saldo', function (s) { return s.No_Batch === b && s.Qty > 0; }).map(function (s) { return { g: s.Gudang_ID, q: s.Qty }; }).forEach(function (s) { mutasi_(ctx, { Jenis: jenis, Item_ID: r.Item_ID, Gudang_ID: s.g, No_Batch: b, Qty: -s.q, Ref_Tipe: 'NCR', Ref_No: r.No_NCR }); }); };
  var gd = r.Ref_Tipe === 'GRN' ? DB.satu('GRN_D', function (d) { return d.QC_ID === r.QC_ID; }) : null;
  if (r.Keputusan === 'Terima dengan Konsesi') { if (b) DB.ubah('Batch', b, { Status_QC: 'Konsesi' }); if (gd) DB.ubah('GRN_D', gd.Detail_ID, { Status_QC: 'Konsesi', Qty_Tolak: 0 }); }
  else if (r.Keputusan === 'Reject') { if (b) { keluar('Reject'); DB.ubah('Batch', b, { Status_QC: 'Ditolak' }); } if (gd) DB.ubah('GRN_D', gd.Detail_ID, { Status_QC: gd.Qty_Tolak < gd.Qty ? 'Sebagian' : 'Ditolak' }); }
  else if (r.Keputusan === 'Retur Vendor') { keluar('Keluar'); DB.ubah('Batch', b, { Status_QC: 'Diretur' }); if (gd) { DB.ubah('GRN_D', gd.Detail_ID, { Status_QC: gd.Qty_Tolak < gd.Qty ? 'Sebagian' : 'Ditolak' }); var d = DB.get('PO_D', gd.PO_D_ID); DB.ubah('PO_D', d.Detail_ID, { Qty_Terima: Math.max(0, bulat_(d.Qty_Terima - r.Qty_Bermasalah, 3)) }); segarkanPo_(ctx, d.PO_ID); } }
  else if (r.Keputusan === 'Rework') {
    var w = DB.get('Work_Order_H', r.Ref_ID); if (b) { keluar('Keluar'); DB.ubah('Batch', b, { Status_QC: 'Rework' }); }
    var x = buatWo_(ctx, { Jenis: 'Rework', WO_Asal_ID: w.WO_ID, NCR_ID: r.NCR_ID, Item_Produk_ID: r.Item_ID, Mesin_ID: w.Mesin_ID, Qty_Target: r.Qty_Bermasalah, SO_ID: w.SO_ID, Project_ID: w.Project_ID, Tgl_Mulai_Rencana: hariIni_() + ' 07:00', Tgl_Selesai_Rencana: tglTambah_(hariIni_(), 2) + ' 17:00', Prioritas: 'Tinggi', Catatan: 'Rework dari ' + w.No_WO + ' (' + r.No_NCR + ')' }, []); DB.ubah('Work_Order_H', x.WO_ID, { Status: 'Dijadwalkan' }, ctx); patch.WO_Rework_ID = x.WO_ID;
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
  TAGIHAN_CUSTOMER: ['Pengingat jatuh tempo (ke customer)', false, false, 'Pengingat invoice {nomor}', 'Yth. {nama},\nInvoice *{nomor}* sebesar {nilai} jatuh tempo pada {tempo}. Abaikan pesan ini bila sudah dibayar.\n— {perusahaan}']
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
    if (u) lonceng_(u.User_ID, isiTemplat_(k.subjek, v), isiTemplat_(k.pesan, Object.assign({}, v, { link: '' })).replace(/\*/g, '').split('\n').slice(1).join(' ').slice(0, 240), tautan, { APPROVAL_MINTA: 'approval', APPROVAL_HASIL: 'approval', STOK_MINIMUM: 'peringatan', COST_OVERRUN: 'bahaya', NCR_TERBIT: 'mutu', JATUH_TEMPO: 'uang' }[event]);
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
function gudangBawaan_(kategori) { var j = { Raw: 'Bahan Baku', Consumable: 'Bahan Baku', WIP: 'WIP', FG: 'Barang Jadi' }[kategori], g = DB.satu('Gudang', function (x) { return x.Status !== 'Nonaktif' && x.Jenis === j; }) || DB.satu('Gudang', function (x) { return x.Status !== 'Nonaktif'; }); if (!g) throw galat_('VALIDATION', 'Belum ada gudang aktif. Tambahkan gudang di Master Data.'); return g.Gudang_ID; }

/* ---------- Mesin stok ---------- */
function batchSiap_(b) { return !!b && (b.Status_QC === 'Lulus' || b.Status_QC === 'Konsesi'); }
function mutasi_(ctx, m) {
  var id = m.Item_ID + '|' + m.Gudang_ID + '|' + m.No_Batch, s = DB.get('Stok_Saldo', id), it = DB.get('Item', m.Item_ID), sisa = bulat_((s ? s.Qty : 0) + m.Qty, 4);
  if (sisa < 0) throw galat_('STOK', 'Stok ' + it.Kode_Item + ' (' + it.Nama_Item + ') di ' + (DB.get('Gudang', m.Gudang_ID) || {}).Nama_Gudang + ' hanya tersisa ' + angka_(s ? s.Qty : 0) + ' ' + it.Satuan + ', tidak cukup untuk ' + angka_(-m.Qty) + ' ' + it.Satuan + '.');
  if (s) DB.ubah('Stok_Saldo', id, { Qty: sisa }); else DB.tambah('Stok_Saldo', { Saldo_ID: id, Item_ID: m.Item_ID, Gudang_ID: m.Gudang_ID, No_Batch: m.No_Batch, Qty: sisa, Tgl_Masuk: hariIni_() });
  var harga = m.Harga === undefined ? num_((DB.get('Batch', m.No_Batch) || {}).Harga_Satuan) : m.Harga;
  DB.catat('Stok_Mutasi', { Mutasi_ID: 'MUT-' + pad_(urut_('MUT'), 6), Tanggal: hariIni_(), Item_ID: m.Item_ID, Gudang_ID: m.Gudang_ID, Jenis: m.Jenis, Qty: m.Qty, Satuan: it.Satuan, No_Batch: m.No_Batch, Ref_Tipe: m.Ref_Tipe, Ref_No: m.Ref_No, Harga_Satuan: harga, Nilai: bulat_(harga * m.Qty), Catatan: m.Catatan || '', Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() });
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
    DB.ubah('Sales_Order_H', so.SO_ID, { Project_ID: pid }, ctx);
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
function biayaProject_() {                                            // {project: {material,tenaga,overhead,target,jadi}}
  var m = {}; DB.all('Work_Order_H').forEach(function (w) {
    if (!w.Project_ID || w.Status === 'Dibatalkan') return; var x = m[w.Project_ID] = m[w.Project_ID] || { material: 0, tenaga: 0, overhead: 0, target: 0, jadi: 0, total: 0 };
    x.material += w.Biaya_Material_Aktual; x.tenaga += w.Biaya_Tenaga_Aktual; x.overhead += w.Biaya_Overhead_Aktual; x.total = x.material + x.tenaga + x.overhead;
    if (!w.WO_Induk_ID && w.Jenis !== 'Rework') { x.target += w.Qty_Target; x.jadi += Math.min(w.Qty_Target, w.Qty_Selesai); }
  }); return m;
}
function daftarProject_(ctx, p) {
  var P = periode_(p, 365), b = biayaProject_(), rows = DB.cari('Project', function (r) { return P.isi(r.Dibuat_Pada) || (!p.dari && ['Selesai', 'Dibatalkan'].indexOf(r.Status) < 0); }).slice().reverse().map(function (r) { var x = b[r.Project_ID] || {}, o = Object.assign({}, r); o.Aktual = bulat_(x.total || 0, 0); o.Progres = x.target ? Math.round(x.jadi / x.target * 100) : 0; return o; });
  return ringkas_(rows, 'Project_ID No_Project Nama_Project SO_ID Customer_ID PIC Tgl_Mulai Tgl_Selesai Nilai_Kontrak Budget Aktual Progres Status Diubah_Pada');
}
function ambilProject_(ctx, p) {
  var r = DB.get('Project', p.id); if (!r) throw galat_('TIDAK_ADA', 'Project tidak ditemukan.'); var x = biayaProject_()[p.id] || { material: 0, tenaga: 0, overhead: 0, total: 0, target: 0, jadi: 0 };
  return { h: r, biaya: x, wo: DB.cari('Work_Order_H', function (w) { return w.Project_ID === p.id; }).map(function (w) { return ambil_(w, 'WO_ID No_WO Jenis Item_Produk_ID Qty_Target Qty_Selesai Qty_Reject Status Biaya_Material_Aktual Biaya_Tenaga_Aktual Biaya_Overhead_Aktual'); }), po: boleh_(ctx, 'po', 'L') ? DB.cari('PO_H', function (w) { return w.Project_ID === p.id; }).map(function (w) { return ambil_(w, 'PO_ID No_PO Vendor_ID Total_Nilai Status'); }) : [] };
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
  var r = DB.get('Project', pid); if (!r || !r.Budget || r.Alert_Budget) return; var x = biayaProject_()[pid]; if (!x) return; var batas = num_(konfig_('BATAS_ALERT_BUDGET', 90));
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
/* OEE = Ketersediaan × Performa × Kualitas, dari laporan produksi & log downtime */
function oee_(P) {
  var ideal = {}, m = {}; DB.all('Routing').forEach(function (r) { if (!r.Hapus) ideal[r.Item_Produk_ID + '|' + r.Nama_Proses] = r.Menit_Per_Unit; }); var wo = peta_(DB.all('Work_Order_H'), 'WO_ID');
  var x = function (id) { return m[id] = m[id] || { menit: 0, down: 0, ideal: 0, good: 0, reject: 0 }; };
  DB.all('Production_Report').forEach(function (r) { if (!P.isi(r.Tanggal) || !r.Mesin_ID) return; var o = x(r.Mesin_ID), w = wo[r.WO_ID] || {}; o.menit += r.Menit_Kerja; o.down += r.Jam_Downtime * 60; o.good += r.Qty_Good; o.reject += r.Qty_Reject; o.ideal += num_(ideal[w.Item_Produk_ID + '|' + r.Proses_Routing]) * (r.Qty_Good + r.Qty_Reject); });
  DB.all('Downtime_Log').forEach(function (r) { if (P.isi(r.Tanggal) && m[r.Mesin_ID]) m[r.Mesin_ID].down += r.Menit; });
  return Object.keys(m).map(function (id) { var o = m[id], jalan = Math.max(0, o.menit - o.down), a = o.menit ? jalan / o.menit : 0, pf = jalan ? (o.ideal ? Math.min(1, o.ideal / jalan) : 1) : 0, q = o.good + o.reject ? o.good / (o.good + o.reject) : 0; return { mesin: id, a: bulat_(a * 100, 1), p: bulat_(pf * 100, 1), q: bulat_(q * 100, 1), oee: bulat_(a * pf * q * 100, 1), menit: Math.round(o.menit), down: Math.round(o.down), good: o.good, reject: o.reject }; }).sort(function (a, b) { return b.oee - a.oee; });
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
  [['SCM', '01_SCM'], ['QC', '02_QC'], ['FINANCE', '03_FINANCE'], ['SALES', '04_SALES'], ['PRODUKSI', '05_PRODUKSI'], ['ARSIP', '99_ARSIP']].forEach(function (f) { if (!prop_('FOLDER_' + f[0])) P.setProperty('FOLDER_' + f[0], root.createFolder(f[1]).getId()); });
  _PROP = null;
  Object.keys(DB_NAMA).forEach(function (d) {
    if (!prop_('SS_' + d)) { var s = SpreadsheetApp.create(DB_NAMA[d]); try { DriveApp.getFileById(s.getId()).moveTo(root); } catch (e) { } P.setProperty('SS_' + d, s.getId()); _PROP = null; }
    var ss = ss_(d); ss.setSpreadsheetTimeZone('Asia/Jakarta'); Object.keys(SKEMA).forEach(function (t) { if (SKEMA[t][0] === d) pastikanTabel_(ss, t); }); ss.getSheets().forEach(function (sh) { if (!SKEMA[sh.getName()] && /^(Sheet|Lembar)\s?1$/i.test(sh.getName()) && ss.getSheets().length > 1) ss.deleteSheet(sh); }); Logger.log('   ✔ ' + DB_NAMA[d]);
  });
  _DB = {}; var sandi = kunci_(isiAwal_); pasangPemicu_(); hangatkan_('setup');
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
  if (!DB.all('Approval_Rules').length) ATURAN_AWAL.forEach(function (a, i) { DB.tambah('Approval_Rules', { Rule_ID: idBaru_('RUL'), Jenis_Dokumen: a[0], Kondisi_Field: 'Total_Nilai', Operator: a[1], Nilai_Batas: a[2], Urutan_1: a[3], Urutan_2: a[4], Urutan_3: a[5], Urut: i + 1, Aktif: true }); });
  CONFIG_AWAL.forEach(function (c) { if (!DB.get('Config', c[0])) DB.tambah('Config', { Kunci: c[0], Nilai: c[1], Keterangan: c[2] }); });
  if (!DB.all('Gudang').length) [['GD-RM', 'Gudang Bahan Baku', 'Bahan Baku'], ['GD-WIP', 'Gudang Setengah Jadi', 'WIP'], ['GD-FG', 'Gudang Barang Jadi', 'Barang Jadi']].forEach(function (g) { DB.tambah('Gudang', { Gudang_ID: idBaru_('GDG'), Kode_Gudang: g[0], Nama_Gudang: g[1], Jenis: g[2], Status: 'Aktif' }); });
  if (DB.satu('Users', function (u) { return u.Role_ID === 'SUPERADMIN'; })) return '';
  var sandi = acak_(12) + '7a', salt = Utilities.getUuid(), email = ''; try { email = Session.getEffectiveUser().getEmail(); } catch (e) { }
  DB.tambah('Users', { User_ID: idBaru_('USR'), Username: 'admin', Nama_Lengkap: 'Super Admin', Email: email, Salt: salt, Password_Hash: hashSandi_(sandi, salt), Role_ID: 'SUPERADMIN', Departemen: 'IT', Status: 'Aktif', Harus_Ganti_Sandi: true, Sesi_Rev: 1 }); return sandi;
}
function resetSandiAdmin() {
  var sandi = acak_(12) + '7a', nama = kunci_(function () { var u = DB.satu('Users', function (x) { return x.Role_ID === 'SUPERADMIN'; }), salt = Utilities.getUuid(); if (!u) throw new Error('Akun admin belum ada. Jalankan setupAplikasi.'); DB.ubah('Users', u.User_ID, { Salt: salt, Password_Hash: hashSandi_(sandi, salt), Status: 'Aktif', Gagal_Login: 0, Kunci_Sampai: '', Harus_Ganti_Sandi: true, Sesi_Rev: num_(u.Sesi_Rev) + 1 }); return u.Username; });
  Logger.log('🔐 Sandi baru — nama pengguna: ' + nama + ' · kata sandi: ' + sandi);
}
/* ---------- Pemicu waktu ---------- */
function pasangPemicu_() {
  var ada = {}; ScriptApp.getProjectTriggers().forEach(function (t) { ada[t.getHandlerFunction()] = 1; });
  if (!ada.pemicuMenit) ScriptApp.newTrigger('pemicuMenit').timeBased().everyMinutes(1).create(); if (!ada.pemicuHarian) ScriptApp.newTrigger('pemicuHarian').timeBased().atHour(1).everyDays(1).inTimezone('Asia/Jakarta').create();
}
function pemicuMenit() { pindahError_(); prosesAntrean_(); if (konfig_('KEEP_WARM', 'YA') === 'YA') hangatkan_('tick'); }
function pemicuHarian() {
  [backupHarian_, pengingatJatuhTempo_, rekonsiliasiStok_, pangkasSistem_, hitungKapasitas_].forEach(function (f) { try { f(); } catch (e) { catatError_('Kritis', 'Pemicu harian', f.name + ': ' + e.message, ''); } }); pindahError_();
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
    'konfig.simpan': { f: 'pengaturan', h: 'U', tulis: true, fn: function (ctx, p) { var o = p.isi || {}, lama = {}; Object.keys(o).forEach(function (k) { if (!CONFIG_AWAL.some(function (c) { return c[0] === k; }) || k === 'NOTIF_MATRIKS') return; lama[k] = konfig_(k); setKonfig_(ctx, k, String(o[k]).trim()); }); audit_(ctx, 'Ubah', 'Konfigurasi', '', lama, o); return true; } },
    'audit.list': { f: 'audit', cache: false, fn: function (ctx, p) { return ringkas_(ekor_('Audit_Log', 2000).slice().reverse(), 'Log_ID Waktu User_ID Nama_User Aksi Modul Ref_No Data_Sebelum Data_Sesudah'); } },
    'sistem.sehat': { f: 'pengaturan', cache: false, fn: kesehatan_ },
    'sistem.kapasitas': { f: 'pengaturan', h: 'U', tulis: true, luar: true, fn: function () { hitungKapasitas_(); return true; } },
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
  return { kapasitas: kap, kuotaEmail: kuota, antrean: q.filter(function (a) { return a.Status === 'Antri' || a.Status === 'Diproses'; }).length, gagal: q.filter(function (a) { return a.Status === 'Gagal'; }).length, aktif: Object.keys(on).length, pengguna: u.length, error: log, backup: prop_('BACKUP_TERAKHIR'), mrp: prop_('MRP_TERAKHIR').split('|')[0], versi: APP_VERSION, arsip: daftarArsip_(), ms: Date.now() - t0 };
}

/* ---------- Berkas ---------- */
var MIME_BOLEH = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx' };
function unggahBerkas_(ctx, p) {
  var f = fitur_(p.fitur); if (!f || !boleh_(ctx, p.fitur, 'TU')) throw galat_('FORBIDDEN', 'Anda tidak bisa mengunggah berkas di sini.'); if (!MIME_BOLEH[p.mime]) throw galat_('VALIDATION', 'Format berkas harus jpg, png, pdf, xlsx, atau docx.');
  var data = String(p.b64 || ''); if (!data || data.length > 10 * 1024 * 1024 * 4 / 3) throw galat_('VALIDATION', 'Ukuran berkas maksimal 10 MB.'); var fd = { quotation: 'SALES', so: 'SALES', qc: 'QC', ncr: 'QC', ap: 'FINANCE', ar: 'FINANCE', kas: 'FINANCE', produksi: 'PRODUKSI' }[p.fitur] || 'SCM', nama = (String(p.ref || p.fitur).replace(/[^\w-]/g, '-') + '_' + hariIni_() + '_' + String(p.nama || 'berkas').replace(/[^\w. -]/g, '')).slice(0, 120);
  var bytes = Utilities.base64Decode(data), file = DriveApp.getFolderById(prop_('FOLDER_' + fd)).createFile(Utilities.newBlob(bytes, p.mime, nama)), fid = file.getId();
  return kunci_(function () { var id = idBaru_('BRK'); DB.tambah('Berkas', { Berkas_ID: id, File_ID: fid, Nama: String(p.nama || nama).slice(0, 120), Mime: p.mime, Ukuran: bytes.length, Fitur: p.fitur, Diunggah_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }); return { id: id, nama: String(p.nama || nama).slice(0, 120) }; });
}
function ambilBerkas_(ctx, p) {                                       // berkas Drive tetap privat; dikirim lewat API setelah izin diperiksa
  var b = DB.get('Berkas', p.id); if (!b) throw galat_('TIDAK_ADA', 'Berkas tidak ditemukan.'); if (b.Diunggah_Oleh !== ctx.u.User_ID && !boleh_(ctx, b.Fitur, 'L') && !DB.all('Approval_Log').some(function (a) { return bolehPutus_(ctx, a) && a.Jenis_Dokumen && DOK[a.Jenis_Dokumen].fitur === b.Fitur; })) throw galat_('FORBIDDEN', 'Anda tidak memiliki izin membuka berkas ini.');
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
 * 1) Salinan utuh ketujuh spreadsheet disimpan sebagai ARSIP_{TAHUN}. Tidak ada data yang hilang.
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
      n += buang('Sales_Order_H', F('SO_ID')) + buang('Sales_Order_D', F('SO_ID')) + buang('Work_Order_H', W) + buang('Work_Order_D', W) + buang('Production_Report', W) + buang('MPS', F('SO_ID')) + buang('Project', F('SO_ID')) + buang('Delivery_Order_H', F('SO_ID')) + buang('Delivery_Order_D', function (r) { return dol[r.DO_ID]; }) + buang('AR_Invoice', F('SO_ID')) + buang('AR_Invoice_D', function (r) { return arl[r.AR_ID]; }) + buang('AR_Receipt', function (r) { return arl[r.AR_ID]; });
    } else if (X === 2) {                                             // kas & ledger stok: baris lama diganti satu baris saldo awal
      var kas = DB.all('Kas_Bank'), sal = {}; kas.forEach(function (k) { if (lama(k.Tanggal)) sal[k.Akun] = (sal[k.Akun] || 0) + (k.Jenis === 'Masuk' ? k.Nilai : -k.Nilai); }); if (Object.keys(sal).length) { var baru = Object.keys(sal).filter(function (a) { return Math.abs(sal[a]) > 0.01; }).map(function (a) { return { Kas_ID: 'SALDO-' + th + '-' + a.replace(/\W/g, ''), Tanggal: batas, Jenis: sal[a] >= 0 ? 'Masuk' : 'Keluar', Akun: a, Kategori: 'Saldo Awal', Keterangan: 'Saldo akhir ' + th, Ref_Tipe: 'SALDO', Ref_No: 'SALDO-' + th, Nilai: bulat_(Math.abs(sal[a])), Dibuat_Oleh: ctx.u.User_ID, Dibuat_Pada: kini_() }; }), sisa = kas.filter(function (k) { return !lama(k.Tanggal); }); n += kas.length - sisa.length; tulisUlang_('Kas_Bank', baru.concat(sisa)); }
      var k2 = skema_('Stok_Mutasi').kol, sh = sheet_('Stok_Mutasi'), ln = sh.getLastRow(), mt = ln > 1 ? sh.getRange(2, 1, ln - 1, k2.length).getValues().map(function (r) { return keObjek_(k2, r.map(function (v, j) { return masuk_(v, skema_('Stok_Mutasi').tipe[k2[j]]); }), skema_('Stok_Mutasi')); }) : [], sm = {}; mt.forEach(function (m) { if (!lama(m.Tanggal)) return; var id = m.Item_ID + '|' + m.Gudang_ID + '|' + m.No_Batch; sm[id] = sm[id] || { q: 0, m: m }; sm[id].q += m.Qty; }); if (Object.keys(sm).length) { var aw = Object.keys(sm).filter(function (x) { return Math.abs(sm[x].q) > 1e-6; }).map(function (x) { var m = sm[x].m; return Object.assign({}, m, { Mutasi_ID: 'SALDO-' + th + '-' + m.No_Batch, Tanggal: batas, Jenis: 'Saldo Awal', Qty: bulat_(sm[x].q, 4), Ref_Tipe: 'SALDO', Ref_No: 'SALDO-' + th, Nilai: bulat_(sm[x].q * m.Harga_Satuan), Catatan: 'Saldo akhir ' + th }); }), ss2 = mt.filter(function (m) { return !lama(m.Tanggal); }); n += mt.length - ss2.length; tulisUlang_('Stok_Mutasi', aw.concat(ss2)); }
      n += buang('Stok_Saldo', function (s) { return Math.abs(s.Qty) < 1e-6 && s.Tgl_Masuk <= batas; });
    } else {                                                          // log & catatan sistem
      n += buang('Downtime_Log', function (r) { return lama(r.Tanggal); }) + buang('MRP_Result', function (r) { return r.Status !== 'Aktif' && lama(r.Dibuat_Pada); }); var kl = skema_('Audit_Log').kol, sa = sheet_('Audit_Log'), la = sa.getLastRow(), au = la > 1 ? sa.getRange(2, 1, la - 1, kl.length).getValues().map(function (r) { return keObjek_(kl, r.map(function (v) { return masuk_(v); }), skema_('Audit_Log')); }) : [], s3 = au.filter(function (r) { return !lama(r.Waktu); }); if (s3.length < au.length) { n += au.length - s3.length; tulisUlang_('Audit_Log', s3); }
      audit_(ctx, 'Tambah', 'Arsip tahunan', th); return { selesai: true, langkah: L + 1, total: dbs.length + 4, ket: 'Arsip ' + th + ' selesai', baris: n };
    }
    return { selesai: false, langkah: L + 1, total: dbs.length + 4, ket: ['Merapikan pembelian', 'Merapikan penjualan', 'Menutup saldo kas & stok'][X], baris: n };
  });
}
var ARSIP_TABEL = { Sales_Order_H: 'so', Purchase_Order: 'po', PO_H: 'po', PR_H: 'pr', GRN_H: 'grn', Work_Order_H: 'wo', Production_Report: 'produksi', Downtime_Log: 'produksi', QC_Inspection: 'qc', NCR: 'ncr', Delivery_Order_H: 'do', AP_Invoice: 'ap', AR_Invoice: 'ar', Kas_Bank: 'kas', Quotation_H: 'quotation', Project: 'project' };
function bacaArsip_(ctx, p) {
  if (!p.tahun) return { tahun: daftarArsip_(), tabel: Object.keys(ARSIP_TABEL).filter(function (t) { return SKEMA[t] && boleh_(ctx, ARSIP_TABEL[t], 'L'); }) }; if (!ARSIP_TABEL[p.tabel] || !SKEMA[p.tabel]) throw galat_('VALIDATION', 'Tabel tidak dikenal.'); wajibHak_(ctx, ARSIP_TABEL[p.tabel], 'L'); var a = JSON.parse(prop_('ARSIP_' + p.tahun, '{}')), s = skema_(p.tabel); if (!a[s.db]) throw galat_('TIDAK_ADA', 'Arsip tahun ini belum ada.');
  var sh = SpreadsheetApp.openById(a[s.db]).getSheetByName(p.tabel), v = sh.getDataRange().getValues(), h = v[0].map(String), sr = p.tabel === 'PR_H' ? saringPr_(ctx) : null, tg = h.indexOf('Tanggal'); return { k: h, r: v.slice(1).map(function (r) { return r.map(function (x, j) { return masuk_(x, s.tipe[h[j]] === 'j' ? '' : s.tipe[h[j]]); }); }).filter(function (r) { if (tg > -1 && String(r[tg]).slice(0, 4) !== p.tahun) return false; if (!sr) return true; var o = {}; h.forEach(function (k, j) { o[k] = r[j]; }); return sr(o); }).reverse().slice(0, 3000) };
}

  return { doPost: typeof doPost === 'function' ? doPost : null, doGet: typeof doGet === 'function' ? doGet : null, pemicuMenit: typeof pemicuMenit === 'function' ? pemicuMenit : null, pemicuHarian: typeof pemicuHarian === 'function' ? pemicuHarian : null,
    reset: function () { _DB = {}; _PEND = {}; _LOGQ = {}; _SSM = {}; _PROP = null; _PROP_UBAH = {}; _NQ = 0; _AKSI = null; _KUNCI = false; } };
};
