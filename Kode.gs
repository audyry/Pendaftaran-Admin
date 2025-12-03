/**
 * KONFIGURASI UTAMA
 * Ganti ID di bawah ini dengan ID Spreadsheet dan ID Folder Google Drive Anda.
 */
const CONFIG = {
  SPREADSHEET_ID: "1FmLt9eh-kowmRKAQzDZlNppNvuFkMpgwFl5QS6eXYGs", // Contoh: 1xR5...
  SHEET_NAME: "Data_Pendaftar", // Pastikan nama Tab di bawah sama persis
  FOLDER_ID: "1h6rPwxPI3XLAEVv_I60vmMLz9C0RV_NI" // ID Folder untuk simpan KTM
};

/* --- FUNGSI UTAMA --- */

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Pendaftaran Admin Baru')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Fungsi ini dipanggil dari Frontend (HTML)
 * Menerima data form dan string file base64
 */
function prosesPendaftaran(dataForm) {
  const lock = LockService.getScriptLock();
  
  // Tunggu maksimal 10 detik agar tidak bentrok jika ada yang daftar bersamaan
  try {
    lock.waitLock(10000); 
  } catch (e) {
    return { status: 'error', message: 'Server sibuk, silakan coba lagi dalam beberapa detik.' };
  }

  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
    
    // 1. GENERATE ID & TIMESTAMP
    const timestamp = new Date();
    const idRegistrasi = "REG-" + Utilities.formatDate(timestamp, "GMT+7", "ddHHmmss"); // Contoh: REG-04123045

    // 2. UPLOAD FILE KE DRIVE
    let fileUrl = "";
    if (dataForm.ktmData && dataForm.ktmMime && dataForm.ktmName) {
      const dataBlob = Utilities.newBlob(Utilities.base64Decode(dataForm.ktmData), dataForm.ktmMime, dataForm.ktmName);
      const folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
      
      // Rename file agar rapi: NAMA_PRODI_ID.ext
      const ext = dataForm.ktmName.split('.').pop();
      const newFileName = `${dataForm.nama}_${dataForm.prodi}_${idRegistrasi}.${ext}`.toUpperCase().replace(/\s/g, '_');
      
      const file = folder.createFile(dataBlob).setName(newFileName);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); // Agar admin bisa lihat tanpa request access
      fileUrl = file.getUrl();
    } else {
      fileUrl = "Tidak ada file";
    }

    // 3. FORMAT WA (Auto 62)
    let cleanWA = dataForm.wa.toString().replace(/\D/g, ''); // Hapus karakter non-angka
    if (cleanWA.startsWith('0')) cleanWA = '62' + cleanWA.substring(1);
    if (!cleanWA.startsWith('62')) cleanWA = '62' + cleanWA;
    // Tambah tanda kutip satu (') agar sheet membacanya sebagai teks, bukan angka ilmiah
    const formatWA = "'" + cleanWA; 

    // 4. SIMPAN KE SPREADSHEET
    // Urutan: Timestamp, ID, Nama, Fakultas, Prodi, WA, Hard, Soft, Pengalaman, Link KTM, Status
    sheet.appendRow([
      timestamp,
      idRegistrasi,
      dataForm.nama,
      dataForm.fakultas,
      dataForm.prodi,
      formatWA,
      dataForm.hardSkill,
      dataForm.softSkill,
      dataForm.pengalaman,
      fileUrl,
      "Pending" // Status default
    ]);

    return { status: 'success', message: 'Pendaftaran berhasil dikirim!' };

  } catch (error) {
    return { status: 'error', message: 'Terjadi kesalahan: ' + error.toString() };
  } finally {
    lock.releaseLock();
  }
}
