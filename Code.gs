// ===============================================
// === PENGATURAN ID ANDA (WAJIB DIGANTI) ===
// GANTI DENGAN ID GOOGLE SHEET DATABASE SISWA ANDA
const SPREADSHEET_ID = '1vnBRC-DQ05mix6ryjMdg8hmVKpZk2GqJXTuB0oiPFik'; 
const SHEET_NAME = 'Sheet1'; 
// GANTI DENGAN ID FOLDER GOOGLE DRIVE UTAMA (Tempat folder siswa baru akan dibuat)
const PARENT_FOLDER_ID = '1Og56eOesHTBCJhwTKhAGMYwAJpyAvFHA'; 

// === KONSTANTA KHUSUS LEDGER (Sudah sesuai permintaan Anda) ===
// ID Folder Kelas Sentral untuk semua Ledger Kelas X Akuntansi dan Keuangan Lembaga
const LEDGER_CLASS_FOLDER_ID = '16aw4C5qTwJmNZw_FQe1Vcnm-M1xqmjbk'; 
// ===============================================


// ------------------------------------------
// 1. FUNGSI UTAMA DEPLOYMENT (Routing)
// ------------------------------------------

function doGet(e) {
  const page = e.parameter.page || 'upload'; 

  if (page === 'review') {
    return HtmlService.createTemplateFromFile('Review').evaluate()
      .setTitle('Review File Siswa')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else if (page === 'manage') {
    return HtmlService.createTemplateFromFile('Manage').evaluate()
      .setTitle('Manajemen Siswa')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  
  // Default: halaman upload
  return HtmlService.createTemplateFromFile('Upload').evaluate()
    .setTitle('Wali Kelas: Upload File')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ------------------------------------------
// 2. FUNGSI DATABASE UTILITY
// ------------------------------------------

function getStudentData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (sheet.getLastRow() < 2) return [];

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();

  return data.map(row => ({
    name: row[0],
    class: row[1],
    folderId: row[2]
  }));
}

function getStudentNamesForDropdown() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (sheet.getLastRow() < 2) return [];

  const names = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  return names.flat().sort(); 
}

// ------------------------------------------
// 3. FUNGSI UPLOAD FILE
// ------------------------------------------

function uploadFile(formObject) {
  const studentName = formObject.studentName.trim();
  const fileBlob = formObject.myFile;
  const docType = formObject.docType; 

  if (!studentName || !fileBlob || !docType) {
    throw new Error("Nama Siswa, Jenis Dokumen, dan File harus diisi.");
  }

  let destinationFolderId;
  let destinationFolderName;

  if (docType === 'ledger') {
    destinationFolderId = LEDGER_CLASS_FOLDER_ID;
    
  } else { // docType === 'rapor'
    const studentData = getStudentData();
    const targetStudent = studentData.find(s => s.name.toUpperCase() === studentName.toUpperCase());
    
    if (!targetStudent) {
      throw new Error(`Siswa "${studentName}" tidak ditemukan dalam database.`);
    }
    destinationFolderId = targetStudent.folderId;
  }

  try {
    const destinationFolder = DriveApp.getFolderById(destinationFolderId);
    destinationFolderName = destinationFolder.getName();

    const finalFileName = (docType === 'ledger') 
                          ? `${studentName} - ${fileBlob.getName()}` 
                          : fileBlob.getName();
    
    const file = destinationFolder.createFile(fileBlob).setName(finalFileName);
    
    return {
      success: true,
      fileName: file.getName(),
      folderName: destinationFolderName
    };
  } catch (e) {
    Logger.log(e);
    throw new Error("Gagal mengupload file. Pastikan Anda memiliki izin akses ke folder tujuan.");
  }
}

// ------------------------------------------
// 4. FUNGSI REVIEW: Mendapatkan Daftar File
// ------------------------------------------

function getFilesInFolder(folderId) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    const files = folder.getFiles();
    const fileList = [];
    
    while (files.hasNext()) {
      const file = files.next();
      fileList.push({
        name: file.getName(),
        id: file.getId(),
        url: file.getUrl(),
        lastUpdated: file.getLastUpdated().toLocaleDateString()
      });
    }
    return fileList;
  } catch (e) {
    return null;
  }
}


// ------------------------------------------
// 5. FUNGSI MANAGE: TAMBAH SISWA
// ------------------------------------------

function tambahSiswa(formObject) {
  const studentName = formObject.studentName.trim();
  const studentClass = formObject.studentClass.trim();

  if (!studentName || !studentClass) throw new Error("Nama Siswa dan Kelas harus diisi.");

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const folderName = `${studentName} - ${studentClass}`;
  
  for (let i = 1; i < data.length; i++) { 
    if (data[i][0].toUpperCase() === studentName.toUpperCase()) {
      return { success: false, message: `Siswa "${studentName}" sudah terdaftar.` };
    }
  }

  try {
    const parentFolder = DriveApp.getFolderById(PARENT_FOLDER_ID);
    const studentFolder = parentFolder.createFolder(folderName);
    const folderId = studentFolder.getId();
    
    sheet.appendRow([studentName, studentClass, folderId]);

    return { success: true, message: `Siswa "${studentName}" berhasil ditambahkan & Folder dibuat.` };

  } catch (e) {
    Logger.log(e);
    throw new Error("Gagal menambahkan siswa. Periksa ID Folder Utama dan izin Drive.");
  }
}

// ------------------------------------------
// 6. FUNGSI MANAGE: HAPUS SISWA
// ------------------------------------------

function hapusSiswa(studentName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) { 
    if (data[i][0].toUpperCase() === studentName.toUpperCase()) {
      sheet.deleteRow(i + 1); 
      return { success: true, message: `Siswa "${studentName}" berhasil dihapus dari database.` };
    }
  }

  return { success: false, message: `Siswa "${studentName}" tidak ditemukan.` };
}