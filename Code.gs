/**
 * =================================================================
 * FOLDERKU JOMBANG v5.5 - BACKEND SERVER (GOOGLE APPS SCRIPT)
 * Dinas Pendidikan Dan Kebudayaan Kabupaten Jombang
 * =================================================================
 */

// ID Spreadsheet Aktif
const SPREADSHEET_ID = "1Z7EZ-7rpiAZWli089x79qootlsDKR0MPGDgSOrYt-gw";

/**
 * Menyajikan halaman HTML utama aplikasi.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Folderku - Dinas Pendidikan Dan Kebudayaan Kab. Jombang')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Membuat menu kustom di Google Spreadsheet saat dokumen dibuka.
 */
function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('📁 Aplikasi Folder 5 Lapisan')
      .addItem('Buka Pembuat & Info Folder', 'bukaPopupAplikasi')
      .addToUi();
  } catch (e) {
    // Diabaikan jika dijalankan di luar lingkungan spreadsheet
  }
}

/**
 * Menampilkan popup dialog aplikasi di dalam Google Spreadsheet.
 */
function bukaPopupAplikasi() {
  const htmlOutput = HtmlService.createHtmlOutputFromFile('Index')
      .setWidth(540)
      .setHeight(720)
      .setSandboxMode(HtmlService.SandboxMode.IFRAME);
  
  SpreadsheetApp.getUi().showModalDialog(htmlOutput, 'Folderku Jombang v5.5');
}

/**
 * Mendapatkan objek Spreadsheet secara aman berdasarkan ID atau dokumen aktif.
 */
function dapatkanSpreadsheet() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== "") {
    try {
      return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
    } catch (e) {
      throw new Error("Gagal membuka Spreadsheet. Periksa ID Spreadsheet di Code.gs");
    }
  } else {
    try {
      return SpreadsheetApp.getActiveSpreadsheet();
    } catch (e) {
      throw new Error("Gagal mendeteksi Spreadsheet aktif.");
    }
  }
}

/**
 * Memproses pembuatan folder bertingkat hingga 5 LAPISAN.
 * Memiliki fitur AUTO-INHERIT: Sel induk yang dikosongkan pada baris bawah
 * akan otomatis dihubungkan dengan folder induk aktif terakhir di atasnya.
 * 
 * @param {string} folderId - ID folder Google Drive utama (Root).
 * @param {string} tipeArah - 'kolom' (kolom A-E) atau 'baris' (baris 1-5).
 */
function prosesPembuatanFolder(folderId, tipeArah) {
  if (!folderId || folderId.trim() === "") {
    throw new Error("ID Folder Google Drive utama wajib diisi!");
  }
  
  let rootFolder;
  try {
    rootFolder = DriveApp.getFolderById(folderId.trim());
  } catch (e) {
    throw new Error("ID Folder Drive tidak valid atau tidak memiliki izin akses.");
  }

  const ss = dapatkanSpreadsheet();
  const sheet = ss.getActiveSheet();
  
  let berhasilDibuat = 0;
  let sudahAda = 0;
  let totalDataProcessed = 0;
  const folderCache = {};

  // Fungsi internal untuk membuat atau mengambil folder yang sudah ada
  function dapatkanAtauBuatFolder(parentFolder, folderName) {
    const parentId = parentFolder.getId();
    const cacheKey = parentId + "_" + folderName;

    if (folderCache[cacheKey]) {
      return { folder: folderCache[cacheKey], isNew: false };
    }

    const folders = parentFolder.getFoldersByName(folderName);
    if (folders.hasNext()) {
      const existing = folders.next();
      folderCache[cacheKey] = existing;
      return { folder: existing, isNew: false };
    } else {
      const newFolder = parentFolder.createFolder(folderName);
      folderCache[cacheKey] = newFolder;
      return { folder: newFolder, isNew: true };
    }
  }

  if (tipeArah === 'kolom') {
    const lastRow = sheet.getLastRow();
    if (lastRow < 1) {
      throw new Error("Tidak ada data baris yang ditemukan di spreadsheet.");
    }
    
    const rangeData = sheet.getRange(1, 1, lastRow, 5).getValues();
    totalDataProcessed = lastRow;

    // Variabel penampung untuk mewarisi induk di atasnya (Auto-Inherit)
    let currentLapis1Folder = null;
    let currentLapis2Folder = null;
    let currentLapis3Folder = null;
    let currentLapis4Folder = null;

    for (let i = 0; i < rangeData.length; i++) {
      const cellLapis1 = rangeData[i][0] ? rangeData[i][0].toString().trim() : "";
      const cellLapis2 = rangeData[i][1] ? rangeData[i][1].toString().trim() : "";
      const cellLapis3 = rangeData[i][2] ? rangeData[i][2].toString().trim() : "";
      const cellLapis4 = rangeData[i][3] ? rangeData[i][3].toString().trim() : "";
      const cellLapis5 = rangeData[i][4] ? rangeData[i][4].toString().trim() : "";

      // LAPISAN 1
      if (cellLapis1 !== "") {
        const res = dapatkanAtauBuatFolder(rootFolder, cellLapis1);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
        currentLapis1Folder = res.folder;
        currentLapis2Folder = null;
        currentLapis3Folder = null;
        currentLapis4Folder = null;
      }

      // LAPISAN 2
      if (cellLapis2 !== "") {
        const activeParent = currentLapis1Folder || rootFolder;
        const res = dapatkanAtauBuatFolder(activeParent, cellLapis2);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
        currentLapis2Folder = res.folder;
        currentLapis3Folder = null;
        currentLapis4Folder = null;
      }

      // LAPISAN 3
      if (cellLapis3 !== "") {
        const activeParent = currentLapis2Folder || currentLapis1Folder || rootFolder;
        const res = dapatkanAtauBuatFolder(activeParent, cellLapis3);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
        currentLapis3Folder = res.folder;
        currentLapis4Folder = null;
      }

      // LAPISAN 4
      if (cellLapis4 !== "") {
        const activeParent = currentLapis3Folder || currentLapis2Folder || currentLapis1Folder || rootFolder;
        const res = dapatkanAtauBuatFolder(activeParent, cellLapis4);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
        currentLapis4Folder = res.folder;
      }

      // LAPISAN 5
      if (cellLapis5 !== "") {
        const activeParent = currentLapis4Folder || currentLapis3Folder || currentLapis2Folder || currentLapis1Folder || rootFolder;
        const res = dapatkanAtauBuatFolder(activeParent, cellLapis5);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
      }
    }
  } else {
    // Mode BARIS Bertingkat (Baris 1-5)
    const lastColumn = sheet.getLastColumn();
    if (lastColumn < 1) {
      throw new Error("Tidak ada data kolom yang ditemukan di spreadsheet.");
    }

    const rangeData = sheet.getRange(1, 1, 5, lastColumn).getValues();
    totalDataProcessed = lastColumn;

    let currentLapis1Folder = null;
    let currentLapis2Folder = null;
    let currentLapis3Folder = null;
    let currentLapis4Folder = null;

    for (let j = 0; j < lastColumn; j++) {
      const cellLapis1 = rangeData[0][j] ? rangeData[0][j].toString().trim() : "";
      const cellLapis2 = rangeData[1][j] ? rangeData[1][j].toString().trim() : "";
      const cellLapis3 = rangeData[2][j] ? rangeData[2][j].toString().trim() : "";
      const cellLapis4 = rangeData[3][j] ? rangeData[3][j].toString().trim() : "";
      const cellLapis5 = rangeData[4][j] ? rangeData[4][j].toString().trim() : "";

      if (cellLapis1 !== "") {
        const res = dapatkanAtauBuatFolder(rootFolder, cellLapis1);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
        currentLapis1Folder = res.folder;
        currentLapis2Folder = null;
        currentLapis3Folder = null;
        currentLapis4Folder = null;
      }

      if (cellLapis2 !== "") {
        const activeParent = currentLapis1Folder || rootFolder;
        const res = dapatkanAtauBuatFolder(activeParent, cellLapis2);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
        currentLapis2Folder = res.folder;
        currentLapis3Folder = null;
        currentLapis4Folder = null;
      }

      if (cellLapis3 !== "") {
        const activeParent = currentLapis2Folder || currentLapis1Folder || rootFolder;
        const res = dapatkanAtauBuatFolder(activeParent, cellLapis3);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
        currentLapis3Folder = res.folder;
        currentLapis4Folder = null;
      }

      if (cellLapis4 !== "") {
        const activeParent = currentLapis3Folder || currentLapis2Folder || currentLapis1Folder || rootFolder;
        const res = dapatkanAtauBuatFolder(activeParent, cellLapis4);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
        currentLapis4Folder = res.folder;
      }

      if (cellLapis5 !== "") {
        const activeParent = currentLapis4Folder || currentLapis3Folder || currentLapis2Folder || currentLapis1Folder || rootFolder;
        const res = dapatkanAtauBuatFolder(activeParent, cellLapis5);
        if (res.isNew) berhasilDibuat++; else sudahAda++;
      }
    }
  }

  return {
    parentName: rootFolder.getName(),
    parentUrl: rootFolder.getUrl(),
    berhasilDibuat: berhasilDibuat,
    sudahAda: sudahAda,
    totalProcessed: totalDataProcessed,
    tipeArah: tipeArah
  };
}


function hitungDanAnalisisFolder(folderId) {
  if (!folderId || folderId.trim() === "") {
    throw new Error("ID Folder Google Drive wajib diisi!");
  }

  let rootFolder;
  try {
    rootFolder = DriveApp.getFolderById(folderId.trim());
  } catch (e) {
    throw new Error("ID Folder Drive tidak valid atau tidak memiliki akses.");
  }

  let totalFolderCount = 0;
  let totalFileCount = 0;
  let totalByteSize = 0;
  let maxDepthReached = 1;

  const countPerLapis = {
    lapis1: 0,
    lapis2: 0,
    lapis3: 0,
    lapis4: 0,
    lapis5: 0
  };

  function traverseFolder(folder, currentDepth) {
    if (currentDepth > maxDepthReached) {
      maxDepthReached = currentDepth;
    }

    if (currentDepth === 1) countPerLapis.lapis1++;
    else if (currentDepth === 2) countPerLapis.lapis2++;
    else if (currentDepth === 3) countPerLapis.lapis3++;
    else if (currentDepth === 4) countPerLapis.lapis4++;
    else if (currentDepth >= 5) countPerLapis.lapis5++;

    const files = folder.getFiles();
    let fileInThisFolder = 0;
    while (files.hasNext()) {
      const file = files.next();
      fileInThisFolder++;
      totalFileCount++;
      totalByteSize += file.getSize();
    }

    const nodeData = {
      name: folder.getName(),
      id: folder.getId(),
      url: folder.getUrl(),
      depth: currentDepth,
      fileCount: fileInThisFolder,
      children: []
    };

    const subfolders = folder.getFolders();
    while (subfolders.hasNext()) {
      const sub = subfolders.next();
      totalFolderCount++;
      const childNode = traverseFolder(sub, currentDepth + 1);
      nodeData.children.push(childNode);
    }

    return nodeData;
  }

  const treeStructure = traverseFolder(rootFolder, 1);

  function formatBytes(bytes) {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB', 'TB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
  }

  return {
    rootName: rootFolder.getName(),
    totalFolder: totalFolderCount,
    totalFile: totalFileCount,
    formattedSize: formatBytes(totalByteSize),
    maxDepth: maxDepthReached,
    countPerLapis: countPerLapis,
    treeData: treeStructure
  };
}

/**
 * Mengekspor kembali seluruh hierarki folder Google Drive ke sheet "Tarik_Folder_Data".
 * @param {string} folderId - ID Folder Drive utama.
 * @param {string} tipeArah - 'kolom' atau 'baris'.
 */
function tarikStrukturKeSheet(folderId, tipeArah) {
  if (!folderId || folderId.trim() === "") {
    throw new Error("ID Folder Google Drive wajib diisi!");
  }

  let rootFolder;
  try {
    rootFolder = DriveApp.getFolderById(folderId.trim());
  } catch (e) {
    throw new Error("ID Folder Drive tidak valid atau tidak memiliki akses.");
  }

  const ss = dapatkanSpreadsheet();
  let sheet = ss.getSheetByName("Tarik_Folder_Data");
  if (!sheet) {
    sheet = ss.insertSheet("Tarik_Folder_Data");
  } else {
    sheet.clear();
  }

  const paths = [];

  function collectPaths(folder, currentPath) {
    const newPath = [...currentPath, folder.getName()];
    paths.push(newPath);

    const subfolders = folder.getFolders();
    while (subfolders.hasNext()) {
      collectPaths(subfolders.next(), newPath);
    }
  }

  const topSubfolders = rootFolder.getFolders();
  while (topSubfolders.hasNext()) {
    collectPaths(topSubfolders.next(), []);
  }

  if (paths.length === 0) {
    throw new Error("Tidak ditemukan sub-folder di dalam folder root ini.");
  }

  if (tipeArah === 'kolom') {
    const formattedData = paths.map(p => {
      const row = ["", "", "", "", ""];
      for (let i = 0; i < Math.min(p.length, 5); i++) {
        row[i] = p[i];
      }
      return row;
    });

    sheet.getRange(1, 1, formattedData.length, 5).setValues(formattedData);
  } else {
    const formattedData = [[], [], [], [], []];
    paths.forEach(p => {
      for (let i = 0; i < 5; i++) {
        formattedData[i].push(p[i] || "");
      }
    });

    sheet.getRange(1, 1, 5, formattedData[0].length).setValues(formattedData);
  }

  return {
    totalRowsExtracted: paths.length,
    sheetName: sheet.getName()
  };
}