function getEnv(key) {
  const fallback = {
    'SPREADSHEET_ID': '',
    'ADMIN_EMAIL': ''
  };
  return PropertiesService.getScriptProperties().getProperty(key) || fallback[key];
}

// FUNGSI BARU: Membaca Database USERS untuk Login
function loginUser(username, password) {
  try {
    const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('USERS');
    const data = sheet.getDataRange().getValues();

    // Looping dari baris ke-2 mencari kecocokan username & password
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === username && data[i][2] === password) {
        return {
          success: true,
          role: data[i][3], // 'ADMIN' atau 'SECURITY'
          name: data[i][4]  // Nama Lengkap
        };
      }
    }
    return { success: false, message: 'Username atau Password salah!' };
  } catch (error) {
    return { success: false, message: 'Gagal membaca database USERS.' };
  }
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Mess Manager Pro')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ==========================================
// 2. FUNGSI BACA DATA (READ)
// ==========================================
function getKamarDariSheets(dummyCacheBuster) {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('KAMAR');
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    let obj = {};
    headers.forEach((header, index) => { obj[header] = row[index]; });
    return obj;
  });
}

function getPesertaDariSheets(dummyCacheBuster) {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('PESERTA');
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    let obj = {};
    headers.forEach((header, index) => {
      if ((header === 'checkInDate' || header === 'checkOutDate') && row[index]) {
        try {
          let d = new Date(row[index]);
          d.setHours(d.getHours() + 8);
          obj[header] = d.toISOString().split('T')[0];
        } catch (e) { obj[header] = row[index]; }
      } else {
        obj[header] = row[index];
      }
    });
    return obj;
  });
}

function getLogKunciDariSheets(dummyCacheBuster) {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('LOG_KUNCI');
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).slice(-50).reverse().map(row => {
    let obj = {};
    headers.forEach((header, index) => { obj[header] = row[index]; });
    return obj;
  });
}

// ==========================================
// 3. FUNGSI UBAH DATA & LOG AKTIVITAS
// ==========================================
function catatLogAktivitas(pesertaName, aksi, detail, adminName) {
  try {
    const sheetLog = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('LOG_AKTIVITAS');
    const waktu = new Date().toLocaleString('id-ID', { timeZone: 'Asia/Jakarta' });
    const logId = 'ACT-' + Date.now();
    sheetLog.appendRow([logId, waktu, pesertaName, aksi, detail, adminName]);
  } catch (e) { }
}

function pindahKamarPeserta(participantId, participantName, targetRoomId, targetRoomName, adminName) {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('PESERTA');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idIndex = headers.indexOf('id');
  const roomIndex = headers.indexOf('roomId');

  for (let i = 1; i < data.length; i++) {
    if (data[i][idIndex] === participantId) {
      sheet.getRange(i + 1, roomIndex + 1).setValue(targetRoomId);
      let aksi = targetRoomId === 'CHECKOUT' ? 'CHECK-OUT' : 'PINDAH KAMAR';
      let detail = targetRoomId === 'CHECKOUT' ? 'Selesai Mess' : `Dipindah ke ${targetRoomName}`;
      catatLogAktivitas(participantName, aksi, detail, adminName);
      return true;
    }
  }
  throw new Error("Peserta tidak ditemukan");
}

function simpanPesertaBaru(newEntry, adminName) {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('PESERTA');
  sheet.appendRow([
    newEntry.id, newEntry.name, newEntry.program,
    newEntry.checkInDate, newEntry.checkOutDate, newEntry.roomId || ""
  ]);
  catatLogAktivitas(newEntry.name, "TAMBAH PESERTA", "Masuk ke Antrean", adminName);
  return true;
}

function tambahKamarBaru(newRoom) {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('KAMAR');
  sheet.appendRow([newRoom.id, newRoom.name, newRoom.floor, newRoom.capacity, newRoom.keyStatus, newRoom.gender]);
  return true;
}

function hapusKamarData(roomId) {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('KAMAR');
  const data = sheet.getDataRange().getValues();
  const idIndex = data[0].indexOf('id');

  for (let i = 1; i < data.length; i++) {
    if (data[i][idIndex] === roomId) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
}

function updateDataKamar(roomToUpdate) {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('KAMAR');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idIndex = headers.indexOf('id');

  for (let i = 1; i < data.length; i++) {
    if (data[i][idIndex] === roomToUpdate.id) {
      sheet.getRange(i + 1, headers.indexOf('name') + 1).setValue(roomToUpdate.name);
      sheet.getRange(i + 1, headers.indexOf('floor') + 1).setValue(roomToUpdate.floor);
      sheet.getRange(i + 1, headers.indexOf('capacity') + 1).setValue(roomToUpdate.capacity);
      let genderIdx = headers.indexOf('gender');
      if (genderIdx !== -1) {
        sheet.getRange(i + 1, genderIdx + 1).setValue(roomToUpdate.gender);
      }
      return true;
    }
  }
}

function updateStatusKunci(roomId, newStatus, newLog) {
  const sheetKamar = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('KAMAR');
  const dataKamar = sheetKamar.getDataRange().getValues();
  const idIndex = dataKamar[0].indexOf('id');
  const statusIndex = dataKamar[0].indexOf('keyStatus');

  for (let i = 1; i < dataKamar.length; i++) {
    if (dataKamar[i][idIndex] === roomId) {
      sheetKamar.getRange(i + 1, statusIndex + 1).setValue(newStatus);
      break;
    }
  }
  const sheetLog = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('LOG_KUNCI');
  sheetLog.appendRow([newLog.id, newLog.time, newLog.room, newLog.action, newLog.by, newLog.admin]);
  return true;
}

// ==========================================
// 4. NOTIFIKASI EMAIL (MESIN WAKTU)
// ==========================================
function cekJatuhTempoDanKirimEmail() {
  const sheet = SpreadsheetApp.openById(getEnv('SPREADSHEET_ID')).getSheetByName('PESERTA');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  const idOutDate = headers.indexOf('checkOutDate');
  const idName = headers.indexOf('name');
  const idRoom = headers.indexOf('roomId');

  let listPesertaHampirKeluar = [];
  const today = new Date();

  for (let i = 1; i < data.length; i++) {
    let outDateVal = data[i][idOutDate];
    let roomIdVal = data[i][idRoom];
    let nameVal = data[i][idName];

    if (roomIdVal === 'CHECKOUT' || !outDateVal) continue;

    let outDate = new Date(outDateVal);
    let diffTime = outDate - today;
    let diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));

    if (diffDays <= 30 && diffDays >= 0) {
      listPesertaHampirKeluar.push(`- ${nameVal} (Sisa ${diffDays} Hari, Jatuh Tempo: ${outDateVal.toLocaleDateString()})`);
    }
  }

  if (listPesertaHampirKeluar.length > 0) {
    let subject = "🚨 Peringatan Mess: " + listPesertaHampirKeluar.length + " Karyawan Mendekati Check-Out!";
    let body = "Halo,\n\nBerikut adalah daftar karyawan yang masa tinggal di mess-nya akan habis dalam waktu 30 hari ke depan:\n\n";
    body += listPesertaHampirKeluar.join("\n");
    body += "\n\nHarap segera dikonfirmasi atau dipindahkan statusnya ke Check-Out.\n\nTerima kasih,\nSistem Otomatis Mess Manager";
    MailApp.sendEmail(getEnv('ADMIN_EMAIL'), subject, body);
  }
}