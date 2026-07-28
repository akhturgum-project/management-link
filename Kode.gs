function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('ASA Property Bali - SEO Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==========================================
// SYSTEM PROTECTOR: AUTO-CREATE TAB & HEADERS
// ==========================================
function checkAndCreateSheetHeaders(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  const data = sheet.getDataRange().getValues();
  if (data.length === 0 || (data.length === 1 && data[0][0] === "")) {
    sheet.clear(); 
    sheet.appendRow(headers);
  }
}

// ==========================================
// 1. SISTEM VERIFIKASI LOGIN SECURE (LIVE)
// ==========================================
function verifyAdminLogin(username, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    checkAndCreateSheetHeaders(ss, "Admin_Users", ["Username", "Password", "Nama_Lengkap"]);
    
    let sheet = ss.getSheetByName("Admin_Users");
    const data = sheet.getDataRange().getValues();
    
    // Fallback: Jika tab admin masih kosong, buat akun default.
    // PENTING UNTUK GITHUB: Jangan taruh password asli di sini!
    if (data.length <= 1) {
      sheet.appendRow(["admin_default", "GANTI_PASSWORD_INI", "Admin Utama"]);
    }
    
    const updatedData = sheet.getDataRange().getValues();
    for (let i = 1; i < updatedData.length; i++) {
      const dbUser = updatedData[i][0].toString().trim();
      const dbPass = updatedData[i][1].toString().trim();
      const dbNama = updatedData[i][2].toString().trim();
      
      if (dbUser === username && dbPass === password) {
        logLoginEvent(dbNama);
        return {
          success: true,
          nama: dbNama,
          token: "valid_token_" + Utilities.getUuid().substring(0, 8)
        };
      }
    }
    return { success: false, message: "Username atau Password salah!" };
  } catch (error) {
    return { success: false, message: "Error Server: " + error.message };
  }
}

function logLoginEvent(adminName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    checkAndCreateSheetHeaders(ss, "Login_Logs", ["Tanggal & Waktu", "Nama Administrator", "Status Aktivitas"]);
    let logSheet = ss.getSheetByName("Login_Logs");
    const formattedDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    logSheet.appendRow([formattedDate, adminName, "Berhasil masuk ke Dashboard"]);
  } catch (e) {}
}

// ==========================================
// 2. FUNGSI AMBIL DATA DASHBOARD (READ)
// ==========================================
function getAllDashboardData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    checkAndCreateSheetHeaders(ss, "Artikel_Internal", ["ID", "Tanggal", "Judul", "URL", "Keyword_Utama", "Status"]);
    checkAndCreateSheetHeaders(ss, "Backlink_Outbound", ["ID", "Tanggal", "URL_Artikel_ASA", "URL_Target_Eksternal", "Anchor_Text", "Tipe"]);
    checkAndCreateSheetHeaders(ss, "Backlink_Inbound", ["ID", "Tanggal", "URL_Sumber_Eksternal", "URL_Target_ASA", "Anchor_Text", "DA", "PA", "Spam_Score", "Tipe", "Status", "Last_Checked"]);
    checkAndCreateSheetHeaders(ss, "Internal_Link", ["ID", "Tanggal", "URL_Artikel_Asal", "Target_Link_Internal", "Anchor_Text"]);
    
    return {
      success: true,
      artikelInternal: getSheetDataToArray(ss.getSheetByName("Artikel_Internal")),
      backlinkOutbound: getSheetDataToArray(ss.getSheetByName("Backlink_Outbound")),
      backlinkInbound: getSheetDataToArray(ss.getSheetByName("Backlink_Inbound")),
      internalLink: getSheetDataToArray(ss.getSheetByName("Internal_Link")),
      anchorAnalysis: calculateAnchorFrequency(ss.getSheetByName("Backlink_Inbound"), "URL_Target_ASA"),
      anchorInternal: calculateAnchorFrequency(ss.getSheetByName("Internal_Link"), "Target_Link_Internal"),
      crossAnalysis: calculateCrossAnchorAnalysis(ss.getSheetByName("Backlink_Inbound"), ss.getSheetByName("Internal_Link")) // FITUR BARU TAB 7
    };
  } catch (error) {
    throw new Error("Gagal membaca Spreadsheet. Pastikan tab tidak ada yang terkunci: " + error.message);
  }
}

function getSheetDataToArray(sheet) {
  if (!sheet) return [];
  const range = sheet.getDataRange();
  const values = range.getValues();
  if (values.length <= 1) return [];
  
  const headers = values[0];
  const data = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row[0] || row[0] === "") continue; 

    const obj = {};
    headers.forEach((header, index) => {
      try {
        if (row[index] instanceof Date) {
          obj[header] = Utilities.formatDate(row[index], Session.getScriptTimeZone(), "yyyy-MM-dd");
        } else {
          obj[header] = row[index];
        }
      } catch (e) {
        obj[header] = row[index] ? row[index].toString() : "";
      }
    });
    data.push(obj);
  }
  return data;
}

// ==========================================
// 3. CORE WRITER (Fungsi Tulisan ke Sheets)
// ==========================================
function writeRowData(sheetName, item) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  
  if (item.Tanggal && item.Tanggal instanceof Date) {
    item.Tanggal = Utilities.formatDate(item.Tanggal, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }

  if (item.ID) {
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == item.ID) {
        const rowRange = sheet.getRange(i + 1, 1, 1, headers.length);
        const newRowValues = headers.map(header => item[header] !== undefined ? item[header] : data[i][headers.indexOf(header)]);
        rowRange.setValues([newRowValues]);
        return; // Selesai edit
      }
    }
  } else {
    item.ID = Utilities.getUuid();
    if (sheetName === "Backlink_Inbound") {
      item.Status = item.Status || "Belum Dicek";
      item.Last_Checked = "-";
    }
    const newRowValues = headers.map(header => item[header] !== undefined ? item[header] : "");
    sheet.appendRow(newRowValues);
  }
}

// ==========================================
// 4. FUNGSI SIMPAN DATA (LINIER)
// ==========================================
function saveData(sheetName, item) {
  try {
    writeRowData(sheetName, item);
    return getAllDashboardData();
  } catch (error) {
    throw new Error("Gagal menyimpan data: " + error.message);
  }
}

function saveArtikelLengkap(artikelItem, internalLinksArray, outboundItem) {
  try {
    writeRowData("Artikel_Internal", artikelItem);
    if (internalLinksArray && internalLinksArray.length > 0) {
      internalLinksArray.forEach(link => {
        writeRowData("Internal_Link", link);
      });
    }
    if (outboundItem) {
      writeRowData("Backlink_Outbound", outboundItem);
    }
    return getAllDashboardData();
  } catch (error) {
    throw new Error("Gagal menyimpan data Mega-Form: " + error.message);
  }
}

// ==========================================
// 5. FUNGSI HAPUS DATA (DELETE)
// ==========================================
function deleteData(sheetName, id) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == id) {
        sheet.deleteRow(i + 1);
        break;
      }
    }
    return getAllDashboardData();
  } catch (error) {
    throw new Error("Gagal menghapus data: " + error.message);
  }
}

// ==========================================
// 6. ANALISIS ANCHOR TEXT & LIVE CHECKER
// ==========================================
function calculateAnchorFrequency(sheet, targetColumnName) {
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  
  const headers = values[0];
  const anchorIndex = headers.indexOf("Anchor_Text");
  const statusIndex = headers.indexOf("Status"); 
  const targetIndex = headers.indexOf(targetColumnName);
  
  if (anchorIndex === -1) return [];

  const frequencyMap = {};
  for (let i = 1; i < values.length; i++) {
    if (!values[i][0]) continue;
    let anchor = values[i][anchorIndex];
    let status = statusIndex !== -1 ? values[i][statusIndex] : "Aktif"; 
    let target = targetIndex !== -1 ? values[i][targetIndex] : "";
    
    if (!anchor) continue;
    anchor = anchor.toString().trim();
    
    if (!frequencyMap[anchor]) {
      frequencyMap[anchor] = { anchor: anchor, total: 0, active: 0, targets: new Set() };
    }
    
    frequencyMap[anchor].total += 1;
    if (status === "Aktif") frequencyMap[anchor].active += 1;
    if (target) frequencyMap[anchor].targets.add(target.toString().trim().toLowerCase());
  }
  
  return Object.values(frequencyMap).map(item => {
    return { Anchor_Text: item.anchor, Total_Penggunaan: item.total, Total_Aktif: item.active, Variasi_Target: item.targets.size };
  }).sort((a, b) => b.Total_Penggunaan - a.Total_Penggunaan);
}

// FITUR BARU: RADAR SINYAL GANDA (EKSTERNAL VS INTERNAL)
function calculateCrossAnchorAnalysis(sheetInbound, sheetInternal) {
  if (!sheetInbound || !sheetInternal) return [];
  
  const inData = sheetInbound.getDataRange().getValues();
  const intData = sheetInternal.getDataRange().getValues();
  
  const inHeaders = inData[0] || [];
  const intHeaders = intData[0] || [];
  
  const inAnchorIdx = inHeaders.indexOf("Anchor_Text");
  const inTargetIdx = inHeaders.indexOf("URL_Target_ASA");
  const inStatusIdx = inHeaders.indexOf("Status");
  
  const intAnchorIdx = intHeaders.indexOf("Anchor_Text");
  const intTargetIdx = intHeaders.indexOf("Target_Link_Internal");
  
  const map = {};
  
  // Ambil Data Eksternal
  if (inAnchorIdx !== -1 && inTargetIdx !== -1) {
    for (let i = 1; i < inData.length; i++) {
      if (!inData[i][0]) continue;
      
      let rawAnchor = inData[i][inAnchorIdx];
      let rawTarget = inData[i][inTargetIdx];
      let status = inStatusIdx !== -1 ? inData[i][inStatusIdx] : "Aktif";
      
      let anchor = rawAnchor ? String(rawAnchor).trim().toLowerCase() : "";
      let target = rawTarget ? String(rawTarget).trim().toLowerCase().replace(/\/$/, "") : "";
      
      if (!anchor || !target || status !== "Aktif") continue;
      
      if (!map[anchor]) map[anchor] = { anchorOri: String(rawAnchor), extTargets: [], intTargets: [] };
      if (map[anchor].extTargets.indexOf(target) === -1) map[anchor].extTargets.push(target);
    }
  }
  
  // Ambil Data Internal
  if (intAnchorIdx !== -1 && intTargetIdx !== -1) {
    for (let i = 1; i < intData.length; i++) {
      if (!intData[i][0]) continue;
      
      let rawAnchor = intData[i][intAnchorIdx];
      let rawTarget = intData[i][intTargetIdx];
      
      let anchor = rawAnchor ? String(rawAnchor).trim().toLowerCase() : "";
      let target = rawTarget ? String(rawTarget).trim().toLowerCase().replace(/\/$/, "") : "";
      
      if (!anchor || !target) continue;
      
      if (!map[anchor]) map[anchor] = { anchorOri: String(rawAnchor), extTargets: [], intTargets: [] };
      if (map[anchor].intTargets.indexOf(target) === -1) map[anchor].intTargets.push(target);
    }
  }
  
  const results = [];
  for (const key in map) {
    const extArr = map[key].extTargets;
    const intArr = map[key].intTargets;
    
    if (extArr.length > 0 && intArr.length > 0) {
      let statusAlert = "Aman";
      
      // Gabungkan array untuk cek variasi target
      let allTargets = [];
      for (let j = 0; j < extArr.length; j++) if (allTargets.indexOf(extArr[j]) === -1) allTargets.push(extArr[j]);
      for (let k = 0; k < intArr.length; k++) if (allTargets.indexOf(intArr[k]) === -1) allTargets.push(intArr[k]);
      
      if (allTargets.length > 1) {
         statusAlert = "Sinyal Ganda";
      }
      
      results.push({
        Anchor_Text: map[key].anchorOri,
        Target_Eksternal: extArr.join("<br>"),
        Target_Internal: intArr.join("<br>"),
        Status_Alert: statusAlert
      });
    }
  }
  
  return results;
}

function checkInboundLinkLive(id) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Backlink_Inbound");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    
    let rowIndex = -1;
    let sourceUrl = "", targetUrl = "";
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == id) {
        rowIndex = i + 1;
        sourceUrl = data[i][headers.indexOf("URL_Sumber_Eksternal")];
        targetUrl = data[i][headers.indexOf("URL_Target_ASA")];
        break;
      }
    }
    
    if (rowIndex === -1) return getAllDashboardData();
    
    let finalStatus = "Error";
    try {
      const response = UrlFetchApp.fetch(sourceUrl, { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0' }});
      if (response.getResponseCode() === 200) {
        const htmlContent = response.getContentText().toLowerCase();
        const cleanTarget = targetUrl.toLowerCase().trim().replace(/\/$/, "");
        finalStatus = htmlContent.includes(cleanTarget) ? "Aktif" : "Hilang";
      } else {
        finalStatus = "Error (HTTP " + response.getResponseCode() + ")";
      }
    } catch (e) { finalStatus = "Error (Koneksi)"; }
    
    sheet.getRange(rowIndex, headers.indexOf("Status") + 1).setValue(finalStatus);
    sheet.getRange(rowIndex, headers.indexOf("Last_Checked") + 1).setValue(new Date().toLocaleString('id-ID'));
    return getAllDashboardData();
  } catch (error) {
    throw new Error("Gagal memeriksa tautan live: " + error.message);
  }
}
