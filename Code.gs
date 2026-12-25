function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Catatan Keuangan Kontraktor')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Fungsi untuk memanggil file Style.html
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

// 1. Fungsi Login
function cekLogin(username, password) {
  const sheet = getSpreadsheet().getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(username).trim() && 
        String(data[i][1]).trim() === String(password).trim()) {
      return { success: true, nama: data[i][2] };
    }
  }
  return { success: false, message: 'Username atau Password salah!' };
}

// 2. Fungsi Simpan Pengeluaran
function simpanPengeluaran(obj) {
  const sheet = getSpreadsheet().getSheetByName('Pengeluaran');
  const total = Number(obj.harga) * Number(obj.qty);
  sheet.appendRow([
    obj.tanggal,
    obj.proyek,
    obj.kategori,
    obj.barang,
    obj.satuan,
    Number(obj.harga),
    Number(obj.qty),
    total,
    obj.keterangan
  ]);
  return { success: true, message: 'Pengeluaran berhasil disimpan!' };
}

// 3. Fungsi Simpan Pemasukan (Termin)
function simpanPemasukan(obj) {
  const sheet = getSpreadsheet().getSheetByName('Pemasukan');
  sheet.appendRow([
    obj.tanggal,
    obj.proyek,
    obj.keterangan,
    Number(obj.nominal)
  ]);
  return { success: true, message: 'Pemasukan berhasil disimpan!' };
}

// 4. Ambil Semua Data (Dashboard, Filter, & Autocomplete)
function getDashboardData() {
  const ss = getSpreadsheet();
  
  // Data Pengeluaran
  const pSheet = ss.getSheetByName('Pengeluaran');
  const pData = pSheet.getDataRange().getValues();
  const pengeluaran = [];
  const listBarang = new Set();
  const listProyek = new Set();

  for (let i = 1; i < pData.length; i++) {
    if (!pData[i][0]) continue;
    let tgl = pData[i][0] instanceof Date 
      ? Utilities.formatDate(pData[i][0], Session.getScriptTimeZone(), 'yyyy-MM-dd') 
      : String(pData[i][0]);
    
    listBarang.add(String(pData[i][3]).trim());
    listProyek.add(String(pData[i][1]).trim());

    pengeluaran.push({
      tanggal: tgl,
      proyek: String(pData[i][1]),
      kategori: String(pData[i][2]),
      barang: String(pData[i][3]),
      satuan: String(pData[i][4]),
      harga: Number(pData[i][5]) || 0,
      qty: Number(pData[i][6]) || 0,
      total: Number(pData[i][7]) || 0,
      keterangan: String(pData[i][8] || '')
    });
  }

  // Data Pemasukan
  const mSheet = ss.getSheetByName('Pemasukan');
  const mData = mSheet.getDataRange().getValues();
  const pemasukan = [];

  for (let i = 1; i < mData.length; i++) {
    if (!mData[i][0]) continue;
    let tgl = mData[i][0] instanceof Date 
      ? Utilities.formatDate(mData[i][0], Session.getScriptTimeZone(), 'yyyy-MM-dd') 
      : String(mData[i][0]);
    
    listProyek.add(String(mData[i][1]).trim());

    pemasukan.push({
      tanggal: tgl,
      proyek: String(mData[i][1]),
      keterangan: String(mData[i][2]),
      nominal: Number(mData[i][3]) || 0
    });
  }

  return {
    pengeluaran: pengeluaran,
    pemasukan: pemasukan,
    listBarang: Array.from(listBarang).filter(Boolean),
    listProyek: Array.from(listProyek).filter(Boolean)
  };
}
