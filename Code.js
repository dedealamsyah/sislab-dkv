const SPREADSHEET_ID = '1-kcN0vyAvIosDh5r5kvI0jmeBBT1hG9TdyIXfEDfnzw';

function doGet(e) {
  let page = 'index';
  if (e && e.parameter && e.parameter.p) page = e.parameter.p;
  
  if (page === 'admin') {
    return HtmlService.createHtmlOutputFromFile('Admin')
      .setTitle('Admin SIMLAB DKV')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SIMLAB DKV')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getJadwalHariIni() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheetJadwal = ss.getSheetByName('Jadwal');
    const data = sheetJadwal.getDataRange().getValues();
    if (data.length <= 1) return { status: 'success', data: [] };

    const today = new Date();
    const wibTime = new Date(today.toLocaleString("en-US", {timeZone: "Asia/Jakarta"}));
    const todayStr = wibTime.getFullYear() + "-" + String(wibTime.getMonth() + 1).padStart(2, '0') + "-" + String(wibTime.getDate()).padStart(2, '0');

    let jadwalHariIni = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][3]) continue; 
      let dateObj = new Date(data[i][3]);
      let rowTanggalStr = dateObj.getFullYear() + "-" + String(dateObj.getMonth() + 1).padStart(2, '0') + "-" + String(dateObj.getDate()).padStart(2, '0');

      if (rowTanggalStr === todayStr) {
        jadwalHariIni.push({
          lab: data[i][1].toString().trim(),
          jamMulai: formatWaktu(data[i][4]),
          jamSelesai: formatWaktu(data[i][5]),
          kegiatan: data[i][6]
        });
      }
    }
    jadwalHariIni.sort((a, b) => a.jamMulai.localeCompare(b.jamMulai));
    return { status: 'success', data: jadwalHariIni };
  } catch (e) { return { status: 'error', data: [], pesan: e.toString() }; }
}

function getAllJadwal() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Jadwal');
  const data = sheet.getDataRange().getValues();
  let result = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    result.push({
      id: data[i][0], lab: data[i][1], guru: data[i][2],
      tanggal: Utilities.formatDate(new Date(data[i][3]), Session.getScriptTimeZone(), "yyyy-MM-dd"),
      mulai: formatWaktu(data[i][4]), selesai: formatWaktu(data[i][5]), kegiatan: data[i][6]
    });
  }
  return result.reverse(); 
}

function simpanJadwal(obj) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Jadwal');
    const data = sheet.getDataRange().getValues();

    let bookedLabs = [];
    for (let i = 1; i < data.length; i++) {
      let rowId = data[i][0].toString();
      let rowLab = data[i][1].toString();
      let rowTgl = Utilities.formatDate(new Date(data[i][3]), Session.getScriptTimeZone(), "yyyy-MM-dd");
      let rowMulai = formatWaktu(data[i][4]);
      let rowSelesai = formatWaktu(data[i][5]);

      if (obj.id_jadwal && rowId === obj.id_jadwal) continue;
      if (rowTgl === obj.tanggal) {
        if (obj.jam_mulai < rowSelesai && obj.jam_selesai > rowMulai) bookedLabs.push(rowLab);
      }
    }

    if (bookedLabs.includes(obj.id_lab)) {
      const allLabs = ["Lab 1", "Lab 2 TEFA", "Lab 3", "Lab 4", "Lab 5", "Lab 6"];
      const freeLabs = allLabs.filter(l => !bookedLabs.includes(l));
      let pesanSaran = freeLabs.length > 0 ? "💡 SARAN: Gunakan ruangan kosong: " + freeLabs.join(", ") : "🚨 Semua ruangan Penuh.";
      return { status: 'error', pesan: 'GAGAL: ' + obj.id_lab + ' terpakai!\n\n' + pesanSaran };
    }

    let detailPeruntukan = "";
    if (obj.tipe_peruntukan === "KBM" || obj.tipe_peruntukan === "Praktikum") {
      detailPeruntukan = obj.tipe_peruntukan + " | " + obj.nama_mapel + " (" + obj.nama_guru + ")";
    } else if (obj.tipe_peruntukan === "Ujian") {
      detailPeruntukan = "UJIAN | " + obj.nama_ujian + " (Guru/Pengawas: " + obj.nama_pengawas + ")";
    } else {
      detailPeruntukan = "PENGGANTI RUANGAN | Dialihkan dari " + obj.ruangan_lama + " (Mapel: " + obj.nama_mapel_pindah + " - Guru: " + obj.nama_guru_pindah + ") Ket: " + obj.alasan;
    }

    let kegiatanString = obj.kelas + " | " + detailPeruntukan;
    const email = Session.getActiveUser().getEmail() || 'Admin';

    if (obj.id_jadwal) {
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === obj.id_jadwal) {
          sheet.getRange(i + 1, 2, 1, 6).setValues([[obj.id_lab, email, obj.tanggal, "'" + obj.jam_mulai, "'" + obj.jam_selesai, kegiatanString]]);
          return { status: 'success', pesan: 'Jadwal berhasil diperbarui!' };
        }
      }
    } else {
      sheet.appendRow(["JDL-" + new Date().getTime(), obj.id_lab, email, obj.tanggal, "'" + obj.jam_mulai, "'" + obj.jam_selesai, kegiatanString]);
      return { status: 'success', pesan: 'Jadwal berhasil ditambahkan!' };
    }
  } catch (e) { return { status: 'error', pesan: e.toString() }; }
}

function hapusJadwal(id) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('Jadwal');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) { sheet.deleteRow(i + 1); return "Berhasil dihapus"; }
  }
}

function formatWaktu(w) {
  if (!w) return "";
  if (w instanceof Date) {
    let h = String(w.getHours()).padStart(2, '0');
    let m = String(w.getMinutes()).padStart(2, '0');
    return `${h}:${m}`;
  }
  let str = w.toString().replace(/'/g, ''); 
  return str.substring(0, 5);
}

function getScriptUrl() { return ScriptApp.getService().getUrl(); }