function doGet(e) {
  var id = e.parameter.id;
  var kelas = e.parameter.kelas;
  if (!id || !kelas) {
    return HtmlService.createHtmlOutput("Parameter id atau kelas tidak ditemukan.");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  if (kelas === "Guru") {
    var sheetGuru = ss.getSheetByName("Guru_Map");
    var data = sheetGuru.getDataRange().getValues();
    var found = false;

    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString().toLowerCase().trim() === id.toString().toLowerCase().trim()) {
        found = true;
        break;
      }
    }

    if (!found) return HtmlService.createHtmlOutput("Nama tidak ditemukan di Guru_Map.");

    var template = HtmlService.createTemplateFromFile("absen_guru");
    template.namaGuru = data[i][0]; // tampilkan sesuai Guru_Map
    template.mapel = data[i][1];    // tampilkan mapel/jabatan
    return template.evaluate().setTitle("Absensi Guru");
  } else {
    var template = HtmlService.createTemplateFromFile("absen_siswa");
    template.namaSiswa = id;
    template.kelas = kelas;
    return template.evaluate().setTitle("Absensi Siswa");
  }
}

function absenGuru(nama, mapel, status, lat, lon) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Absensi_Guru");
  if (!sheet) {
    sheet = ss.insertSheet("Absensi_Guru");
    sheet.appendRow(["Tanggal", "Waktu", "Nama", "Mapel/Jabatan", "Status", "Latitude", "Longitude"]);
  }

  var waktu = new Date();
  sheet.appendRow([
    Utilities.formatDate(waktu, "Asia/Jakarta", "yyyy-MM-dd"),
    Utilities.formatDate(waktu, "Asia/Jakarta", "HH:mm:ss"),
    nama, mapel, status, lat, lon
  ]);
  return true;
}
