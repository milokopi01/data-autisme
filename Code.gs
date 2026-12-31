/**
 * Data Murid Autisme — Pendidikan Khas
 * Backend borang web 3D: kod sekolah, nama sekolah, nama murid,
 * No. KP dan No. Kad OKU. Satu baris bagi setiap murid.
 *
 * Cara hidupkan:
 * 1. Jalankan setup() sekali dan benarkan akses.
 * 2. Deploy > New deployment > Web app.
 * 3. Execute as: Me. Who has access: Anyone.
 * 4. Salin URL Web App ke API_URL dalam index.html.
 */

var NAMA_FAIL_DATA = "Data Murid Autisme";
var NAMA_TAB = "DATA_MURID_AUTISME";
var KEPALA = [
  "Tarikh / Masa",
  "Kod Sekolah",
  "Nama Sekolah",
  "Nama Murid",
  "No. KP",
  "No. Kad OKU",
  "ID Penghantaran"
];

function setup() {
  var ss = dapatkanFailData_();
  var sheet = dapatkanTab_(ss);
  Logger.log("Link data: " + ss.getUrl());
  Logger.log("Tab: " + sheet.getName());
  return ss.getUrl();
}

function doGet() {
  return json_({
    ok: true,
    mesej: "Borang Data Murid Autisme aktif."
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (data.action !== "hantar") {
      return json_({ok: false, mesej: "Tindakan tidak dikenali."});
    }

    var kodSekolah = bersih_(data.kodSekolah).toUpperCase().replace(/\s+/g, "");
    var namaSekolah = bersih_(data.namaSekolah).replace(/\s+/g, " ");
    var idPenghantaran = bersih_(data.idPenghantaran).slice(0, 80);
    var murid = Array.isArray(data.murid) ? data.murid : [];

    if (!/^[A-Z0-9]{3,12}$/.test(kodSekolah)) {
      return json_({ok: false, mesej: "Kod Sekolah tidak sah."});
    }
    if (namaSekolah.length < 3) {
      return json_({ok: false, mesej: "Nama Sekolah belum lengkap."});
    }
    if (!murid.length || murid.length > 1000) {
      return json_({ok: false, mesej: "Bilangan murid tidak sah."});
    }

    var bersihMurid = [];
    var kpDalamBorang = {};
    var okuDalamBorang = {};
    for (var i = 0; i < murid.length; i++) {
      var nama = bersih_(murid[i].nama).replace(/\s+/g, " ");
      var kp = bersih_(murid[i].kp).replace(/\D/g, "");
      var oku = bersih_(murid[i].oku).toUpperCase().replace(/\s+/g, "");
      if (nama.length < 3) {
        return json_({ok: false, mesej: "Nama Murid " + (i + 1) + " belum lengkap."});
      }
      if (!kpSah_(kp)) {
        return json_({ok: false, mesej: "No. KP Murid " + (i + 1) + " tidak sah."});
      }
      if (!oku) {
        return json_({ok: false, mesej: "No. Kad OKU Murid " + (i + 1) + " belum diisi."});
      }
      if (kpDalamBorang[kp] || okuDalamBorang[oku]) {
        return json_({ok: false, mesej: "Ada rekod murid yang berulang dalam borang ini."});
      }
      kpDalamBorang[kp] = true;
      okuDalamBorang[oku] = true;
      bersihMurid.push({nama: nama, kp: kp, oku: oku});
    }

    var ss = dapatkanFailData_();
    var sheet = dapatkanTab_(ss);
    var kpSediaAda = {};
    var barisAkhir = sheet.getLastRow();
    if (barisAkhir > 1) {
      var nilaiKp = sheet.getRange(2, 5, barisAkhir - 1, 1).getDisplayValues();
      for (var r = 0; r < nilaiKp.length; r++) {
        var kpLama = String(nilaiKp[r][0] || "").replace(/\D/g, "");
        if (kpLama) kpSediaAda[kpLama] = true;
      }
    }

    var masa = new Date();
    var barisBaharu = [];
    var pendua = 0;
    bersihMurid.forEach(function(m) {
      if (kpSediaAda[m.kp]) {
        pendua++;
        return;
      }
      barisBaharu.push([
        masa,
        kodSekolah,
        namaSekolah,
        m.nama,
        "'" + m.kp,
        "'" + m.oku,
        idPenghantaran
      ]);
    });

    if (barisBaharu.length) {
      sheet.getRange(barisAkhir + 1, 1, barisBaharu.length, KEPALA.length)
        .setValues(barisBaharu);
      sheet.getRange(barisAkhir + 1, 1, barisBaharu.length, 1)
        .setNumberFormat("dd/mm/yyyy hh:mm:ss");
      sheet.getRange(barisAkhir + 1, 5, barisBaharu.length, 2)
        .setNumberFormat("@");
    }

    return json_({
      ok: true,
      diterima: barisBaharu.length,
      pendua: pendua,
      mesej: "Data berjaya diterima."
    });
  } catch (err) {
    return json_({
      ok: false,
      mesej: "Penghantaran gagal. Sila cuba lagi."
    });
  } finally {
    lock.releaseLock();
  }
}

function dapatkanFailData_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("ID_FAIL_DATA");
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (err) {
      props.deleteProperty("ID_FAIL_DATA");
    }
  }
  var ss = SpreadsheetApp.create(NAMA_FAIL_DATA);
  props.setProperty("ID_FAIL_DATA", ss.getId());
  return ss;
}

function dapatkanTab_(ss) {
  var sheet = ss.getSheetByName(NAMA_TAB);
  if (!sheet) {
    var helaian = ss.getSheets();
    if (helaian.length === 1 && helaian[0].getLastRow() === 0) {
      sheet = helaian[0];
      sheet.setName(NAMA_TAB);
    } else {
      sheet = ss.insertSheet(NAMA_TAB);
    }
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, KEPALA.length).setValues([KEPALA]);
  }
  var kepala = sheet.getRange(1, 1, 1, KEPALA.length);
  kepala.setFontWeight("bold")
    .setFontColor("#FFFFFF")
    .setBackground("#0798B8")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 34);
  var lebar = [150, 120, 280, 280, 150, 170, 190];
  lebar.forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
  if (!sheet.getFilter() && sheet.getLastRow() > 1) {
    sheet.getRange(1, 1, sheet.getLastRow(), KEPALA.length).createFilter();
  }
  return sheet;
}

function bersih_(nilai) {
  return String(nilai == null ? "" : nilai).trim();
}

function kpSah_(kp) {
  if (!/^\d{12}$/.test(kp)) return false;
  var bulan = Number(kp.slice(2, 4));
  var hari = Number(kp.slice(4, 6));
  return bulan >= 1 && bulan <= 12 && hari >= 1 && hari <= 31;
}

function json_(objek) {
  return ContentService
    .createTextOutput(JSON.stringify(objek))
    .setMimeType(ContentService.MimeType.JSON);
}
