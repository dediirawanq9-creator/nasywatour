/**
 * NASYWA TOUR & TRAVEL — Google Apps Script Backend
 * Mendukung hosting langsung di Apps Script (/exec) DAN frontend terpisah di Netlify (CORS JSON API).
 *
 * Cara Setup:
 * 1. Jalankan setupNasywa() satu kali dari editor Apps Script.
 * 2. Password admin otomatis disetel ke: adminhq12345678
 *    Untuk mereset ulang password kapan saja, jalankan fungsi resetAdminPassword().
 */

const CFG = {
  brand: "Nasywa Tour & Travel",
  tagline: "Your Journey Our Commitment",
  timezone: "Asia/Jakarta",
  sheets: {
    Settings: ["key", "value"],
    Banners: ["id", "title", "subtitle", "image_url", "mobile_image_url", "cta_text", "cta_url", "active", "sort"],
    Packages: [
      "id", "slug", "name", "category", "destination", "duration",
      "price_open", "price_private", "price_family", "price_company",
      "min_private", "min_family", "min_company", "summary", "description",
      "highlights", "itinerary", "important_notes",
      "include_items", "exclude_items", "image_url", "featured", "active", "sort"
    ],
    Schedules: ["id", "package_id", "start_date", "end_date", "meeting_point", "status", "quota", "booked", "note"],
    Destinations: ["id", "slug", "name", "region", "description", "image_url", "package_count", "active", "sort"],
    Gallery: ["id", "title", "category", "image_url", "caption", "active", "sort"],
    Testimonials: ["id", "name", "city", "package_name", "quote", "rating", "image_url", "active", "sort"],
    Articles: ["id", "slug", "title", "category", "publish_date", "excerpt", "content", "image_url", "active", "sort"],
    FAQ: ["id", "category", "question", "answer", "active", "sort"],
    Pages: ["key", "content"],
    Pemesanan: [
      "booking_code", "created_at", "package_id", "package_name",
      "trip_category", "schedule_id", "departure_date", "customer_name",
      "whatsapp", "pax", "notes", "status", "admin_notes", "source"
    ]
  }
};

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === "getPublicData") {
    try {
      return jsonOut_(getPublicData());
    } catch (err) {
      return jsonOut_({ ok: false, error: err.message || String(err) });
    }
  }

  const isAdmin = !!(e && e.parameter && e.parameter.admin === "1");
  const t = HtmlService.createTemplateFromFile(isAdmin ? "Admin" : "Index");
  t.brand = CFG.brand;
  return t.evaluate()
    .setTitle((isAdmin ? "Admin — " : "") + CFG.brand + " — " + CFG.tagline)
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = String(body.action || "");

    if (action === "getPublicData") {
      return jsonOut_(getPublicData());
    }
    if (action === "createBooking") {
      return jsonOut_(createBooking(body.payload || {}));
    }
    if (action === "adminLogin") {
      return jsonOut_(adminLogin(body.password));
    }
    if (action === "adminGetData") {
      return jsonOut_(adminGetData(body.token));
    }
    if (action === "adminSaveRow") {
      return jsonOut_(adminSaveRow(body.token, body.sheetName, body.rowObject));
    }
    if (action === "adminDeleteRow") {
      return jsonOut_(adminDeleteRow(body.token, body.sheetName, body.key));
    }
    if (action === "adminUploadImage") {
      return jsonOut_(adminUploadImage(body.token, body.fileName, body.mimeType, body.base64));
    }

    return jsonOut_({ ok: false, error: "Action tidak dikenal: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message || String(err) });
  }
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function setupNasywa() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  const savedId = props.getProperty("NASYWA_SPREADSHEET_ID");
  if (savedId) {
    ss = SpreadsheetApp.openById(savedId);
  } else {
    ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) ss = SpreadsheetApp.create("NASYWA — Website Database");
    props.setProperty("NASYWA_SPREADSHEET_ID", ss.getId());
  }

  Object.keys(CFG.sheets).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = CFG.sheets[name];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    } else {
      const existing = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].filter(String);
      headers.forEach(h => {
        if (existing.indexOf(h) < 0) {
          sh.getRange(1, sh.getLastColumn() + 1).setValue(h);
        }
      });
      sh.setFrozenRows(1);
    }
  });

  let folderId = props.getProperty("NASYWA_DRIVE_FOLDER_ID");
  if (!folderId) {
    const folder = DriveApp.createFolder("NASYWA WEBSITE ASSETS");
    folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    folderId = folder.getId();
    props.setProperty("NASYWA_DRIVE_FOLDER_ID", folderId);
  }

  seedIfEmpty_(ss);
  ensureContentDefaults_(ss);

  // Reset password admin langsung ke "adminhq12345678"
  resetAdminPassword();

  return {
    ok: true,
    spreadsheetUrl: ss.getUrl(),
    driveFolderUrl: "https://drive.google.com/drive/folders/" + folderId
  };
}

function resetAdminPassword() {
  return setAdminPassword("adminhq12345678");
}

function setAdminPassword(password) {
  const pw = String(password || "");
  if (pw.length < 8) {
    throw new Error("Gunakan password minimal 8 karakter.");
  }
  const salt = Utilities.getUuid();
  const hash = digest_(pw, salt);
  const p = PropertiesService.getScriptProperties();
  p.setProperty("NASYWA_ADMIN_SALT", salt);
  p.setProperty("NASYWA_ADMIN_HASH", hash);
  return "Password admin berhasil disetel.";
}

function seedIfEmpty_(ss) {
  const seeds = {
    Settings: [
      ["brand_name", "Nasywa Tour & Travel"],
      ["tagline", "Your Journey Our Commitment"],
      ["logo_url", "https://nasywatour.com/storage/settings/CCaxpRaOSK7jkiD7lgrXXwm8nQdiS7Ba.webp"],
      ["hero_image", "https://nasywatour.com/storage/settings/1pUdFSbkbirKMEDQlLDzNOA3SYtmFX1P.webp"],
      ["hero_title", "Jelajahi Indonesia bersama Nasywa Tour & Travel"],
      ["hero_subtitle", "Open trip dengan jadwal pasti, atau atur sendiri private, family, dan company trip Anda."],
      ["open_trip_image", "https://nasywatour.com/storage/settings/FjqvkKOK3auEKGfsWcSO0JB9Tz9zk2KE.webp"],
      ["private_trip_image", "https://nasywatour.com/storage/settings/vFsu5VJjf5RVzlU9Wsmpw5ZgTpF1oYeI.webp"],
      ["family_trip_image", "https://nasywatour.com/storage/settings/oRDrEwSdsp5m23UdokN5cIxbsqVnDjOK.webp"],
      ["company_trip_image", "https://nasywatour.com/storage/settings/8rXHFIWxlgmNbmKk1B8etq97lyo0h1uw.webp"],
      ["whatsapp", "62811860905"],
      ["phone", "0811860905"],
      ["email", "nasywalovekrw@gmail.com"],
      ["instagram", "https://www.instagram.com/nasywatourtravelkarawang?knvt=cDYzMHVyb2luZDMy"],
      ["operating_hours", "Senin-Jumat: 08.00-17.00"],
      ["office_address", "Kantor Pusat : Perum Grand Cilamaya Residence Blok B1 No 06 , Mekarmaya Cilamaya Wetan - Karawang. Kantor Cabang : Cluster de Asri Blok B No 12 Palumbonsari, Karawang Timur Karawang"]
    ],
    Banners: [
      ["BNR01", "Jelajahi Indonesia bersama Nasywa Tour & Travel", "Open trip dengan jadwal pasti, atau atur sendiri private, family, dan company trip Anda.", "https://nasywatour.com/storage/settings/1pUdFSbkbirKMEDQlLDzNOA3SYtmFX1P.webp", "", "", "", true, 1]
    ],
    Packages: [
      ["PKG001", "bromo-sunrise-2d1n", "Bromo Sunrise 2D1N", "Open Trip|Private Trip|Family Trip|Company Trip", "Gunung Bromo", "2 Hari 1 Malam", 350000, 850000, 750000, 600000, 2, 4, 20, "Menyaksikan matahari terbit dari Penanjakan, lalu menjelajah kawah Bromo, Pasir Berbisik, dan Bukit Teletubbies dengan jeep.", "Perjalanan singkat untuk menikmati salah satu sunrise terbaik di Indonesia. Kami berangkat dari Malang tengah malam, naik jeep ke Penanjakan, dan menunggu matahari muncul di balik Gunung Semeru.\n\nSetelah sunrise, perjalanan berlanjut ke lautan pasir dan kawah Bromo, Pasir Berbisik, serta padang savana Bukit Teletubbies sebelum kembali ke Malang siang hari.", "Cocok untuk pemula, tanpa pendakian berat|Jeep sudah termasuk, satu jeep untuk 5-6 peserta|Bisa private trip untuk keluarga atau rombongan", "Hari 1::Kumpul di Malang, perjalanan ke Tumpang::Meeting point Stasiun Malang pukul 22.00.|Hari 2::Sunrise Penanjakan::Jeep berangkat 02.30 menuju Penanjakan.|Hari 2::Kawah Bromo, Pasir Berbisik, Bukit Teletubbies::Menjelajah lautan pasir dan savana.|Hari 2::Kembali ke Malang::Tiba sekitar pukul 13.00.", "Bawa identitas (KTP) asli. Suhu dini hari bisa di bawah 5°C, bawa jaket tebal, sarung tangan, dan kupluk.", "Jeep Bromo|Tiket masuk kawasan|Pemandu lokal|Dokumentasi", "Transport ke Malang|Sewa kuda|Makan pribadi", "https://nasywatour.com/storage/packages/MNxkB2tJmy8pzYN7WkfBNGt0zXfnQnPy.webp", true, true, 1],
      ["PKG002", "sailing-komodo-3d2n", "Sailing Komodo 3D2N", "Open Trip|Private Trip|Family Trip", "Labuan Bajo", "3 Hari 2 Malam", 2750000, 5500000, 4800000, "", 2, 4, "", "Tiga hari berlayar dengan kapal phinisi: trekking Pulau Padar, Pink Beach, komodo di habitat aslinya, dan snorkeling bersama manta.", "Jelajahi Taman Nasional Komodo dengan menginap di kapal phinisi. Rute meliputi Pulau Kelor, sunrise di Pulau Padar, Pink Beach, Pulau Komodo bersama ranger, dan snorkeling di Manta Point sebelum kembali ke Labuan Bajo.", "Menginap 2 malam di kapal phinisi nyaman|Dipandu ranger resmi di Pulau Komodo|Snorkeling di Pink Beach dan Manta Point", "Hari 1::Labuan Bajo - Pulau Kelor - Manjarite - Kalong::Penjemputan bandara/hotel, berlayar dan menikmati sunset di Pulau Kalong.|Hari 2::Pulau Padar - Pink Beach - Pulau Komodo - Taka Makassar::Trekking sunrise Pulau Padar, berenang di Pink Beach, melihat komodo.|Hari 3::Kanawa Island - Labuan Bajo::Snorkeling pagi di Pulau Kanawa lalu kembali ke pelabuhan.", "Bawa identitas asli, sunblock ramah terumbu karang, dan obat anti mabuk laut bila diperlukan.", "Kapal phinisi|Makan selama trip|Tiket taman nasional|Ranger Komodo", "Tiket pesawat|Alat snorkeling pribadi|Tip kru", "https://nasywatour.com/storage/packages/4kJS5HZ6sDBpdXyLSdA2tPpBbC1ALPVZ.webp", true, true, 2],
      ["PKG003", "nusa-penida-one-day", "Nusa Penida One Day", "Open Trip|Private Trip|Family Trip", "Nusa Penida", "1 Hari", 650000, 1100000, 950000, "", 2, 4, "", "Sehari penuh menjelajah Nusa Penida: Kelingking Beach, Broken Beach, Angel Billabong, dan Crystal Bay.", "Paket satu hari dari Sanur. Menyeberang dengan fast boat pagi hari, lalu berkeliling dengan mobil bersama driver lokal ke Kelingking Beach, Broken Beach, Angel Billabong, dan Crystal Bay.", "Fast boat PP dari Pelabuhan Sanur|Mobil ber-AC beserta driver|Rute barat Nusa Penida lengkap dalam 1 hari", "Hari 1::Sanur - Nusa Penida::Berkumpul di Pelabuhan Sanur pukul 07.30, menyeberang dengan fast boat.|Hari 1::Kelingking Beach - Angel Billabong - Broken Beach::Menjelajah tebing ikonik Nusa Penida dan makan siang lokal.|Hari 1::Crystal Bay - Kembali ke Sanur::Bersantai di Crystal Bay lalu kembali ke Sanur sore hari.", "Gunakan alas kaki yang tidak licin karena beberapa jalur tebing berbatu.", "Fast boat PP|Mobil selama di Nusa Penida|Makan siang", "Retribusi pelabuhan|Penjemputan hotel", "https://nasywatour.com/storage/packages/TVLwPWpLRElalySNEvSejP3D5raMDp80.webp", true, true, 3],
      ["PKG004", "dieng-golden-sunrise-2d1n", "Dieng Golden Sunrise 2D1N", "Open Trip|Private Trip|Company Trip", "Dataran Tinggi Dieng", "2 Hari 1 Malam", 425000, 950000, "", 550000, 4, "", 25, "Golden sunrise dari Bukit Sikunir, Telaga Warna, Kawah Sikidang, dan kompleks Candi Arjuna di dataran tinggi Dieng.", "Berangkat dari Jakarta malam hari dan tiba di Dieng menjelang subuh. Pendakian singkat ke Bukit Sikunir untuk menyaksikan golden sunrise dengan latar Gunung Sindoro, dilanjutkan Telaga Warna, Kawah Sikidang, dan kompleks Candi Arjuna.", "Transport PP dari Jakarta|Pendakian ringan Bukit Sikunir|Mengunjungi Candi Arjuna, Telaga Warna, dan Kawah Sikidang", "Hari 1::Meeting point - Perjalanan menuju Dieng::Berangkat malam hari menuju Wonosobo/Dieng.|Hari 2::Bukit Sikunir - Telaga Warna - Kawah Sikidang - Candi Arjuna::Sunrise di Sikunir, wisata kawah dan candi, lalu perjalanan pulang.", "Suhu Dieng sangat dingin di malam dan subuh hari, siapkan jaket tebal.", "Transport PP|Tiket masuk wisata|Pemandu", "Makan|Pengeluaran pribadi", "https://nasywatour.com/storage/packages/txMEtsXOaW1IENjOLG6QY5dnzmzOFImo.webp", true, true, 4],
      ["PKG005", "kawah-ijen-blue-fire-2d1n", "Kawah Ijen Blue Fire 2D1N", "Open Trip|Private Trip", "Kawah Ijen", "2 Hari 1 Malam", 375000, 800000, "", "", 2, "", "", "Mendaki Kawah Ijen dini hari untuk melihat api biru, lalu menikmati sunrise di bibir kawah berwarna toska.", "Kawah Ijen terkenal dengan fenomena api biru yang terlihat menjelang subuh. Pendakian dimulai sekitar pukul 01.00 dari Paltuding bersama pemandu. Setelah melihat blue fire, nikmati sunrise dan danau kawah berwarna toska.", "Pemandu lokal berpengalaman|Masker gas sudah disediakan|Pemandangan api biru dan danau kawah toska", "Hari 1::Banyuwangi - Paltuding::Penjemputan di Banyuwangi dan persiapan pendakian malam.|Hari 2::Trekking Ijen - Blue Fire - Sunrise::Mendaki dari Paltuding pukul 01.00, melihat blue fire dan sunrise kawah.", "Peserta wajib dalam kondisi fisik sehat.", "Transport lokal|Masker gas|Tiket masuk|Pemandu", "Transport ke Banyuwangi|Porter", "https://nasywatour.com/storage/packages/F8bA1EqRNlMtk3Gx5ssXxVfKZYJx0Ii4.webp", true, true, 5],
      ["PKG006", "pulau-harapan-2d1n", "Pulau Harapan 2D1N", "Open Trip|Family Trip|Company Trip", "Kepulauan Seribu", "2 Hari 1 Malam", 495000, "", 650000, 575000, "", 4, 20, "Snorkeling, sunset, dan BBQ di Pulau Harapan, Kepulauan Seribu. Liburan laut tanpa jauh dari Jakarta.", "Pilihan liburan laut terdekat dari Jakarta. Kapal berangkat dari Muara Angke pagi hari, lalu kita snorkeling di dua spot dengan terumbu karang yang masih terjaga.\n\nMalam harinya menikmati sunset dan BBQ di tepi pantai. Hari kedua diisi island hopping ke pulau-pulau sekitar sebelum kembali ke Jakarta.", "Menginap di homestay ber-AC|Makan 3 kali dan alat snorkeling sudah termasuk|Cocok untuk keluarga dan rombongan kantor", "Hari 1::Muara Angke - Pulau Harapan - Snorkeling - BBQ::Penyeberangan pagi, snorkeling 2 spot, sunset, dan BBQ malam.|Hari 2::Island Hopping - Kembali ke Jakarta::Jelajah pulau sekitar lalu kembali ke Muara Angke.", "Bawa dry bag dan pakaian ganti secukupnya.", "Kapal PP|Homestay AC|Makan 3x|Alat snorkeling", "Retribusi pelabuhan|Dokumentasi bawah air", "https://nasywatour.com/storage/packages/SYQBhJ3LuSw5XfTS3zU3VcKKJ5njMvYT.webp", true, true, 6],
      ["PKG007", "jogja-dan-borobudur-3d2n", "Jogja dan Borobudur 3D2N", "Open Trip|Private Trip|Family Trip|Company Trip", "Candi Borobudur", "3 Hari 2 Malam", 1250000, 2100000, 1850000, 1500000, 2, 4, 30, "Tiga hari menikmati Yogyakarta: Keraton, Taman Sari, sunrise Borobudur, Merapi lava tour, dan Malioboro.", "Paket lengkap untuk mengenal budaya dan alam Yogyakarta. Hari pertama mengunjungi Keraton dan Taman Sari, hari kedua menyaksikan sunrise di sekitar Borobudur lalu menjelajah lereng Merapi dengan jeep.\n\nHari terakhir bebas berbelanja di Malioboro dan mencari oleh-oleh sebelum kepulangan.", "Menginap 2 malam di hotel|Transport ber-AC selama di Yogyakarta|Ritme santai, cocok untuk keluarga dan study tour", "Hari 1::Keraton - Taman Sari::Wisata sejarah Keraton dan Taman Sari.|Hari 2::Sunrise Borobudur - Merapi Lava Tour::Sunrise area Borobudur lalu jeep lereng Merapi.|Hari 3::Malioboro - Kepulangan::Belanja oleh-oleh khas Jogja lalu pengantaran kembali.", "Untuk rombongan sekolah atau kantor, rute dapat disesuaikan.", "Hotel 2 malam|Transport AC|Tiket masuk wisata|Pemandu", "Tiket kereta/pesawat|Makan siang dan malam", "https://nasywatour.com/storage/packages/JUzFqU6w3athSCDUZ3wBKSpwCS124L4g.webp", true, true, 7],
      ["PKG008", "samosir-danau-toba-3d2n", "Samosir Danau Toba 3D2N", "Open Trip|Family Trip", "Danau Toba", "3 Hari 2 Malam", 1650000, "", 2400000, "", "", 4, "", "Menyeberang ke Pulau Samosir, mengenal budaya Batak di Desa Tomok, dan menikmati panorama Danau Toba dari Bukit Holbung.", "Perjalanan ke danau vulkanik terbesar di Indonesia. Dari Medan kita menuju Parapat, lalu menyeberang ke Pulau Samosir.\n\nDi Samosir kita mengunjungi Desa Tomok dengan makam raja dan rumah adat Batak, lalu menikmati pemandangan Danau Toba dari Bukit Holbung sebelum kembali ke Medan.", "Menginap 2 malam di hotel|Kapal penyeberangan sudah termasuk|Cocok untuk keluarga dan open trip", "Hari 1::Medan - Parapat - Pulau Samosir::Perjalanan dari Medan menuju Parapat dan menyeberang ke Samosir.|Hari 2::Desa Tomok - Bukit Holbung::Wisata budaya Batak lalu menikmati panorama Danau Toba.|Hari 3::Samosir - Medan::Perjalanan kembali ke Medan.", "Disarankan memesan tiket pesawat kedatangan pagi di Kualanamu.", "Hotel|Transport|Kapal penyeberangan", "Tiket pesawat|Makan malam", "https://nasywatour.com/storage/packages/l3Jmvlz0ZDTo3qMxOn8ixqe0dzBy3e4Y.webp", true, true, 8],
      ["PKG009", "bali-family-holiday-4d3n", "Bali Family Holiday 4D3N", "Private Trip|Family Trip", "Desa Wisata Penglipuran", "4 Hari 3 Malam", "", 3200000, 2900000, "", 2, 4, "", "Liburan keluarga ke Bali dengan mobil private: sunset Tanah Lot, Desa Penglipuran, Kintamani, dan Nusa Penida.", "Paket liburan keluarga dengan ritme santai dan mobil private beserta driver selama di Bali. Hari pertama menikmati sunset di Tanah Lot, lalu mengunjungi Desa Penglipuran dan Kintamani keesokan harinya.\n\nHari ketiga menyeberang ke Nusa Penida, dan hari terakhir berbelanja oleh-oleh sebelum kepulangan.", "Menginap 3 malam di hotel|Mobil private dan driver selama trip|Jadwal bisa disesuaikan dengan kebutuhan keluarga", "Hari 1::Bandara Ngurah Rai - Tanah Lot::Penjemputan bandara, check-in hotel, sunset Tanah Lot.|Hari 2::Desa Penglipuran - Kintamani::Desa adat Penglipuran dan makan siang menghadap Gunung Batur.|Hari 3::Nusa Penida Day Tour::Menyeberang ke Nusa Penida.|Hari 4::Pusat Oleh-Oleh - Bandara::Belanja oleh-oleh Bali sebelum ke bandara.", "Informasikan jika membawa anak kecil atau lansia agar jadwal disesuaikan.", "Hotel 3 malam|Mobil private dan driver|Tiket wisata|Fast boat Nusa Penida", "Tiket pesawat|Makan malam", "https://nasywatour.com/storage/packages/DnHWAVgQJYr8DxOhWCiqyZlWL25ujDPk.webp", true, true, 9],
      ["PKG010", "company-gathering-pulau-seribu-2d1n", "Company Gathering Pulau Seribu 2D1N", "Company Trip", "Kepulauan Seribu", "2 Hari 1 Malam", "", "", "", 650000, "", "", 30, "Outing kantor ke Pulau Seribu dengan kapal charter, games pantai, BBQ, dan malam keakraban.", "Paket gathering untuk rombongan kantor yang ingin mempererat kebersamaan tim. Kapal charter berangkat dari Marina, lalu acara dibuka dengan games pantai bersama fasilitator.\n\nMalam harinya ada BBQ dan malam keakraban dengan sound system. Hari kedua diisi snorkeling dan foto bersama sebelum kembali ke Jakarta.", "Kapal charter khusus rombongan|Fasilitator games dan sound system sudah termasuk|Susunan acara bisa disesuaikan dengan kebutuhan kantor", "Hari 1::Marina Ancol - Pulau Seribu - Fun Games - BBQ::Kapal charter berangkat dari Marina, fun games pantai, BBQ dan malam keakraban.|Hari 2::Snorkeling - Foto Bersama - Kembali ke Jakarta::Snorkeling santai, sesi foto tim, kembali ke Marina Ancol.", "Minimal 30 peserta untuk harga paket ini.", "Kapal charter|Resort|Makan 4x dan BBQ|Fasilitator games|Sound system", "Kaos seragam|Doorprize", "https://nasywatour.com/storage/packages/7i8YoxuPMs6PZihsH8adivZelqKwcuZS.webp", true, true, 10]
    ],
    Schedules: [
      ["SCH001", "PKG001", "2026-12-09", "2026-12-10", "Stasiun Malang", "Tersedia", 15, 4, ""],
      ["SCH002", "PKG001", "2026-12-16", "2026-12-17", "Stasiun Malang / Jakarta", "Tersedia", 15, 6, "Meeting point bisa dari Jakarta"],
      ["SCH003", "PKG001", "2026-12-30", "2026-12-31", "Stasiun Malang", "Tersedia", 15, 8, ""],
      ["SCH004", "PKG002", "2026-12-11", "2026-12-13", "Pelabuhan Labuan Bajo", "Tersedia", 15, 7, ""],
      ["SCH005", "PKG002", "2026-12-18", "2026-12-20", "Pelabuhan Labuan Bajo / Jakarta", "Tersedia", 15, 5, "Meeting point bisa dari Jakarta"],
      ["SCH006", "PKG003", "2026-12-13", "2026-12-13", "Pelabuhan Sanur", "Tersedia", 15, 5, ""],
      ["SCH007", "PKG004", "2026-12-15", "2026-12-16", "Jakarta", "Tersedia", 15, 6, ""],
      ["SCH008", "PKG005", "2026-12-17", "2026-12-18", "Banyuwangi Kota", "Tersedia", 15, 3, ""],
      ["SCH009", "PKG006", "2026-12-19", "2026-12-20", "Muara Angke", "Tersedia", 15, 6, ""],
      ["SCH010", "PKG007", "2026-12-21", "2026-12-23", "Stasiun Tugu Yogyakarta", "Tersedia", 15, 4, ""],
      ["SCH011", "PKG008", "2026-12-23", "2026-12-25", "Bandara Kualanamu Medan", "Tersedia", 15, 4, ""]
    ],
    Destinations: [
      ["DST01", "gunung-bromo", "Gunung Bromo", "Probolinggo, Jawa Timur", "Kaldera vulkanik ikonik di Jawa Timur dengan sunrise Penanjakan, lautan pasir, dan padang savana.", "https://nasywatour.com/storage/destinations/gAg5xZ0PxZCFyyTwjNTTHgGMkgiHK8Hc.webp", 1, true, 1],
      ["DST02", "labuan-bajo", "Labuan Bajo", "Manggarai Barat, NTT", "Pintu gerbang menuju Taman Nasional Komodo dengan Pulau Padar, Pink Beach, dan perairan manta.", "https://nasywatour.com/storage/destinations/aWteJltpIMtzc7V6pxFRok7DOS06rpDp.webp", 1, true, 2],
      ["DST03", "candi-borobudur", "Candi Borobudur", "Magelang, Jawa Tengah", "Candi Buddha terbesar di dunia yang dikelilingi perbukitan Menoreh.", "https://nasywatour.com/storage/destinations/oLeLQq79rFSoIwoogF5v8aT1EiQhB4lT.webp", 1, true, 3],
      ["DST04", "yogyakarta", "Yogyakarta", "DI Yogyakarta", "Kota budaya dengan Keraton, Taman Sari, petualangan jeep Merapi, dan Malioboro.", "https://nasywatour.com/storage/destinations/kqCVuhTsNrPcnqgpNQY7tWqXWgITwmoH.webp", 1, true, 4],
      ["DST05", "danau-toba", "Danau Toba", "Sumatera Utara", "Danau vulkanik terbesar di Indonesia dengan Pulau Samosir, Desa Tomok, dan Bukit Holbung.", "https://nasywatour.com/storage/destinations/d2vxh6VwvLmR37vmTRxZD3x1jGstIzqH.webp", 1, true, 5],
      ["DST06", "nusa-penida", "Nusa Penida", "Klungkung, Bali", "Pulau dengan tebing ikonik Kelingking Beach, Broken Beach, Angel Billabong, dan Crystal Bay.", "https://nasywatour.com/storage/destinations/Fcweps1lsJmnfMjAba2ujYQ7jzbWVGzu.webp", 2, true, 6],
      ["DST07", "dataran-tinggi-dieng", "Dataran Tinggi Dieng", "Wonosobo, Jawa Tengah", "Dataran tinggi sejuk dengan golden sunrise Bukit Sikunir, Telaga Warna, dan Candi Arjuna.", "https://nasywatour.com/storage/destinations/GkeE9Xc9XIH6eK8DAhrK303wqF3l35u7.webp", 1, true, 7],
      ["DST08", "kawah-ijen", "Kawah Ijen", "Banyuwangi, Jawa Timur", "Kawah vulkanik dengan fenomena api biru (blue fire) dan danau berwarna toska.", "https://nasywatour.com/storage/destinations/39kCy6eTOZWFeaoVnrUfeV36syRodpC2.webp", 1, true, 8],
      ["DST09", "kepulauan-seribu", "Kepulauan Seribu", "DKI Jakarta", "Destinasi bahari terdekat dari Jakarta untuk snorkeling, island hopping, dan gathering.", "https://nasywatour.com/storage/destinations/FoOAXYefrWJAOI05t3kMTj92kMbq0Bts.webp", 2, true, 9],
      ["DST10", "desa-wisata-penglipuran", "Desa Wisata Penglipuran", "Bangli, Bali", "Desa adat Bali yang asri dan tertata rapi dengan arsitektur tradisional.", "https://nasywatour.com/storage/destinations/DjfzsNzGKcWkns7FvHkYiCKYm8ChxsMc.webp", 1, true, 10]
    ],
    Gallery: [
      ["GAL01", "Rombongan SMPN 1 Banyusari", "Company Trip", "https://nasywatour.com/storage/gallery/3SAuzdPS4JkyWhVWIHq9G6gpstLe5n0R.webp", "Dokumentasi perjalanan wisata rombongan SMPN 1 Banyusari.", true, 1],
      ["GAL02", "Rombongan RSUD Karawang", "Company Trip", "https://nasywatour.com/storage/gallery/tSQjFSKeK89AFbFNY4MzASnqnuGyk3hq.webp", "Kegiatan gathering bersama rombongan RSUD Karawang.", true, 2],
      ["GAL03", "Rombongan Trip Ke Bali", "Family Trip", "https://nasywatour.com/storage/gallery/ltk6nuPBIurUlPYDz8kFvzTYFU7kIwmc.webp", "Momen kebersamaan peserta saat liburan wisata di Bali.", true, 3]
    ],
    Testimonials: [
      ["TST01", "Rina", "Bandung", "Bromo Sunrise 2D1N", "Pemandu sabar dan jadwal tepat waktu. Sunrise-nya luar biasa.", 5, "", true, 1],
      ["TST02", "Dimas", "Bekasi", "Sailing Komodo 3D2N", "Kapal bersih, makanan enak, kru ramah. Padar wajib!", 5, "", true, 2],
      ["TST03", "Keluarga Pak Hendra", "Karawang", "Jogja dan Borobudur 3D2N", "Cocok untuk keluarga, ritmenya santai dan anak-anak senang.", 4, "", true, 3],
      ["TST04", "CV Subur Jaya Makmur", "Jakarta", "Company Gathering Pulau Seribu 2D1N", "Acara kantor berjalan lancar, games-nya seru.", 5, "", true, 4],
      ["TST05", "Sari", "Depok", "Nusa Penida One Day", "Seharian padat tapi terbayar dengan pemandangannya.", 5, "", true, 5],
      ["TST06", "Yoga", "Bogor", "Dieng Golden Sunrise 2D1N", "Open trip pertama saya, langsung dapat teman baru.", 5, "", true, 6]
    ],
    Articles: [
      ["ART01", "10-barang-wajib-dibawa-saat-open-trip-ke-gunung", "10 Barang Wajib Dibawa Saat Open Trip ke Gunung", "Tips Perjalanan", "30 November 2026", "Mendaki untuk melihat sunrise butuh persiapan. Berikut daftar singkat yang bisa Anda gunakan.", "Siapkan jaket tebal windproof, kupluk, sarung tangan, sepatu tracking, headlamp, masker, powerbank, obat pribadi, air minum, dan KTP asli.", "https://nasywatour.com/storage/blog/wAxkFyUeBRDz9XLs5wSrfDUJhV15ygiY.webp", true, 1],
      ["ART02", "panduan-singkat-berlibur-ke-labuan-bajo", "Panduan Singkat Berlibur ke Labuan Bajo", "Panduan Destinasi", "24 November 2026", "Labuan Bajo adalah pintu masuk Taman Nasional Komodo.", "Waktu terbaik berkunjung adalah April hingga November saat cuaca cerah dan ombak tenang.", "https://nasywatour.com/storage/blog/0hbofwZl0FwVahSnm7F1Av1N1qfNbntd.webp", true, 2],
      ["ART03", "open-trip-atau-private-trip-mana-yang-cocok-untuk-anda", "Open Trip atau Private Trip, Mana yang Cocok untuk Anda?", "Tips Perjalanan", "17 November 2026", "Keduanya punya kelebihan masing-masing.", "Open Trip hemat untuk solo atau berdua dengan jadwal tetap, sedangkan Private Trip fleksibel penuh untuk keluarga dan rombongan.", "https://nasywatour.com/storage/blog/34gdTQrLQhrZOyNOGoVbdoksEHKDxNoV.webp", true, 3],
      ["ART04", "cerita-company-gathering-40-orang-di-pulau-seribu", "Cerita Company Gathering 40 Orang di Pulau Seribu", "Cerita Trip", "9 November 2026", "Sebanyak 40 karyawan berangkat bersama dari Marina Ancol untuk acara gathering dua hari satu malam di Pulau Seribu.", "Kegiatan diisi kapal charter, fun games pantai, BBQ malam keakraban, dan snorkeling santai bersama tim.", "https://nasywatour.com/storage/blog/YCoFsL1A6l0B5ZMjlfmd8rS8JCf0r5Mg.webp", true, 4]
    ],
    FAQ: [
      ["FAQ01", "Umum", "Apakah booking di website langsung terkonfirmasi?", "Belum. Booking di website adalah permintaan pemesanan. Admin akan menghubungi Anda melalui WhatsApp untuk konfirmasi ketersediaan dan langkah pembayaran.", true, 1],
      ["FAQ02", "Umum", "Apa beda Open Trip dan Private Trip?", "Open trip berangkat bersama peserta lain di tanggal yang sudah ditentukan, dengan harga per pax. Private, family, dan company trip khusus untuk rombongan Anda, dengan tanggal yang Anda pilih sendiri.", true, 2],
      ["FAQ03", "Umum", "Apakah bisa berangkat sendirian?", "Bisa. Pilih paket Open Trip, Anda akan bergabung dengan peserta lain.", true, 3],
      ["FAQ04", "Pembayaran", "Bagaimana cara pembayarannya?", "Setelah admin mengonfirmasi, Anda membayar uang muka melalui transfer bank. Pelunasan paling lambat 7 hari sebelum keberangkatan.", true, 4],
      ["FAQ05", "Pembayaran", "Apakah harga sudah termasuk tiket pesawat?", "Umumnya belum. Rincian yang termasuk dan tidak termasuk tercantum di setiap halaman paket.", true, 5],
      ["FAQ06", "Pembatalan", "Bagaimana jika saya membatalkan perjalanan?", "Ketentuan pengembalian dana mengikuti Syarat dan Ketentuan. Hubungi admin secepatnya jika ada perubahan rencana.", true, 6],
      ["FAQ07", "Pembatalan", "Apa yang terjadi jika open trip tidak memenuhi kuota minimum?", "Admin akan menawarkan jadwal pengganti atau pengembalian dana penuh.", true, 7],
      ["FAQ08", "Company Trip", "Apakah bisa request itinerary untuk acara kantor?", "Bisa. Pilih paket Company Trip lalu tulis kebutuhan acara Anda di kolom catatan saat booking.", true, 8]
    ],
    Pages: [
      ["about_title", "Tentang Nasywa Tour & Travel"],
      ["about_profile", "Nasywa Travel Sahabat perjalanan Anda untuk pengalaman liburan yang seru, teratur, dan berkesan. Kami menghadirkan beragam pilihan paket wisata domestik maupun internasional, mulai dari open trip hemat, private trip eksklusif, hingga perjalanan rombongan seperti company gathering dan study tour. Seluruh rangkaian jadwal perjalanan (itinerary), transportasi wisata, dan koordinasi di lapangan kami rancang secara detail agar Anda tinggal duduk santai dan menikmati setiap destinasinya."],
      ["about_journey", "Nasywa Travel lahir dari kecintaan kami terhadap dunia perjalanan dan keinginan sederhana: membuat siapa pun bisa menikmati liburan seru tanpa harus pusing memikirkan teknis di lapangan."],
      ["vision", "Menjadi mitra perjalanan wisata terpercaya pilihan utama masyarakat yang menghadirkan pengalaman liburan seru, terencana, dan berkesan di setiap destinasi domestik maupun internasional."],
      ["mission", "Merancang Perjalanan yang Teratur & Efektif: Menyusun rangkaian jadwal perjalanan (itinerary) yang matang dan realistis.|Menghadirkan Paket Wisata yang Fleksibel & Terjangkau: Menyediakan open trip hemat hingga perjalanan rombongan perusahaan.|Memberikan Pendampingan Lapangan yang Ramah & Sigap: Tim tour leader dan pemandu berpengalaman.|Mengutamakan Transportasi Wisata yang Prima: Unit kendaraan dan akomodasi terawat dan aman."],
      ["privacy", "Data yang kami kumpulkan: Nama, nomor WhatsApp, dan detail perjalanan yang Anda isi di form booking.\n\nPenggunaan data: Data hanya dipakai untuk menindaklanjuti permintaan booking Anda dan tidak dibagikan ke pihak lain di luar keperluan perjalanan.\n\nMenghapus data: Hubungi admin untuk meminta data Anda dihapus."],
      ["terms", "Pemesanan: Booking di website adalah permintaan pemesanan. Pemesanan dianggap sah setelah dikonfirmasi admin dan uang muka dibayarkan.\n\nPembayaran: Uang muka 30% saat konfirmasi, pelunasan paling lambat 7 hari sebelum keberangkatan.\n\nPembatalan: Lebih dari 14 hari sebelum keberangkatan: uang muka kembali 50%. Kurang dari 14 hari: uang muka hangus."]
    ]
  };

  Object.keys(seeds).forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh && sh.getLastRow() < 2) {
      const rows = seeds[name];
      sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    }
  });
}

function ensureContentDefaults_(ss) {
  const defaults = {
    home_types_title: "Pilih gaya perjalanan Anda",
    home_types_subtitle: "Berangkat bareng peserta lain, atau atur sendiri untuk rombongan.",
    home_open_title: "Open trip terdekat",
    home_open_subtitle: "Berangkat bersama peserta lain. Harga per pax, tinggal pilih tanggal.",
    home_dest_title: "Destinasi pilihan",
    home_dest_subtitle: "Dari kaldera Bromo sampai pulau-pulau di Labuan Bajo.",
    home_group_title: "Trip untuk rombongan Anda",
    home_group_subtitle: "Private trip, liburan keluarga, dan perjalanan kantor dengan tanggal yang Anda tentukan.",
    why_title: "Kenapa jalan bareng Nasywa Tour & Travel",
    benefit_1_title: "Harga jelas per pax",
    benefit_1_description: "Tidak ada biaya tersembunyi, semua tercantum di halaman paket",
    benefit_2_title: "Jadwal open trip pasti",
    benefit_2_description: "Tanggal keberangkatan diumumkan jauh hari",
    benefit_3_title: "Bisa private",
    benefit_3_description: "Tanggal dan ritme perjalanan bisa disesuaikan untuk rombongan Anda",
    benefit_4_title: "Admin responsif",
    benefit_4_description: "Tanya jawab dan konfirmasi langsung lewat WhatsApp",
    home_testimonial_title: "Cerita peserta",
    home_journal_title: "Travel journal",
    home_faq_title: "Pertanyaan umum",
    cta_title: "Belum menemukan paket yang cocok?",
    cta_description: "Ceritakan tujuan, tanggal, dan jumlah peserta Anda. Admin kami bantu carikan pilihan yang pas.",
    type_open_desc: "Gabung dengan peserta lain di jadwal yang sudah ditentukan. Harga per pax, cocok untuk berangkat sendiri atau berdua.",
    type_private_desc: "Perjalanan khusus untuk rombongan Anda. Tanggal dan ritme perjalanan bisa diatur sendiri.",
    type_family_desc: "Itinerary santai dan fasilitas nyaman untuk keluarga, dari anak-anak sampai orang tua.",
    type_company_desc: "Outing, gathering, dan perjalanan insentif untuk kantor, instansi, atau komunitas."
  };
  const sh = ss.getSheetByName("Pages");
  const existing = new Set(readRows_(sh).map(r => String(r.key)));
  const missing = Object.keys(defaults).filter(k => !existing.has(k)).map(k => [k, defaults[k]]);
  if (missing.length) {
    sh.getRange(sh.getLastRow() + 1, 1, missing.length, 2).setValues(missing);
  }
}

function getPublicData() {
  const ss = db_();
  const settings = {};
  readRows_(ss.getSheetByName("Settings")).forEach(r => {
    settings[r.key] = r.value;
  });

  const data = {
    settings,
    banners: activeRows_("Banners"),
    packages: activeRows_("Packages"),
    schedules: activeRows_("Schedules"),
    destinations: activeRows_("Destinations"),
    gallery: activeRows_("Gallery"),
    testimonials: activeRows_("Testimonials"),
    articles: activeRows_("Articles"),
    faq: activeRows_("FAQ"),
    pages: readRows_(ss.getSheetByName("Pages"))
  };
  return JSON.parse(JSON.stringify(data));
}

function createBooking(payload) {
  payload = payload || {};
  const name = String(payload.customer_name || "").trim();
  const wa = String(payload.whatsapp || "").replace(/[^\d+]/g, "");
  const packageId = String(payload.package_id || "").trim();
  const category = String(payload.trip_category || "Open Trip").trim();
  const pax = Math.max(1, Number(payload.pax || 1));

  if (name.length < 2) throw new Error("Nama lengkap wajib diisi.");
  if (wa.replace(/\D/g, "").length < 9) throw new Error("Nomor WhatsApp tidak valid.");
  if (!packageId) throw new Error("Pilih paket wisata terlebih dahulu.");
  if (pax > 1000) throw new Error("Jumlah peserta tidak valid.");

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = db_();
    const sh = ss.getSheetByName("Pemesanan");
    const p = readRows_(ss.getSheetByName("Packages")).find(x => String(x.id) === packageId);
    if (!p) throw new Error("Paket tidak ditemukan atau sudah tidak aktif.");

    const code = "NSW-" + Utilities.formatDate(new Date(), CFG.timezone, "yyMMdd") + "-" + Utilities.getUuid().slice(0, 6).toUpperCase();
    const scheduleId = String(payload.schedule_id || "");
    const departure = String(payload.departure_date || "");

    const booking = {
      booking_code: code,
      created_at: new Date(),
      package_id: packageId,
      package_name: p.name,
      trip_category: category,
      schedule_id: scheduleId,
      departure_date: departure,
      customer_name: name,
      whatsapp: wa,
      pax: pax,
      notes: String(payload.notes || "").slice(0, 1000),
      status: "Menunggu Konfirmasi",
      admin_notes: "",
      source: "Website"
    };

    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    sh.appendRow(headers.map(h => Object.prototype.hasOwnProperty.call(booking, h) ? booking[h] : ""));

    const settings = {};
    readRows_(ss.getSheetByName("Settings")).forEach(r => {
      settings[r.key] = r.value;
    });
    const msg =
      "Halo Nasywa Tour & Travel, saya ingin konfirmasi booking.%0A" +
      "Kode: " + encodeURIComponent(code) + "%0A" +
      "Paket: " + encodeURIComponent(p.name) + "%0A" +
      "Kategori: " + encodeURIComponent(category) + "%0A" +
      "Tanggal: " + encodeURIComponent(departure || "Fleksibel") + "%0A" +
      "Peserta: " + pax + " pax%0A" +
      "Nama: " + encodeURIComponent(name);

    return {
      ok: true,
      booking_code: code,
      whatsapp_url: "https://wa.me/" + String(settings.whatsapp || "62811860905").replace(/\D/g, "") + "?text=" + msg
    };
  } finally {
    lock.releaseLock();
  }
}

function adminLogin(password) {
  const props = PropertiesService.getScriptProperties();
  const salt = props.getProperty("NASYWA_ADMIN_SALT");
  const hash = props.getProperty("NASYWA_ADMIN_HASH");
  if (!salt || !hash) {
    throw new Error("Admin belum disiapkan. Jalankan setupNasywa() atau resetAdminPassword() dari Apps Script editor.");
  }
  const candidate = digest_(String(password || ""), salt);
  if (candidate !== hash) {
    throw new Error("Password administrator salah.");
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put("ADMIN_" + token, "1", 21600);
  return { ok: true, token: token };
}

function adminGetData(token) {
  requireAdmin_(token);
  const ss = db_();
  const out = {};
  Object.keys(CFG.sheets).forEach(n => {
    const sh = ss.getSheetByName(n);
    if (n === "Pemesanan" && sh && sh.getLastRow() > 1) {
      const values = sh.getDataRange().getValues();
      const headers = values.shift();
      out[n] = values
        .map((row, i) => {
          const obj = { __row: i + 2 };
          headers.forEach((h, j) => {
            obj[h] = row[j] instanceof Date ? Utilities.formatDate(row[j], CFG.timezone, "yyyy-MM-dd HH:mm:ss") : row[j];
          });
          return obj;
        })
        .filter(r => headers.some(h => r[h] !== ""));
    } else {
      out[n] = readRows_(sh);
    }
  });
  return JSON.parse(JSON.stringify(out));
}

function adminSaveRow(token, sheetName, rowObject) {
  requireAdmin_(token);
  if (!CFG.sheets[sheetName]) throw new Error("Tabel tidak diizinkan.");
  const sh = db_().getSheetByName(sheetName);
  const obj = rowObject || {};
  validateAdminRow_(sheetName, obj);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];

  if (sheetName === "Pemesanan") {
    const row = Number(obj.__row || 0);
    if (!row || row < 2 || row > sh.getLastRow()) throw new Error("Baris booking tidak valid.");
    headers.forEach((h, i) => {
      if (Object.prototype.hasOwnProperty.call(obj, h)) {
        sh.getRange(row, i + 1).setValue(obj[h]);
      }
    });
    return { ok: true };
  }

  const keyHeader = headers[0];
  const key = String(obj[keyHeader] || "");
  if (!key) throw new Error("Kolom ID/kunci wajib diisi: " + keyHeader);

  const values = sh.getDataRange().getValues();
  let target = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === key) {
      target = i + 1;
      break;
    }
  }

  if (target > 0 && obj.__allowUpdate !== true) {
    throw new Error("ID/kunci sudah digunakan. Gunakan ID yang berbeda untuk data baru.");
  }

  if (target > 0) {
    const existingRow = sh.getRange(target, 1, 1, headers.length).getValues()[0];
    const rowValues = headers.map((h, i) => (Object.prototype.hasOwnProperty.call(obj, h) ? obj[h] : existingRow[i]));
    sh.getRange(target, 1, 1, headers.length).setValues([rowValues]);
  } else {
    const rowValues = headers.map(h => (obj[h] === undefined ? "" : obj[h]));
    sh.appendRow(rowValues);
  }
  return { ok: true };
}

function adminDeleteRow(token, sheetName, key) {
  requireAdmin_(token);
  if (!CFG.sheets[sheetName] || ["Pemesanan", "Settings", "Pages"].includes(sheetName)) {
    throw new Error("Penghapusan tidak diizinkan untuk tabel ini.");
  }
  const sh = db_().getSheetByName(sheetName);
  const vals = sh.getDataRange().getValues();

  if (sheetName === "Packages") {
    const schedules = readRows_(db_().getSheetByName("Schedules"));
    const bookings = readRows_(db_().getSheetByName("Pemesanan"));
    if (schedules.some(x => String(x.package_id) === String(key)) || bookings.some(x => String(x.package_id) === String(key))) {
      throw new Error("Paket masih dipakai jadwal atau booking. Nonaktifkan paket, jangan hapus.");
    }
  }

  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(key)) {
      sh.deleteRow(i + 1);
      return { ok: true };
    }
  }
  throw new Error("Data tidak ditemukan.");
}

function adminUploadImage(token, fileName, mimeType, base64) {
  requireAdmin_(token);
  const folderId = PropertiesService.getScriptProperties().getProperty("NASYWA_DRIVE_FOLDER_ID");
  if (!folderId) throw new Error("Folder Drive belum dibuat. Jalankan setupNasywa().");

  const bytes = Utilities.base64Decode(String(base64 || "").split(",").pop());
  if (bytes.length > 8 * 1024 * 1024) throw new Error("Ukuran gambar maksimal 8 MB.");

  const blob = Utilities.newBlob(bytes, mimeType || "image/jpeg", String(fileName || "image").replace(/[^\w.-]/g, "_"));
  const file = DriveApp.getFolderById(folderId).createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return {
    ok: true,
    file_id: file.getId(),
    url: "https://lh3.googleusercontent.com/d/" + file.getId()
  };
}

function validateAdminRow_(sheetName, obj) {
  const required = {
    Banners: ["id", "title", "image_url"],
    Packages: ["id", "name", "category", "destination"],
    Schedules: ["id", "package_id", "start_date"],
    Destinations: ["id", "name"],
    Gallery: ["id", "title", "image_url"],
    Testimonials: ["id", "name", "quote"],
    Articles: ["id", "title", "slug"],
    FAQ: ["id", "question", "answer"],
    Settings: ["key"],
    Pages: ["key"]
  };
  (required[sheetName] || []).forEach(k => {
    if (String(obj[k] === undefined || obj[k] === null ? "" : obj[k]).trim() === "") {
      throw new Error("Kolom wajib belum diisi: " + k);
    }
  });

  ["image_url", "mobile_image_url", "cta_url"].forEach(k => {
    const v = String(obj[k] || "").trim();
    if (v && !/^https:\/\//i.test(v)) {
      throw new Error(k + " harus berupa URL HTTPS.");
    }
  });

  ["price_open", "price_private", "price_family", "price_company", "min_private", "min_family", "min_company", "quota", "booked", "pax", "sort", "package_count"].forEach(k => {
    if (obj[k] !== undefined && obj[k] !== "" && (!Number.isFinite(Number(obj[k])) || Number(obj[k]) < 0)) {
      throw new Error("Nilai " + k + " harus berupa angka nol atau lebih.");
    }
  });

  if (sheetName === "Schedules") {
    const p = readRows_(db_().getSheetByName("Packages")).find(x => String(x.id) === String(obj.package_id));
    if (!p) throw new Error("ID paket pada jadwal tidak ditemukan.");
    if (obj.end_date && obj.start_date && String(obj.end_date) < String(obj.start_date)) {
      throw new Error("Tanggal selesai tidak boleh sebelum tanggal mulai.");
    }
  }

  if (sheetName === "Packages" && obj.slug && !/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(String(obj.slug))) {
    throw new Error("Slug hanya boleh huruf kecil, angka, dan tanda hubung.");
  }
}

function db_() {
  const id = PropertiesService.getScriptProperties().getProperty("NASYWA_SPREADSHEET_ID");
  if (!id) throw new Error("Database belum disiapkan. Jalankan setupNasywa().");
  return SpreadsheetApp.openById(id);
}

function readRows_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  return values
    .filter(r => r.some(v => v !== ""))
    .map(r => {
      const o = {};
      headers.forEach((h, i) => {
        o[h] = r[i] instanceof Date ? Utilities.formatDate(r[i], CFG.timezone, "yyyy-MM-dd") : r[i];
      });
      return o;
    });
}

function activeRows_(name) {
  return readRows_(db_().getSheetByName(name))
    .filter(r => String(r.active).toLowerCase() !== "false" && r.active !== 0)
    .sort((a, b) => Number(a.sort || 0) - Number(b.sort || 0));
}

function digest_(value, salt) {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + "|" + value, Utilities.Charset.UTF_8)
  );
}

function requireAdmin_(token) {
  if (!token || CacheService.getScriptCache().get("ADMIN_" + token) !== "1") {
    throw new Error("Sesi admin berakhir. Silakan login kembali.");
  }
}