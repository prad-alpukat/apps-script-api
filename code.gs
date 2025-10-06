/**
 * Google Apps Script API untuk Spreadsheet
 * Fitur:
 * - path=products → ambil semua data (pagination + search by name)
 * - path=detail-product&id=123 → ambil satu data berdasarkan ID
 * 
 * Contoh:
 * ?path=products&page=1&limit=10
 * ?path=products&search=laptop
 * ?path=detail-product&id=123
 */

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Sheet1'); // Ganti dengan nama sheet kamu
  const data = sheet.getDataRange().getValues();
  const headers = data.shift();
  const path = e.parameter.path;

  if (!path) {
    return respond({ success: false, message: "Parameter 'path' wajib diisi." });
  }

  // === /products ===
  if (path === "products") {
    const page = parseInt(e.parameter.page) || 1;
    const limit = parseInt(e.parameter.limit) || 10;
    const search = (e.parameter.search || "").toLowerCase();

    // Ubah sheet ke bentuk array of object
    const allData = data.map(row => {
      const item = {};
      headers.forEach((header, i) => {
        item[header] = row[i];
      });
      return item;
    });

    // 🔍 Filter berdasarkan kolom "name" jika ada parameter search
    let filteredData = allData;
    if (search) {
      filteredData = allData.filter(item => {
        const nameValue = String(item.name || "").toLowerCase();
        return nameValue.includes(search);
      });
    }

    // Pagination
    const start = (page - 1) * limit;
    const end = start + limit;
    const pagedData = filteredData.slice(start, end);

    const result = {
      success: true,
      path: path,
      search: search || null,
      page: page,
      limit: limit,
      total: filteredData.length,
      total_pages: Math.ceil(filteredData.length / limit),
      data: pagedData
    };

    return respond(result);
  }

  // === /detail-product ===
  if (path === "detail-product") {
    const id = e.parameter.id;
    if (!id) {
      return respond({ success: false, message: "Parameter 'id' wajib diisi untuk detail-product." });
    }

    const jsonData = data.map(row => {
      const item = {};
      headers.forEach((header, i) => {
        item[header] = row[i];
      });
      return item;
    });

    const found = jsonData.find(item => String(item.id) === String(id));

    if (!found) {
      return respond({ success: false, message: `Produk dengan ID ${id} tidak ditemukan.` });
    }

    return respond({ success: true, path: path, data: found });
  }

  // === Jika path tidak dikenali ===
  return respond({
    success: false,
    message: `Endpoint '${path}' tidak ditemukan. Gunakan path=products atau path=detail-product.`
  });
}

/**
 * Fungsi pembantu untuk membuat output JSON
 */
function respond(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj, null, 2))
    .setMimeType(ContentService.MimeType.JSON);
}

