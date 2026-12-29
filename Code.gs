const CONFIG = {
  STUDENT_SHEET: 'SENARAI_MURID',
  PRODUCT_SHEET: 'PRODUK',
  ORDER_SHEET: 'TEMPAHAN',
  FOLDER_NAME: 'RESIT TEMPAHAN BAJU SUKAN',
  SIZES: ['2XS', 'XS', 'S', 'M', 'L', 'XL', '2XL', '3XL']
};

// Jalankan sekali sahaja untuk menyediakan sistem
function setupSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const configs = [
    {
      name: CONFIG.STUDENT_SHEET,
      headers: ['Nama Murid', 'Kelas', 'Rumah Sukan']
    },
    {
      name: CONFIG.PRODUCT_SHEET,
      headers: ['ID', 'Nama Baju', 'ImageURL', 'Harga Pendek', 'Harga Panjang', 'Aktif']
    },
    {
      name: CONFIG.ORDER_SHEET,
      headers: [
        'Tarikh',
        'No Resit',
        'Nama Ibu Bapa',
        'No Telefon',
        'Nama Murid',
        'Kelas',
        'Jenis Baju',
        'Jenis Lengan',
        'Saiz',
        'Kuantiti',
        'Harga Seunit',
        'Jumlah',
        'Pautan PDF',
        'Rumah Sukan'
      ]
    }
  ];

  configs.forEach(c => {
    let sh = ss.getSheetByName(c.name);
    if (!sh) sh = ss.insertSheet(c.name);

    sh.getRange(1, 1, 1, c.headers.length)
      .setValues([c.headers])
      .setFontWeight('bold')
      .setBackground('#d9ead3');
    sh.setFrozenRows(1);
  });

  const productSheet = ss.getSheetByName(CONFIG.PRODUCT_SHEET);

  if (productSheet.getLastRow() === 1) {
    const products = Array.from({length: 6}, (_, i) => [
      'B' + (i + 1),
      'Baju ' + (i + 1),
      '',
      0,
      0,
      'YA'
    ]);

    productSheet.getRange(2, 1, 6, 6)
      .setValues(products);
  }

  let folderId = PropertiesService.getScriptProperties()
    .getProperty('RECEIPT_FOLDER_ID');

  if (!folderId) {
    const folder = DriveApp.createFolder(CONFIG.FOLDER_NAME);
    folderId = folder.getId();

    PropertiesService.getScriptProperties()
      .setProperty('RECEIPT_FOLDER_ID', folderId);
  }

  SpreadsheetApp.getUi().alert(
    'Sistem berjaya disediakan. Sila isi senarai murid dan produk.'
  );
}

function doGet(e) {
  const page = e && e.parameter && e.parameter.page;

  return HtmlService
    .createHtmlOutputFromFile(
      page === 'admin' ? 'Admin' : 'Index'
    )
    .setTitle(
      page === 'admin'
        ? 'Dashboard Admin - Tempahan Baju'
        : 'Tempahan Baju Sukan Sekolah'
    )
    .addMetaTag('viewport',
      'width=device-width, initial-scale=1');
}

// Ambil senarai murid dan produk untuk borang
function getFormData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const students = ss.getSheetByName(CONFIG.STUDENT_SHEET)
    .getDataRange().getValues()
    .slice(1)
    .filter(r => r[0])
    .map(r => ({
      name: String(r[0]),
      className: String(r[1] || ''),
      houseName: String(r[2] || '')
    }));

  const products = ss.getSheetByName(CONFIG.PRODUCT_SHEET)
    .getDataRange().getValues()
    .slice(1)
    .filter(r => r[0] && r[1] &&
      String(r[5]).toUpperCase() === 'YA')
    .map(r => ({
      id: String(r[0]),
      name: String(r[1]),
      image: String(r[2] || ''),
      shortPrice: Number(r[3]) || 0,
      longPrice: Number(r[4]) || 0
    }));

  return {
    students,
    products,
    sizes: CONFIG.SIZES
  };
}



// Proses tempahan
function submitOrder(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    if (!data || !data.parent || !data.phone ||
        !data.student || !Array.isArray(data.items) ||
        data.items.length === 0) {
      throw new Error('Sila lengkapkan semua maklumat tempahan.');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const studentSheet = ss.getSheetByName(CONFIG.STUDENT_SHEET);
    const productSheet = ss.getSheetByName(CONFIG.PRODUCT_SHEET);

    const students = studentSheet.getDataRange().getValues().slice(1);
    const student = students.find(r =>
      String(r[0]) === String(data.student)
    );

    if (!student) throw new Error('Nama murid tidak sah.');

    const products = productSheet.getDataRange().getValues().slice(1);
    const orderItems = data.items.map(item => {
      const product = products.find(r =>
        String(r[0]) === String(item.id) &&
        String(r[5]).toUpperCase() === 'YA'
      );

      if (!product) throw new Error('Produk tidak sah.');
      if (!['Panjang', 'Pendek'].includes(item.sleeve)) {
        throw new Error('Pilihan lengan tidak sah.');
      }
      if (!CONFIG.SIZES.includes(item.size)) {
        throw new Error('Saiz tidak sah.');
      }

      const qty = Number(item.qty);
      if (!Number.isInteger(qty) || qty < 1 || qty > 50) {
        throw new Error('Kuantiti tidak sah.');
      }

      const price = item.sleeve === 'Pendek'
  ? Number(product[3])
  : Number(product[4]);
      if (!Number.isFinite(price) || price < 0) {
        throw new Error('Harga produk tidak sah.');
      }

      return {
        name: String(product[1]),
        sleeve: item.sleeve,
        size: item.size,
        qty,
        price,
        total: qty * price
      };
    });

    const grandTotal = orderItems.reduce(
      (sum, item) => sum + item.total, 0
    );

    const orderNo = 'BS-' +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd') +
      '-' + Utilities.getUuid().substring(0, 6).toUpperCase();

    const date = new Date();

    const receiptUrl = createReceipt({
      orderNo,
      date,
      parent: String(data.parent).trim(),
      phone: String(data.phone).trim(),
      student: String(student[0]),
      className: String(student[1] || ''),
      houseName: String(student[2] || ''),
      items: orderItems,
      total: grandTotal
    });

    const sheet = ss.getSheetByName(CONFIG.ORDER_SHEET);

    const rows = orderItems.map(item => [
      date,
      orderNo,
      String(data.parent).trim(),
      String(data.phone).trim(),
      String(student[0]),
      String(student[1] || ''),
      item.name,
      item.sleeve,
      item.size,
      item.qty,
      item.price,
      item.total,
      receiptUrl,
      String(student[2] || '')
    ]);

    sheet.getRange(
      sheet.getLastRow() + 1, 1, rows.length, rows[0].length
    ).setValues(rows);

    return {
      success: true,
      orderNo,
      receiptUrl,
      total: grandTotal
    };

  } finally {
    lock.releaseLock();
  }
}

// Jana resit PDF
function createReceipt(order) {
  const folderId = PropertiesService.getScriptProperties()
    .getProperty('RECEIPT_FOLDER_ID');

  if (!folderId) throw new Error('Folder resit belum disediakan.');

  const folder = DriveApp.getFolderById(folderId);
  const doc = DocumentApp.create('Resit ' + order.orderNo);
  const body = doc.getBody();

  body.appendParagraph('RESIT TEMPAHAN BAJU SUKAN')
    .setHeading(DocumentApp.ParagraphHeading.HEADING1)
    .setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  body.appendParagraph('SEKOLAH: [NAMA SEKOLAH]')
    .setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  body.appendHorizontalRule();

  body.appendParagraph('No. Resit: ' + order.orderNo);
  body.appendParagraph(
    'Tarikh: ' + Utilities.formatDate(
      order.date,
      Session.getScriptTimeZone(),
      'dd/MM/yyyy HH:mm'
    )
  );

  body.appendParagraph('Nama Ibu Bapa: ' + order.parent);
  body.appendParagraph('No. Telefon: ' + order.phone);
  body.appendParagraph('Nama Murid: ' + order.student);
  body.appendParagraph('Kelas: ' + order.className);
  body.appendParagraph('Rumah Sukan: ' + (order.houseName || '-'));

  body.appendParagraph(' ');
  body.appendParagraph('BUTIRAN TEMPAHAN')
    .setHeading(DocumentApp.ParagraphHeading.HEADING2);

  const tableData = [
    ['Baju', 'Lengan', 'Saiz', 'Qty', 'Harga', 'Jumlah']
  ];

  order.items.forEach(item => {
    tableData.push([
      item.name,
      item.sleeve,
      item.size,
      String(item.qty),
      'RM ' + item.price.toFixed(2),
      'RM ' + item.total.toFixed(2)
    ]);
  });

  const table = body.appendTable(tableData);

  for (let c = 0; c < 6; c++) {
    table.getRow(0).getCell(c)
      .editAsText()
      .setBold(true);
  }

  body.appendParagraph(' ');
  body.appendParagraph(
    'JUMLAH KESELURUHAN: RM ' + order.total.toFixed(2)
  ).setBold(true);

  body.appendParagraph(' ');
  body.appendParagraph(
    'Terima kasih atas tempahan anda.'
  ).setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  doc.saveAndClose();

  const pdfBlob = DriveApp.getFileById(doc.getId())
    .getAs(MimeType.PDF)
    .setName('Resit-' + order.orderNo + '.pdf');

  const pdfFile = folder.createFile(pdfBlob);

  // Padam dokumen sementara, simpan PDF sahaja
  DriveApp.getFileById(doc.getId()).setTrashed(true);

  // Pautan PDF boleh dibuka oleh pemilik pautan
  pdfFile.setSharing(
    DriveApp.Access.ANYONE_WITH_LINK,
    DriveApp.Permission.VIEW
  );

  return pdfFile.getUrl();
}

/**
 * Tetapkan PIN admin dalam:
 * Apps Script > Project Settings > Script Properties
 *
 * Property: ADMIN_PIN
 * Value: PIN rahsia pilihan sekolah
 */

function getAdminData(pin) {
  const savedPin = PropertiesService
    .getScriptProperties()
    .getProperty('ADMIN_PIN');

  if (!savedPin || String(pin) !== savedPin) {
    throw new Error('PIN admin tidak sah.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.ORDER_SHEET);

  if (!sh || sh.getLastRow() < 2) {
    return {
      orders: [],
      totalOrders: 0,
      totalItems: 0,
      totalSales: 0,
      totalStudents: 0,
      sizes: {},
      products: {}
    };
  }

  const rows = sh.getDataRange().getValues().slice(1);

  const ordersMap = {};
  const sizes = {};
  const products = {};
  const students = new Set();

  let totalItems = 0;
  let totalSales = 0;

  rows.forEach(r => {
    const date = r[0];
    const no = String(r[1]);
    const student = String(r[4]);
    const product = String(r[6]);
    const size = String(r[8]);
    const qty = Number(r[9]) || 0;
    const amount = Number(r[11]) || 0;

    if (!no) return;

    if (!ordersMap[no]) {
      ordersMap[no] = {
        no: no,
        date: date,
        parent: String(r[2]),
        phone: String(r[3]),
        student: student,
        className: String(r[5]),
        total: 0,
        items: 0,
        pdf: String(r[12])
      };
    }

    ordersMap[no].total += amount;
    ordersMap[no].items += qty;

    totalItems += qty;
    totalSales += amount;

    sizes[size] = (sizes[size] || 0) + qty;
    products[product] = (products[product] || 0) + qty;

    students.add(student);
  });

  const orders = Object.values(ordersMap)
    .sort((a, b) => {
      return new Date(b.date) - new Date(a.date);
    })
    .map(o => ({
      ...o,
      date: Utilities.formatDate(
        new Date(o.date),
        Session.getScriptTimeZone(),
        'dd/MM/yyyy HH:mm'
      )
    }));

  return {
    orders,
    totalOrders: orders.length,
    totalItems,
    totalSales,
    totalStudents: students.size,
    sizes,
    products
  };
}
function authorizeReceiptServices() {
  const doc = DocumentApp.create('Ujian Kebenaran Resit');
  DriveApp.getFileById(doc.getId()).setTrashed(true);
}
