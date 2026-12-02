/**
 * Rizqeen Fragrance - sistem order (Google Apps Script)
 *
 * Fungsi:
 *  - Terima order + resit dari order page (GitHub Pages)
 *  - Simpan order dalam tab "Order", resit dalam folder Google Drive
 *  - Hantar e-mel notifikasi dengan Order ID
 *  - Beri senarai combo live (tab "Combo") kepada order page
 *  - Menu "Rizqeen": eksport order yang dah sah ke fail import J&T
 *  - Bila no tracking diisi, link WhatsApp untuk hantar tracking dibuat sendiri
 *
 * Cara pasang: lihat SETUP.md dalam repo.
 */

const CONFIG = {
  // Kosongkan untuk hantar ke akaun Google yang deploy script ini.
  NOTIFY_EMAIL: '',
  ORDER_SHEET: 'Order',
  COMBO_SHEET: 'Combo',
  RECEIPT_FOLDER: 'Resit Order Rizqeen',
  JNT_FOLDER: 'Import J&T Rizqeen',
  // Berat default setiap parcel (kg) untuk fail J&T. Ubah dalam fail eksport jika perlu.
  DEFAULT_WEIGHT_KG: 0.5,
};

const ORDER_HEADERS = [
  'Order ID', 'Masa', 'Nama', 'Telefon', 'Alamat', 'Poskod', 'Bandar', 'Negeri', 'Zon',
  'Item', 'Kuantiti', 'Subtotal (RM)', 'Pos (RM)', 'Jumlah (RM)', 'Resit',
  'Status Bayaran', 'Status Pos', 'No Tracking', 'WhatsApp Tracking',
];
const COL = Object.fromEntries(ORDER_HEADERS.map((h, i) => [h, i + 1]));

const COMBO_HEADERS = ['Nama', 'Harga Semenanjung (RM)', 'Harga Sabah/Sarawak (RM)', 'Nota', 'Gambar', 'Aktif'];

/** Jalankan SEKALI selepas tampal kod: cipta tab, header, folder dan contoh combo. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.ORDER_SHEET) || ss.insertSheet(CONFIG.ORDER_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(ORDER_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ORDER_HEADERS.length).setFontWeight('bold').setBackground('#f3efe9');
    const statusBayar = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Semak', 'Sah', 'Tak sah'], true).build();
    sh.getRange(2, COL['Status Bayaran'], 1000).setDataValidation(statusBayar);
    const statusPos = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Dieksport J&T', 'Dah pos'], true).setAllowInvalid(true).build();
    sh.getRange(2, COL['Status Pos'], 1000).setDataValidation(statusPos);
    sh.getRange(2, COL['Telefon'], 1000).setNumberFormat('@');
    sh.getRange(2, COL['Poskod'], 1000).setNumberFormat('@');
    sh.getRange(2, COL['No Tracking'], 1000).setNumberFormat('@');
  }
  let cb = ss.getSheetByName(CONFIG.COMBO_SHEET) || ss.insertSheet(CONFIG.COMBO_SHEET);
  if (cb.getLastRow() === 0) {
    cb.appendRow(COMBO_HEADERS);
    cb.appendRow(['Combo Rebel + Night Out', 67, 71, 'Termasuk pos + free gift',
      '9pm_rebel_100ml_baru.jpg, 9pm_night_out_100ml.webp', 'YA']);
    cb.setFrozenRows(1);
    cb.getRange(1, 1, 1, COMBO_HEADERS.length).setFontWeight('bold').setBackground('#f3efe9');
    cb.getRange(2, 6, 200).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['YA', 'TIDAK'], true).build());
  }
  getFolder_(CONFIG.RECEIPT_FOLDER);
  getFolder_(CONFIG.JNT_FOLDER);
  const def = ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(def);
  SpreadsheetApp.getUi().alert('Setup siap. Seterusnya: Deploy > New deployment > Web app.');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Rizqeen')
    .addItem('Eksport order SAH ke fail J&T', 'exportJnt')
    .addItem('Buat semula link WhatsApp tracking', 'rebuildWaLinks')
    .addToUi();
}

/** Order page minta senarai combo aktif. */
function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'combo') {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.COMBO_SHEET);
    const rows = sh ? sh.getDataRange().getValues().slice(1) : [];
    const combo = rows
      .filter(r => r[0] && String(r[5]).trim().toUpperCase() === 'YA')
      .map(r => ({
        nama: String(r[0]),
        harga: Number(r[1]) || 0,
        harga_ss: Number(r[2]) || Number(r[1]) || 0,
        nota: String(r[3] || ''),
        gambar: String(r[4] || '').split(',').map(s => s.trim()).filter(String),
      }));
    return json_({ ok: true, combo });
  }
  return json_({ ok: true, msg: 'Rizqeen order API' });
}

/** Order page hantar order + resit. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const err = validate_(d);
    if (err) return json_({ ok: false, error: err });

    const now = new Date();
    const id = nextOrderId_(now);
    const receiptUrl = saveReceipt_(d.resit, id);
    const itemText = d.items.map(i => `${i.qty} x ${i.nama}`).join('\n');
    const qty = d.items.reduce((a, i) => a + Number(i.qty), 0);

    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.ORDER_SHEET);
    sh.appendRow([
      id, now, d.nama, phone_(d.telefon), d.alamat, String(d.poskod), d.bandar, d.negeri, d.zon,
      itemText, qty, Number(d.subtotal), Number(d.pos), Number(d.jumlah), receiptUrl,
      'Semak', '', '', '',
    ]);

    notify_(id, d, itemText, receiptUrl, sh.getParent().getUrl());
    return json_({ ok: true, id });
  } catch (x) {
    console.error(x);
    return json_({ ok: false, error: 'Ralat sistem. Sila WhatsApp kami.' });
  } finally {
    lock.releaseLock();
  }
}

/** Bila No Tracking diisi, buat link WhatsApp sedia untuk dihantar. */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== CONFIG.ORDER_SHEET || e.range.getRow() < 2) return;
  if (e.range.getColumn() !== COL['No Tracking']) return;
  setWaLink_(sh, e.range.getRow());
}

function rebuildWaLinks() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.ORDER_SHEET);
  for (let r = 2; r <= sh.getLastRow(); r++) setWaLink_(sh, r);
}

/** Eksport order yang Status Bayaran = Sah dan belum dieksport, ke fail Google Sheet untuk import J&T. */
function exportJnt() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.ORDER_SHEET);
  const data = sh.getDataRange().getValues();
  const rows = [];
  const marks = [];
  for (let r = 1; r < data.length; r++) {
    const v = data[r];
    if (v[COL['Status Bayaran'] - 1] === 'Sah' && !v[COL['Status Pos'] - 1]) {
      rows.push([
        v[COL['Nama'] - 1], "'" + v[COL['Telefon'] - 1], v[COL['Alamat'] - 1], "'" + v[COL['Poskod'] - 1],
        v[COL['Bandar'] - 1], v[COL['Negeri'] - 1], CONFIG.DEFAULT_WEIGHT_KG, 'Perfume',
        v[COL['Kuantiti'] - 1], v[COL['Subtotal (RM)'] - 1], v[COL['Order ID'] - 1],
      ]);
      marks.push(r + 1);
    }
  }
  if (!rows.length) return ui.alert('Tiada order "Sah" yang belum dieksport.');

  const name = 'J&T import ' + Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HHmm');
  const out = SpreadsheetApp.create(name);
  const os = out.getSheets()[0];
  os.appendRow(['Nama Penerima', 'Telefon', 'Alamat', 'Poskod', 'Bandar', 'Negeri',
    'Berat (kg)', 'Kandungan', 'Kuantiti', 'Nilai (RM)', 'Rujukan (Order ID)']);
  os.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  DriveApp.getFileById(out.getId()).moveTo(getFolder_(CONFIG.JNT_FOLDER));
  marks.forEach(r => sh.getRange(r, COL['Status Pos']).setValue('Dieksport J&T'));

  ui.alert(`${rows.length} order dieksport.\n\nFail: ${out.getUrl()}\n\n` +
    'Buka fail itu > File > Download > Microsoft Excel (.xlsx), kemudian upload di J&T VIP (Bulk Import).');
}

// ---------- helpers ----------

function validate_(d) {
  if (!d || !Array.isArray(d.items) || !d.items.length) return 'Tiada item.';
  for (const k of ['nama', 'telefon', 'alamat', 'poskod', 'bandar', 'negeri']) {
    if (!d[k] || !String(d[k]).trim()) return 'Butiran tak lengkap: ' + k;
  }
  if (!/^\d{5}$/.test(String(d.poskod))) return 'Poskod tak sah.';
  if (!d.resit || !d.resit.data) return 'Resit tiada.';
  return '';
}

function nextOrderId_(now) {
  const day = Utilities.formatDate(now, 'Asia/Kuala_Lumpur', 'yyMMdd');
  const props = PropertiesService.getScriptProperties();
  const key = 'seq_' + day;
  const n = Number(props.getProperty(key) || 0) + 1;
  props.setProperty(key, String(n));
  return `RZ${day}-${String(n).padStart(3, '0')}`;
}

function saveReceipt_(r, id) {
  const m = String(r.data).match(/^data:([^;]+);base64,(.+)$/);
  if (!m) throw new Error('Format resit tak sah');
  const mime = m[1];
  if (!/^image\/|^application\/pdf$/.test(mime)) throw new Error('Jenis resit tak dibenarkan');
  const ext = mime === 'application/pdf' ? '.pdf' : '.jpg';
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), mime, id + ext);
  return getFolder_(CONFIG.RECEIPT_FOLDER).createFile(blob).getUrl();
}

function notify_(id, d, itemText, receiptUrl, sheetUrl) {
  const to = CONFIG.NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
  const body = [
    `Order baru: ${id}`,
    `Jumlah: RM${Number(d.jumlah).toFixed(2)} (pos RM${Number(d.pos).toFixed(2)})`,
    '',
    itemText,
    '',
    `Nama: ${d.nama}`,
    `Telefon: ${d.telefon}`,
    `Alamat: ${d.alamat}, ${d.poskod} ${d.bandar}, ${d.negeri}`,
    '',
    `Resit: ${receiptUrl}`,
    `Sheet order: ${sheetUrl}`,
    '',
    'Semak bank OCBC. Kalau duit dah masuk, tukar Status Bayaran kepada "Sah".',
  ].join('\n');
  MailApp.sendEmail(to, `[Rizqeen] Order ${id} - RM${Number(d.jumlah).toFixed(2)}`, body);
}

function setWaLink_(sh, row) {
  const tracking = String(sh.getRange(row, COL['No Tracking']).getValue()).trim();
  const cell = sh.getRange(row, COL['WhatsApp Tracking']);
  if (!tracking) return cell.clearContent();
  const phone = String(sh.getRange(row, COL['Telefon']).getValue()).replace(/\D/g, '');
  const id = sh.getRange(row, COL['Order ID']).getValue();
  const name = sh.getRange(row, COL['Nama']).getValue();
  const msg = `Assalamualaikum ${name}, order ${id} dari Rizqeen Fragrance dah dihantar dengan J&T.\n` +
    `No tracking: ${tracking}\nSemak status di laman web J&T Express.\nTerima kasih!`;
  const url = 'https://wa.me/' + phone + '?text=' + encodeURIComponent(msg);
  cell.setFormula(`=HYPERLINK("${url}","Hantar tracking")`);
  sh.getRange(row, COL['Status Pos']).setValue('Dah pos');
}

function phone_(t) {
  let p = String(t).replace(/\D/g, '');
  if (p.startsWith('0')) p = '6' + p;
  if (!p.startsWith('6')) p = '60' + p;
  return p;
}

function getFolder_(name) {
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
