/**
 * =========================================================
 *  CASYS — Cash Advance SYStem — Backend (Google Apps Script)
 * =========================================================
 */

// Folder ID Google Drive untuk simpan struk (opsional, jika kosong disimpan di root Drive)
const DRIVE_ROOT_FOLDER_ID = '';

const SHEETS = {
  USERS: 'Users',
  CA: 'CA',
  EXPENSES: 'Expenses',
  SETTLEMENTS: 'Settlements'
};

const ALLOWED_FUNCTIONS = [
  'login', 'getDashboardData', 'getCAList', 'createCA', 'setCaStatus',
  'getExpenses', 'addExpense', 'getSettlements', 'createSettlement',
  'reviewSettlement', 'getUsers', 'createUser'
];

/**
 * JALANKAN FUNGSI INI 1 KALI UNTUK MEMBUAT STRUKTUR TABEL OTOMATIS
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const structure = {
    [SHEETS.USERS]: ['username', 'password', 'fullName', 'role', 'active'],
    [SHEETS.CA]: ['caId', 'type', 'parentCaId', 'siteId', 'siteName', 'projectId', 'noCA', 'teamName', 'pic', 'budgetMaterial', 'budgetJasa', 'budgetMobDemob', 'budgetTotal', 'status', 'createdBy', 'createdDate'],
    [SHEETS.EXPENSES]: ['expenseId', 'caId', 'category', 'description', 'amount', 'date', 'inputBy', 'createdDate'],
    [SHEETS.SETTLEMENTS]: ['settlementId', 'caId', 'siteId', 'projectId', 'amount', 'receiptLink', 'fileName', 'status', 'notes', 'submittedBy', 'submittedDate', 'reviewedBy', 'reviewedDate']
  };

  Object.keys(structure).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
    }
    if (sh.getLastRow() === 0) {
      sh.appendRow(structure[name]);
      sh.getRange(1, 1, 1, structure[name].length).setFontWeight('bold').setBackground('#E4E9F1');
    }
  });

  // Buat default user jika belum ada
  const uSheet = ss.getSheetByName(SHEETS.USERS);
  if (uSheet.getLastRow() <= 1) {
    uSheet.appendRow(['admin', 'admin123', 'System Administrator', 'admin', true]);
    uSheet.appendRow(['pm1', 'pm123', 'Budi Project Manager', 'pm', true]);
  }
  
  Logger.log('Setup Database Berhasil!');
}

/**
 * JALANKAN FUNGSI INI DARI EDITOR APPS SCRIPT UNTUK OTOMATIS MENGISI DATA DUMMY TEST
 */
function populateDummyData() {
  setupDatabase();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();

  // 1. Data Dummy Users
  const uSheet = ss.getSheetByName(SHEETS.USERS);
  if (uSheet.getLastRow() > 1) {
    uSheet.getRange(2, 1, uSheet.getLastRow() - 1, uSheet.getLastColumn()).clearContent();
  }
  const usersData = [
    ['admin', 'admin123', 'System Administrator', 'admin', true],
    ['pm1', 'pm123', 'Budi Santoso (PM 1)', 'pm', true],
    ['pm2', 'pm123', 'Dewi Lestari (PM 2)', 'pm', true]
  ];
  uSheet.getRange(2, 1, usersData.length, usersData[0].length).setValues(usersData);

  // 2. Data Dummy CA
  const caSheet = ss.getSheetByName(SHEETS.CA);
  if (caSheet.getLastRow() > 1) {
    caSheet.getRange(2, 1, caSheet.getLastRow() - 1, caSheet.getLastColumn()).clearContent();
  }
  const caData = [
    ['CA0001', 'Original', '', 'SDR009', 'Site Sudirman Tower', 'PROJ-TELCO-01', 'CA/001/VIII/2026', 'Team Alpha', 'pm1', 5000000, 7000000, 2000000, 14000000, 'Active', 'admin', now],
    ['CA0002', 'Additional', 'CA0001', 'SDR009', 'Site Sudirman Tower (Add)', 'PROJ-TELCO-01', 'CA/002/VIII/2026', 'Team Alpha', 'pm1', 2000000, 1000000, 500000, 3500000, 'Active', 'admin', now],
    ['CA0003', 'Original', '', 'UPD155', 'Site Kuningan Epicentrum', 'PROJ-TELCO-02', 'CA/003/VIII/2026', 'Team Beta', 'pm1', 8000000, 6000000, 2500000, 16500000, 'Active', 'admin', now],
    ['CA0004', 'Original', '', 'THM042', 'Site Thamrin Plaza', 'PROJ-TELCO-01', 'CA/004/VIII/2026', 'Team Gamma', 'pm2', 4500000, 5500000, 1500000, 11500000, 'Active', 'admin', now],
    ['CA0005', 'Original', '', 'BDG012', 'Site Bandung Central', 'PROJ-TELCO-03', 'CA/005/VIII/2026', 'Team Delta', 'pm2', 6000000, 4000000, 3000000, 13000000, 'Draft', 'admin', now]
  ];
  caSheet.getRange(2, 1, caData.length, caData[0].length).setValues(caData);

  // 3. Data Dummy Expenses
  const expSheet = ss.getSheetByName(SHEETS.EXPENSES);
  if (expSheet.getLastRow() > 1) {
    expSheet.getRange(2, 1, expSheet.getLastRow() - 1, expSheet.getLastColumn()).clearContent();
  }
  const expData = [
    ['EXP0001', 'CA0001', 'Material (Local)', 'Beli kabel UTP Belden 1 roll & RJ45', 1850000, '2026-08-10', 'pm1', now],
    ['EXP0002', 'CA0001', 'Services (Jasa)', 'Upah teknisi instalasi grounding 2 hari', 2500000, '2026-08-11', 'pm1', now],
    ['EXP0003', 'CA0001', 'Mob/Demob', 'Sewa mobil pick-up & bensin tim', 950000, '2026-08-12', 'pm1', now],
    ['EXP0004', 'CA0002', 'Material (Local)', 'Beli konektor feeder & pipa conduit', 1200000, '2026-08-14', 'pm1', now],
    ['EXP0005', 'CA0003', 'Material (Local)', 'Beli patch cord optic & OTB box', 3400000, '2026-08-12', 'pm1', now],
    ['EXP0006', 'CA0003', 'Services (Jasa)', 'Biaya terminasi & splicing kabel fiber', 2800000, '2026-08-13', 'pm1', now],
    ['EXP0007', 'CA0004', 'Mob/Demob', 'Tiket travel & akomodasi teknisi', 1100000, '2026-08-15', 'pm2', now]
  ];
  expSheet.getRange(2, 1, expData.length, expData[0].length).setValues(expData);

  // 4. Data Dummy Settlements
  const stlSheet = ss.getSheetByName(SHEETS.SETTLEMENTS);
  if (stlSheet.getLastRow() > 1) {
    stlSheet.getRange(2, 1, stlSheet.getLastRow() - 1, stlSheet.getLastColumn()).clearContent();
  }
  const stlData = [
    ['STL0001', 'CA0001', 'SDR009', 'PROJ-TELCO-01', 5300000, '', 'struk_kabel_dan_jasa.pdf', 'Approved', 'Settlement termin 1 site Sudirman', 'pm1', '2026-08-13', 'admin', '2026-08-14'],
    ['STL0002', 'CA0002', 'SDR009', 'PROJ-TELCO-01', 1200000, '', 'nota_material_tambahan.jpg', 'Pending Review', 'Settlement additional material', 'pm1', '2026-08-15', '', ''],
    ['STL0003', 'CA0003', 'UPD155', 'PROJ-TELCO-02', 6200000, '', 'struk_terminasi_fiber.pdf', 'Pending Review', 'Klaim struk terminasi dan OTB', 'pm1', '2026-08-16', '', '']
  ];
  stlSheet.getRange(2, 1, stlData.length, stlData[0].length).setValues(stlData);

  Logger.log('Data Dummy Berhasil Diisi ke Seluruh Sheet!');
}

// ---- HTTP HANDLERS ----
function doGet(e){
  return ContentService.createTextOutput('CASYS Backend Server Aktif.').setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e){
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse(e.postData.contents);
    const fn = body.fn;
    const args = body.args || [];
    
    if (!ALLOWED_FUNCTIONS.includes(fn) || typeof this[fn] !== 'function'){
      throw new Error('Akses fungsi ditolak: ' + fn);
    }
    
    const result = this[fn].apply(null, args);
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  } catch (err){
    return ContentService.createTextOutput(JSON.stringify({ __error: err.message || String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// ---- HELPERS ----
function ss_(){ return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name){
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Sheet ' + name + ' belum dibuat. Jalankan fungsi setupDatabase() terlebih dahulu.');
  return sh;
}
function readAll_(name){
  const sh = sheet_(name);
  const values = sh.getDataRange().getValues();
  if (values.length <= 1) return [];
  const headers = values.shift();
  return values
    .filter(row => row.some(cell => cell !== '' && cell !== null))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = row[i]);
      return obj;
    });
}
function appendRow_(name, obj){
  const sh = sheet_(name);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const row = headers.map(h => (obj[h] !== undefined ? obj[h] : ''));
  sh.appendRow(row);
}
function updateRowFields_(name, idCol, idVal, fields){
  const sh = sheet_(name);
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const col = headers.indexOf(idCol);
  let rowIdx = -1;
  for (let r = 1; r < data.length; r++){
    if (String(data[r][col]) === String(idVal)){
      rowIdx = r + 1;
      break;
    }
  }
  if (rowIdx === -1) throw new Error(idVal + ' tidak ditemukan di ' + name);
  Object.keys(fields).forEach(key => {
    const cIdx = headers.indexOf(key);
    if (cIdx !== -1) sh.getRange(rowIdx, cIdx + 1).setValue(fields[key]);
  });
}
function nextId_(prefix, name, idCol, padLen){
  const rows = readAll_(name);
  let max = 0;
  rows.forEach(r => {
    const m = String(r[idCol] || '').match(new RegExp('^' + prefix + '(\\d+)$'));
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return prefix + String(max + 1).padStart(padLen, '0');
}

// ---- LOGIKA UTAMA ----
function login(username, password){
  const users = readAll_(SHEETS.USERS);
  const found = users.find(u => String(u.username).toLowerCase() === String(username).toLowerCase());
  if (!found) return { ok:false, message:'Username tidak terdaftar.' };
  if (!found.active) return { ok:false, message:'Akun dinonaktifkan.' };
  if (String(found.password) !== String(password)) return { ok:false, message:'Password salah.' };
  return { ok:true, user:{ username:found.username, fullName:found.fullName, role:found.role } };
}

function getUsers(){
  return readAll_(SHEETS.USERS).map(u => ({ username:u.username, fullName:u.fullName, role:u.role, active:u.active }));
}

function createUser(payload){
  const users = readAll_(SHEETS.USERS);
  if (users.some(u => String(u.username).toLowerCase() === String(payload.username).toLowerCase())){
    return { ok:false, message:'Username sudah terpakai.' };
  }
  appendRow_(SHEETS.USERS, {
    username: payload.username,
    password: payload.password,
    fullName: payload.fullName,
    role: payload.role,
    active: true
  });
  return { ok:true };
}

function visibleCa_(username, role){
  const all = readAll_(SHEETS.CA);
  if (role === 'admin') return all;
  return all.filter(c => String(c.pic).toLowerCase() === String(username).toLowerCase());
}

function getCAList(username, role){
  return visibleCa_(username, role);
}

function createCA(payload, actingUser){
  const caId = nextId_('CA', SHEETS.CA, 'caId', 4);
  const total = (Number(payload.budgetMaterial)||0) + (Number(payload.budgetJasa)||0) + (Number(payload.budgetMobDemob)||0);
  appendRow_(SHEETS.CA, {
    caId: caId,
    type: payload.type,
    parentCaId: payload.parentCaId || '',
    siteId: payload.siteId,
    siteName: payload.siteName,
    projectId: payload.projectId,
    noCA: payload.noCA,
    teamName: payload.teamName,
    pic: payload.pic,
    budgetMaterial: Number(payload.budgetMaterial)||0,
    budgetJasa: Number(payload.budgetJasa)||0,
    budgetMobDemob: Number(payload.budgetMobDemob)||0,
    budgetTotal: total,
    status: payload.status || 'Draft',
    createdBy: actingUser,
    createdDate: new Date()
  });
  return { ok:true, caId:caId };
}

function setCaStatus(caId, status, actingUser){
  updateRowFields_(SHEETS.CA, 'caId', caId, { status: status });
  return { ok:true };
}

function getExpenses(caId){
  return readAll_(SHEETS.EXPENSES).filter(e => e.caId === caId);
}

function addExpense(payload, actingUser){
  const expenseId = nextId_('EXP', SHEETS.EXPENSES, 'expenseId', 4);
  appendRow_(SHEETS.EXPENSES, {
    expenseId: expenseId,
    caId: payload.caId,
    category: payload.category,
    description: payload.description,
    amount: Number(payload.amount)||0,
    date: payload.date,
    inputBy: actingUser,
    createdDate: new Date()
  });
  return { ok:true, expenseId:expenseId };
}

function getSettlements(username, role){
  const visibleIds = visibleCa_(username, role).map(c => c.caId);
  return readAll_(SHEETS.SETTLEMENTS).filter(s => visibleIds.indexOf(s.caId) !== -1);
}

function createSettlement(payload, actingUser){
  const ca = readAll_(SHEETS.CA).find(c => c.caId === payload.caId);
  if (!ca) return { ok:false, message:'CA tidak ditemukan.' };

  const existing = readAll_(SHEETS.SETTLEMENTS).filter(s => s.caId === payload.caId);
  const approvedTotal = existing.filter(s => s.status === 'Approved').reduce((a,b) => a + Number(b.amount||0), 0);
  const pendingTotal = existing.filter(s => s.status === 'Pending Review').reduce((a,b) => a + Number(b.amount||0), 0);
  const remaining = Number(ca.budgetTotal) - (approvedTotal + pendingTotal);
  const amount = Number(payload.amount) || 0;

  if (amount > remaining){
    return { ok:false, message: 'Nominal melebihi sisa budget (' + remaining + ').' };
  }

  const settlementId = nextId_('STL', SHEETS.SETTLEMENTS, 'settlementId', 4);
  let receiptLink = '';
  let fileName = '';
  if (payload.fileBase64){
    const uploaded = saveReceiptToDrive_(ca.caId, payload.fileBase64, payload.fileName, payload.mimeType, payload.notes, payload.date);
    receiptLink = uploaded.url;
    fileName = uploaded.name;
  }

  appendRow_(SHEETS.SETTLEMENTS, {
    settlementId: settlementId,
    caId: ca.caId,
    siteId: ca.siteId,
    projectId: ca.projectId,
    amount: amount,
    receiptLink: receiptLink,
    fileName: fileName,
    status: 'Pending Review',
    notes: payload.notes || '',
    submittedBy: actingUser,
    submittedDate: new Date(),
    reviewedBy: '',
    reviewedDate: ''
  });
  return { ok:true, settlementId:settlementId, receiptLink:receiptLink };
}

function reviewSettlement(settlementId, decision, actingUser){
  const s = readAll_(SHEETS.SETTLEMENTS).find(x => x.settlementId === settlementId);
  if (!s) return { ok:false, message:'Settlement tidak ditemukan.' };
  if (s.status !== 'Pending Review') return { ok:false, message:'Settlement sudah direview sebelumnya.' };

  updateRowFields_(SHEETS.SETTLEMENTS, 'settlementId', settlementId, {
    status: decision,
    reviewedBy: actingUser,
    reviewedDate: new Date()
  });
  return { ok:true };
}

function getDashboardData(username, role){
  const caList = visibleCa_(username, role);
  const ids = caList.map(c => c.caId);
  const allExpenses = readAll_(SHEETS.EXPENSES).filter(e => ids.indexOf(e.caId) !== -1);
  const settlements = readAll_(SHEETS.SETTLEMENTS).filter(s => ids.indexOf(s.caId) !== -1);

  const totalFunds = caList.reduce((s,c) => s + Number(c.budgetTotal||0), 0);
  const activeSites = new Set(caList.filter(c => c.status==='Active' || c.status==='Draft').map(c => c.siteId)).size;
  const pendingSettlements = settlements.filter(s => s.status === 'Pending Review').length;

  const breakdown = { 'Material (Local)':0, 'Services (Jasa)':0, 'Mob/Demob':0, 'Other':0 };
  allExpenses.forEach(e => {
    const key = breakdown.hasOwnProperty(e.category) ? e.category : 'Other';
    breakdown[key] += Number(e.amount||0);
  });

  const recentSettlements = settlements
    .sort((a,b) => new Date(b.submittedDate) - new Date(a.submittedDate))
    .slice(0,6)
    .map(s => ({ settlementId:s.settlementId, siteId:s.siteId, projectId:s.projectId, amount:s.amount, status:s.status }));

  return { totalFunds, activeSites, pendingSettlements, breakdown, caList, recentSettlements };
}

function saveReceiptToDrive_(caId, base64Data, originalName, mimeType, notes, date){
  let folder;
  if (DRIVE_ROOT_FOLDER_ID){
    const root = DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID);
    const existing = root.getFoldersByName(caId);
    folder = existing.hasNext() ? existing.next() : root.createFolder(caId);
  } else {
    folder = DriveApp.getRootFolder();
  }

  const commaIdx = base64Data.indexOf(',');
  const pureBase64 = commaIdx !== -1 ? base64Data.substring(commaIdx + 1) : base64Data;
  const bytes = Utilities.base64Decode(pureBase64);
  const type = mimeType || 'application/octet-stream';
  const ext = (originalName && originalName.indexOf('.') !== -1) ? originalName.split('.').pop() : (type.split('/')[1] || 'dat');

  const datePart = date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const slug = (notes || 'struk').toString().trim().toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/(^-|-$)/g, '').slice(0, 30) || 'struk';
  const fileName = `${datePart}_${caId}_${slug}.${ext}`;

  const blob = Utilities.newBlob(bytes, type, fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { url: file.getUrl(), name: fileName };
}
