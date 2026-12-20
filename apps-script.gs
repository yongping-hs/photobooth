// 拍貼機 → Google 雲端硬碟 上傳程式（第 6 版：開始畫面樣式所有裝置共用；第 5 版：加上一次性票券；第 4 版：花絮影片統一放「全部花絮影片」）
// 每拍一組，會在雲端硬碟「拍貼機照片」資料夾裡開一個小資料夾，設成「知道連結的人都能查看」，
// QR Code 連到這個小資料夾，照片、動態 GIF、花絮影片上傳完就會陸續出現。

const KEY = 'xmas2026';            // ← 密碼，拍貼機網頁要用一樣的
const FOLDER_NAME = '拍貼機照片';   // ← 雲端硬碟裡的資料夾名稱
const TICKET_SHEET = '拍貼機票券';  // ← 票券清單（Google 試算表，放在「拍貼機照片」資料夾裡）

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    // 第 6 版：開始畫面要顯示哪些樣式（管理員設定，所有裝置共用；讀取不用密碼）
    if (data.action === 'cfg_get') {
      const v = PropertiesService.getScriptProperties().getProperty('show');
      return reply({ ok: true, show: v ? JSON.parse(v) : null });
    }
    if (data.action === 'cfg_set') {
      if (data.key !== KEY) return reply({ ok: false, error: '密碼不對' });
      const show = (data.show || []).map(String).filter(x => /^[a-z0-9]{1,20}$/.test(x)).slice(0, 20);
      PropertiesService.getScriptProperties().setProperty('show', JSON.stringify(show));
      return reply({ ok: true });
    }

    // 第 5 版：沒有密碼、但有票券碼的人，只能做票券允許的事
    if (data.key !== KEY) {
      if (data.ticket) return reply(ticketAction(data));
      return reply({ ok: false, error: '密碼不對' });
    }

    // 第 5 版：批次產生票券
    if (data.action === 'tickets_make') {
      const n = Math.max(1, Math.min(200, parseInt(data.n, 10) || 0));
      const sh = ticketSheet();
      const have = {};
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(r => have[r[0]] = 1);
      const A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', codes = [];
      while (codes.length < n) {
        let c = 'YP-';
        for (let i = 0; i < 5; i++) c += A[Math.floor(Math.random() * A.length)];
        if (!have[c]) { have[c] = 1; codes.push(c); }
      }
      const now = new Date();
      sh.getRange(sh.getLastRow() + 1, 1, n, 6).setValues(codes.map(c => [c, '未使用', now, '', '', '']));
      return reply({ ok: true, codes: codes, sheetUrl: sh.getParent().getUrl() });
    }

    // 第 3 版：先開資料夾（馬上回傳網址給 QR Code）
    if (data.action === 'mkdir') {
      const sub = getFolder().createFolder(data.folder || ('拍貼-' + Date.now()));
      sub.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return reply({ ok: true, id: sub.getId(), url: sub.getUrl() });
    }

    // 第 3 版：把一個檔案放進剛剛開的資料夾
    if (data.action === 'put') {
      // 第 4 版：花絮影片統一放進「全部花絮影片」大資料夾（不公開）
      if (data.shared) {
        const it = getFolder().getFoldersByName(String(data.shared));
        const big = it.hasNext() ? it.next() : getFolder().createFolder(String(data.shared));
        big.createFile(Utilities.newBlob(Utilities.base64Decode(data.data), data.mime, data.name));
        return reply({ ok: true });
      }
      const sub = DriveApp.getFolderById(data.folderId);
      if (!isInside(sub)) return reply({ ok: false, error: '資料夾不對' });
      sub.createFile(Utilities.newBlob(Utilities.base64Decode(data.data), data.mime, data.name));
      return reply({ ok: true });
    }

    // 第 2 版：照片＋GIF 一次放進同一個小資料夾
    if (data.files && data.files.length) {
      const sub = getFolder().createFolder(data.folder || ('拍貼-' + Date.now()));
      data.files.forEach(f => {
        sub.createFile(Utilities.newBlob(Utilities.base64Decode(f.data), f.mime, f.name));
      });
      sub.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return reply({ ok: true, id: sub.getId(), url: sub.getUrl() });
    }

    // 第 1 版：只有一張照片
    const blob = Utilities.newBlob(Utilities.base64Decode(data.image), 'image/jpeg', data.name || ('拍貼-' + Date.now() + '.jpg'));
    const file = getFolder().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return reply({ ok: true, id: file.getId(), url: 'https://drive.google.com/file/d/' + file.getId() + '/view' });
  } catch (err) {
    return reply({ ok: false, error: String(err) });
  }
}

// ---------- 第 5 版：票券 ----------
// 試算表欄位：代碼｜狀態（未使用／已使用／作廢）｜建立時間｜使用時間｜資料夾 ID｜資料夾網址
// 要作廢某張票券：在試算表把「狀態」改成「作廢」
function ticketSheet() {
  const it = getFolder().getFilesByName(TICKET_SHEET);
  let ss;
  if (it.hasNext()) ss = SpreadsheetApp.open(it.next());
  else {
    ss = SpreadsheetApp.create(TICKET_SHEET);
    DriveApp.getFileById(ss.getId()).moveTo(getFolder());
    ss.getSheets()[0].getRange(1, 1, 1, 6).setValues([['代碼', '狀態', '建立時間', '使用時間', '資料夾 ID', '資料夾網址']]).setFontWeight('bold');
    ss.getSheets()[0].setFrozenRows(1);
  }
  return ss.getSheets()[0];
}

function findTicket(sh, code) {
  if (sh.getLastRow() < 2) return null;
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  for (let i = 0; i < vals.length; i++) if (vals[i][0] === code) return { row: i + 2, v: vals[i] };
  return null;
}

function ticketAction(data) {
  const code = String(data.ticket).toUpperCase().trim();
  const sh = ticketSheet();
  let t = findTicket(sh, code);
  if (!t) return { ok: false, error: '票券碼不對' };
  const status = t.v[1];
  if (data.action === 'ticket_check') return { ok: true, status: status };
  if (status === '作廢') return { ok: false, error: '這張票券已經作廢' };

  // 拍完要上傳：開資料夾，票券同時作廢（只能開一次；上鎖避免同一張票同時用兩次）
  if (data.action === 'mkdir') {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      t = findTicket(sh, code);
      if (t.v[1] !== '未使用') return { ok: false, error: '這張票券已經用過了' };
      const sub = getFolder().createFolder(data.folder || ('拍貼-' + Date.now()));
      sub.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      sh.getRange(t.row, 2, 1, 5).setValues([['已使用', t.v[2], new Date(), sub.getId(), sub.getUrl()]]);
      return { ok: true, id: sub.getId(), url: sub.getUrl() };
    } finally {
      lock.releaseLock();
    }
  }

  // 只能把檔案放進這張票券開的資料夾（花絮影片放共用大資料夾）
  if (data.action === 'put' && status === '已使用') {
    let dest;
    if (data.shared) {
      const it = getFolder().getFoldersByName('全部花絮影片');
      dest = it.hasNext() ? it.next() : getFolder().createFolder('全部花絮影片');
    } else {
      if (data.folderId !== t.v[4]) return { ok: false, error: '資料夾不對' };
      dest = DriveApp.getFolderById(data.folderId);
    }
    dest.createFile(Utilities.newBlob(Utilities.base64Decode(data.data), data.mime, data.name));
    return { ok: true };
  }
  return { ok: false, error: '票券不支援這個動作' };
}

// 只允許放進「拍貼機照片」底下的資料夾
function isInside(folder) {
  const root = getFolder().getId();
  const parents = folder.getParents();
  while (parents.hasNext()) if (parents.next().getId() === root) return true;
  return false;
}

function getFolder() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 第一次可以先按「執行」這個函式，讓 Google 跳出授權畫面
function 授權測試() {
  getFolder();
  ticketSheet();
}
