const SCHOOL_SETTINGS_SHEET_NAME = "ตั้งค่าโรงเรียน";
const DEFAULT_SCHOOL_NAME = "โรงเรียนวัดหนองตะเฆ่";
const DEFAULT_SCHOOL_LOGO_URL = "https://i.postimg.cc/mDdv8xpQ/tra-rong-re-yn.png";
const DEFAULT_DIRECTOR_NAME = "นางสาวกันตนา จิตรบรรจง";
const SHARED_DRIVE_FOLDER_NAME = "Library System";
const LEGACY_SHARED_DRIVE_FOLDER_NAME = "WNTK Library System";

function onOpen() { 
  SpreadsheetApp.getUi()
    .createMenu('📚 Library System')
    .addItem('เปิดโปรแกรม', 'showModal')
    .addItem('🔄 ซิงค์ข้อมูลขึ้น Firebase', 'setupFirebaseSync')
    .addToUi(); 
}

function showModal() { 
  var html = HtmlService.createHtmlOutputFromFile('Page').setWidth(450).setHeight(800); 
  SpreadsheetApp.getUi().showModalDialog(html, 'Library System'); 
}

function doGet(e) { 
  return HtmlService.createHtmlOutputFromFile('Page')
    .setTitle("Library System")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); 
}

function getSchoolSettings(ssArg) {
  try {
    const ss = ssArg || SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SCHOOL_SETTINGS_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SCHOOL_SETTINGS_SHEET_NAME);
      sheet.appendRow(["ชื่อโรงเรียน", "ลิงก์ตราโรงเรียน", "ชื่อผู้อำนวยการ"]);
      sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#D8F3DC");
      sheet.appendRow([DEFAULT_SCHOOL_NAME, DEFAULT_SCHOOL_LOGO_URL, DEFAULT_DIRECTOR_NAME]);
      try {
        sheet.setColumnWidth(1, 280);
        sheet.setColumnWidth(2, 420);
        sheet.setColumnWidth(3, 260);
      } catch (e) {}
    } else {
      const lastRow = sheet.getLastRow();
      if (lastRow < 1 || !String(sheet.getRange(1, 1).getValue() || '').trim()) {
        sheet.getRange(1, 1, 1, 3).setValues([["ชื่อโรงเรียน", "ลิงก์ตราโรงเรียน", "ชื่อผู้อำนวยการ"]]);
        sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#D8F3DC");
      } else if (!String(sheet.getRange(1, 3).getValue() || '').trim()) {
        sheet.getRange(1, 3).setValue("ชื่อผู้อำนวยการ").setFontWeight("bold").setBackground("#D8F3DC");
        try { sheet.setColumnWidth(3, 260); } catch (e) {}
      }
      if (sheet.getLastRow() < 2) {
        sheet.appendRow([DEFAULT_SCHOOL_NAME, DEFAULT_SCHOOL_LOGO_URL, DEFAULT_DIRECTOR_NAME]);
      } else if (!String(sheet.getRange(2, 3).getValue() || '').trim()) {
        sheet.getRange(2, 3).setValue(DEFAULT_DIRECTOR_NAME);
      }
    }
    const row = sheet.getRange(2, 1, 1, 3).getValues()[0];
    const schoolName = String(row[0] || '').trim() || DEFAULT_SCHOOL_NAME;
    const schoolLogoUrl = String(row[1] || '').trim() || DEFAULT_SCHOOL_LOGO_URL;
    const directorName = String(row[2] || '').trim() || DEFAULT_DIRECTOR_NAME;
    return { schoolName: schoolName, schoolLogoUrl: schoolLogoUrl, directorName: directorName };
  } catch (e) {
    return { schoolName: DEFAULT_SCHOOL_NAME, schoolLogoUrl: DEFAULT_SCHOOL_LOGO_URL, directorName: DEFAULT_DIRECTOR_NAME };
  }
}

// กด Run ฟังก์ชันนี้ 1 ครั้งเพื่ออนุญาตสิทธิ์และสร้างโฟลเดอร์ "Library System" ใน Google Drive
function setupLibraryFolder() {
  const targetFolder = _resolveOrMigrateLibraryDriveFolder();
  Logger.log("✅ สร้าง/เชื่อมต่อโฟลเดอร์ Library System สำเร็จ: " + targetFolder.getUrl());
  return targetFolder.getUrl();
}

function setupWNTKFolder() {
  return setupLibraryFolder();
}

// ==========================================
// 🔥 ระบบเชื่อมต่อและซิงค์ Cloud Firestore (ช่วยแสดงผลไว + Real-time)
// ==========================================

const FIREBASE_PROJECT_ID = "library-system-de0f7";
const FIREBASE_WEB_API_KEY = "AIzaSyBhw-ma3N29pvJEv2wgUsPhUJ6z4_pdsoA";
const FIREBASE_SYNC_EMAIL = "library-sync@library-system-de0f7.firebaseapp.com";
const FIREBASE_SYNC_PASSWORD_DEFAULT = "2or6qhAQTnVxx5U4mY0qPxN5R4OaWmA6!A9z";

function _getFirebaseSyncCreds() {
  let email = FIREBASE_SYNC_EMAIL;
  let password = FIREBASE_SYNC_PASSWORD_DEFAULT;
  try {
    const props = PropertiesService.getScriptProperties();
    email = props.getProperty("FIREBASE_SYNC_EMAIL") || FIREBASE_SYNC_EMAIL;
    password = props.getProperty("FIREBASE_SYNC_PASSWORD") || FIREBASE_SYNC_PASSWORD_DEFAULT;
  } catch (e) {}
  return { email: email, password: password };
}

function _getFirebaseSyncIdToken(forceRefresh, throwOnError) {
  try {
    if (typeof UrlFetchApp === 'undefined') return "";
    const cache = CacheService.getScriptCache();
    if (!forceRefresh) {
      const cached = cache.get("FB_SYNC_ID_TOKEN");
      if (cached) return cached;
    }
    const creds = _getFirebaseSyncCreds();
    const res = UrlFetchApp.fetch(
      "https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=" + FIREBASE_WEB_API_KEY,
      {
        method: "post",
        contentType: "application/json",
        payload: JSON.stringify({
          email: creds.email,
          password: creds.password,
          returnSecureToken: true
        }),
        muteHttpExceptions: true
      }
    );
    if (res.getResponseCode() === 200) {
      const parsed = JSON.parse(res.getContentText() || "{}");
      if (parsed.idToken) {
        try { cache.put("FB_SYNC_ID_TOKEN", parsed.idToken, 2700); } catch (e) {}
        return parsed.idToken;
      }
    } else {
      console.warn("Firebase auth warning:", res.getResponseCode(), res.getContentText());
      if (throwOnError) throw new Error("Firebase Auth HTTP " + res.getResponseCode() + ": " + res.getContentText());
    }
  } catch (e) {
    console.warn("_getFirebaseSyncIdToken warning:", e);
    if (throwOnError) throw e;
  }
  return "";
}

function _buildFirestoreBatchRequests(docMap, token, nowMs) {
  const reqs = [];
  const baseUrl = "https://firestore.googleapis.com/v1/projects/" + FIREBASE_PROJECT_ID + "/databases/(default)/documents/library_cache/";
  for (let docId in docMap) {
    if (!Object.prototype.hasOwnProperty.call(docMap, docId)) continue;
    const val = docMap[docId];
    if (val === undefined || val === null) continue;
    const jsonStr = JSON.stringify(val);
    if (!jsonStr || jsonStr.length > 1030000) continue;
    reqs.push({
      url: baseUrl + encodeURIComponent(docId),
      method: "patch",
      contentType: "application/json",
      headers: { Authorization: "Bearer " + token },
      payload: JSON.stringify({
        fields: {
          json: { stringValue: jsonStr },
          updatedAt: { integerValue: String(nowMs) },
          version: { integerValue: "1" }
        }
      }),
      muteHttpExceptions: true
    });
  }
  return reqs;
}

function _fsWriteBatch(docMap, throwOnError) {
  try {
    if (typeof UrlFetchApp === 'undefined' || !docMap) return false;
    let token = _getFirebaseSyncIdToken(false, throwOnError);
    if (!token) return false;
    const nowMs = Date.now();
    let reqs = _buildFirestoreBatchRequests(docMap, token, nowMs);
    if (reqs.length === 0) return true;
    let responses = UrlFetchApp.fetchAll(reqs);
    const needRetry = responses.some(r => {
      const code = r.getResponseCode();
      return code === 401 || code === 403;
    });
    if (needRetry) {
      token = _getFirebaseSyncIdToken(true, throwOnError);
      if (token) {
        reqs = _buildFirestoreBatchRequests(docMap, token, Date.now());
        responses = UrlFetchApp.fetchAll(reqs);
      }
    }
    const bad = responses.find(r => r.getResponseCode() < 200 || r.getResponseCode() >= 300);
    if (bad) {
      console.warn("_fsWriteBatch HTTP warning:", bad.getResponseCode(), bad.getContentText());
      if (throwOnError) throw new Error("Firestore HTTP " + bad.getResponseCode() + ": " + bad.getContentText());
      return false;
    }
    return true;
  } catch (e) {
    console.warn("_fsWriteBatch warning:", e);
    if (throwOnError) throw e;
    return false;
  }
}

function _fsBuildFullDataDocMap(fullData) {
  if (!fullData) return {};
  return {
    full_data_students: fullData.students || {},
    full_data_books: fullData.books || {},
    full_data_meta: {
      rewards: fullData.rewards || [],
      redeemedThisMonthByStudent: fullData.redeemedThisMonthByStudent || {},
      schoolSettings: fullData.schoolSettings || getSchoolSettings()
    },
    school_settings: fullData.schoolSettings || getSchoolSettings()
  };
}

function _fsBuildSinglePassMap(ssArg, includeBookLabels) {
  const ss = ssArg || SpreadsheetApp.getActiveSpreadsheet();
  const sSheet = ss.getSheetByName("Students");
  const bSheet = ss.getSheetByName("Books");
  const lSheet = ss.getSheetByName("Logs");
  const rSheet = ss.getSheetByName("Rewards");

  const sData = sSheet ? sSheet.getDataRange().getValues() : [];
  if (bSheet) ensureBookCategoryColumn(bSheet);
  const bData = bSheet ? bSheet.getDataRange().getValues() : [];
  const lData = (lSheet && lSheet.getLastRow() >= 2) ? lSheet.getDataRange().getValues() : [];
  if (rSheet) ensureRewardEmojiColumn(rSheet);
  const rData = rSheet ? rSheet.getDataRange().getValues() : [];
  const schoolSettings = getSchoolSettings(ss);

  const students = {};
  const studentGradeMap = {};
  for (let i = 1; i < sData.length; i++) {
    const sid = String(sData[i][0] || '').trim();
    if (!sid) continue;
    const sName = String(sData[i][1] || '').trim();
    const sGrade = String(sData[i][2] || '').trim();
    students[sid] = { name: sName, grade: sGrade, score: _parseSheetScore(sData[i][3]) };
    if (sName) studentGradeMap[sName] = sGrade || '-';
  }

  const bookMap = {};
  const bookNameMap = {};
  const bookLabels = [];
  for (let i = 1; i < bData.length; i++) {
    const bid = String(bData[i][0] || '').trim();
    if (!bid) continue;
    const bName = String(bData[i][1] || '').trim();
    const bAuthor = String(bData[i][2] || '').trim() || '-';
    const bStatus = String(bData[i][3] || '').trim();
    const bBorrowersStr = String(bData[i][4] || '').trim();
    const bQty = Math.max(1, Number(bData[i][5]) || 1);
    const bCat = String(bData[i][6] || '').trim() || 'ทั่วไป';
    bookNameMap[bid] = bName;
    bookMap[bid] = {
      name: bName, author: bAuthor, category: bCat,
      status: bStatus, borrowersStr: bBorrowersStr, totalQty: bQty
    };
    if (includeBookLabels && bName) {
      bookLabels.push({ id: bid, name: bName, category: bCat, author: bAuthor, totalQty: bQty });
    }
  }

  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const curMonth = now.getMonth();
  const curYear = now.getFullYear();
  const targetYearBE = curYear + 543;

  const activeBorrows = {};
  const latestBorrowerMap = {};
  const latestBorrowDateMap = {};
  const sortedLogs = [];
  const redeemedThisMonthByStudent = {};
  const usageRows = [];
  const readerCounts = {};
  let gBorrows = 0, gReturns = 0;
  let dBorrows = 0, dReturns = 0, dStu = {}, dBook = {};
  let mBorrows = 0, mReturns = 0, mStu = {}, mBook = {};

  for (let j = 1; j < lData.length; j++) {
    const row = lData[j];
    const rawDate = row[0];
    const d = new Date(rawDate);
    const validDate = !isNaN(d.getTime());
    const action = String(row[1] || '').trim();
    const sId = String(row[2] || '').trim();
    const sName = String(row[3] || '').trim();
    const bid = String(row[4] || '').trim();
    const staff = String(row[7] || '').trim();

    if (bid) {
      sortedLogs.push({ idx: j, ts: validDate ? d.getTime() : 0, action: action, sId: sId, sName: sName, bid: bid, rawDate: rawDate });
    }

    if (validDate) {
      if (action === "แลกของรางวัล" && d.getMonth() === curMonth && d.getFullYear() === curYear && sId && bid) {
        if (!redeemedThisMonthByStudent[sId]) redeemedThisMonthByStudent[sId] = [];
        if (redeemedThisMonthByStudent[sId].indexOf(bid) === -1) redeemedThisMonthByStudent[sId].push(bid);
      }
      const isReturn = (action === 'คืน' || action === 'คืน(ระบบตัด)' || action.indexOf('คืน') === 0);
      if (d.getFullYear() === curYear) {
        if (action === 'ยืม') {
          gBorrows++;
          if (sName) {
            const key = sId || sName;
            const stInfo = sId ? students[sId] : null;
            const grade = (stInfo && stInfo.grade) ? stInfo.grade : (studentGradeMap[sName] || '-');
            if (!readerCounts[key]) readerCounts[key] = { name: sName, grade: grade, count: 0 };
            readerCounts[key].count++;
          }
        } else if (isReturn) {
          gReturns++;
        }
        if (action === 'ยืม' || isReturn) {
          const dateBE = Utilities.formatDate(d, "GMT+7", "dd/MM/") + (d.getFullYear() + 543);
          const timeStr = Utilities.formatDate(d, "GMT+7", "HH:mm");
          usageRows.push({ ts: d.getTime(), date: dateBE, time: timeStr, action: action, studentName: sName || 'สมาชิกทั่วไป', bookName: bookNameMap[bid] || bid || '-' });
        }
      }
      if (d.getMonth() === curMonth && d.getFullYear() === curYear) {
        if (action === 'ยืม') {
          mBorrows++;
          if (sName) mStu[sName] = (mStu[sName] || 0) + 1;
          if (bid) mBook[bid] = (mBook[bid] || 0) + 1;
        } else if (isReturn) {
          mReturns++;
        }
        if (d.getDate() === today.getDate()) {
          if (action === 'ยืม') {
            dBorrows++;
            if (sName) dStu[sName] = (dStu[sName] || 0) + 1;
            if (bid) dBook[bid] = (dBook[bid] || 0) + 1;
          } else if (isReturn) {
            dReturns++;
          }
        }
      }
    }
  }

  sortedLogs.sort((a, b) => (a.ts - b.ts) || (a.idx - b.idx));
  for (let j = 0; j < sortedLogs.length; j++) {
    const r = sortedLogs[j];
    const bid = r.bid;
    if (!activeBorrows[bid]) activeBorrows[bid] = [];
    if (r.sName) latestBorrowerMap[bid] = r.sName;
    if (r.rawDate) latestBorrowDateMap[bid] = new Date(r.rawDate);
    if (r.action === "ยืม") {
      activeBorrows[bid].push({ studentId: r.sId, studentName: r.sName, date: new Date(r.rawDate) });
    } else if (r.action === "คืน" || r.action === "คืน(ระบบตัด)" || r.action.indexOf("คืน") === 0) {
      let idx = activeBorrows[bid].findIndex(b => (r.sId && b.studentId === r.sId) || (r.sName && b.studentName === r.sName));
      if (idx !== -1) activeBorrows[bid].splice(idx, 1);
      else if (activeBorrows[bid].length > 0) activeBorrows[bid].shift();
    }
  }

  const books = {};
  const borrowedList = [];
  for (let bid in bookMap) {
    const bm = bookMap[bid];
    const sheetBorrowers = bm.borrowersStr ? bm.borrowersStr.split(",").map(s => s.trim()).filter(Boolean) : [];
    const activeList = activeBorrows[bid] || [];
    const isCurrentlyBorrowed = (bm.status === "ถูกยืม") || (activeList.length > 0) || (sheetBorrowers.length >= bm.totalQty);
    let latestBorrower = "", borrowDays = 0, borrowDaysText = "";

    if (activeList.length > 0) {
      const lastActive = activeList[activeList.length - 1];
      latestBorrower = lastActive.studentName || sheetBorrowers[sheetBorrowers.length - 1] || "";
      if (lastActive.date && !isNaN(lastActive.date.getTime())) {
        const bDate = new Date(lastActive.date); bDate.setHours(0, 0, 0, 0);
        borrowDays = Math.max(0, Math.round((today.getTime() - bDate.getTime()) / 86400000));
        borrowDaysText = borrowDays === 0 ? "ยืมวันนี้" : `ยืมไปแล้ว ${borrowDays} วัน`;
      }
      for (let k = 0; k < activeList.length; k++) {
        const ab = activeList[k];
        let diffDays = 0, borrowDateThai = "-";
        if (ab.date && !isNaN(ab.date.getTime())) {
          const bDate = new Date(ab.date); bDate.setHours(0, 0, 0, 0);
          diffDays = Math.max(0, Math.round((today.getTime() - bDate.getTime()) / 86400000));
          borrowDateThai = Utilities.formatDate(ab.date, "GMT+7", "dd/MM/") + (ab.date.getFullYear() + 543);
        }
        borrowedList.push({
          bookId: bid, bookName: bm.name || bid, studentId: ab.studentId || "-",
          borrowerName: ab.studentName || "ไม่ระบุชื่อ", days: diffDays,
          borrowDaysText: diffDays === 0 ? "ยืมวันนี้" : `ยืมไปแล้ว ${diffDays} วัน`, borrowDateThai: borrowDateThai
        });
      }
    } else if (sheetBorrowers.length > 0) {
      latestBorrower = sheetBorrowers[sheetBorrowers.length - 1];
    } else if (latestBorrowerMap[bid]) {
      latestBorrower = latestBorrowerMap[bid];
    }

    if (activeList.length === 0 && (bm.status === "ถูกยืม" || bm.borrowersStr !== "")) {
      const fbList = sheetBorrowers.length ? sheetBorrowers : ["ไม่ระบุชื่อ"];
      fbList.forEach(bn => {
        borrowedList.push({
          bookId: bid, bookName: bm.name || bid, studentId: "-",
          borrowerName: bn, days: 0, borrowDaysText: "กำลังถูกยืม", borrowDateThai: "-"
        });
      });
    }

    let available = 0, statusText = "";
    if (isCurrentlyBorrowed) {
      const effectiveCount = Math.max(sheetBorrowers.length, activeList.length, 1);
      available = Math.max(0, bm.totalQty - effectiveCount);
      statusText = available > 0 ? `ว่าง จำนวน ${available} เล่ม` : `ถูกยืม (ว่าง 0 เล่ม)`;
    } else {
      available = bm.totalQty;
      statusText = `ว่าง จำนวน ${available} เล่ม`;
      latestBorrower = "";
    }

    let currentBorrowers = [];
    if (activeList.length > 0) {
      currentBorrowers = activeList.map(b => b.studentName || b.studentId).filter(Boolean);
      for (let s of sheetBorrowers) {
        if (!currentBorrowers.includes(s) && currentBorrowers.length < bm.totalQty) currentBorrowers.push(s);
      }
    } else if (sheetBorrowers.length > 0) {
      currentBorrowers = sheetBorrowers.slice();
    }

    const copies = [];
    if (bm.totalQty > 1) {
      for (let k = 1; k <= bm.totalQty; k++) {
        if (k <= currentBorrowers.length) {
          copies.push({ copyNum: k, borrower: currentBorrowers[k - 1], isAvailable: false, text: `เล่มที่ ${k}: อยู่ที่ ${currentBorrowers[k - 1]}` });
        } else {
          copies.push({ copyNum: k, borrower: "", isAvailable: true, text: `เล่มที่ ${k}: ว่าง` });
        }
      }
    }

    books[bid] = {
      name: bm.name, category: bm.category, author: bm.author, status: statusText,
      available: available, totalQty: bm.totalQty, copies: copies,
      borrowerName: latestBorrower, borrowDays: borrowDays, borrowDaysText: borrowDaysText
    };
  }
  borrowedList.sort((a, b) => b.days - a.days);

  const rewards = [];
  for (let j = 1; j < rData.length; j++) {
    const rId = String(rData[j][0] || '').trim();
    const rName = String(rData[j][1] || '').trim();
    const rCost = Number(rData[j][2]) || 0;
    const rEmoji = String(rData[j][3] || '').trim() || _getDefaultRewardEmoji(rName);
    if (rId && rName) rewards.push({ id: rId, name: rName, cost: rCost, emoji: rEmoji });
  }

  const recentLogs = [];
  const startIdx = Math.max(1, lData.length - 25);
  for (let i = lData.length - 1; i >= startIdx; i--) {
    const row = lData[i];
    const d = new Date(row[0]);
    const dateStr = !isNaN(d.getTime()) ? (Utilities.formatDate(d, "GMT+7", "dd/MM/") + (d.getFullYear() + 543)) : "";
    const timeStr = !isNaN(d.getTime()) ? (d.getHours().toString().padStart(2, '0') + ":" + d.getMinutes().toString().padStart(2, '0')) : "";
    let dueDateStr = "";
    if (row[5]) {
      const dd = new Date(row[5]);
      dueDateStr = !isNaN(dd.getTime()) ? (Utilities.formatDate(dd, "GMT+7", "dd/MM/") + (dd.getFullYear() + 543)) : String(row[5]).trim();
    }
    const bid = String(row[4] || '').trim();
    recentLogs.push({
      rowIndex: i + 1, date: dateStr, time: timeStr, action: String(row[1] || '').trim(),
      studentId: String(row[2] || '').trim(), studentName: String(row[3] || '').trim(),
      bookId: bid, bookName: bookNameMap[bid] || bid, dueDate: dueDateStr,
      note: String(row[6] || '').trim(), staffName: String(row[7] || '').trim()
    });
  }

  usageRows.sort((a, b) => b.ts - a.ts);
  const topReaders = Object.keys(readerCounts).map(k => readerCounts[k]).sort((a, b) => b.count - a.count).slice(0, 20)
    .map((item, idx) => ({ rank: idx + 1, name: item.name, grade: item.grade, count: item.count }));

  const map = {
    full_data_students: students,
    full_data_books: books,
    full_data_meta: { rewards: rewards, redeemedThisMonthByStudent: redeemedThisMonthByStudent, schoolSettings: schoolSettings },
    school_settings: schoolSettings,
    borrowed_books: borrowedList,
    recent_logs: recentLogs,
    guest_summary: {
      status: "success", yearBE: targetYearBE, borrows: gBorrows, returns: gReturns,
      usageLogs: usageRows.slice(0, 150).map(r => ({ date: r.date, time: r.time, action: r.action, studentName: r.studentName, bookName: r.bookName })),
      topReaders: topReaders, schoolSettings: schoolSettings
    },
    stats_day: {
      borrows: dBorrows, returns: dReturns,
      topStudents: Object.keys(dStu).map(k => ({ name: k, count: dStu[k] })).sort((a, b) => b.count - a.count).slice(0, 3),
      topBooks: Object.keys(dBook).map(k => ({ name: bookNameMap[k] || k, count: dBook[k] })).sort((a, b) => b.count - a.count).slice(0, 3)
    },
    stats_month: {
      borrows: mBorrows, returns: mReturns,
      topStudents: Object.keys(mStu).map(k => ({ name: k, count: mStu[k] })).sort((a, b) => b.count - a.count).slice(0, 3),
      topBooks: Object.keys(mBook).map(k => ({ name: bookNameMap[k] || k, count: mBook[k] })).sort((a, b) => b.count - a.count).slice(0, 3)
    }
  };
  if (includeBookLabels) map.book_labels = bookLabels;
  return map;
}

function _fsSyncAfterTransaction(preFullData, preBorrowed) {
  try {
    const map = _fsBuildSinglePassMap(SpreadsheetApp.getActiveSpreadsheet(), false);
    return _fsWriteBatch(map);
  } catch (e) {
    console.warn("_fsSyncAfterTransaction warning:", e);
    return false;
  }
}

function _fsSyncAfterBookChange() {
  try {
    const map = _fsBuildSinglePassMap(SpreadsheetApp.getActiveSpreadsheet(), true);
    return _fsWriteBatch(map);
  } catch (e) {
    console.warn("_fsSyncAfterBookChange warning:", e);
    return false;
  }
}

function setupFirebaseSync() {
  // 1. บังคับตรวจสอบและเรียกขอสิทธิ์ UrlFetchApp + Trigger นอก try/catch
  try {
    const authInfo = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL);
    if (authInfo && authInfo.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.REQUIRED) {
      Logger.log("🔐 หากหน้าจอขอสิทธิ์ไม่เด้งอัตโนมัติ ให้กด F5 รีเฟรชหน้าเว็บ Apps Script แล้วกด Run ใหม่อีกครั้ง หรือเปิดลิงก์: " + authInfo.getAuthorizationUrl());
    }
  } catch (authCheckErr) {}

  // ทดสอบสิทธิ์ UrlFetchApp และ ProjectTriggers โดยตรง (หากยังไม่อนุญาต จะเด้ง Dialog ขออนุญาตทันที)
  _getFirebaseSyncIdToken(true, true);
  const existingTriggers = ScriptApp.getProjectTriggers();

  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty("FIREBASE_SYNC_EMAIL", FIREBASE_SYNC_EMAIL);
    props.setProperty("FIREBASE_SYNC_PASSWORD", FIREBASE_SYNC_PASSWORD_DEFAULT);
  } catch (e) {}

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fullData = getFullLibraryData(true);
  const map = _fsBuildFullDataDocMap(fullData);
  map.guest_summary = getGuestLibrarySummary(null, true);
  map.borrowed_books = getCurrentlyBorrowedBooks(true);
  map.recent_logs = getRecentLogs(true);
  map.book_labels = getAllBooksForLabels(true);
  map.student_cards = getAllStudentsForCards(true);
  map.stats_day = getAdvancedStats('day', true);
  map.stats_month = getAdvancedStats('month', true);
  map.stats_year = getAdvancedStats('year', true);
  map.stats_all = getAdvancedStats('all', true);
  const mediaRes = getLearningMediaList(true);
  if (mediaRes && mediaRes.status === "success") map.learning_media = mediaRes;
  const arcRes = getActivityReportArchive(true);
  if (arcRes && arcRes.status === "success") map.activity_archive = arcRes;

  const ok = _fsWriteBatch(map, true);

  const hasEditTrigger = existingTriggers.some(t => t.getHandlerFunction() === "onLibrarySpreadsheetEdit");
  if (!hasEditTrigger && ss) {
    ScriptApp.newTrigger("onLibrarySpreadsheetEdit").forSpreadsheet(ss).onEdit().create();
  }

  const msg = ok ? "✅ เชื่อมต่อและซิงค์ข้อมูลขึ้น Firebase เรียบร้อยแล้ว (" + Object.keys(map).length + " ชุดข้อมูล)" : "⚠️ ซิงค์ข้อมูลยังไม่ครบ";
  Logger.log(msg);
  return msg;
}

function onLibrarySpreadsheetEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    const sName = sheet ? sheet.getName() : "";
    if (!sName || sName === "Staff" || sName === "Backups") return;

    const map = {};
    if (sName === SCHOOL_SETTINGS_SHEET_NAME) {
      const settings = getSchoolSettings();
      map.school_settings = settings;
      map.guest_summary = getGuestLibrarySummary(null, true);
      Object.assign(map, _fsBuildFullDataDocMap(getFullLibraryData(true)));
    } else if (sName === "Books") {
      Object.assign(map, _fsBuildFullDataDocMap(getFullLibraryData(true)));
      map.book_labels = getAllBooksForLabels(true);
      map.borrowed_books = getCurrentlyBorrowedBooks(true);
    } else if (sName === "Students") {
      Object.assign(map, _fsBuildFullDataDocMap(getFullLibraryData(true)));
      map.student_cards = getAllStudentsForCards(true);
      map.guest_summary = getGuestLibrarySummary(null, true);
    } else if (sName === "Rewards") {
      Object.assign(map, _fsBuildFullDataDocMap(getFullLibraryData(true)));
    } else if (sName === "Logs") {
      Object.assign(map, _fsBuildFullDataDocMap(getFullLibraryData(true)));
      map.guest_summary = getGuestLibrarySummary(null, true);
      map.recent_logs = getRecentLogs(true);
      map.borrowed_books = getCurrentlyBorrowedBooks(true);
      map.stats_day = getAdvancedStats('day', true);
      map.stats_month = getAdvancedStats('month', true);
    } else if (sName === "ActivityReports") {
      const arcRes = getActivityReportArchive(true);
      if (arcRes && arcRes.status === "success") map.activity_archive = arcRes;
    } else if (sName === "LearningMedia") {
      const mediaRes = getLearningMediaList(true);
      if (mediaRes && mediaRes.status === "success") map.learning_media = mediaRes;
    } else if (sName === CERT_NUMBER_SHEET_NAME) {
      const certRes = getLatestCertificateNumber(true);
      if (certRes && certRes.status === "success") map.cert_number_state = certRes;
    }
    if (Object.keys(map).length > 0) _fsWriteBatch(map);
  } catch (err) {
    console.warn("onLibrarySpreadsheetEdit warning:", err);
  }
}

// --- 1. Login System & Role Management ---
// ตรวจสอบและเพิ่มคอลัมน์ Role ใน Sheet 'Staff' หลังคอลัมน์ Name (คอลัมน์ D)
function ensureStaffSheetRoleColumn(sheet) {
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  
  if (lastCol < 4) {
    sheet.getRange(1, 4).setValue("Role");
    sheet.getRange(1, 4).setFontWeight("bold").setBackground("#D8F3DC");
  }
  
  if (lastRow > 1) {
    const roles = sheet.getRange(2, 4, lastRow - 1, 1).getValues();
    let updated = false;
    for (let r = 0; r < roles.length; r++) {
      if (!roles[r][0] || String(roles[r][0]).trim() === "") {
        roles[r][0] = "admin"; // กำหนดให้ทุกคนมีบทบาทเริ่มต้นเป็น admin ตามคำสั่งของผู้ใช้
        updated = true;
      }
    }
    if (updated) {
      sheet.getRange(2, 4, lastRow - 1, 1).setValues(roles);
    }
  }
}

function loginStaff(pin, skipLibraryData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Staff");
  if (!sheet) return { status: "error", msg: "ไม่พบ Sheet 'Staff'" };
  
  ensureStaffSheetRoleColumn(sheet);
  
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).trim() === String(pin).trim()) {
      checkAndAutoBackupOnLogin();
      const rawRole = String(data[i][3] || 'admin').trim().toLowerCase();
      const isStaff = (rawRole === 'staff' || rawRole === 'youth' || rawRole === 'ยุวบรรณารักษ์');
      const role = isStaff ? 'staff' : 'admin';
      return { 
        status: "success", 
        name: data[i][2],
        role: role,
        libraryData: skipLibraryData ? null : getFullLibraryData() // โหลดข้อมูลทั้งหมดลงเครื่องทันทีที่ล็อกอิน (ข้ามได้หากอ่านจาก Firebase แล้ว)
      };
    }
  }
  return { status: "fail" };
}

// ฟังก์ชันเพิ่มยุวบรรณารักษ์ (สำหรับครูบรรณารักษ์ / Admin)
function addYouthStaff(pin, name) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("Staff");
    if (!sheet) {
      sheet = ss.insertSheet("Staff");
      sheet.appendRow(["ID", "PIN", "Name", "Role"]);
      sheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#D8F3DC");
    }
    
    ensureStaffSheetRoleColumn(sheet);
    
    pin = String(pin || '').trim();
    name = String(name || '').trim();
    
    if (!pin) return { status: "error", msg: "กรุณาระบุรหัสใช้งาน (PIN)" };
    if (!name) return { status: "error", msg: "กรุณาระบุชื่อยุวบรรณารักษ์" };
    
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]).trim() === pin) {
        return { status: "error", msg: `รหัสใช้งาน (PIN) นี้มีผู้ใช้งานแล้ว (${data[i][2]})` };
      }
    }
    
    const nextNum = Math.max(1, data.length);
    const nextId = "ST-" + String(nextNum).padStart(3, '0');
    
    sheet.appendRow([nextId, pin, name, "staff"]);
    return { status: "success", msg: `เพิ่มยุวบรรณารักษ์ "${name}" สำเร็จ!` };
  } catch(e) {
    return { status: "error", msg: "เกิดข้อผิดพลาด: " + e.toString() };
  }
}

// --- 2. History & Print Data ---
function getRecentLogs(skipFsSync) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("Logs");
  const bSheet = ss.getSheetByName("Books");
  const lastRow = logSheet.getLastRow();
  const numRows = 25;
  if (lastRow < 2) return []; 
  const startRow = Math.max(2, lastRow - numRows + 1);
  const data = logSheet.getRange(startRow, 1, lastRow - startRow + 1, 8).getValues();

  // สร้าง map ชื่อหนังสือเพื่อดึงชื่อเรื่องมาแสดงในประวัติ
  let bookNameMap = {};
  if (bSheet) {
    const bData = bSheet.getDataRange().getValues();
    for (let b = 1; b < bData.length; b++) {
      const bid = String(bData[b][0] || '').trim();
      if (bid) {
        bookNameMap[bid] = String(bData[b][1] || '').trim();
      }
    }
  }

  let logs = [];
  for (let i = 0; i < data.length; i++) {
    let row = data[i];
    let d = new Date(row[0]);
    let dateStr = !isNaN(d.getTime()) ? (Utilities.formatDate(d, "GMT+7", "dd/MM/") + (d.getFullYear() + 543)) : "";
    let timeStr = !isNaN(d.getTime()) ? (d.getHours().toString().padStart(2, '0') + ":" + d.getMinutes().toString().padStart(2, '0')) : "";
    
    // กำหนดส่ง (dueDate)
    let dueDateStr = "";
    if (row[5]) {
      let dd = new Date(row[5]);
      if (!isNaN(dd.getTime())) {
        dueDateStr = Utilities.formatDate(dd, "GMT+7", "dd/MM/") + (dd.getFullYear() + 543);
      } else {
        dueDateStr = String(row[5]).trim();
      }
    }

    const bookId = String(row[4] || '').trim();
    const bookTitle = bookNameMap[bookId] || bookId;

    logs.push({
      rowIndex: startRow + i,
      date: dateStr,
      time: timeStr,
      action: String(row[1] || '').trim(),
      studentId: String(row[2] || '').trim(),
      studentName: String(row[3] || '').trim(),
      bookId: bookId,
      bookName: bookTitle,
      dueDate: dueDateStr,
      note: String(row[6] || '').trim(),
      staffName: String(row[7] || '').trim()
    });
  }
  const finalLogs = logs.reverse();
  if (!skipFsSync) _fsWriteBatch({ recent_logs: finalLogs });
  return finalLogs;
}

function deleteSpecificLog(rowIndex) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("Logs");
  try {
    const lastRow = logSheet.getLastRow();
    if (rowIndex > lastRow || rowIndex < 2) return "error:❌ ไม่พบรายการนี้";
    
    const rowData = logSheet.getRange(rowIndex, 1, 1, 8).getValues()[0];
    const action = String(rowData[1] || '').trim();
    const studentId = String(rowData[2] || '').trim();
    const studentNameLog = String(rowData[3] || '').trim();
    const bookId = String(rowData[4] || '').trim();
    const note = String(rowData[6] || '');
    
    if (action === "คืน" && studentId !== "") {
       const studentSheet = ss.getSheetByName("Students");
       const sRow = findRow(studentSheet, studentId);
       if (sRow !== -1) {
          let currentScore = studentSheet.getRange(sRow, 4).getValue() || 0;
          
          if (note.includes("+10")) {
             currentScore -= 10;
          } else if (note.includes("หักคะแนน")) { 
             currentScore += 5;
          }
          
          if (currentScore < 0) currentScore = 0;
          studentSheet.getRange(sRow, 4).setValue(currentScore);
       }
    } else if (action === "ยืม" && bookId !== "") {
       const bookSheet = ss.getSheetByName("Books");
       if (bookSheet) {
         const bRow = findRow(bookSheet, bookId);
         if (bRow !== -1) {
           const totalQty = Math.max(1, Number(bookSheet.getRange(bRow, 6).getValue()) || 1);
           const borrowersStr = String(bookSheet.getRange(bRow, 5).getValue() || '').trim();
           let borrowers = borrowersStr ? borrowersStr.split(",").map(s => s.trim()).filter(Boolean) : [];
           let idx = studentNameLog ? borrowers.indexOf(studentNameLog) : -1;
           if (idx === -1 && studentId) idx = borrowers.indexOf(studentId);
           if (idx !== -1) {
             borrowers.splice(idx, 1);
             const avail = Math.max(0, totalQty - borrowers.length);
             bookSheet.getRange(bRow, 4).setValue(avail > 0 ? "ว่าง" : "ถูกยืม");
             bookSheet.getRange(bRow, 5).setValue(borrowers.join(", "));
           }
         }
       }
    }

    logSheet.deleteRow(rowIndex);
    _fsSyncAfterTransaction();
    return "success:🗑️ ลบรายการและปรับปรุงคะแนนเรียบร้อย";
  } catch(e) { return "error:❌ เกิดข้อผิดพลาด"; }
}

// --- 3. Transaction (รองรับหลายเล่ม + ระบบจำนวนหนังสือ + แสดงชื่อผู้ยืมในชีต) ---
function processMultipleTransactions(studentId, bookIds, action, staffName) {
  if (!Array.isArray(bookIds) || bookIds.length === 0) return "error:❌ กรุณาสแกนรหัสให้ครบ";
  if (bookIds.length === 1) return processTransaction(studentId, bookIds[0], action, staffName);

  let successCount = 0;
  for (let i = 0; i < bookIds.length; i++) {
    let bid = String(bookIds[i]).trim();
    if (!bid) continue;
    let res = processTransaction(studentId, bid, action, staffName, true);
    if (res.startsWith("success:")) successCount++;
  }
  if (successCount > 0) _fsSyncAfterTransaction();
  const actionText = (action === 'borrow') ? 'ยืม' : 'คืน';
  if (successCount === bookIds.length) {
    return `success:✅ ${actionText}สำเร็จ ${successCount} เล่ม`;
  } else if (successCount > 0) {
    return `warning:⚠️ ${actionText}สำเร็จ ${successCount}/${bookIds.length} เล่ม`;
  } else {
    return `error:❌ ทำรายการไม่สำเร็จ`;
  }
}

function processTransaction(studentId, bookId, action, staffName, skipFsSync) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bookSheet = ss.getSheetByName("Books");
  const studentSheet = ss.getSheetByName("Students");
  const logSheet = ss.getSheetByName("Logs");
  studentId = String(studentId).trim(); bookId = String(bookId).trim();
  if (studentId == "" || bookId == "") return "error:❌ กรุณาสแกนรหัสให้ครบ";
  const sRow = findRow(studentSheet, studentId);
  if (sRow == -1) return "error:❌ ไม่พบรหัสนักเรียน (" + studentId + ")";
  const bRow = findRow(bookSheet, bookId);
  if (bRow == -1) return "error:❌ ไม่พบรหัสหนังสือ (" + bookId + ")";
  
  const studentName = String(studentSheet.getRange(sRow, 2).getValue()).trim();
  const sheetStatus = String(bookSheet.getRange(bRow, 4).getValue()).trim();
  const totalQty = Math.max(1, Number(bookSheet.getRange(bRow, 6).getValue()) || 1);
  const borrowersStr = String(bookSheet.getRange(bRow, 5).getValue()).trim();
  let borrowers = borrowersStr ? borrowersStr.split(",").map(s => s.trim()).filter(s => s !== "") : [];

  // 🛡️ ป้องกันกรณี Books Sheet ระบุสถานะ "ว่าง" แต่คอลัมน์ผู้ยืมยังมีชื่อค้างจากการแก้ไข/ลบประวัติ: ตรวจเทียบกับ Logs จริง
  if (action == "borrow" && sheetStatus === "ว่าง" && borrowers.length > 0 && (totalQty - borrowers.length) <= 0 && logSheet) {
    const lDataCheck = logSheet.getLastRow() >= 2 ? logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 5).getValues() : [];
    let openCount = 0;
    for (let li = 0; li < lDataCheck.length; li++) {
      if (String(lDataCheck[li][4] || '').trim() === bookId) {
        const act = String(lDataCheck[li][1] || '').trim();
        if (act === "ยืม") openCount++;
        else if (act === "คืน" || act === "คืน(ระบบตัด)" || act.indexOf("คืน") === 0) openCount = Math.max(0, openCount - 1);
      }
    }
    if (openCount === 0) {
      borrowers = [];
      bookSheet.getRange(bRow, 5).setValue("");
    }
  }

  const available = totalQty - borrowers.length;
  const today = new Date();
  
  if (action == "borrow") {
    let autoReturnNote = "";
    if (available <= 0) {
      // ⚡ หากมีการยืมหนังสือที่ยังไม่ได้ทำการคืน ให้ระบบทำการคืน (คิด/หักคะแนนคนยืมคนแรกก่อน) แล้วค่อยทำรายการยืมสำหรับคนที่สองทีหลัง
      if (borrowers.indexOf(studentName) !== -1 || borrowers.indexOf(studentId) !== -1) {
        return "warning:⚠️ นักเรียนคนนี้ (" + studentName + ") กำลังยืมหนังสือเล่มนี้อยู่แล้ว";
      }

      let prevBorrowerIdent = borrowers.length > 0 ? borrowers[0] : "";
      let prevStudentId = "";
      let prevStudentName = prevBorrowerIdent;
      let prevDueDate = null;

      let prevSRow = -1;
      if (prevBorrowerIdent) {
        prevSRow = findRow(studentSheet, prevBorrowerIdent);
        if (prevSRow !== -1) {
          prevStudentId = prevBorrowerIdent;
          prevStudentName = String(studentSheet.getRange(prevSRow, 2).getValue()).trim();
        } else {
          const sData = studentSheet.getDataRange().getValues();
          for (let j = 1; j < sData.length; j++) {
            if (String(sData[j][1]).trim() === prevBorrowerIdent) {
              prevSRow = j + 1;
              prevStudentId = String(sData[j][0]).trim();
              break;
            }
          }
        }
      }

      const lastBorrowLog = findLastBorrowLogOptimized(logSheet, bookId, prevStudentId);
      if (lastBorrowLog) {
        prevDueDate = lastBorrowLog.dueDate ? new Date(lastBorrowLog.dueDate) : null;
        if (!prevStudentId && lastBorrowLog.studentId) prevStudentId = lastBorrowLog.studentId;
        if (!prevStudentName && lastBorrowLog.studentName) prevStudentName = lastBorrowLog.studentName;
      }

      let prevScoreMsg = "";
      if (prevSRow !== -1) {
        let prevScore = Number(studentSheet.getRange(prevSRow, 4).getValue()) || 0;
        if (prevDueDate && !isNaN(prevDueDate.getTime())) {
          const checkDate = new Date(); checkDate.setHours(0,0,0,0);
          const dDate = new Date(prevDueDate); dDate.setHours(0,0,0,0);
          if (checkDate <= dDate) {
            prevScore += 10;
            prevScoreMsg = "(+10 คะแนน)";
          } else {
            prevScore -= 5;
            prevScoreMsg = "(คืนช้า หักคะแนน -5)";
          }
        } else {
          prevScore += 10;
          prevScoreMsg = "(+10 คะแนน)";
        }
        studentSheet.getRange(prevSRow, 4).setValue(Math.max(0, prevScore));
      }

      logSheet.appendRow([today, "คืน", prevStudentId, prevStudentName, bookId, "", "คืนอัตโนมัติ(ส่งต่อ) " + prevScoreMsg, staffName]);

      if (borrowers.length > 0) {
        borrowers.shift();
      }
      autoReturnNote = `[คืนจาก ${prevStudentName || 'ผู้ยืมเดิม'} ${prevScoreMsg}] `;
    }

    if (countHolding(bookSheet, studentId, studentName) >= 3) return "warning:⚠️ ยืมเกินโควตา 3 เล่ม";
    
    // ✅ บันทึกเป็นชื่อผู้ยืมในชีต Books
    borrowers.push(studentName);
    const newAvailable = totalQty - borrowers.length;
    bookSheet.getRange(bRow, 4).setValue(newAvailable > 0 ? "ว่าง" : "ถูกยืม");
    bookSheet.getRange(bRow, 5).setValue(borrowers.join(", "));
    
    const dueDate = new Date(); dueDate.setDate(today.getDate() + 3); 
    logSheet.appendRow([today, "ยืม", studentId, studentName, bookId, dueDate, "", staffName]);
    
    if (!skipFsSync) _fsSyncAfterTransaction();
    return "success:✅ " + autoReturnNote + "ยืมสำเร็จ!";
    
  } else if (action == "return") {
    // 🛡️ ป้องกันการสแกนคืนซ้ำ / คืนหนังสือที่ไม่ได้ถูกยืมอยู่ (สาเหตุที่ยอดคืนเกินยอดยืม)
    if (borrowers.length === 0 && sheetStatus !== "ถูกยืม") {
      return "warning:⚠️ หนังสือเล่มนี้ยังไม่ได้ถูกยืม (สถานะว่างอยู่แล้ว)";
    }

    // ตรวจสอบว่านักเรียนคนนี้ยืมจริงหรือไม่ ถ้าไม่ใช่ ให้จับคู่จากผู้ยืมจริงของเล่มนี้
    let targetStudentId = studentId;
    let targetStudentName = studentName;
    let targetSRow = sRow;

    let idx = borrowers.indexOf(studentName);
    if (idx === -1) idx = borrowers.indexOf(studentId);

    if (idx === -1 && borrowers.length > 0) {
      const actualIdent = borrowers[0];
      const matchedLog = findLastBorrowLogOptimized(logSheet, bookId, "");
      if (matchedLog && matchedLog.studentId) {
        targetStudentId = matchedLog.studentId;
        targetStudentName = matchedLog.studentName || actualIdent;
      } else {
        targetStudentName = actualIdent;
      }
      const foundRow = targetStudentId ? findRow(studentSheet, targetStudentId) : -1;
      if (foundRow !== -1) targetSRow = foundRow;
      idx = 0;
    }

    const lastLog = findLastBorrowLogOptimized(logSheet, bookId, targetStudentId); 
    let newScore = (targetSRow !== -1) ? (Number(studentSheet.getRange(targetSRow, 4).getValue()) || 0) : 0;
    let msg = "";
    if (lastLog && lastLog.dueDate && targetSRow !== -1) {
       const dueDate = new Date(lastLog.dueDate);
       const checkDate = new Date(); checkDate.setHours(0,0,0,0); dueDate.setHours(0,0,0,0);
       if (checkDate <= dueDate) { newScore += 10; msg = "(+10 คะแนน)"; } 
       else { newScore -= 5; msg = "(คืนช้า หักคะแนน)"; }
       studentSheet.getRange(targetSRow, 4).setValue(Math.max(0, newScore));
    }
    
    if (idx !== -1 && idx < borrowers.length) {
       borrowers.splice(idx, 1);
    } else if (borrowers.length > 0) {
       borrowers.pop();
    }
    
    const newAvailable = totalQty - borrowers.length;
    bookSheet.getRange(bRow, 4).setValue(newAvailable > 0 ? "ว่าง" : "ถูกยืม");
    bookSheet.getRange(bRow, 5).setValue(borrowers.join(", "));
    logSheet.appendRow([new Date(), "คืน", targetStudentId, targetStudentName, bookId, "", msg, staffName]);
    if (!skipFsSync) _fsSyncAfterTransaction();
    return "success:✅ คืนสำเร็จ! " + msg;
  }
}

// --- 4. Rewards & Stats ---
function _getDefaultRewardEmoji(rewardName) {
   const n = String(rewardName || '').toLowerCase();
   if (n.includes('ดินสอ')) return '✏️';
   if (n.includes('ปากกา')) return '🖊️';
   if (n.includes('ยางลบ')) return '🧽';
   if (n.includes('ไม้บรรทัด')) return '📏';
   if (n.includes('สมุด') || n.includes('โน้ต')) return '📓';
   if (n.includes('สี') || n.includes('ระบาย') || n.includes('พู่กัน')) return '🎨';
   if (n.includes('กบเหลา') || n.includes('กรรไกร')) return '✂️';
   if (n.includes('ขนม') || n.includes('ลูกอม') || n.includes('เยลลี่') || n.includes('เวเฟอร์') || n.includes('ช็อกโก')) return '🍬';
   if (n.includes('นม') || n.includes('น้ำ') || n.includes('เครื่องดื่ม')) return '🧃';
   if (n.includes('สติกเกอร์') || n.includes('สติ๊กเกอร์') || n.includes('ดาว')) return '⭐';
   if (n.includes('กระเป๋า') || n.includes('เป้')) return '🎒';
   if (n.includes('ตุ๊กตา')) return '🧸';
   if (n.includes('พวงกุญแจ')) return '🔑';
   if (n.includes('หนังสือ') || n.includes('นิทาน') || n.includes('การ์ตูน')) return '📚';
   if (n.includes('หน้ากาก') || n.includes('แมส')) return '😷';
   if (n.includes('ริบบิ้น') || n.includes('กิ๊บ') || n.includes('โบว์')) return '🎀';
   if (n.includes('แฟ้ม') || n.includes('ซอง')) return '📁';
   if (n.includes('บัตร') || n.includes('คูปอง')) return '🎫';
   return '🎁';
}

function ensureRewardEmojiColumn(rSheet) {
   if (!rSheet) return;
   const lastCol = rSheet.getLastColumn();
   if (lastCol < 4 || !String(rSheet.getRange(1, 4).getValue() || '').trim()) {
      rSheet.getRange(1, 4).setValue("อิโมจิ");
      rSheet.getRange(1, 4).setFontWeight("bold").setBackground("#D8F3DC");
   }
}

function getRedeemedRewardMapThisMonth(ss) {
   const map = {};
   const logSheet = ss ? ss.getSheetByName("Logs") : null;
   if (!logSheet || logSheet.getLastRow() < 2) return map;
   const now = new Date();
   const curYear = now.getFullYear();
   const curMonth = now.getMonth();
   const lData = logSheet.getDataRange().getValues();
   for (let i = 1; i < lData.length; i++) {
      const action = String(lData[i][1] || '').trim();
      if (action !== "แลกของรางวัล") continue;
      const d = new Date(lData[i][0]);
      if (isNaN(d.getTime())) continue;
      if (d.getFullYear() === curYear && d.getMonth() === curMonth) {
         const sid = String(lData[i][2] || '').trim();
         const rid = String(lData[i][4] || '').trim();
         if (sid && rid) {
            if (!map[sid]) map[sid] = [];
            if (map[sid].indexOf(rid) === -1) map[sid].push(rid);
         }
      }
   }
   return map;
}

function processRedemption(studentId, rewardId, cost, rewardName, staffName) {
   const ss = SpreadsheetApp.getActiveSpreadsheet();
   const sSheet = ss.getSheetByName("Students");
   const logSheet = ss.getSheetByName("Logs");
   const sid = String(studentId || '').trim();
   const rid = String(rewardId || '').trim();
   const sRow = findRow(sSheet, sid);
   if (sRow == -1) return "error:❌ ไม่พบข้อมูลนักเรียน";

   const redeemedMap = getRedeemedRewardMapThisMonth(ss);
   const redeemedList = redeemedMap[sid] || [];
   if (redeemedList.indexOf(rid) !== -1) {
      return "error:❌ นักเรียนแลกรางวัลชิ้นนี้ครบโควต้าเดือนนี้แล้ว (จำกัด 1 ชิ้น/อย่าง/เดือน)";
   }

   let currentScore = _parseSheetScore(sSheet.getRange(sRow, 4).getValue());
   if (currentScore < cost) return "error:❌ คะแนนไม่พอแลก!";
   sSheet.getRange(sRow, 4).setValue(currentScore - cost);
   logSheet.appendRow([new Date(), "แลกของรางวัล", sid, sSheet.getRange(sRow, 2).getValue(), rid, "", rewardName + " (-"+cost+")", staffName]);
   try {
     const fd = getFullLibraryData(true);
     const map = _fsBuildFullDataDocMap(fd);
     map.recent_logs = getRecentLogs(true);
     _fsWriteBatch(map);
   } catch (e) {}
   return "success:✅ แลกรางวัลสำเร็จ!";
}

function checkDateMatch(rowDate, today, range) {
    if (!rowDate) return false;
    if (typeof range === 'object') {
       if (range.type === 'custom_day') {
           let val = String(range.value).trim();
           let y, m, d;
           if (val.includes('/')) {
               let parts = val.split('/');
               d = parseInt(parts[0], 10);
               m = parseInt(parts[1], 10) - 1;
               y = parseInt(parts[2], 10);
           } else {
               let parts = val.split('-');
               y = parseInt(parts[0], 10);
               m = parseInt(parts[1], 10) - 1;
               d = parseInt(parts[2], 10);
           }
           if (y > 2400) y -= 543;
           return (rowDate.getDate() == d && rowDate.getMonth() == m && rowDate.getFullYear() == y);
       } else if (range.type === 'custom_month') {
           let parts = range.value.split('-');
           let y = parseInt(parts[0], 10);
           if (y > 2400) y -= 543;
           return (rowDate.getMonth() == parseInt(parts[1], 10) - 1 && rowDate.getFullYear() == y);
       } else if (range.type === 'custom_year') {
           let y = parseInt(range.value, 10);
           if (y > 2400) y -= 543;
           return (rowDate.getFullYear() == y);
       }
    } else {
       if (range === 'day') return (rowDate.getDate()===today.getDate() && rowDate.getMonth()===today.getMonth() && rowDate.getFullYear()===today.getFullYear());
       else if (range === 'month') return (rowDate.getMonth()===today.getMonth() && rowDate.getFullYear()===today.getFullYear());
       else if (range === 'year') return (rowDate.getFullYear()===today.getFullYear());
       else return true;
    }
    return false;
}

function getAdvancedStats(range, skipFsSync) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logData = ss.getSheetByName("Logs").getDataRange().getValues();
  const bookData = ss.getSheetByName("Books").getDataRange().getValues();
  let bookMap = {};
  for(let i=1; i<bookData.length; i++) { bookMap[String(bookData[i][0]).trim()] = bookData[i][1]; }
  const today = new Date();
  
  let borrows = 0, returns = 0;
  let studentCount = {};
  let bookCount = {};

  for(let i=1; i<logData.length; i++) {
    let rowDate = new Date(logData[i][0]);
    if (!logData[i][0] || isNaN(rowDate.getTime())) continue;
    let action = String(logData[i][1] || '').trim();
    let sName = String(logData[i][3] || '').trim();
    let bId = String(logData[i][4] || '').trim();
    
    if (checkDateMatch(rowDate, today, range)) {
       if (action === 'ยืม') {
           borrows++;
           if (sName) studentCount[sName] = (studentCount[sName]||0) + 1;
           if (bId) bookCount[bId] = (bookCount[bId]||0) + 1;
       } else if (action === 'คืน' || action === 'คืน(ระบบตัด)' || action.indexOf('คืน') === 0) {
           returns++;
       }
    }
  }
  
  let topStudents = Object.keys(studentCount).map(k => ({name: k, count: studentCount[k]})).sort((a,b)=>b.count-a.count).slice(0,3);
  let topBooks = Object.keys(bookCount).map(k => ({name: bookMap[k] || k, count: bookCount[k]})).sort((a,b)=>b.count-a.count).slice(0,3);
  
  const statsObj = { borrows, returns, topStudents, topBooks };
  if (!skipFsSync && typeof range === 'string' && (range === 'day' || range === 'month' || range === 'year' || range === 'all')) {
    const m = {};
    m['stats_' + range] = statsObj;
    _fsWriteBatch(m);
  }
  return statsObj;
}

function getLogsByRange(range) {
   const ss = SpreadsheetApp.getActiveSpreadsheet();
   const logData = ss.getSheetByName("Logs").getDataRange().getValues();
   const bookData = ss.getSheetByName("Books").getDataRange().getValues();
   
   let bookMap = {};
   if(bookData.length > 1) {
      for(let j=1; j<bookData.length; j++) { bookMap[String(bookData[j][0]).trim()] = bookData[j][1]; }
   }

   if(logData.length < 2) return [];
   const today = new Date();
   let result = [];
   
   for(let i=1; i<logData.length; i++) {
      let d = new Date(logData[i][0]);
      if (!logData[i][0] || isNaN(d.getTime())) continue;

      if(checkDateMatch(d, today, range)) {
         let bId = String(logData[i][4]).trim();
         let dBE = d.getFullYear() + 543;
         let dateBE = Utilities.formatDate(d, "GMT+7", "dd/MM/") + dBE;
         result.push({
           date: dateBE,
           time: Utilities.formatDate(d, "GMT+7", "HH:mm"),
           action: String(logData[i][1] || '').trim(),
           studentId: logData[i][2],
           studentName: logData[i][3],
           bookId: bId,
           bookName: bookMap[bId] || bId, 
           staff: logData[i][7] || ''
         });
      }
   }
   return result.reverse(); 
}

// 👀 ข้อมูลหน้าแรกสำหรับ Guest (เฉพาะตารางการใช้งานห้องสมุด + จัดอันดับยอดนักอ่านประจำปี พ.ศ.)
function getGuestLibrarySummary(yearBE, skipFsSync) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lSheet = ss.getSheetByName("Logs");
  const bSheet = ss.getSheetByName("Books");
  const sSheet = ss.getSheetByName("Students");

  const now = new Date();
  const targetYearBE = yearBE ? parseInt(yearBE, 10) : (now.getFullYear() + 543);
  const targetYearCE = targetYearBE > 2400 ? targetYearBE - 543 : targetYearBE;

  let bookMap = {};
  if (bSheet) {
    const bData = bSheet.getDataRange().getValues();
    for (let i = 1; i < bData.length; i++) {
      const bid = String(bData[i][0] || '').trim();
      if (bid) bookMap[bid] = String(bData[i][1] || '').trim();
    }
  }

  let gradeById = {};
  let gradeByName = {};
  if (sSheet) {
    const sData = sSheet.getDataRange().getValues();
    for (let i = 1; i < sData.length; i++) {
      const sid = String(sData[i][0] || '').trim();
      const sname = String(sData[i][1] || '').trim();
      const sgrade = String(sData[i][2] || '').trim();
      if (sid && sgrade) gradeById[sid] = sgrade;
      if (sname && sgrade) gradeByName[sname] = sgrade;
    }
  }

  let borrows = 0;
  let returns = 0;
  let readerCounts = {}; // key -> { name, grade, count }
  let usageRows = [];

  if (lSheet && lSheet.getLastRow() >= 2) {
    const lData = lSheet.getDataRange().getValues();
    for (let i = 1; i < lData.length; i++) {
      const d = new Date(lData[i][0]);
      if (!lData[i][0] || isNaN(d.getTime())) continue;
      if (d.getFullYear() !== targetYearCE) continue;

      const action = String(lData[i][1] || '').trim();
      if (action !== 'ยืม' && action !== 'คืน' && action !== 'คืน(ระบบตัด)' && action.indexOf('คืน') !== 0) continue;

      const sid = String(lData[i][2] || '').trim();
      const sname = String(lData[i][3] || '').trim() || 'สมาชิก';
      const bid = String(lData[i][4] || '').trim();
      const bname = bookMap[bid] || bid || '-';

      if (action === 'ยืม') {
        borrows++;
        const readerKey = sid || sname;
        if (!readerCounts[readerKey]) {
          readerCounts[readerKey] = {
            name: sname,
            grade: gradeById[sid] || gradeByName[sname] || '',
            count: 0
          };
        }
        readerCounts[readerKey].count++;
      } else {
        returns++;
      }

      const dBE = d.getFullYear() + 543;
      const dateBE = Utilities.formatDate(d, "GMT+7", "dd/MM/") + dBE;
      usageRows.push({
        ts: d.getTime(),
        date: dateBE,
        time: Utilities.formatDate(d, "GMT+7", "HH:mm"),
        action: action === 'ยืม' ? 'ยืม' : 'คืน',
        studentName: sname,
        bookName: bname
      });
    }
  }

  usageRows.sort((a, b) => b.ts - a.ts);
  const usageLogs = usageRows.slice(0, 150).map(r => ({
    date: r.date,
    time: r.time,
    action: r.action,
    studentName: r.studentName,
    bookName: r.bookName
  }));

  const topReaders = Object.keys(readerCounts)
    .map(k => readerCounts[k])
    .sort((a, b) => b.count - a.count)
    .slice(0, 20)
    .map((item, idx) => ({
      rank: idx + 1,
      name: item.name,
      grade: item.grade,
      count: item.count
    }));

  const summaryObj = {
    status: "success",
    yearBE: targetYearBE,
    borrows: borrows,
    returns: returns,
    usageLogs: usageLogs,
    topReaders: topReaders,
    schoolSettings: getSchoolSettings(ss)
  };
  if (!skipFsSync && !yearBE) {
    _fsWriteBatch({
      guest_summary: summaryObj,
      school_settings: summaryObj.schoolSettings
    });
  }
  return summaryObj;
}

// 🛠️ ตรวจสอบและทำความสะอาดรายการ "คืน" ซ้ำ/เกินที่ไม่มีรายการ "ยืม" รองรับใน Logs
function reconcileDuplicateReturnLogs(dryRun) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lSheet = ss.getSheetByName("Logs");
  if (!lSheet || lSheet.getLastRow() < 2) {
    return { status: "success", deletedCount: 0, msg: "ไม่มีข้อมูล Logs" };
  }

  const lData = lSheet.getDataRange().getValues();
  let entries = [];
  for (let i = 1; i < lData.length; i++) {
    const d = new Date(lData[i][0]);
    entries.push({
      rowNumber: i + 1,
      ts: !isNaN(d.getTime()) ? d.getTime() : 0,
      action: String(lData[i][1] || '').trim(),
      bookId: String(lData[i][4] || '').trim()
    });
  }

  // เรียงตามเวลาจริงจากเก่าสุด -> ใหม่สุด เพื่อจับคู่ ยืม -> คืน ของหนังสือแต่ละเล่มอย่างถูกต้อง
  entries.sort((a, b) => (a.ts - b.ts) || (a.rowNumber - b.rowNumber));

  let activeCountByBook = {};
  let rowsToDelete = [];
  let totalBorrows = 0;
  let validReturns = 0;

  for (let i = 0; i < entries.length; i++) {
    const e = entries[i];
    if (!e.bookId) continue;
    if (!activeCountByBook[e.bookId]) activeCountByBook[e.bookId] = 0;

    if (e.action === 'ยืม') {
      totalBorrows++;
      activeCountByBook[e.bookId]++;
    } else if (e.action === 'คืน' || e.action === 'คืน(ระบบตัด)' || e.action.indexOf('คืน') === 0) {
      if (activeCountByBook[e.bookId] > 0) {
        activeCountByBook[e.bookId]--;
        validReturns++;
      } else {
        rowsToDelete.push(e.rowNumber);
      }
    }
  }

  if (!dryRun && rowsToDelete.length > 0) {
    rowsToDelete.sort((a, b) => b - a);
    for (let j = 0; j < rowsToDelete.length; j++) {
      lSheet.deleteRow(rowsToDelete[j]);
    }
  }

  return {
    status: "success",
    dryRun: !!dryRun,
    totalBorrows: totalBorrows,
    validReturns: validReturns,
    orphanReturnsFound: rowsToDelete.length,
    deletedCount: dryRun ? 0 : rowsToDelete.length
  };
}

// --- Helpers ---
function _parseSheetScore(val) {
  const num = Number(String(val === undefined || val === null ? '' : val).replace(/,/g, '').trim());
  return isNaN(num) ? 0 : Math.max(0, num);
}

function _findBookRowIndex(data, targetBid) {
  const target = String(targetBid || '').trim();
  if (!target || !data) return -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim() === target) return i;
  }
  if (/^0+\d+$/.test(target)) {
    const stripped = target.replace(/^0+/, '');
    for (let i = 1; i < data.length; i++) {
      const cellStr = String(data[i][0] || '').trim();
      if (/^\d+$/.test(cellStr) && cellStr.replace(/^0+/, '') === stripped) return i;
    }
  }
  return -1;
}

function findRow(sheet, id) {
  const data = sheet.getDataRange().getValues();
  const target = String(id || '').trim();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === target) return i + 1;
  }
  if (sheet.getName() === "Books") {
    const idx = _findBookRowIndex(data, target);
    if (idx !== -1) return idx + 1;
  }
  return -1;
}
function getAllStudentNames() { const data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Students").getDataRange().getValues(); let map = {}; for (let i = 1; i < data.length; i++) { map[String(data[i][0]).trim()] = data[i][1]; } return map; }

function getNames(studentId, bookId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); 
  let sInfo = null, bInfo = null;

  // 1. ดึงข้อมูลนักเรียน (ประมวลผลบนหน่วยความจำ รวดเร็ว)
  if (studentId) { 
    const sSheet = ss.getSheetByName("Students");
    if (sSheet) {
      const sData = sSheet.getDataRange().getValues();
      const targetSid = String(studentId).trim();
      for (let i = 1; i < sData.length; i++) {
        if (String(sData[i][0]).trim() === targetSid) {
          sInfo = { 
            name: String(sData[i][1] || '').trim(), 
            grade: String(sData[i][2] || '').trim(), 
            score: _parseSheetScore(sData[i][3])
          };
          break;
        }
      }
    }
  }

  // 2. ดึงข้อมูลหนังสือ พร้อมคำนวณจำนวนวันการยืม และผู้ยืมคนล่าสุด
  if (bookId) { 
    const bookSheet = ss.getSheetByName("Books");
    if (bookSheet) {
      const bData = bookSheet.getDataRange().getValues();
      const targetBid = String(bookId).trim();
      const matchedIdx = _findBookRowIndex(bData, targetBid);
      if (matchedIdx !== -1) {
        const i = matchedIdx;
        const resolvedBid = String(bData[i][0] || '').trim();
        const bName = String(bData[i][1] || '').trim();
          const bAuthor = String(bData[i][2] || '').trim() || '-';
          const bCategory = String(bData[i][6] || '').trim() || 'ทั่วไป';
          const sheetStatus = String(bData[i][3] || '').trim();
          const totalQty = Math.max(1, Number(bData[i][5]) || 1);
          const borrowersStr = String(bData[i][4] || '').trim();
          const sheetBorrowers = borrowersStr ? borrowersStr.split(",").map(s => s.trim()).filter(Boolean) : [];

          // ตรวจสอบประวัติจาก Logs ตามลำดับเวลา เพื่อหาสถานะยืมปัจจุบันและผู้ยืมล่าสุด
          let activeBorrows = [];
          let latestBorrower = "";
          let latestBorrowDate = null;
          const logSheet = ss.getSheetByName("Logs");
          if (logSheet && logSheet.getLastRow() >= 2) {
            const logData = logSheet.getDataRange().getValues();
            const matchedRows = [];
            for (let j = 1; j < logData.length; j++) {
              const logBid = String(logData[j][4]).trim();
              if (logBid === targetBid || logBid === resolvedBid) {
                const rawDate = logData[j][0];
                const d = new Date(rawDate);
                matchedRows.push({
                  idx: j,
                  ts: !isNaN(d.getTime()) ? d.getTime() : 0,
                  action: String(logData[j][1] || '').trim(),
                  sId: String(logData[j][2] || '').trim(),
                  sName: String(logData[j][3] || '').trim(),
                  rawDate: rawDate
                });
              }
            }
            matchedRows.sort((a, b) => (a.ts - b.ts) || (a.idx - b.idx));
            for (let j = 0; j < matchedRows.length; j++) {
              const mr = matchedRows[j];
              if (mr.sName) latestBorrower = mr.sName;
              if (mr.rawDate) latestBorrowDate = new Date(mr.rawDate);

              if (mr.action === "ยืม") {
                activeBorrows.push({ studentId: mr.sId, studentName: mr.sName, date: new Date(mr.rawDate) });
              } else if (mr.action === "คืน" || mr.action === "คืน(ระบบตัด)" || mr.action.indexOf("คืน") === 0) {
                let idx = activeBorrows.findIndex(b => (mr.sId && b.studentId === mr.sId) || (mr.sName && b.studentName === mr.sName));
                if (idx !== -1) activeBorrows.splice(idx, 1);
                else if (activeBorrows.length > 0) activeBorrows.shift();
              }
            }
          }

          if (sheetBorrowers.length > 0) {
            latestBorrower = sheetBorrowers[sheetBorrowers.length - 1];
          }

          const isCurrentlyBorrowed = (sheetStatus === "ถูกยืม") || (activeBorrows.length > 0) || (sheetBorrowers.length >= totalQty);
          let borrowDays = 0;
          let borrowDaysText = "";

          const today = new Date();
          today.setHours(0,0,0,0);

          if (activeBorrows.length > 0) {
            const lastActive = activeBorrows[activeBorrows.length - 1];
            if (lastActive.studentName) latestBorrower = lastActive.studentName;
            if (lastActive.date && !isNaN(lastActive.date.getTime())) {
              const bDate = new Date(lastActive.date);
              bDate.setHours(0,0,0,0);
              borrowDays = Math.max(0, Math.round((today.getTime() - bDate.getTime()) / (1000 * 60 * 60 * 24)));
              borrowDaysText = borrowDays === 0 ? "ยืมวันนี้" : `ยืมไปแล้ว ${borrowDays} วัน`;
            }
          } else if (latestBorrowDate && !isNaN(latestBorrowDate.getTime()) && isCurrentlyBorrowed) {
            const bDate = new Date(latestBorrowDate);
            bDate.setHours(0,0,0,0);
            borrowDays = Math.max(0, Math.round((today.getTime() - bDate.getTime()) / (1000 * 60 * 60 * 24)));
            borrowDaysText = borrowDays === 0 ? "ยืมวันนี้" : `ยืมไปแล้ว ${borrowDays} วัน`;
          }

          let available = 0;
          let statusText = "";

          if (isCurrentlyBorrowed) {
            const effectiveCount = Math.max(sheetBorrowers.length, activeBorrows.length, 1);
            available = Math.max(0, totalQty - effectiveCount);
            if (available > 0) {
              statusText = `ว่าง จำนวน ${available} เล่ม`;
            } else {
              statusText = `ถูกยืม (ว่าง 0 เล่ม)`;
            }
          } else {
            available = totalQty;
            statusText = `ว่าง จำนวน ${available} เล่ม`;
            latestBorrower = "";
          }

          let currentBorrowers = [];
          if (activeBorrows.length > 0) {
            currentBorrowers = activeBorrows.map(b => b.studentName || b.studentId).filter(Boolean);
            for (let s of sheetBorrowers) {
              if (!currentBorrowers.includes(s) && currentBorrowers.length < totalQty) {
                currentBorrowers.push(s);
              }
            }
          } else if (sheetBorrowers.length > 0) {
            currentBorrowers = sheetBorrowers.slice();
          }

          let copies = [];
          if (totalQty > 1) {
            for (let k = 1; k <= totalQty; k++) {
              if (k <= currentBorrowers.length) {
                const bName = currentBorrowers[k - 1];
                copies.push({
                  copyNum: k,
                  borrower: bName,
                  isAvailable: false,
                  text: `เล่มที่ ${k}: อยู่ที่ ${bName}`
                });
              } else {
                copies.push({
                  copyNum: k,
                  borrower: "",
                  isAvailable: true,
                  text: `เล่มที่ ${k}: ว่าง`
                });
              }
            }
          }

          bInfo = { 
            name: bName, 
            author: bAuthor,
            category: bCategory,
            status: statusText, 
            available: available, 
            totalQty: totalQty,
            copies: copies,
            borrowerName: latestBorrower, 
            borrowDays: borrowDays, 
            borrowDaysText: borrowDaysText
          };
      }
    }
  }

  return {student: sInfo, book: bInfo};
}

function countHolding(sheet, studentId, studentName) { 
  const data = sheet.getRange("E2:E").getValues(); 
  let count = 0; 
  const targetId = String(studentId).trim();
  const targetName = studentName ? String(studentName).trim() : "";
  for (let i = 0; i < data.length; i++) { 
    let cell = String(data[i][0]).trim();
    if (!cell) continue;
    let list = cell.split(",").map(s => s.trim());
    list.forEach(item => { 
      if (item === targetId || (targetName && item === targetName)) count++; 
    });
  } 
  return count; 
}

function findLastBorrowLogOptimized(sheet, bookId, studentId) { 
  const data = sheet.getDataRange().getValues(); 
  for (let i = data.length - 1; i >= 0; i--) { 
    if (String(data[i][4]).trim() == String(bookId).trim() && data[i][1] == "ยืม") {
      if (!studentId || String(data[i][2]).trim() == String(studentId).trim()) {
        return { 
          dueDate: data[i][5],
          studentId: String(data[i][2]).trim(),
          studentName: String(data[i][3]).trim(),
          rowIndex: i + 1
        }; 
      }
    }
  } 
  return null; 
}

function formatDate(date) { 
  let d = new Date(date); 
  if (isNaN(d.getTime())) return "";
  let day = String(d.getDate()).padStart(2, '0');
  let month = String(d.getMonth() + 1).padStart(2, '0');
  let year = d.getFullYear() + 543;
  return `${day}/${month}/${year}`; 
}

function ensureBookCategoryColumn(sheet) {
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  if (lastCol < 7 || !String(sheet.getRange(1, 7).getValue() || '').trim()) {
    sheet.getRange(1, 7).setValue("หมวดหมู่หนังสือ");
    sheet.getRange(1, 7).setFontWeight("bold").setBackground("#D8F3DC");
  }
}

function addNewBook(id, name, author, qty, category) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Books");
  ensureBookCategoryColumn(sheet);
  const cleanId = String(id || '').trim();
  if (!cleanId) return "error:❌ กรุณาระบุรหัสหนังสือครับ";
  const cleanName = String(name || '').trim();
  const cleanAuthor = String(author || '').trim() || '-';
  const addQty = Math.max(1, parseInt(qty, 10) || 1);
  const finalCategory = String(category || '').trim() || "ทั่วไป";
  const existingRow = findRow(sheet, cleanId);
  
  if (existingRow != -1) {
    const currentTotal = Number(sheet.getRange(existingRow, 6).getValue()) || 1;
    const newTotal = currentTotal + addQty;
    sheet.getRange(existingRow, 6).setValue(newTotal);
    const curCat = String(sheet.getRange(existingRow, 7).getValue() || '').trim();
    if (!curCat && finalCategory) {
      sheet.getRange(existingRow, 7).setValue(finalCategory);
    }
    
    const borrowersStr = String(sheet.getRange(existingRow, 5).getValue()).trim();
    const borrowers = borrowersStr ? borrowersStr.split(",").map(s => s.trim()).filter(s => s !== "") : [];
    if (newTotal - borrowers.length > 0) {
      sheet.getRange(existingRow, 4).setValue("ว่าง");
    }
    SpreadsheetApp.flush();
    _fsSyncAfterBookChange();
    return `success:✅ เพิ่มจำนวนหนังสือรหัสเดิมเรียบร้อย (+${addQty} เล่ม รวม ${newTotal} เล่ม)`;
  }
  
  const newRow = sheet.getLastRow() + 1;
  // ตั้งคอลัมน์รหัสเป็น Plain Text (@) ก่อนเขียน เพื่อไม่ให้ Google Sheets ตัดเลข 0 นำหน้าบาร์โค้ด
  sheet.getRange(newRow, 1).setNumberFormat("@");
  sheet.getRange(newRow, 1, 1, 7).setValues([[cleanId, cleanName, cleanAuthor, "ว่าง", "", addQty, finalCategory]]);
  SpreadsheetApp.flush();
  _fsSyncAfterBookChange();
  return `success:✅ เพิ่มหนังสือเรียบร้อย (${addQty} เล่ม)`;
}

function updateBookInfo(bookId, newName, newAuthor, newCategory, newQty) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Books");
    if (!sheet) return { status: "error", msg: "ไม่พบ Sheet 'Books'" };
    ensureBookCategoryColumn(sheet);

    const id = String(bookId || '').trim();
    const row = findRow(sheet, id);
    if (row === -1) return { status: "error", msg: "ไม่พบรหัสหนังสือ (" + id + ")" };

    const cleanName = String(newName || '').trim();
    const cleanAuthor = String(newAuthor || '').trim() || '-';
    const cleanCat = String(newCategory || '').trim() || 'ทั่วไป';
    const qty = Math.max(1, parseInt(newQty, 10) || 1);
    if (!cleanName) return { status: "error", msg: "กรุณาระบุชื่อหนังสือครับ" };

    sheet.getRange(row, 2).setValue(cleanName);
    sheet.getRange(row, 3).setValue(cleanAuthor);
    sheet.getRange(row, 6).setValue(qty);
    sheet.getRange(row, 7).setValue(cleanCat);

    const borrowersStr = String(sheet.getRange(row, 5).getValue() || '').trim();
    const borrowers = borrowersStr ? borrowersStr.split(",").map(s => s.trim()).filter(Boolean) : [];
    const available = Math.max(0, qty - borrowers.length);
    const newStatus = available > 0 ? "ว่าง" : "ถูกยืม";
    sheet.getRange(row, 4).setValue(newStatus);
    _fsSyncAfterBookChange();

    return {
      status: "success",
      msg: "แก้ไขข้อมูลหนังสือเรียบร้อยแล้วครับ",
      book: {
        id: id,
        name: cleanName,
        author: cleanAuthor,
        category: cleanCat,
        totalQty: qty,
        available: available,
        status: available > 0 ? `ว่าง จำนวน ${available} เล่ม` : `ถูกยืม (ว่าง 0 เล่ม)`
      }
    };
  } catch (err) {
    return { status: "error", msg: "เกิดข้อผิดพลาด: " + err.toString() };
  }
}

function getStudentScoreAndRewards(studentId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sSheet = ss.getSheetByName("Students");
  const rSheet = ss.getSheetByName("Rewards");
  if (!sSheet || !rSheet) return { error: "❌ ไม่พบ Sheet 'Students' หรือ 'Rewards'" };
  
  const targetId = String(studentId).trim();
  const sData = sSheet.getDataRange().getValues();
  let sRowData = null;
  for (let i = 1; i < sData.length; i++) {
    if (String(sData[i][0]).trim() === targetId) {
      sRowData = sData[i];
      break;
    }
  }
  if (!sRowData) return { error: "❌ ไม่พบข้อมูลนักเรียน (" + targetId + ")" };
  
  ensureRewardEmojiColumn(rSheet);
  const rData = rSheet.getDataRange().getValues();
  const rewards = [];
  for (let j = 1; j < rData.length; j++) {
    const rId = String(rData[j][0] || '').trim();
    const rName = String(rData[j][1] || '').trim();
    const rCost = Number(rData[j][2]) || 0;
    let rEmoji = String(rData[j][3] || '').trim();
    if (rId && rName) {
      if (!rEmoji) {
        rEmoji = _getDefaultRewardEmoji(rName);
        try { rSheet.getRange(j + 1, 4).setValue(rEmoji); } catch (e) {}
      }
      rewards.push({ id: rId, name: rName, cost: rCost, emoji: rEmoji });
    }
  }

  const redeemedMap = getRedeemedRewardMapThisMonth(ss);
  const redeemedThisMonthIds = redeemedMap[targetId] || [];
  
  return { 
    name: String(sRowData[1] || '').trim(), 
    grade: String(sRowData[2] || '').trim(), 
    score: _parseSheetScore(sRowData[3]), 
    rewards: rewards,
    redeemedThisMonthIds: redeemedThisMonthIds
  };
}

// ดึงคะแนนนักเรียนทั้งหมดล่าสุดจาก Sheet 'Students' โดยตรง (รวดเร็ว ไม่ต้องสแกน Books/Logs)
function getStudentScoresFromSheet(syncFs) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sSheet = ss.getSheetByName("Students");
    if (!sSheet) return { status: "error", msg: "ไม่พบ Sheet 'Students'" };
    const sData = sSheet.getDataRange().getValues();
    const students = {};
    for (let i = 1; i < sData.length; i++) {
      const id = String(sData[i][0] || '').trim();
      if (id) {
        students[id] = {
          name: String(sData[i][1] || '').trim(),
          grade: String(sData[i][2] || '').trim(),
          score: _parseSheetScore(sData[i][3])
        };
      }
    }
    if (syncFs && typeof _fsWriteBatch === "function") {
      _fsWriteBatch({ full_data_students: students });
    }
    return { status: "success", students: students };
  } catch (err) {
    return { status: "error", msg: "ไม่สามารถดึงคะแนนนักเรียนจาก Sheet ได้: " + err.toString() };
  }
}

// ฟังก์ชันโหลดข้อมูลทั้งระบบเพื่อทำ In-Memory Cache (ความเร็วระดับ 0.01 วินาที)
function getFullLibraryData(skipFsSync) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sSheet = ss.getSheetByName("Students");
  const bSheet = ss.getSheetByName("Books");
  const lSheet = ss.getSheetByName("Logs");

  let students = {};
  if (sSheet) {
    const sData = sSheet.getDataRange().getValues();
    for (let i = 1; i < sData.length; i++) {
      const id = String(sData[i][0] || '').trim();
      if (id) {
        students[id] = { 
          name: String(sData[i][1] || '').trim(), 
          grade: String(sData[i][2] || '').trim(), 
          score: _parseSheetScore(sData[i][3])
        };
      }
    }
  }

  // ติดตามสถานะยืมปัจจุบันและผู้ยืมล่าสุดจาก Logs (เรียงตามเวลาจริงก่อนประมวลผล)
  let activeBorrows = {}; // bid -> [{ studentId, studentName, date }]
  let latestBorrowerMap = {}; // bid -> studentName
  let latestBorrowDateMap = {}; // bid -> Date
  if (lSheet && lSheet.getLastRow() >= 2) {
    const lData = lSheet.getDataRange().getValues();
    let sortedLogs = [];
    for (let j = 1; j < lData.length; j++) {
      const d = new Date(lData[j][0]);
      sortedLogs.push({
        idx: j,
        ts: !isNaN(d.getTime()) ? d.getTime() : 0,
        action: String(lData[j][1] || '').trim(),
        sId: String(lData[j][2] || '').trim(),
        sName: String(lData[j][3] || '').trim(),
        bid: String(lData[j][4] || '').trim(),
        rawDate: lData[j][0]
      });
    }
    sortedLogs.sort((a, b) => (a.ts - b.ts) || (a.idx - b.idx));

    for (let j = 0; j < sortedLogs.length; j++) {
      const row = sortedLogs[j];
      const bid = row.bid;
      if (!bid) continue;
      if (!activeBorrows[bid]) activeBorrows[bid] = [];
      if (row.sName) latestBorrowerMap[bid] = row.sName;
      if (row.rawDate) latestBorrowDateMap[bid] = new Date(row.rawDate);

      if (row.action === "ยืม") {
        activeBorrows[bid].push({
          studentId: row.sId,
          studentName: row.sName,
          date: new Date(row.rawDate)
        });
      } else if (row.action === "คืน" || row.action === "คืน(ระบบตัด)" || row.action.indexOf("คืน") === 0) {
        let idx = activeBorrows[bid].findIndex(b => (row.sId && b.studentId === row.sId) || (row.sName && b.studentName === row.sName));
        if (idx !== -1) {
          activeBorrows[bid].splice(idx, 1);
        } else if (activeBorrows[bid].length > 0) {
          activeBorrows[bid].shift();
        }
      }
    }
  }

  const today = new Date();
  today.setHours(0,0,0,0);

  let books = {};
  if (bSheet) {
    ensureBookCategoryColumn(bSheet);
    const bData = bSheet.getDataRange().getValues();
    for (let i = 1; i < bData.length; i++) {
      const bid = String(bData[i][0] || '').trim();
      if (bid) {
        const bName = String(bData[i][1] || '').trim();
        const sheetStatus = String(bData[i][3] || '').trim();
        const totalQty = Math.max(1, Number(bData[i][5]) || 1);
        const borrowersStr = String(bData[i][4] || '').trim();
        const sheetBorrowers = borrowersStr ? borrowersStr.split(",").map(s => s.trim()).filter(Boolean) : [];
        
        const activeList = activeBorrows[bid] || [];
        const isCurrentlyBorrowed = (sheetStatus === "ถูกยืม") || (activeList.length > 0) || (sheetBorrowers.length >= totalQty);

        let latestBorrower = "";
        let borrowDays = 0;
        let borrowDaysText = "";

        if (activeList.length > 0) {
          const lastActive = activeList[activeList.length - 1];
          latestBorrower = lastActive.studentName || sheetBorrowers[sheetBorrowers.length - 1] || "";
          if (lastActive.date && !isNaN(lastActive.date.getTime())) {
            const bDate = new Date(lastActive.date);
            bDate.setHours(0,0,0,0);
            borrowDays = Math.max(0, Math.round((today.getTime() - bDate.getTime()) / (1000 * 60 * 60 * 24)));
            borrowDaysText = borrowDays === 0 ? "ยืมวันนี้" : `ยืมไปแล้ว ${borrowDays} วัน`;
          }
        } else if (sheetBorrowers.length > 0) {
          latestBorrower = sheetBorrowers[sheetBorrowers.length - 1];
        } else if (latestBorrowerMap[bid]) {
          latestBorrower = latestBorrowerMap[bid];
        }

        let available = 0;
        let statusText = "";

        if (isCurrentlyBorrowed) {
          const effectiveCount = Math.max(sheetBorrowers.length, activeList.length, 1);
          available = Math.max(0, totalQty - effectiveCount);
          if (available > 0) {
            statusText = `ว่าง จำนวน ${available} เล่ม`;
          } else {
            statusText = `ถูกยืม (ว่าง 0 เล่ม)`;
          }
        } else {
          available = totalQty;
          statusText = `ว่าง จำนวน ${available} เล่ม`;
          latestBorrower = "";
        }

        let currentBorrowers = [];
        if (activeList.length > 0) {
          currentBorrowers = activeList.map(b => b.studentName || b.studentId).filter(Boolean);
          for (let s of sheetBorrowers) {
            if (!currentBorrowers.includes(s) && currentBorrowers.length < totalQty) {
              currentBorrowers.push(s);
            }
          }
        } else if (sheetBorrowers.length > 0) {
          currentBorrowers = sheetBorrowers.slice();
        }

        let copies = [];
        if (totalQty > 1) {
          for (let k = 1; k <= totalQty; k++) {
            if (k <= currentBorrowers.length) {
              const bName = currentBorrowers[k - 1];
              copies.push({
                copyNum: k,
                borrower: bName,
                isAvailable: false,
                text: `เล่มที่ ${k}: อยู่ที่ ${bName}`
              });
            } else {
              copies.push({
                copyNum: k,
                borrower: "",
                isAvailable: true,
                text: `เล่มที่ ${k}: ว่าง`
              });
            }
          }
        }

        books[bid] = {
          name: bName,
          category: String(bData[i][6] || '').trim() || 'ทั่วไป',
          author: String(bData[i][2] || '').trim() || '-',
          status: statusText,
          available: available,
          totalQty: totalQty,
          copies: copies,
          borrowerName: latestBorrower,
          borrowDays: borrowDays,
          borrowDaysText: borrowDaysText
        };
      }
    }
  }

  const rSheet = ss.getSheetByName("Rewards");
  let rewards = [];
  if (rSheet) {
    ensureRewardEmojiColumn(rSheet);
    const rData = rSheet.getDataRange().getValues();
    for (let j = 1; j < rData.length; j++) {
      const rId = String(rData[j][0] || '').trim();
      const rName = String(rData[j][1] || '').trim();
      const rCost = Number(rData[j][2]) || 0;
      let rEmoji = String(rData[j][3] || '').trim();
      if (rId && rName) {
        if (!rEmoji) {
          rEmoji = _getDefaultRewardEmoji(rName);
          try { rSheet.getRange(j + 1, 4).setValue(rEmoji); } catch (e) {}
        }
        rewards.push({ id: rId, name: rName, cost: rCost, emoji: rEmoji });
      }
    }
  }

  const redeemedThisMonthByStudent = getRedeemedRewardMapThisMonth(ss);
  const schoolSettings = getSchoolSettings(ss);

  const fullPayload = { students: students, books: books, rewards: rewards, redeemedThisMonthByStudent: redeemedThisMonthByStudent, schoolSettings: schoolSettings };
  if (!skipFsSync) {
    _fsWriteBatch(_fsBuildFullDataDocMap(fullPayload));
  }
  return fullPayload;
}

// ฟังก์ชันดึงรายชื่อหนังสือที่ถูกยืมอยู่ขณะนี้ (ยังไม่คืน)
function getCurrentlyBorrowedBooks(skipFsSync) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bookSheet = ss.getSheetByName("Books");
  const logSheet = ss.getSheetByName("Logs");
  
  let bookMap = {};
  if (bookSheet) {
    const bData = bookSheet.getDataRange().getValues();
    for (let i = 1; i < bData.length; i++) {
      const bid = String(bData[i][0] || '').trim();
      if (bid) {
        bookMap[bid] = {
          name: String(bData[i][1] || '').trim(),
          status: String(bData[i][3] || '').trim(),
          borrowersStr: String(bData[i][4] || '').trim(),
          totalQty: Math.max(1, Number(bData[i][5]) || 1)
        };
      }
    }
  }

  let activeBorrows = {}; // bid -> [{ studentId, studentName, date }]
  if (logSheet && logSheet.getLastRow() >= 2) {
    const lData = logSheet.getDataRange().getValues();
    let sortedLogs = [];
    for (let j = 1; j < lData.length; j++) {
      const d = new Date(lData[j][0]);
      sortedLogs.push({
        idx: j,
        ts: !isNaN(d.getTime()) ? d.getTime() : 0,
        action: String(lData[j][1] || '').trim(),
        sId: String(lData[j][2] || '').trim(),
        sName: String(lData[j][3] || '').trim(),
        bid: String(lData[j][4] || '').trim(),
        rawDate: lData[j][0]
      });
    }
    sortedLogs.sort((a, b) => (a.ts - b.ts) || (a.idx - b.idx));

    for (let j = 0; j < sortedLogs.length; j++) {
      const row = sortedLogs[j];
      const bid = row.bid;
      if (!bid) continue;
      if (!activeBorrows[bid]) activeBorrows[bid] = [];

      if (row.action === "ยืม") {
        activeBorrows[bid].push({
          studentId: row.sId,
          studentName: row.sName,
          date: new Date(row.rawDate)
        });
      } else if (row.action === "คืน" || row.action === "คืน(ระบบตัด)" || row.action.indexOf("คืน") === 0) {
        let idx = activeBorrows[bid].findIndex(b => (row.sId && b.studentId === row.sId) || (row.sName && b.studentName === row.sName));
        if (idx !== -1) {
          activeBorrows[bid].splice(idx, 1);
        } else if (activeBorrows[bid].length > 0) {
          activeBorrows[bid].shift();
        }
      }
    }
  }

  const today = new Date();
  today.setHours(0,0,0,0);
  let result = [];

  for (let bid in activeBorrows) {
    const list = activeBorrows[bid];
    for (let k = 0; k < list.length; k++) {
      const b = list[k];
      let diffDays = 0;
      let borrowDateThai = "-";
      if (b.date && !isNaN(b.date.getTime())) {
        const d = new Date(b.date);
        d.setHours(0,0,0,0);
        diffDays = Math.max(0, Math.round((today.getTime() - d.getTime()) / (1000 * 60 * 60 * 24)));
        const dBE = b.date.getFullYear() + 543;
        borrowDateThai = Utilities.formatDate(b.date, "GMT+7", "dd/MM/") + dBE;
      }
      result.push({
        bookId: bid,
        bookName: (bookMap[bid] ? bookMap[bid].name : bid) || bid,
        studentId: b.studentId || "-",
        borrowerName: b.studentName || "ไม่ระบุชื่อ",
        days: diffDays,
        borrowDaysText: diffDays === 0 ? "ยืมวันนี้" : `ยืมไปแล้ว ${diffDays} วัน`,
        borrowDateThai: borrowDateThai
      });
    }
  }

  // เผื่อมีรายการที่ถูกยืมในชีต Books แต่ยังไม่มี log ให้แสดงด้วย
  for (let bid in bookMap) {
    const bInfo = bookMap[bid];
    const isRecorded = result.some(r => r.bookId === bid);
    if (!isRecorded && (bInfo.status === "ถูกยืม" || bInfo.borrowersStr !== "")) {
      const borrowers = bInfo.borrowersStr ? bInfo.borrowersStr.split(",").map(s => s.trim()).filter(Boolean) : ["ไม่ระบุชื่อ"];
      borrowers.forEach(borrowerName => {
        result.push({
          bookId: bid,
          bookName: bInfo.name || bid,
          studentId: "-",
          borrowerName: borrowerName,
          days: 0,
          borrowDaysText: "กำลังถูกยืม",
          borrowDateThai: "-"
        });
      });
    }
  }

  result.sort((a, b) => b.days - a.days);
  if (!skipFsSync) _fsWriteBatch({ borrowed_books: result });
  return result;
}

// ฟังก์ชันลบรายการยืม (บันทึกการคืนหนังสือจากหน้าต่างหนังสือที่ถูกยืม)
function markBookAsReturned(bookId, studentId, borrowerName, staffName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bookSheet = ss.getSheetByName("Books");
  const studentSheet = ss.getSheetByName("Students");
  const logSheet = ss.getSheetByName("Logs");
  
  bookId = String(bookId || '').trim();
  studentId = String(studentId || '').trim();
  borrowerName = String(borrowerName || '').trim();
  staffName = String(staffName || 'เจ้าหน้าที่').trim();

  if (!bookId) return "error:❌ ไม่พบรหัสหนังสือ";

  // 1. ค้นหาแถวหนังสือในชีต Books และป้องกันการคืนซ้ำ
  let bRow = findRow(bookSheet, bookId);
  let bookName = bookId;
  let wasBorrowedInBooks = false;
  if (bRow !== -1) {
    bookName = String(bookSheet.getRange(bRow, 2).getValue() || bookId).trim();
    const sheetStatus = String(bookSheet.getRange(bRow, 4).getValue() || '').trim();
    const totalQty = Math.max(1, Number(bookSheet.getRange(bRow, 6).getValue()) || 1);
    const borrowersStr = String(bookSheet.getRange(bRow, 5).getValue()).trim();
    let borrowers = borrowersStr ? borrowersStr.split(",").map(s => s.trim()).filter(s => s !== "") : [];
    wasBorrowedInBooks = (borrowers.length > 0 || sheetStatus === "ถูกยืม");

    if (!wasBorrowedInBooks) {
      const currentActive = getCurrentlyBorrowedBooks().filter(item => item.bookId === bookId);
      if (currentActive.length === 0) {
        return {
          status: "error",
          msg: "warning:⚠️ หนังสือเล่มนี้ถูกคืนเรียบร้อยแล้ว"
        };
      }
    }
    
    // ลบชื่อหรือรหัสผู้ยืมออกจากรายการผู้ยืม
    let idx = -1;
    if (borrowerName && borrowerName !== "-" && borrowerName !== "ไม่ระบุชื่อ") {
      idx = borrowers.indexOf(borrowerName);
    }
    if (idx === -1 && studentId && studentId !== "-") {
      idx = borrowers.indexOf(studentId);
    }
    if (idx !== -1) {
      borrowers.splice(idx, 1);
    } else if (borrowers.length > 0) {
      borrowers.pop();
    }

    const newAvailable = Math.max(0, totalQty - borrowers.length);
    bookSheet.getRange(bRow, 4).setValue(newAvailable > 0 ? "ว่าง" : "ถูกยืม");
    bookSheet.getRange(bRow, 5).setValue(borrowers.join(", "));
  }

  // 2. ถ้ามีข้อมูลนักเรียน ให้คำนวณคะแนน
  let sRow = -1;
  let finalStudentName = borrowerName;
  if (studentId && studentId !== "-") {
    sRow = findRow(studentSheet, studentId);
  }
  if (sRow === -1 && borrowerName && borrowerName !== "-" && borrowerName !== "ไม่ระบุชื่อ" && studentSheet) {
    const sData = studentSheet.getDataRange().getValues();
    for (let i = 1; i < sData.length; i++) {
      if (String(sData[i][1]).trim() === borrowerName) {
        sRow = i + 1;
        studentId = String(sData[i][0]).trim();
        break;
      }
    }
  }

  let scoreMsg = "";
  if (sRow !== -1 && studentSheet) {
    finalStudentName = String(studentSheet.getRange(sRow, 2).getValue()).trim();
    const lastLog = findLastBorrowLogOptimized(logSheet, bookId, studentId);
    let newScore = Number(studentSheet.getRange(sRow, 4).getValue()) || 0;
    if (lastLog && lastLog.dueDate) {
      const dueDate = new Date(lastLog.dueDate);
      const checkDate = new Date();
      checkDate.setHours(0,0,0,0);
      dueDate.setHours(0,0,0,0);
      if (checkDate <= dueDate) {
        newScore += 10;
        scoreMsg = "(+10 คะแนน)";
      } else {
        newScore -= 5;
        scoreMsg = "(คืนช้า หักคะแนน)";
      }
      studentSheet.getRange(sRow, 4).setValue(Math.max(0, newScore));
    }
  }

  // 3. บันทึกประวัติการคืนลงในชีต Logs
  if (logSheet) {
    const sIdForLog = (studentId && studentId !== "-") ? studentId : "";
    const sNameForLog = (finalStudentName && finalStudentName !== "-" && finalStudentName !== "ไม่ระบุชื่อ") ? finalStudentName : "ผู้ยืมทั่วไป";
    logSheet.appendRow([new Date(), "คืน", sIdForLog, sNameForLog, bookId, "", scoreMsg, staffName]);
  }

  const freshBorrowed = getCurrentlyBorrowedBooks(true);
  const freshLibData = getFullLibraryData(true);
  _fsSyncAfterTransaction(freshLibData, freshBorrowed);

  return {
    status: "success",
    msg: "success:✅ คืนหนังสือสำเร็จเรียบร้อย " + scoreMsg,
    borrowedBooks: freshBorrowed,
    libraryData: freshLibData
  };
}

// ฟังก์ชันดึงรายชื่อนักเรียนทั้งหมดพร้อมชั้นเรียนสำหรับพิมพ์บัตรสมาชิก
function getAllStudentsForCards(skipFsSync) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sSheet = ss.getSheetByName("Students");
  if (!sSheet) return [];
  const sData = sSheet.getDataRange().getValues();
  let list = [];
  for (let i = 1; i < sData.length; i++) {
    let id = String(sData[i][0] || '').trim();
    let name = String(sData[i][1] || '').trim();
    let grade = String(sData[i][2] || '').trim();
    if (id && name) {
      list.push({ id: id, name: name, grade: grade || '-' });
    }
  }
  if (!skipFsSync) _fsWriteBatch({ student_cards: list });
  return list;
}

// ฟังก์ชันดึงรายการหนังสือทั้งหมดสำหรับพิมพ์สติกเกอร์บาร์โค้ดติดสันหนังสือ
function getAllBooksForLabels(skipFsSync) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bSheet = ss.getSheetByName("Books");
  if (!bSheet) return [];
  ensureBookCategoryColumn(bSheet);
  const bData = bSheet.getDataRange().getValues();
  let list = [];
  for (let i = 1; i < bData.length; i++) {
    let id = String(bData[i][0] || '').trim();
    let name = String(bData[i][1] || '').trim();
    let author = String(bData[i][2] || '').trim() || '-';
    let category = String(bData[i][6] || '').trim() || 'ทั่วไป';
    let totalQty = Math.max(1, Number(bData[i][5]) || 1);
    if (id && name) {
      list.push({ id: id, name: name, category: category, author: author, totalQty: totalQty });
    }
  }
  if (!skipFsSync) _fsWriteBatch({ book_labels: list });
  return list;
}

// ==========================================
// 💾 ระบบสำรองข้อมูลอัตโนมัติ (Automated Backup System)
// ==========================================

const BACKUP_SHEET_NAME = "Backups";
const MAX_BACKUP_RECORDS = 30; // เก็บประวัติสำรองข้อมูล 30 รายการล่าสุด

// ฟังก์ชันแปลง Date เป็น วัน เดือน ปี พ.ศ. พร้อมเวลา (dd/mm/yyyy พ.ศ. HH:mm:ss)
function formatThaiDateTimeBE(date) {
  if (!date) return '-';
  const d = new Date(date);
  const day = String(d.getDate()).padStart(2, '0');
  const month = String(d.getMonth() + 1).padStart(2, '0');
  const yearBE = d.getFullYear() + 543;
  const hours = String(d.getHours()).padStart(2, '0');
  const minutes = String(d.getMinutes()).padStart(2, '0');
  const seconds = String(d.getSeconds()).padStart(2, '0');
  return `${day}/${month}/${yearBE} ${hours}:${minutes}:${seconds}`;
}

// ตรวจสอบและดึงชีตสำหรับบันทึกรายการสำรองข้อมูล (Backups)
function getOrCreateBackupLogSheet(ss) {
  let sheet = ss.getSheetByName(BACKUP_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(BACKUP_SHEET_NAME);
    sheet.appendRow(["วันที่/เวลา", "ชื่อไฟล์สำรอง", "ลิงก์ไฟล์", "รหัสไฟล์", "ประเภท", "สถานะ"]);
    sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#D8F3DC");
  }
  return sheet;
}


// 📁 ฟังก์ชันสร้าง/ดึงโฟลเดอร์กลาง "Library System" (พร้อมย้ายชื่อจากโฟลเดอร์เดิมอัตโนมัติโดยไม่สร้างซ้ำ)
let lastDriveFolderError = "";
let lastDriveAuthUrl = "";
function _saveSharedFolderIdProps(props, folderId) {
  if (!props || !folderId) return;
  try { props.setProperty("SHARED_DRIVE_FOLDER_ID", folderId); } catch (e) {}
  try { props.setProperty("WNTK_SHARED_DRIVE_FOLDER_ID", folderId); } catch (e) {}
}

function _resolveOrMigrateLibraryDriveFolder() {
  const props = PropertiesService.getScriptProperties();
  const savedFolderId = props.getProperty("SHARED_DRIVE_FOLDER_ID") || props.getProperty("WNTK_SHARED_DRIVE_FOLDER_ID");
  if (savedFolderId) {
    try {
      const existing = DriveApp.getFolderById(savedFolderId);
      if (existing && !existing.isTrashed()) {
        const curName = existing.getName();
        if (curName === SHARED_DRIVE_FOLDER_NAME || curName === LEGACY_SHARED_DRIVE_FOLDER_NAME) {
          if (curName === LEGACY_SHARED_DRIVE_FOLDER_NAME) {
            try { existing.setName(SHARED_DRIVE_FOLDER_NAME); } catch (e) {}
          }
          _saveSharedFolderIdProps(props, existing.getId());
          return existing;
        }
      }
    } catch (idErr) {}
  }

  const candidateNames = [SHARED_DRIVE_FOLDER_NAME, LEGACY_SHARED_DRIVE_FOLDER_NAME];
  for (let i = 0; i < candidateNames.length; i++) {
    const folders = DriveApp.getFoldersByName(candidateNames[i]);
    while (folders.hasNext()) {
      const f = folders.next();
      if (!f.isTrashed()) {
        if (f.getName() === LEGACY_SHARED_DRIVE_FOLDER_NAME) {
          try { f.setName(SHARED_DRIVE_FOLDER_NAME); } catch (e) {}
        }
        _saveSharedFolderIdProps(props, f.getId());
        return f;
      }
    }
  }

  const newFolder = DriveApp.createFolder(SHARED_DRIVE_FOLDER_NAME);
  try {
    newFolder.setDescription("โฟลเดอร์กลางสำหรับเก็บข้อมูลสำรอง รูปภาพ และเอกสารรายงาน ของระบบห้องสมุด Library System");
    _saveSharedFolderIdProps(props, newFolder.getId());
  } catch (e) {}
  return newFolder;
}

function getOrCreateBackupFolder() {
  lastDriveFolderError = "";
  lastDriveAuthUrl = "";
  try {
    if (typeof DriveApp !== 'undefined') {
      return _resolveOrMigrateLibraryDriveFolder();
    } else {
      lastDriveFolderError = "DriveApp is undefined";
    }
  } catch (e) {
    lastDriveFolderError = e.toString();
    try {
      const authInfo = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL);
      if (authInfo) {
        lastDriveAuthUrl = authInfo.getAuthorizationUrl() || "";
      }
    } catch (authErr) {}
    console.warn("getOrCreateBackupFolder warning:", e);
  }
  return null;
}

// 📂 สร้างหรือดึงโฟลเดอร์ย่อยภายในโฟลเดอร์กลาง Library System
function getOrCreateLibrarySubfolder(subFolderName) {
  const root = getOrCreateBackupFolder();
  if (!root) return null;
  if (!subFolderName) return root;
  try {
    const subs = root.getFoldersByName(subFolderName);
    while (subs.hasNext()) {
      const f = subs.next();
      if (!f.isTrashed()) return f;
    }
    return root.createFolder(subFolderName);
  } catch (e) {
    console.warn("getOrCreateLibrarySubfolder warning:", subFolderName, e);
    return root;
  }
}

function setupLibrarySubfolders() {
  const root = getOrCreateBackupFolder();
  if (!root) {
    return { status: "error", msg: "ไม่สามารถเข้าถึงโฟลเดอร์ Google Drive ได้", driveError: lastDriveFolderError };
  }
  const names = ["ข้อมูลสำรอง", "ไฟล์รายงานกิจกรรม", "ไฟล์เกียรติบัตร", "ไฟล์รายงานสถิติ", "สื่อการเรียนรู้"];
  const folders = {};
  for (let i = 0; i < names.length; i++) {
    const sf = getOrCreateLibrarySubfolder(names[i]);
    if (sf) folders[names[i]] = { id: sf.getId(), url: sf.getUrl() };
  }
  return { status: "success", rootUrl: root.getUrl(), subfolders: folders };
}

function setupWNTKSubfolders() {
  return setupLibrarySubfolders();
}

// ☁️ ฟังก์ชันบันทึกรายงานกิจกรรมหรือเกียรติบัตรเป็นรูปภาพ/PDF ลงโฟลเดอร์ย่อยใน Google Drive
function saveActivityReportToDrive(reportData) {
  try {
    if (!reportData) reportData = {};
    const isCert = !!reportData.isCertificate;
    const defaultTitle = isCert ? "เกียรติบัตร" : "รายงานกิจกรรม";
    const title = (reportData.title || defaultTitle).trim();
    const dateStr = (reportData.date || "").trim();
    const htmlContent = reportData.htmlContent || "";
    const fileType = (reportData.fileType || "pdf").toLowerCase();
    const base64Data = reportData.base64Data || "";

    const now = new Date();
    const timeStamp = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(now.getDate()).padStart(2, '0')}_${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(2, '0')}`;
    const cleanTitle = title.replace(/[\\/:*?"<>|]/g, '_');
    const fileName = isCert ? `${cleanTitle}_${timeStamp}` : `รายงานกิจกรรม_${cleanTitle}_${timeStamp}`;

    const folder = getOrCreateLibrarySubfolder(isCert ? "ไฟล์เกียรติบัตร" : "ไฟล์รายงานกิจกรรม");
    if (!folder) {
      return {
        status: "error",
        msg: "ไม่สามารถเข้าถึงโฟลเดอร์ Google Drive ได้ กรุณาอนุญาตสิทธิ์ Google Drive ใน Apps Script Editor ก่อนครับ" + (lastDriveFolderError ? " (" + lastDriveFolderError + ")" : ""),
        driveError: lastDriveFolderError
      };
    }

    let savedFile;
    let finalFileName = fileName + '.pdf';

    if (base64Data) {
      const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
      const bytes = Utilities.base64Decode(cleanBase64);
      if (fileType === 'image') {
        finalFileName = fileName + '.png';
        const imgBlob = Utilities.newBlob(bytes, 'image/png', finalFileName);
        savedFile = folder.createFile(imgBlob);
      } else {
        finalFileName = fileName + '.pdf';
        const pdfBlob = Utilities.newBlob(bytes, 'application/pdf', finalFileName);
        savedFile = folder.createFile(pdfBlob);
      }
    } else if (htmlContent) {
      finalFileName = fileName + '.pdf';
      const htmlBlob = Utilities.newBlob(htmlContent, 'text/html', fileName + '.html');
      const pdfBlob = htmlBlob.getAs('application/pdf').setName(finalFileName);
      savedFile = folder.createFile(pdfBlob);
    } else {
      finalFileName = fileName + '.txt';
      const textContent = `รายงานกิจกรรม\nชื่อกิจกรรม: ${title}\nวันที่: ${dateStr}\nผู้เข้าร่วม: ${reportData.participants || '-'}\nรายละเอียด:\n${reportData.desc || '-'}`;
      const blob = Utilities.newBlob(textContent, 'text/plain', finalFileName);
      savedFile = folder.createFile(blob);
    }

    try {
      savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(e) {}

    // บันทึกประวัติรายงานกิจกรรมลง Sheet 'ActivityReports' อัตโนมัติ (ยกเว้นเกียรติบัตร)
    if (!reportData.isCertificate) {
      try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const arcSheet = getOrCreateActivityArchiveSheet(ss);
        const typeLabel = fileType === 'image' ? 'รูปภาพ (PNG)' : 'เอกสาร PDF';
        const savedAtStr = formatThaiDateTimeBE(now);
        arcSheet.appendRow([
          dateStr || savedAtStr.split(' ')[0],
          title,
          typeLabel,
          savedFile.getUrl(),
          savedFile.getDownloadUrl(),
          savedFile.getId(),
          savedAtStr
        ]);
      } catch (arcErr) {
        console.warn("Could not log to ActivityReports:", arcErr);
      }
    }

    try {
      const arcRes = getActivityReportArchive(true);
      if (arcRes && arcRes.status === "success") _fsWriteBatch({ activity_archive: arcRes });
    } catch (e) {}

    return {
      status: "success",
      msg: `บันทึกรายงานลง Google Drive เรียบร้อยแล้ว`,
      fileName: finalFileName,
      fileUrl: savedFile.getUrl(),
      downloadUrl: savedFile.getDownloadUrl(),
      folderUrl: folder.getUrl()
    };
  } catch (err) {
    return {
      status: "error",
      msg: "เกิดข้อผิดพลาดในการบันทึกรายงานลง Google Drive: " + err.toString()
    };
  }
}

const CERT_NUMBER_SHEET_NAME = "เลขที่เกียรติบัตร";

function getOrCreateCertNumberSheet(ss) {
  let sheet = ss.getSheetByName(CERT_NUMBER_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CERT_NUMBER_SHEET_NAME);
    sheet.appendRow(["ปี พ.ศ.", "เลขล่าสุดที่ใช้งาน", "รูปแบบเลขล่าสุด", "ประเภทล่าสุด", "จำนวนแผ่น", "อัปเดตล่าสุด"]);
    sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#D8F3DC");
  }
  return sheet;
}

function _formatCertSeqNum(seqNum, width) {
  const w = Math.max(4, parseInt(width, 10) || 4);
  const n = Math.max(0, parseInt(seqNum, 10) || 0);
  return String(n).padStart(w, "0");
}

function _buildCertNumberState(ssArg) {
  const ss = ssArg || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateCertNumberSheet(ss);
  const curYearBE = String(new Date().getFullYear() + 543);
  const lastRow = sheet.getLastRow();
  const byYear = {};
  let latestAny = null;

  if (lastRow > 1) {
    const data = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
    for (let i = 0; i < data.length; i++) {
      const yr = String(data[i][0] || "").trim();
      const rawSeq = parseInt(String(data[i][1] || "").replace(/[^\d]/g, ""), 10) || 0;
      if (!yr || rawSeq <= 0) continue;
      const dispText = String(data[i][2] || "").trim();
      let padWidth = 4;
      const matchDigits = dispText.match(/เลขที่\s*([0-9]+)\//);
      if (matchDigits && matchDigits[1]) {
        padWidth = Math.max(4, matchDigits[1].length);
      }
      const formattedSeq = _formatCertSeqNum(rawSeq, padWidth);
      const fullText = dispText || ("เลขที่ " + formattedSeq + "/" + yr);
      const entry = {
        rowIndex: i + 2,
        yearBE: yr,
        lastNumber: rawSeq,
        lastNumberFormatted: formattedSeq,
        padWidth: padWidth,
        fullText: fullText,
        certType: String(data[i][3] || "").trim(),
        count: Math.max(1, parseInt(data[i][4], 10) || 1),
        updatedAt: String(data[i][5] || "").trim()
      };
      byYear[yr] = entry;
      latestAny = entry;
    }
  }

  const activeLatest = byYear[curYearBE] || latestAny || null;
  return {
    status: "success",
    currentYearBE: curYearBE,
    latest: activeLatest,
    byYear: byYear
  };
}

function getLatestCertificateNumber(skipFsSync) {
  try {
    const state = _buildCertNumberState(SpreadsheetApp.getActiveSpreadsheet());
    if (!skipFsSync && typeof _fsWriteBatch === "function") {
      _fsWriteBatch({ cert_number_state: state });
    }
    return state;
  } catch (err) {
    return { status: "error", msg: "ไม่สามารถอ่านเลขที่เกียรติบัตรได้: " + err.toString() };
  }
}

function saveCertificateNumberUsage(payload) {
  try {
    payload = payload || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrCreateCertNumberSheet(ss);
    const now = new Date();
    const yearBE = String(payload.yearBE || (now.getFullYear() + 543)).trim();
    const lastNum = Math.max(1, parseInt(payload.lastNumber, 10) || 1);
    const padWidth = Math.max(4, parseInt(payload.padWidth, 10) || 4);
    const formattedSeq = _formatCertSeqNum(lastNum, padWidth);
    const fullText = "เลขที่ " + formattedSeq + "/" + yearBE;
    const certType = String(payload.certType || "เกียรติบัตร").trim();
    const count = Math.max(1, parseInt(payload.count, 10) || 1);
    const updatedAt = Utilities.formatDate(now, "GMT+7", "dd/MM/") + (now.getFullYear() + 543) + Utilities.formatDate(now, "GMT+7", " HH:mm");

    let targetRow = -1;
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const years = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < years.length; i++) {
        if (String(years[i][0] || "").trim() === yearBE) {
          targetRow = i + 2;
          break;
        }
      }
    }
    if (targetRow === -1) {
      targetRow = lastRow + 1;
    }

    sheet.getRange(targetRow, 1).setNumberFormat("@");
    sheet.getRange(targetRow, 3).setNumberFormat("@");
    sheet.getRange(targetRow, 1, 1, 6).setValues([[yearBE, lastNum, fullText, certType, count, updatedAt]]);
    SpreadsheetApp.flush();

    const state = _buildCertNumberState(ss);
    if (typeof _fsWriteBatch === "function") {
      _fsWriteBatch({ cert_number_state: state });
    }
    return state;
  } catch (err) {
    return { status: "error", msg: "ไม่สามารถบันทึกเลขที่เกียรติบัตรได้: " + err.toString() };
  }
}

const ARCHIVE_SHEET_NAME = "ActivityReports";

function getOrCreateActivityArchiveSheet(ss) {
  let sheet = ss.getSheetByName(ARCHIVE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(ARCHIVE_SHEET_NAME);
    sheet.appendRow(["วันที่จัดกิจกรรม", "ชื่อกิจกรรม", "ประเภทไฟล์", "ลิงก์เปิดดู", "ลิงก์ดาวน์โหลด", "รหัสไฟล์", "วันเวลาที่บันทึก"]);
    sheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#D8F3DC");
  }
  return sheet;
}

// 📚 ดึงคลังย้อนหลังรายงานกิจกรรม (จาก Sheet + สแกนไฟล์ในโฟลเดอร์ Library System)
function getActivityReportArchive(skipFsSync) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const arcSheet = getOrCreateActivityArchiveSheet(ss);
    const lastRow = arcSheet.getLastRow();
    const items = [];
    const seenIds = {};

    if (lastRow > 1) {
      const data = arcSheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
      for (let i = data.length - 1; i >= 0; i--) {
        const actDate = String(data[i][0] || '').trim();
        const title = String(data[i][1] || '').trim();
        const fileType = String(data[i][2] || 'เอกสาร PDF').trim();
        const fileUrl = String(data[i][3] || '').trim();
        const downloadUrl = String(data[i][4] || fileUrl).trim();
        const fileId = String(data[i][5] || '').trim();
        const savedAt = String(data[i][6] || actDate).trim();
        if (title && fileUrl) {
          if (fileId) seenIds[fileId] = true;
          items.push({
            rowIndex: i + 2,
            activityDate: actDate,
            title: title,
            fileType: fileType,
            fileUrl: fileUrl,
            downloadUrl: downloadUrl,
            fileId: fileId,
            savedAt: savedAt
          });
        }
      }
    }

    // สแกนไฟล์รายงานกิจกรรมในโฟลเดอร์ย่อย "ไฟล์รายงานกิจกรรม" และโฟลเดอร์หลักเพิ่มเติม
    let folderUrl = "https://drive.google.com/drive/my-drive";
    try {
      const subFolder = getOrCreateLibrarySubfolder("ไฟล์รายงานกิจกรรม");
      const rootFolder = getOrCreateBackupFolder();
      if (subFolder) folderUrl = subFolder.getUrl();
      else if (rootFolder) folderUrl = rootFolder.getUrl();

      const foldersToScan = [];
      if (subFolder) foldersToScan.push(subFolder);
      if (rootFolder && (!subFolder || rootFolder.getId() !== subFolder.getId())) foldersToScan.push(rootFolder);

      for (let fi = 0; fi < foldersToScan.length; fi++) {
        const files = foldersToScan[fi].getFiles();
        while (files.hasNext()) {
          const f = files.next();
          if (f.isTrashed()) continue;
          const fId = f.getId();
          const fName = f.getName() || '';
          if (seenIds[fId]) continue;
          if (!fName.startsWith("รายงานกิจกรรม_")) continue;

          const mime = f.getMimeType() || '';
          const isImg = mime.includes('image') || fName.toLowerCase().endsWith('.png') || fName.toLowerCase().endsWith('.jpg');
          const cleanTitle = fName.replace(/^รายงานกิจกรรม_/, '').replace(/_\d{8}_\d{4}\.(pdf|png|jpg|jpeg)$/i, '').replace(/\.(pdf|png|jpg|jpeg)$/i, '');
          const createdStr = formatThaiDateTimeBE(f.getDateCreated());
          items.push({
            rowIndex: -1,
            activityDate: createdStr.split(' ')[0],
            title: cleanTitle || fName,
            fileType: isImg ? 'รูปภาพ (PNG)' : 'เอกสาร PDF',
            fileUrl: f.getUrl(),
            downloadUrl: f.getDownloadUrl(),
            fileId: fId,
            savedAt: createdStr
          });
          seenIds[fId] = true;
        }
      }
    } catch (driveErr) {
      console.warn("Scan archive folder warning:", driveErr);
    }

    const arcPayload = {
      status: "success",
      folderUrl: folderUrl,
      items: items
    };
    if (!skipFsSync) _fsWriteBatch({ activity_archive: arcPayload });
    return arcPayload;
  } catch (err) {
    return {
      status: "error",
      msg: "ไม่สามารถโหลดคลังรายงานได้: " + err.toString(),
      items: []
    };
  }
}

// 🗑️ ลบรายการคลังย้อนหลังรายงานกิจกรรม
function deleteActivityReportArchive(fileId, rowIndex) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const arcSheet = getOrCreateActivityArchiveSheet(ss);
    const fId = String(fileId || '').trim();

    if (fId) {
      const lastRow = arcSheet.getLastRow();
      if (lastRow > 1) {
        const data = arcSheet.getRange(2, 1, lastRow - 1, 7).getValues();
        for (let i = data.length - 1; i >= 0; i--) {
          if (String(data[i][5] || '').trim() === fId) {
            arcSheet.deleteRow(i + 2);
          }
        }
      }
      try {
        if (typeof DriveApp !== 'undefined') {
          const file = DriveApp.getFileById(fId);
          if (file) file.setTrashed(true);
        }
      } catch (e) {}
    } else if (rowIndex && Number(rowIndex) > 1) {
      arcSheet.deleteRow(Number(rowIndex));
    }

    try {
      const arcRes = getActivityReportArchive(true);
      if (arcRes && arcRes.status === "success") _fsWriteBatch({ activity_archive: arcRes });
    } catch (e) {}
    return { status: "success", msg: "ลบรายงานออกจากคลังเรียบร้อยแล้ว" };
  } catch (err) {
    return { status: "error", msg: "เกิดข้อผิดพลาดในการลบรายงาน: " + err.toString() };
  }
}

// ==========================================
// 🖼️ คลังเอกสาร: ระบบสื่อการเรียนรู้ (แยกโฟลเดอร์ตามหมวดหมู่ใน Google Drive)
// ==========================================

const MEDIA_SHEET_NAME = "LearningMedia";

function getOrCreateLearningMediaSheet(ss) {
  let sheet = ss.getSheetByName(MEDIA_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(MEDIA_SHEET_NAME);
    sheet.appendRow(["ชื่อสื่อ/เอกสาร", "หมวดหมู่", "ประเภทไฟล์", "ลิงก์เปิดดู", "ลิงก์ดาวน์โหลด", "รหัสไฟล์", "วันเวลาที่บันทึก"]);
    sheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#D8F3DC");
  }
  return sheet;
}

function getOrCreateMediaCategoryFolder(category) {
  const mediaRoot = getOrCreateLibrarySubfolder("สื่อการเรียนรู้");
  if (!mediaRoot) return null;
  const cleanCat = String(category || '').trim() || "ทั่วไป";
  try {
    const subs = mediaRoot.getFoldersByName(cleanCat);
    while (subs.hasNext()) {
      const f = subs.next();
      if (!f.isTrashed()) return f;
    }
    return mediaRoot.createFolder(cleanCat);
  } catch (e) {
    console.warn("getOrCreateMediaCategoryFolder warning:", e);
    return mediaRoot;
  }
}

function saveLearningMediaToDrive(mediaData) {
  try {
    if (!mediaData) mediaData = {};
    const title = String(mediaData.title || '').trim();
    const category = String(mediaData.category || '').trim() || "ทั่วไป";
    const rawFileName = String(mediaData.fileName || '').trim();
    const mimeType = String(mediaData.mimeType || 'image/png').trim();
    const base64Data = String(mediaData.base64Data || '').trim();

    if (!title) return { status: "error", msg: "กรุณาระบุชื่อสื่อการเรียนรู้ครับ" };
    if (!base64Data) return { status: "error", msg: "กรุณาเลือกไฟล์รูปภาพหรือเอกสารก่อนบันทึกครับ" };

    const catFolder = getOrCreateMediaCategoryFolder(category);
    if (!catFolder) {
      return {
        status: "error",
        msg: "ไม่สามารถเข้าถึงโฟลเดอร์ Google Drive ได้ กรุณาอนุญาตสิทธิ์ Google Drive ก่อนครับ" + (lastDriveFolderError ? " (" + lastDriveFolderError + ")" : "")
      };
    }

    let ext = "png";
    if (mimeType.includes("jpeg") || mimeType.includes("jpg")) ext = "jpg";
    else if (mimeType.includes("pdf")) ext = "pdf";
    else if (mimeType.includes("webp")) ext = "webp";
    else if (rawFileName.includes(".")) ext = rawFileName.split(".").pop().toLowerCase();

    const now = new Date();
    const ts = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(now.getDate()).padStart(2, '0')}_${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(2, '0')}${String(now.getSeconds()).padStart(2, '0')}`;
    const safeTitle = title.replace(/[\\/:*?"<>|]/g, '_');
    const finalFileName = `${safeTitle}_${ts}.${ext}`;

    const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
    const bytes = Utilities.base64Decode(cleanBase64);
    const blob = Utilities.newBlob(bytes, mimeType, finalFileName);
    const savedFile = catFolder.createFile(blob);

    try {
      savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {}

    const fileId = savedFile.getId();
    const fileUrl = savedFile.getUrl();
    const downloadUrl = savedFile.getDownloadUrl();
    const savedAtStr = formatThaiDateTimeBE(now);
    const typeLabel = mimeType.includes("pdf") ? "เอกสาร PDF" : "รูปภาพ (" + ext.toUpperCase() + ")";

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mSheet = getOrCreateLearningMediaSheet(ss);
    mSheet.appendRow([title, category, typeLabel, fileUrl, downloadUrl, fileId, savedAtStr]);
    try {
      const mediaRes = getLearningMediaList(true);
      if (mediaRes && mediaRes.status === "success") _fsWriteBatch({ learning_media: mediaRes });
    } catch (e) {}

    return {
      status: "success",
      msg: `บันทึกสื่อ "${title}" ลงหมวดหมู่ "${category}" เรียบร้อยแล้วครับ`,
      fileName: finalFileName,
      fileUrl: fileUrl,
      downloadUrl: downloadUrl,
      folderUrl: catFolder.getUrl(),
      fileId: fileId
    };
  } catch (err) {
    return {
      status: "error",
      msg: "เกิดข้อผิดพลาดในการบันทึกสื่อการเรียนรู้: " + err.toString()
    };
  }
}

function getLearningMediaList(skipFsSync) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mSheet = getOrCreateLearningMediaSheet(ss);
    const lastRow = mSheet.getLastRow();

    const items = [];
    const seenIds = {};
    const catSet = {};

    if (lastRow > 1) {
      const data = mSheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
      for (let i = data.length - 1; i >= 0; i--) {
        const title = String(data[i][0] || '').trim();
        const category = String(data[i][1] || 'ทั่วไป').trim();
        const fileType = String(data[i][2] || 'รูปภาพ').trim();
        const fileUrl = String(data[i][3] || '').trim();
        const downloadUrl = String(data[i][4] || fileUrl).trim();
        const fileId = String(data[i][5] || '').trim();
        const savedAt = String(data[i][6] || '').trim();
        if (category) catSet[category] = true;
        if (title && fileUrl) {
          if (fileId) seenIds[fileId] = true;
          items.push({
            rowIndex: i + 2,
            title: title,
            category: category,
            fileType: fileType,
            fileUrl: fileUrl,
            downloadUrl: downloadUrl,
            previewUrl: fileId ? (`https://lh3.googleusercontent.com/d/${fileId}`) : fileUrl,
            fileId: fileId,
            savedAt: savedAt
          });
        }
      }
    }

    let folderUrl = "https://drive.google.com/drive/my-drive";
    try {
      const mediaRoot = getOrCreateLibrarySubfolder("สื่อการเรียนรู้");
      if (mediaRoot) {
        folderUrl = mediaRoot.getUrl();
        const subFolders = mediaRoot.getFolders();
        while (subFolders.hasNext()) {
          const sf = subFolders.next();
          if (sf.isTrashed()) continue;
          const catName = sf.getName() || 'ทั่วไป';
          catSet[catName] = true;
          const files = sf.getFiles();
          while (files.hasNext()) {
            const f = files.next();
            if (f.isTrashed()) continue;
            const fId = f.getId();
            if (seenIds[fId]) continue;
            const fName = f.getName() || '';
            const mime = f.getMimeType() || '';
            const isPdf = mime.includes('pdf') || fName.toLowerCase().endsWith('.pdf');
            const cleanTitle = fName.replace(/_\d{8}_\d{6}\.[^.]+$/i, '').replace(/\.[^.]+$/i, '');
            items.push({
              rowIndex: -1,
              title: cleanTitle || fName,
              category: catName,
              fileType: isPdf ? 'เอกสาร PDF' : 'รูปภาพ',
              fileUrl: f.getUrl(),
              downloadUrl: f.getDownloadUrl(),
              previewUrl: `https://lh3.googleusercontent.com/d/${fId}`,
              fileId: fId,
              savedAt: formatThaiDateTimeBE(f.getDateCreated())
            });
            seenIds[fId] = true;
          }
        }
      }
    } catch (driveErr) {
      console.warn("Scan learning media folder warning:", driveErr);
    }

    const categories = Object.keys(catSet).sort();
    const mediaPayload = {
      status: "success",
      folderUrl: folderUrl,
      categories: categories,
      items: items
    };
    if (!skipFsSync) _fsWriteBatch({ learning_media: mediaPayload });
    return mediaPayload;
  } catch (err) {
    return {
      status: "error",
      msg: "ไม่สามารถโหลดคลังสื่อการเรียนรู้ได้: " + err.toString(),
      categories: [],
      items: []
    };
  }
}

function deleteLearningMediaItem(fileId, rowIndex) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mSheet = getOrCreateLearningMediaSheet(ss);
    const fId = String(fileId || '').trim();

    if (fId) {
      const lastRow = mSheet.getLastRow();
      if (lastRow > 1) {
        const data = mSheet.getRange(2, 1, lastRow - 1, 7).getValues();
        for (let i = data.length - 1; i >= 0; i--) {
          if (String(data[i][5] || '').trim() === fId) {
            mSheet.deleteRow(i + 2);
          }
        }
      }
      try {
        if (typeof DriveApp !== 'undefined') {
          const file = DriveApp.getFileById(fId);
          if (file) file.setTrashed(true);
        }
      } catch (e) {}
    } else if (rowIndex && Number(rowIndex) > 1) {
      mSheet.deleteRow(Number(rowIndex));
    }

    try {
      const mediaRes = getLearningMediaList(true);
      if (mediaRes && mediaRes.status === "success") _fsWriteBatch({ learning_media: mediaRes });
    } catch (e) {}
    return { status: "success", msg: "ลบสื่อการเรียนรู้เรียบร้อยแล้วครับ" };
  } catch (err) {
    return { status: "error", msg: "เกิดข้อผิดพลาดในการลบสื่อ: " + err.toString() };
  }
}

// 📊 ฟังก์ชันบันทึกรายงานสถิติ (PDF) ลงโฟลเดอร์กลาง Library System ใน Google Drive
function saveStatsPdfToDrive(reportData) {
  try {
    if (!reportData) reportData = {};
    const suffix = (reportData.filenameSuffix || "ทั้งหมด").replace(/[\\/:*?"<>|]/g, '_');
    const htmlContent = reportData.htmlContent || "";
    const base64Data = reportData.base64Data || "";

    const now = new Date();
    const timeStamp = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(now.getDate()).padStart(2, '0')}_${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(2, '0')}`;
    const fileName = `รายงานสถิติห้องสมุด_${suffix}_${timeStamp}`;

    const folder = getOrCreateLibrarySubfolder("ไฟล์รายงานสถิติ");
    if (!folder) {
      return {
        status: "error",
        msg: "ไม่สามารถเข้าถึงโฟลเดอร์ Google Drive ได้ กรุณาอนุญาตสิทธิ์ Google Drive ใน Apps Script ก่อนครับ" + (lastDriveFolderError ? " (" + lastDriveFolderError + ")" : ""),
        driveError: lastDriveFolderError,
        authUrl: lastDriveAuthUrl
      };
    }

    let savedFile;
    const finalFileName = fileName + '.pdf';
    if (base64Data) {
      const cleanBase64 = base64Data.includes(',') ? base64Data.split(',')[1] : base64Data;
      const bytes = Utilities.base64Decode(cleanBase64);
      const pdfBlob = Utilities.newBlob(bytes, 'application/pdf', finalFileName);
      savedFile = folder.createFile(pdfBlob);
    } else if (htmlContent) {
      const htmlBlob = Utilities.newBlob(htmlContent, 'text/html', fileName + '.html');
      const pdfBlob = htmlBlob.getAs('application/pdf').setName(finalFileName);
      savedFile = folder.createFile(pdfBlob);
    } else {
      return { status: "error", msg: "ไม่มีข้อมูลสำหรับสร้างไฟล์ PDF" };
    }

    try {
      savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(e) {}

    return {
      status: "success",
      msg: `บันทึกรายงานสถิติลง Google Drive เรียบร้อยแล้ว`,
      fileName: finalFileName,
      fileUrl: savedFile.getUrl(),
      downloadUrl: savedFile.getDownloadUrl(),
      folderUrl: folder.getUrl()
    };
  } catch (err) {
    return {
      status: "error",
      msg: "เกิดข้อผิดพลาดในการบันทึกรายงานสถิติลง Google Drive: " + err.toString()
    };
  }
}

// สร้างไฟล์สำรองข้อมูล (Full Spreadsheet Snapshot) คัดลอกทุกชีต (Books, Students, Logs, Staff)
// โดยจะลบไฟล์สำรองเดิมใน Google Drive และสำรองทับไฟล์เดิมเสมอ
function createLibraryBackup(triggerType) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();
    const thaiDateStr = formatThaiDateTimeBE(now);
    const day = String(now.getDate()).padStart(2, '0');
    const month = String(now.getMonth() + 1).padStart(2, '0');
    const yearBE = now.getFullYear() + 543;
    const hours = String(now.getHours()).padStart(2, '0');
    const minutes = String(now.getMinutes()).padStart(2, '0');
    const seconds = String(now.getSeconds()).padStart(2, '0');
    const timestamp = `${yearBE}${month}${day}_${hours}${minutes}${seconds}`;
    const backupName = `Backup_Library_System_${timestamp}`;

    // 1. ลบไฟล์สำรองเดิมใน Google Drive และล้างประวัติเดิมเพื่อสำรองทับไฟล์เดิม
    const logSheet = getOrCreateBackupLogSheet(ss);
    const lastRow = logSheet.getLastRow();
    if (lastRow > 1) {
      const oldData = logSheet.getRange(2, 1, lastRow - 1, 6).getValues();
      for (let i = 0; i < oldData.length; i++) {
        const oldFileId = String(oldData[i][3] || '').trim();
        if (oldFileId) {
          try {
            if (typeof DriveApp !== 'undefined') {
              const oldFile = DriveApp.getFileById(oldFileId);
              if (oldFile) oldFile.setTrashed(true);
            }
          } catch(e) {
            console.warn("Could not trash old backup file:", e);
          }
        }
      }
      logSheet.deleteRows(2, lastRow - 1);
    }

    // 2. สร้าง Google Spreadsheet ไฟล์ใหม่สำหรับเก็บสำรองข้อมูล
    const newSs = SpreadsheetApp.create(backupName);
    const newSsId = newSs.getId();
    const newSsUrl = newSs.getUrl();
    const defaultSheet = newSs.getSheets()[0];

    // 3. คัดลอกทุกชีตในระบบ (ยกเว้นชีต Backups เอง)
    const sheets = ss.getSheets();
    for (let i = 0; i < sheets.length; i++) {
      const s = sheets[i];
      if (s.getName() !== BACKUP_SHEET_NAME) {
        const copied = s.copyTo(newSs);
        copied.setName(s.getName());
      }
    }

    // ลบ Sheet1 เริ่มต้นของ Spreadsheet ใหม่
    if (newSs.getSheets().length > 1) {
      newSs.deleteSheet(defaultSheet);
    }

    // 4. ย้ายเข้าโฟลเดอร์ย่อย "ข้อมูลสำรอง" ใน Library System
    let folderUrl = "https://drive.google.com/drive/my-drive";
    try {
      if (typeof DriveApp !== 'undefined') {
        const folder = getOrCreateLibrarySubfolder("ข้อมูลสำรอง");
        if (folder) {
          folderUrl = folder.getUrl();
          const file = DriveApp.getFileById(newSsId);
          if (file) {
            if (typeof file.moveTo === 'function') {
              file.moveTo(folder);
            } else {
              folder.addFile(file);
              try { DriveApp.getRootFolder().removeFile(file); } catch(e) {}
            }
          }
        }
      }
    } catch (driveErr) {
      lastDriveFolderError = lastDriveFolderError || driveErr.toString();
      console.warn("Could not move backup file to folder:", driveErr);
    }

    // 5. บันทึกประวัติไฟล์สำรองใหม่ลงชีต Backups (มีไฟล์ปัจจุบัน 1 ไฟล์เสมอ)
    logSheet.appendRow([
      thaiDateStr,
      backupName,
      newSsUrl,
      newSsId,
      triggerType || "กำหนดเอง (Manual)",
      "สำเร็จ"
    ]);

    return {
      status: "success",
      msg: `สำรองข้อมูลทับไฟล์เดิมสำเร็จเรียบร้อย (${thaiDateStr})`,
      fileName: backupName,
      fileUrl: newSsUrl,
      folderUrl: folderUrl,
      driveError: lastDriveFolderError,
      time: thaiDateStr
    };
  } catch (err) {
    return {
      status: "error",
      msg: "เกิดข้อผิดพลาดในการสำรองข้อมูล: " + err.toString()
    };
  }
}

// ฟังก์ชันลบไฟล์สำรองข้อมูลที่เลือก
function deleteLibraryBackup(fileId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = getOrCreateBackupLogSheet(ss);
    const lastRow = logSheet.getLastRow();
    fileId = String(fileId || '').trim();
    if (!fileId) return { status: "error", msg: "ไม่พบรหัสไฟล์สำรอง" };
    
    let deletedName = "";
    if (lastRow > 1) {
      const data = logSheet.getRange(2, 1, lastRow - 1, 6).getValues();
      for (let i = data.length - 1; i >= 0; i--) {
        const rowFileId = String(data[i][3] || '').trim();
        if (rowFileId === fileId) {
          deletedName = String(data[i][1] || '').trim();
          logSheet.deleteRow(i + 2);
        }
      }
    }
    
    try {
      if (typeof DriveApp !== 'undefined' && fileId) {
        const file = DriveApp.getFileById(fileId);
        if (file) file.setTrashed(true);
      }
    } catch (driveErr) {
      console.warn("DriveApp trash warning:", driveErr);
    }
    
    return { 
      status: "success", 
      msg: `ลบไฟล์สำรอง ${deletedName ? '"' + deletedName + '"' : ''} เรียบร้อยแล้ว` 
    };
  } catch (err) {
    return { 
      status: "error", 
      msg: "เกิดข้อผิดพลาดในการลบไฟล์สำรอง: " + err.toString() 
    };
  }
}

// ดึงข้อมูลประวัติการสำรองข้อมูลและสถานะระบบ
function getLibraryBackupInfo() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = getOrCreateBackupLogSheet(ss);
    const lastRow = logSheet.getLastRow();
    
    let backups = [];
    if (lastRow > 1) {
      const data = logSheet.getRange(2, 1, lastRow - 1, 6).getValues();
      for (let i = data.length - 1; i >= 0; i--) {
        const dateStr = String(data[i][0] || '').trim();
        const name = String(data[i][1] || '').trim();
        const url = String(data[i][2] || '').trim();
        const fileId = String(data[i][3] || '').trim();
        const type = String(data[i][4] || 'อัตโนมัติ').trim();
        if (name && url) {
          backups.push({
            name: name,
            createdAt: dateStr,
            url: url,
            fileId: fileId,
            type: type,
            size: "Google Sheets"
          });
        }
        if (backups.length >= 15) break;
      }
    }

    // ตรวจสอบว่าวันนี้มีการสำรองข้อมูลแล้วหรือยัง (สำหรับ Auto Backup Daily Check)
    const today = new Date();
    const todayDay = String(today.getDate()).padStart(2, '0');
    const todayMonth = String(today.getMonth() + 1).padStart(2, '0');
    const todayYearBE = String(today.getFullYear() + 543);
    const todayPrefix = `${todayDay}/${todayMonth}/${todayYearBE}`;
    
    let backedUpToday = false;
    if (backups.length > 0 && backups[0].createdAt.startsWith(todayPrefix)) {
      backedUpToday = true;
    }

    let folderUrl = "https://drive.google.com/drive/my-drive";
    try {
      if (typeof DriveApp !== 'undefined') {
        const folder = getOrCreateLibrarySubfolder("ข้อมูลสำรอง");
        if (folder) folderUrl = folder.getUrl();
      }
    } catch(e) {}

    return {
      status: "success",
      folderUrl: folderUrl,
      folderName: SHARED_DRIVE_FOLDER_NAME,
      driveError: lastDriveFolderError,
      authUrl: lastDriveAuthUrl,
      hasAutoTrigger: true,
      triggerSchedule: "ทำงานเมื่อล็อกอินเข้าใช้งานครั้งแรกของวัน",
      maxFiles: 1,
      totalBackups: Math.max(0, lastRow - 1),
      backedUpToday: backedUpToday,
      backups: backups
    };
  } catch (err) {
    return {
      status: "error",
      msg: "ไม่สามารถดึงข้อมูลสำรอง: " + err.toString(),
      folderUrl: "https://drive.google.com/drive/my-drive",
      hasAutoTrigger: true,
      backups: []
    };
  }
}

// ตรวจสอบและสำรองข้อมูลอัตโนมัติประจำวันเมื่อเจ้าหน้าที่ล็อกอิน
function checkAndAutoBackupOnLogin() {
  try {
    const today = new Date();
    const todayDay = String(today.getDate()).padStart(2, '0');
    const todayMonth = String(today.getMonth() + 1).padStart(2, '0');
    const todayYearBE = String(today.getFullYear() + 543);
    const todayPrefix = `${todayDay}/${todayMonth}/${todayYearBE}`;

    const cache = CacheService.getScriptCache();
    if (cache.get("AUTO_BACKUP_DONE_" + todayPrefix) === "1") {
      return; // วันนี้ตรวจสอบแล้ว ลดเวลาเปิดชีต Backups ซ้ำ
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = getOrCreateBackupLogSheet(ss);
    const lastRow = logSheet.getLastRow();

    if (lastRow > 1) {
      const lastDate = String(logSheet.getRange(lastRow, 1).getDisplayValue() || '').trim();
      if (lastDate.startsWith(todayPrefix)) {
        try { cache.put("AUTO_BACKUP_DONE_" + todayPrefix, "1", 21600); } catch (e) {}
        return; // วันนี้สำรองข้อมูลไปแล้ว
      }
    }
    // วันนี้ยังไม่มีการสำรองข้อมูล ให้สร้างสแนปช็อตอัตโนมัติ
    createLibraryBackup("อัตโนมัติประจำวัน (Daily Auto)");
    try { cache.put("AUTO_BACKUP_DONE_" + todayPrefix, "1", 21600); } catch (e) {}
  } catch (e) {
    console.error("Auto backup on login check failed:", e);
  }
}

// ฟังก์ชันสำหรับเรียกใช้งานโดยอัตโนมัติจาก Time-driven Trigger หรือ Event
function autoLibraryBackupDailyTrigger() {
  createLibraryBackup("อัตโนมัติ (Daily Trigger)");
}

// ฟังก์ชัน API รับ request จากหน้าเว็บภายนอก
function doPost(e) {
  try {
    var contents = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var data = JSON.parse(contents);
    var action = data.action;
    var args = data.args || [];
    
    var fn = (typeof globalThis !== 'undefined' && typeof globalThis[action] === 'function') 
             ? globalThis[action] 
             : (typeof this[action] === 'function' ? this[action] : null);

    if (!fn) {
      return ContentService.createTextOutput(JSON.stringify({ 
        error: "ไม่พบฟังก์ชัน: " + action 
      })).setMimeType(ContentService.MimeType.JSON);
    }

    var result = fn.apply(null, args);
    return ContentService.createTextOutput(JSON.stringify(result !== undefined ? result : { status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ 
      error: "Error: " + err.toString() 
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
