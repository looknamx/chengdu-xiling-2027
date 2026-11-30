/**
 * Chengdu & Xiling Trip Planner — Live Google Sheets Web App
 * แก้ไขได้ทั้งจากหน้า Web App (ซิงก์ลง Google Sheet ทันที) และแก้จากใน Google Sheet (ซิงก์ขึ้น Web App ทันที)
 */

var SPREADSHEET_ID = '1uNOZUtT1uLJCEiWSNGtSoy6WasAz_zLkuhlLKBhouuk'; // ผูกกับไฟล์ Google Sheet ทริปเฉิงตูของคุณโดยตรง

function getSS_() {
  return SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * หาแถวว่างแถวแรกจริงๆ ในชีต (ไม่โดนหลอกด้วยช่อง Checkbox ว่างๆ ด้านล่าง)
 */
function findNextEmptyRow_(sheet, keyCols) {
  var last = sheet.getLastRow();
  if (last < 2) return 2;
  var maxCol = Math.max.apply(null, keyCols);
  var vals = sheet.getRange(2, 1, last - 1, maxCol).getValues();
  for (var i = 0; i < vals.length; i++) {
    var hasContent = keyCols.some(c => String(vals[i][c - 1] || '').trim() !== '');
    if (!hasContent) return i + 2;
  }
  return last + 1;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : '';
  if (action) {
    try {
      if (action === 'getTripData') {
        return jsonResponse_({ ok: true, data: getTripData() });
      }
      if (action === 'fetchLiveFlightStatus') {
        return jsonResponse_({ ok: true, data: fetchLiveFlightStatus(e.parameter.flightIata || '') });
      }
      if (action === 'ping') {
        return jsonResponse_({ ok: true, ts: new Date().toISOString() });
      }
      return jsonResponse_({ ok: false, error: 'Unknown GET action: ' + action });
    } catch (err) {
      return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
    }
  }

  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Chengdu & Xiling Trip Planner 🐼🏂')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, viewport-fit=cover')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (htmlErr) {
    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><head><meta charset="utf-8"><meta http-equiv="refresh" content="0;url=https://looknamx.github.io/chengdu-xiling-2027/"></head>' +
      '<body style="font-family:sans-serif;padding:24px;text-align:center;">กำลังเปิดหน้าเว็บ <a href="https://looknamx.github.io/chengdu-xiling-2027/">Chengdu & Xiling Trip 2027 (GitHub Pages)</a>...</body></html>'
    );
  }
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var action = String(body.action || '');
    var data;

    if (action === 'getTripData') {
      data = getTripData();
    } else if (action === 'fetchLiveFlightStatus') {
      data = fetchLiveFlightStatus(body.flightIata || '');
    } else if (action === 'updateFlightSettings') {
      data = updateFlightSettings(body.payload || {});
    } else if (action === 'saveSettingsPairs') {
      data = saveSettingsPairs(body.payload || {});
    } else if (action === 'toggleScheduleDone') {
      data = toggleScheduleDone(body.rowIndex, body.done);
    } else if (action === 'addScheduleItem') {
      data = addScheduleItem(body.payload || {});
    } else if (action === 'updateScheduleItem') {
      data = updateScheduleItem(body.payload || {});
    } else if (action === 'deleteScheduleItem') {
      data = deleteScheduleItem(body.rowIndex);
    } else if (action === 'addExpenseItem') {
      data = addExpenseItem(body.payload || {});
    } else if (action === 'updateExpenseItem') {
      data = updateExpenseItem(body.payload || {});
    } else if (action === 'deleteExpenseItem') {
      data = deleteExpenseItem(body.rowIndex);
    } else {
      return jsonResponse_({ ok: false, error: 'Unknown POST action: ' + action });
    }

    return jsonResponse_({ ok: true, data: data });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function saveSettingsPairs(payload) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Settings');
  if (!sheet) throw new Error('ไม่พบชีต Settings');
  var lastRow = sheet.getLastRow();
  var keys = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function(r) { return String(r[0] || '').trim(); }) : [];
  Object.keys(payload || {}).forEach(function(k) {
    if (!k || k === 'flightApiKey' && payload[k] === '__KEEP__') return;
    var val = String(payload[k] === undefined || payload[k] === null ? '' : payload[k]);
    var idx = keys.indexOf(k);
    if (idx >= 0) {
      var cell = sheet.getRange(idx + 2, 2);
      cell.setNumberFormat('@');
      cell.setValue(val);
    } else {
      var next = sheet.getLastRow() + 1;
      sheet.getRange(next, 2).setNumberFormat('@');
      sheet.getRange(next, 1, 1, 2).setValues([[k, val]]);
      keys.push(k);
    }
  });
  return getTripData();
}

/**
 * ดึงข้อมูลสดจากทั้ง 3 ชีต (Settings, Schedule, Expenses)
 */
function getTripData() {
  var ss = getSS_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Bangkok';

  // 1. Settings
  var settings = {
    tripTitle: 'Chengdu & Xiling Trip 2027 🐼🏂',
    subtitle: '22 – 28 Jan 2027 · เฉิงตู & ภูเขาหิมะซีหลิง (4 คน)',
    cnyRate: 4.85,
    travelers: 4,
    chengduHotel: 'Jianguo Puyin Hotel Chengdu Taikoo Li Chunxi Road',
    chengduHotelCn: '煕璞·隐逸文化酒店(成都春熙路太古里店)',
    xilingHotel: 'โรงแรมบนเขา Xiling Snow Mountain',
    xilingHotelCn: '西岭雪山映雪酒店',
    airline: 'Thai AirAsia',
    bookingCode: 'PDH6NZ',
    baggageInfo: 'Cabin Baggage 7kg · Economy · Direct',
    outboundFlight: 'FD562',
    outboundDate: '2027-01-22',
    outboundTime: '22:10 -> 02:00 (+1)',
    outboundRoute: 'DMK (Terminal 1) -> TFU (Terminal 1)',
    returnFlight: 'FD563',
    returnDate: '2027-01-28',
    returnTime: '02:50 -> 04:55',
    returnRoute: 'TFU (Terminal 1) -> DMK (Terminal 1)',
    hasFlightApiKey: false,
    docsFolderUrl: ''
  };

  var settingsSheet = ss.getSheetByName('Settings');
  if (settingsSheet && settingsSheet.getLastRow() >= 2) {
    var sRange = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2);
    var sRows = sRange.getValues();
    var sDisp = sRange.getDisplayValues();
    sRows.forEach(([key, val], idx) => {
      var k = String(key || '').trim();
      if (!k) return;
      if (k === 'flightApiKey') {
        settings.hasFlightApiKey = String(val || '').trim().length > 5;
        return; // ไม่ส่ง raw key ออกไปหน้าเว็บ
      }
      if (k === 'cnyRate' || k === 'travelers') {
        var num = parseFloat(val);
        if (!isNaN(num) && num > 0) settings[k] = num;
      } else if (val instanceof Date && !isNaN(val.getTime())) {
        settings[k] = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
      } else if (val !== '' && val !== null) {
        settings[k] = String(sDisp[idx][1] || val).trim();
      }
    });
  }

  // 2. Schedule
  var schedule = [];
  var schedSheet = ss.getSheetByName('Schedule');
  if (schedSheet && schedSheet.getLastRow() >= 2) {
    var numRows = schedSheet.getLastRow() - 1;
    var numCols = Math.max(12, schedSheet.getLastColumn());
    var range = schedSheet.getRange(2, 1, numRows, numCols);
    var values = range.getValues();
    var displayValues = range.getDisplayValues();
    var rtGrid = null;
    try {
      rtGrid = range.getRichTextValues();
    } catch (e) {}

    values.forEach((row, idx) => {
      var title = String(row[4] || '').trim();
      var rawDate = row[0];
      if (!title && !rawDate) return;

      var dateIso = '';
      var dateLabel = '';
      if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
        dateIso = Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd');
        dateLabel = Utilities.formatDate(rawDate, tz, 'dd MMM');
      } else if (rawDate) {
        dateIso = String(displayValues[idx][0] || rawDate).trim();
        dateLabel = dateIso;
      }

      var timeStr = String(displayValues[idx][3] || '').trim();

      var mapUrl = String(row[7] || '').trim();
      if ((!mapUrl || !/^https?:\/\//i.test(mapUrl)) && rtGrid && rtGrid[idx]) {
        try {
          var rtLinkH = rtGrid[idx][7] && rtGrid[idx][7].getLinkUrl();
          var rtLinkE = rtGrid[idx][4] && rtGrid[idx][4].getLinkUrl();
          mapUrl = rtLinkH || rtLinkE || '';
        } catch (e) {}
      }

      var doneVal = row[10];
      var done =
        doneVal === true ||
        String(doneVal).toUpperCase() === 'TRUE' ||
        String(doneVal).trim() === '✓' ||
        String(doneVal).trim() === '1';

      var imageUrl = String(row[11] || '').trim();
      if ((!imageUrl || !/^https?:\/\//i.test(imageUrl)) && rtGrid && rtGrid[idx]) {
        try {
          var rtLinkL = rtGrid[idx][11] && rtGrid[idx][11].getLinkUrl();
          imageUrl = rtLinkL || '';
        } catch (e) {}
      }

      schedule.push({
        rowIndex: idx + 2,
        date: dateIso,
        dateLabel: dateLabel,
        zone: String(row[1] || 'Chengdu').trim(),
        period: String(row[2] || 'เช้า').trim(),
        time: timeStr,
        title: title,
        chineseName: String(row[5] || '').trim(),
        transport: String(row[6] || '').trim(),
        mapUrl: mapUrl,
        category: String(row[8] || 'Sightseeing').trim(),
        notes: String(row[9] || '').trim(),
        done: done,
        imageUrl: imageUrl
      });
    });
  }

  // 3. Expenses
  var expenses = [];
  var expSheet = ss.getSheetByName('Expenses');
  if (expSheet && expSheet.getLastRow() >= 2) {
    var eRange = expSheet.getRange(2, 1, expSheet.getLastRow() - 1, 7);
    var eValues = eRange.getValues();
    var eDisp = eRange.getDisplayValues();
    eValues.forEach((row, idx) => {
      var item = String(row[1] || '').trim();
      var cny = parseFloat(row[3]);
      if (!item && isNaN(cny)) return;
      var dStr = '';
      if (row[0] instanceof Date && !isNaN(row[0].getTime())) {
        dStr = Utilities.formatDate(row[0], tz, 'yyyy-MM-dd');
      } else {
        dStr = String(eDisp[idx][0] || row[0] || '').trim();
      }
      var amountCny = isNaN(cny) ? 0 : cny;
      var rawThb = parseFloat(row[4]);
      var amountThb = !isNaN(rawThb) && rawThb > 0 ? rawThb : +(amountCny * settings.cnyRate).toFixed(2);

      expenses.push({
        rowIndex: idx + 2,
        date: dStr,
        item: item,
        category: String(row[2] || 'Food').trim(),
        cny: amountCny,
        thb: amountThb,
        payer: String(row[5] || '').trim(),
        note: String(row[6] || '').trim()
      });
    });
  }

  return {
    spreadsheetUrl: ss.getUrl(),
    updatedAt: Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss'),
    settings: settings,
    schedule: schedule,
    expenses: expenses
  };
}

/**
 * ดึงข้อมูลสถานะเที่ยวบินและ Gate แบบ Realtime ผ่าน AviationStack API
 * (อ่าน API Key จากชีต Settings ช่อง flightApiKey)
 */
function fetchLiveFlightStatus(flightIata) {
  var code = String(flightIata || '').replace(/\s+/g, '').toUpperCase();
  if (!code) throw new Error('กรุณาระบุรหัสเที่ยวบิน เช่น FD562');

  var ss = getSS_();
  var settingsSheet = ss.getSheetByName('Settings');
  var apiKey = '';
  if (settingsSheet && settingsSheet.getLastRow() >= 2) {
    var sRows = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues();
    sRows.forEach(([k, v]) => {
      if (String(k || '').trim() === 'flightApiKey') {
        apiKey = String(v || '').trim();
      }
    });
  }

  if (!apiKey) {
    return {
      ok: false,
      needsKey: true,
      flightIata: code,
      message: 'ยังไม่ได้กรอก flightApiKey ในชีต Settings (สมัครฟรี 100 ครั้ง/เดือนที่ aviationstack.com) — หรือกดปุ่ม "เช็ก Gate สดบน Google" ด้านล่างเพื่อดูฟรีได้ทันทีครับ'
    };
  }

  var url = 'http://api.aviationstack.com/v1/flights?access_key=' + encodeURIComponent(apiKey) + '&flight_iata=' + encodeURIComponent(code) + '&limit=1';
  var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  var body = JSON.parse(resp.getContentText() || '{}');

  if (body.error) {
    return {
      ok: false,
      flightIata: code,
      message: 'API แจ้งเตือน: ' + (body.error.message || body.error.info || 'ตรวจสอบ flightApiKey อีกครั้ง')
    };
  }

  if (!body.data || !body.data.length) {
    return {
      ok: false,
      flightIata: code,
      message: 'ยังไม่พบรอบบินสดของ ' + code + ' ในขณะนี้ (ปกติ Gate จะประกาศล่วงหน้า 3–6 ชม. ก่อนเวลาเครื่องออก)'
    };
  }

  var f = body.data[0];
  var dep = f.departure || {};
  var arr = f.arrival || {};
  return {
    ok: true,
    flightIata: code,
    flightDate: f.flight_date || '',
    status: f.flight_status || 'scheduled',
    airline: (f.airline && f.airline.name) || '',
    depIata: dep.iata || '',
    depAirport: dep.airport || '',
    depTerminal: dep.terminal || '-',
    depGate: dep.gate || 'รอประกาศหน้าสนามบิน',
    depDelay: dep.delay || 0,
    depScheduled: dep.scheduled ? String(dep.scheduled).slice(11, 16) : '',
    depEstimated: dep.estimated ? String(dep.estimated).slice(11, 16) : '',
    arrIata: arr.iata || '',
    arrAirport: arr.airport || '',
    arrTerminal: arr.terminal || '-',
    arrGate: arr.gate || '-',
    arrBaggage: arr.baggage || '-',
    arrDelay: arr.delay || 0,
    arrScheduled: arr.scheduled ? String(arr.scheduled).slice(11, 16) : '',
    arrEstimated: arr.estimated ? String(arr.estimated).slice(11, 16) : '',
    fetchedAt: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'HH:mm:ss')
  };
}

/**
 * อัปเดตการตั้งค่าเที่ยวบินและ API Key ลงชีต Settings ได้โดยตรงจากหน้า Web App
 */
function updateFlightSettings(payload) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Settings');
  if (!sheet) throw new Error('ไม่พบชีต Settings');

  var lastRow = sheet.getLastRow();
  var keys = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(r => String(r[0] || '').trim()) : [];

  var allowed = [
    'airline', 'bookingCode', 'baggageInfo',
    'outboundFlight', 'outboundDate', 'outboundTime', 'outboundRoute',
    'returnFlight', 'returnDate', 'returnTime', 'returnRoute', 'flightApiKey'
  ];

  allowed.forEach(k => {
    if (payload[k] === undefined) return;
    if (k === 'flightApiKey' && payload[k] === '__KEEP__') return;
    var idx = keys.indexOf(k);
    var val = String(payload[k] || '').trim();
    if (idx >= 0) {
      var cell = sheet.getRange(idx + 2, 2);
      cell.setNumberFormat('@');
      cell.setValue(val);
    } else {
      var next = sheet.getLastRow() + 1;
      sheet.getRange(next, 2).setNumberFormat('@');
      sheet.getRange(next, 1, 1, 2).setValues([[k, val]]);
      keys.push(k);
    }
  });

  return getTripData();
}

/**
 * ติ๊กเช็กอิน / ยกเลิกเช็กอิน แล้วเขียนกลับลงคอลัมน์ K ของชีต Schedule ทันที
 */
function toggleScheduleDone(rowIndex, done) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Schedule');
  if (!sheet) throw new Error('ไม่พบชีต Schedule');
  var r = Number(rowIndex);
  if (r < 2 || r > sheet.getLastRow()) throw new Error('เลขแถวไม่ถูกต้อง');
  sheet.getRange(r, 11).setValue(Boolean(done));
  return { ok: true, rowIndex: r, done: Boolean(done) };
}

/**
 * เพิ่มรายการแพลนเที่ยวใหม่ต่อท้ายแถวข้อมูลจริงทันที (ไม่กระโดดข้ามช่องว่าง)
 */
function addScheduleItem(payload) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Schedule');
  if (!sheet) throw new Error('ไม่พบชีต Schedule');

  var query = encodeURIComponent((payload.title || '') + ' Chengdu');
  var mapUrl = payload.mapUrl
    ? String(payload.mapUrl).trim()
    : 'https://www.google.com/maps/search/?api=1&query=' + query;

  var targetRow = findNextEmptyRow_(sheet, [1, 5]);
  sheet.getRange(targetRow, 4).setNumberFormat('@');
  sheet.getRange(targetRow, 1, 1, 12).setValues([[
    payload.date || '2027-01-23',
    payload.zone || 'Chengdu',
    payload.period || 'เช้า',
    String(payload.time || '').trim(),
    payload.title || '',
    payload.chineseName || '',
    payload.transport || '',
    mapUrl,
    payload.category || 'Sightseeing',
    payload.notes || '',
    false,
    String(payload.imageUrl || '').trim()
  ]]);
  sheet.getRange(targetRow, 11).insertCheckboxes();
  return getTripData();
}

/**
 * แก้ไขข้อมูลการ์ดแพลนเที่ยวจากหน้า Web App แล้วเขียนทับแถวเดิมในชีต Schedule ทันที
 */
function updateScheduleItem(payload) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Schedule');
  if (!sheet) throw new Error('ไม่พบชีต Schedule');

  var r = Number(payload.rowIndex);
  if (!r || r < 2 || r > sheet.getLastRow()) {
    throw new Error('ไม่พบแถวที่ต้องการแก้ไขในชีต Schedule (แถว ' + r + ')');
  }

  var query = encodeURIComponent((payload.title || '') + ' Chengdu');
  var mapUrl = payload.mapUrl
    ? String(payload.mapUrl).trim()
    : 'https://www.google.com/maps/search/?api=1&query=' + query;

  sheet.getRange(r, 4).setNumberFormat('@');
  sheet.getRange(r, 1, 1, 10).setValues([[
    payload.date || '2027-01-23',
    payload.zone || 'Chengdu',
    payload.period || 'เช้า',
    String(payload.time || '').trim(),
    payload.title || '',
    payload.chineseName || '',
    payload.transport || '',
    mapUrl,
    payload.category || 'Sightseeing',
    payload.notes || ''
  ]]);
  if (payload.imageUrl !== undefined) {
    sheet.getRange(r, 12).setValue(String(payload.imageUrl || '').trim());
  }
  return getTripData();
}

/**
 * ลบการ์ดแพลนเที่ยวออกจากชีต Schedule
 */
function deleteScheduleItem(rowIndex) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Schedule');
  if (!sheet) throw new Error('ไม่พบชีต Schedule');
  var r = Number(rowIndex);
  if (!r || r < 2 || r > sheet.getLastRow()) {
    throw new Error('เลขแถวไม่ถูกต้อง');
  }
  sheet.deleteRow(r);
  return getTripData();
}

/**
 * เพิ่มรายการค่าใช้จ่ายใหม่จากหน้า Web App ลงชีต Expenses
 */
function addExpenseItem(payload) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Expenses');
  if (!sheet) throw new Error('ไม่พบชีต Expenses');

  var nextRow = findNextEmptyRow_(sheet, [2, 4]);
  var cny = parseFloat(payload.cny) || 0;
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    payload.date || '2027-01-23',
    payload.item || '',
    payload.category || 'Food',
    cny,
    '',
    payload.payer || 'กองกลาง',
    payload.note || ''
  ]]);
  sheet.getRange(nextRow, 5).setFormula('=D' + nextRow + '*Settings!$B$4');
  return getTripData();
}

/**
 * แก้ไขรายการค่าใช้จ่ายจากหน้า Web App
 */
function updateExpenseItem(payload) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Expenses');
  if (!sheet) throw new Error('ไม่พบชีต Expenses');

  var r = Number(payload.rowIndex);
  if (!r || r < 2 || r > sheet.getLastRow()) {
    throw new Error('ไม่พบแถวค่าใช้จ่ายที่ต้องการแก้ไข');
  }
  var cny = parseFloat(payload.cny) || 0;
  sheet.getRange(r, 1, 1, 4).setValues([[
    payload.date || '2027-01-23',
    payload.item || '',
    payload.category || 'Food',
    cny
  ]]);
  sheet.getRange(r, 5).setFormula('=D' + r + '*Settings!$B$4');
  sheet.getRange(r, 6, 1, 2).setValues([[
    payload.payer || 'กองกลาง',
    payload.note || ''
  ]]);
  return getTripData();
}

/**
 * ลบรายการค่าใช้จ่ายจากหน้า Web App
 */
function deleteExpenseItem(rowIndex) {
  var ss = getSS_();
  var sheet = ss.getSheetByName('Expenses');
  if (!sheet) throw new Error('ไม่พบชีต Expenses');
  var r = Number(rowIndex);
  if (!r || r < 2 || r > sheet.getLastRow()) {
    throw new Error('เลขแถวไม่ถูกต้อง');
  }
  sheet.deleteRow(r);
  return getTripData();
}
