/* ตัวเชื่อมให้ google.script.run ทำงานบน GitHub Pages โดยเรียก Apps Script Web App ผ่าน fetch */
(function () {
  var url = '';
  try {
    var qp = new URLSearchParams(location.search).get('api');
    if (qp) { localStorage.setItem('trip_gas_url', qp); }
    url = (window.TRIP_CONFIG && window.TRIP_CONFIG.GAS_URL) || localStorage.getItem('trip_gas_url') || '';
  } catch (e) {}
  if (!url) return; // ยังไม่ตั้งค่า -> หน้าเว็บทำงานโหมดออฟไลน์/พรีวิวด้วยข้อมูลในตัว

  var METHODS = ['getTripData', 'fetchLiveFlightStatus', 'updateFlightSettings', 'toggleScheduleDone',
    'addScheduleItem', 'updateScheduleItem', 'deleteScheduleItem',
    'addExpenseItem', 'updateExpenseItem', 'deleteExpenseItem'];

  function call(action, args, ok, fail) {
    var body = { action: action };
    if (action === 'fetchLiveFlightStatus') body.flightIata = args[0];
    else if (action === 'toggleScheduleDone') { body.rowIndex = args[0]; body.done = args[1]; }
    else if (action === 'deleteScheduleItem' || action === 'deleteExpenseItem') body.rowIndex = args[0];
    else if (action !== 'getTripData') body.payload = args[0];

    fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(body),
      redirect: 'follow'
    }).then(function (r) { return r.json(); }).then(function (j) {
      if (j && j.ok) { if (ok) ok(j.data); }
      else if (fail) fail({ message: (j && j.error) || 'API error' });
    }).catch(function (e) {
      if (fail) fail({ message: (e && e.message) || String(e) });
    });
  }

  function runner(ok, fail) {
    var r = {
      withSuccessHandler: function (f) { return runner(f, fail); },
      withFailureHandler: function (f) { return runner(ok, f); }
    };
    METHODS.forEach(function (m) {
      r[m] = function () { call(m, Array.prototype.slice.call(arguments), ok, fail); };
    });
    return r;
  }

  window.google = { script: { run: runner(null, null) } };
})();
