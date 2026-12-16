/**
 * ET₀ 試算表程式（接收網頁同步 + 定時排程）
 * 貼到 Google 試算表的「擴充功能 → Apps Script」，部署為網頁應用程式
 * （執行身分：我；誰可以存取：任何人），再把 …/exec 網址貼回 ET₀ 網頁的設定頁。
 *
 * 工作表1 逐日ET0：每個地點每天一列，新預報覆蓋同一天，舊日期保留 → 每日 ET₀ 與氣象紀錄
 * 工作表2 逐時預報：每個地點每小時一列，同一小時以最新資料覆蓋（含過去 24 小時歷史值）
 * 工作表3 10日預測：固定欄位，每個地點 10 列，每次同步整批更新
 * 工作表4 當日逐時：固定欄位，每個地點 0–23 時 24 列，隔日自動換成新的一天
 * 同步紀錄：每次同步的時間、方式、筆數與結果
 *
 * 氣象資料：預設 Open-Meteo（免金鑰，CC BY 4.0，https://open-meteo.com）；可改用 Google Weather API（需金鑰）。
 */
var TOKEN = '請改成自訂密碼';

var SHEETS = {
  daily: { name: '逐日ET0', pos: 1, keys: [2, 3, 5], sort: [2, 6], text: [6],
    headers: ['更新時間', '地點', '緯度', '經度', '海拔(m)', '日期', '星期', '白天天氣', '夜間天氣', '最高溫(°C)', '最低溫(°C)', '平均溫(°C)',
      'RHmax(%)', 'RHmin(%)', '風速u2(m/s)', '雲量(%)', '降水量(mm)', '降雨機率(%)', 'UV', 'Ra(MJ/m²/d)', 'Rs(MJ/m²/d)', 'Rn(MJ/m²/d)',
      'es(kPa)', 'ea(kPa)', 'VPD(kPa)', 'ET₀ 日PM(mm/d)', 'ET₀ 逐時加總(mm/d)', 'ET₀ 等級', '輻射估算法', '資料來源'] },
  hourly: { name: '逐時預報', pos: 2, keys: [2, 3, 4, 5], sort: [2, 5, 6], text: [5, 7],
    headers: ['更新時間', '地點', '緯度', '經度', '日期', '時', '時間(當地)', '資料類型', '天氣', '氣溫(°C)', '體感(°C)', '露點(°C)', 'RH(%)',
      '風速10m(m/s)', '風速u2(m/s)', '陣風(m/s)', '風向(°)', '風向', '海平面氣壓(hPa)', '雲量(%)', 'UV', '降雨機率(%)', '降水量(mm)',
      '雷雨機率(%)', 'Ra(MJ/m²/h)', 'Rs(MJ/m²/h)', 'ET₀(mm/h)'] },
  ten: { name: '10日預測', pos: 3, keys: [2, 3], sort: [2, 5], text: [6, 22, 23],
    headers: ['更新時間', '地點', '緯度', '經度', '第幾天', '日期', '星期', '白天天氣', '夜間天氣', '最高溫(°C)', '最低溫(°C)', 'RHmax(%)',
      'RHmin(%)', '風速u2(m/s)', '雲量(%)', '降水量(mm)', '降雨機率(%)', 'UV', 'Rs(MJ/m²/d)', 'ET₀(mm/d)', 'ET₀ 等級', '日出', '日落'] },
  today: { name: '當日逐時', pos: 4, keys: [2, 3], sort: [2, 6], text: [5],
    headers: ['更新時間', '地點', '緯度', '經度', '日期', '時', '資料類型', '天氣', '氣溫(°C)', 'RH(%)', '露點(°C)', '風速u2(m/s)', '雲量(%)',
      '降水量(mm)', 'Rs(MJ/m²/h)', 'ET₀(mm/h)', '當日累計ET₀(mm)'] },
  log: { name: '同步紀錄', pos: 5, keys: null, text: [],
    headers: ['同步時間', '觸發方式', '地點', '緯度', '經度', '逐日', '逐時', '10日', '當日', '狀態', '訊息'] }
};
var WEATHER_BASE = 'https://weather.googleapis.com/v1/';

// ───────── 網頁呼叫入口 ─────────
function doPost(e) {
  if (!e || !e.postData) return out({ ok: false, error: '請勿在編輯器直接執行 doPost；請部署後由網頁呼叫，或執行「立即同步全部地點」' });
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: '資料格式錯誤' }); }
  if (d.token !== TOKEN) return out({ ok: false, error: '密碼不符（Webhook 密碼要與程式中的 TOKEN 相同）' });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) return out({ ok: false, error: '試算表忙碌中，請稍後再試' });
  try {
    if (d.action === 'config') return out(saveConfig_(d));
    if (d.action === 'status') return out(status_());
    if (d.action === 'syncAll') return out(syncAll_('手動（全部地點）'));
    if (d.action === 'sync' && d.ds) return out(writeDataset_(d.ds, d.trigger || '手動'));
    return out({ ok: false, error: '未知的動作' });
  } catch (err) {
    log_(['', '手動', '', '', '', 0, 0, 0, 0, '失敗', String(err && err.message || err)]);
    return out({ ok: false, error: String(err && err.message || err) });
  } finally { lock.releaseLock(); }
}

function doGet() { return out(Object.assign({ hello: 'ET₀ 試算表程式運作中' }, { ok: true })); }

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function onOpen() {
  SpreadsheetApp.getUi().createMenu('ET₀ 系統')
    .addItem('立即同步全部地點', 'syncAllMenu')
    .addItem('查看排程狀態', 'showStatus')
    .addToUi();
}
function syncAllMenu() { var r = syncAll_('選單'); SpreadsheetApp.getUi().alert('完成：' + r.done + ' 處成功，' + r.failed + ' 處失敗'); }
function showStatus() {
  var s = status_();
  SpreadsheetApp.getUi().alert('資料來源：' + (s.source === 'google' ? 'Google Weather API' : 'Open-Meteo（免金鑰）') + '\n排程：' + (s.schedule.enabled ? scheduleText_(s.schedule) : '未啟用') + '\n地點：' + s.locations.length + ' 處\n金鑰：' + (s.hasKey ? '已設定' : '未設定') + '\n觸發器：' + s.triggers + ' 個');
}

// ───────── 設定與排程 ─────────
function cfg_() {
  var p = PropertiesService.getScriptProperties();
  var c = JSON.parse(p.getProperty('CFG') || '{}');
  c.source = c.source || 'openmeteo'; c.radMethod = c.radMethod || 'cloud'; c.krs = c.krs || 0.16; c.locations = c.locations || []; c.hourlyHours = c.hourlyHours || 48;
  c.schedule = c.schedule || { enabled: false, freq: 'daily', hour: 6, tz: Session.getScriptTimeZone() };
  return c;
}

function saveConfig_(d) {
  var p = PropertiesService.getScriptProperties();
  if (d.apiKey) p.setProperty('APIKEY', String(d.apiKey).trim());
  var sc = d.schedule || {};
  var c = {
    source: d.source === 'google' ? 'google' : 'openmeteo',
    radMethod: d.radMethod === 'hargreaves' ? 'hargreaves' : 'cloud',
    krs: Number(d.krs) || 0.16,
    hourlyHours: Math.min(240, Math.max(24, Number(d.hourlyHours) || 48)),
    locations: (d.locations || []).slice(0, 20).map(function (l) {
      return { name: String(l.name || '').slice(0, 60), lat: Number(l.lat), lon: Number(l.lon), elev: (l.elev === '' || l.elev === null || l.elev === undefined) ? '' : Number(l.elev), on: l.on !== false };
    }).filter(function (l) { return isFinite(l.lat) && isFinite(l.lon); }),
    schedule: {
      enabled: !!sc.enabled, freq: ['daily', 'twice', 'every6h'].indexOf(sc.freq) >= 0 ? sc.freq : 'daily',
      hour: Math.max(0, Math.min(23, Math.round(Number(sc.hour) || 0))), tz: sc.tz || Session.getScriptTimeZone()
    }
  };
  p.setProperty('CFG', JSON.stringify(c));
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'scheduledSync') ScriptApp.deleteTrigger(t); });
  if (c.schedule.enabled && c.locations.some(function (l) { return l.on; })) {
    var h = c.schedule.hour;
    var hours = c.schedule.freq === 'every6h' ? [h % 6, h % 6 + 6, h % 6 + 12, h % 6 + 18] : c.schedule.freq === 'twice' ? [h, (h + 12) % 24] : [h];
    hours.forEach(function (x) {
      ScriptApp.newTrigger('scheduledSync').timeBased().everyDays(1).atHour(x).inTimezone(c.schedule.tz).create();
    });
  }
  return status_();
}

function scheduleText_(s) {
  var h = s.hour, p = function (n) { return (n < 10 ? '0' : '') + n + ':00'; };
  if (s.freq === 'every6h') return '每 6 小時（' + [h % 6, h % 6 + 6, h % 6 + 12, h % 6 + 18].map(p).join('、') + '）';
  if (s.freq === 'twice') return '每天兩次（' + p(h) + '、' + p((h + 12) % 24) + '）';
  return '每天 ' + p(h);
}

function status_() {
  var c = cfg_(), ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    ok: true, url: ss.getUrl(), source: c.source, hasKey: !!PropertiesService.getScriptProperties().getProperty('APIKEY'),
    triggers: ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'scheduledSync'; }).length,
    schedule: c.schedule, scheduleText: c.schedule.enabled ? scheduleText_(c.schedule) : '未啟用', locations: c.locations
  };
}

/** 時間觸發器呼叫 */
function scheduledSync() { syncAll_('排程'); }

function syncAll_(trigger) {
  var c = cfg_(), done = 0, failed = 0, results = [];
  c.locations.filter(function (l) { return l.on; }).forEach(function (l) {
    try {
      var raw = fetchRaw_(c, l.lat, l.lon);
      var elev = l.elev !== '' ? l.elev : (typeof raw.elevation === 'number' ? Math.max(0, raw.elevation) : elevation_(l.lat, l.lon));
      var ds = buildDataset(raw, { lat: l.lat, lon: l.lon, elev: elev === null ? 0 : elev, place: l.name || (l.lat + ', ' + l.lon), radMethod: c.radMethod, krs: c.krs });
      var r = writeDataset_(ds, trigger);
      results.push({ name: l.name, ok: true, daily: r.daily, hourly: r.hourly });
      done++;
    } catch (err) {
      failed++;
      results.push({ name: l.name, ok: false, error: String(err && err.message || err) });
      log_([stamp_(Session.getScriptTimeZone()), trigger, l.name, l.lat, l.lon, 0, 0, 0, 0, '失敗', String(err && err.message || err)]);
    }
  });
  return { ok: failed === 0, done: done, failed: failed, results: results, url: SpreadsheetApp.getActiveSpreadsheet().getUrl() };
}

// ───────── 氣象資料（伺服器端） ─────────
/** Open-Meteo 免金鑰；失敗且有 Google 金鑰時改用 Google */
function fetchRaw_(c, lat, lon) {
  if (c.source === 'google') return fetchWeatherRaw_(lat, lon, 10, c.hourlyHours);
  try { return fetchOpenMeteo_(lat, lon, 10); }
  catch (e) {
    if (PropertiesService.getScriptProperties().getProperty('APIKEY')) return fetchWeatherRaw_(lat, lon, 10, c.hourlyHours);
    throw e;
  }
}
function fetchOpenMeteo_(lat, lon, days) {
  var res = UrlFetchApp.fetch(openMeteoUrl(lat, lon, days), { muteHttpExceptions: true }), code = res.getResponseCode(), j = null;
  try { j = JSON.parse(res.getContentText()); } catch (e) { }
  if (code === 429) throw new Error('Open-Meteo 429：免費額度已用完，請稍後再試');
  if (code !== 200 || !j || j.error) throw new Error('Open-Meteo ' + code + '：' + (j && j.reason ? j.reason : ''));
  return openMeteoToRaw(j, Date.now());
}

// ───────── Google Weather API（伺服器端） ─────────
function apiKey_() {
  var k = PropertiesService.getScriptProperties().getProperty('APIKEY');
  if (!k) throw new Error('使用 Google 資料來源但試算表程式沒有金鑰：請在網頁「排程管理」按「上傳排程設定」，或改用 Open-Meteo');
  return k;
}
function wUrl_(path, lat, lon, extra) {
  var q = ['key=' + encodeURIComponent(apiKey_()), 'location.latitude=' + lat, 'location.longitude=' + lon, 'languageCode=zh-TW', 'unitsSystem=METRIC'];
  Object.keys(extra || {}).forEach(function (k) { q.push(k + '=' + encodeURIComponent(extra[k])); });
  return WEATHER_BASE + path + '?' + q.join('&');
}
function parse_(res) {
  var code = res.getResponseCode(), text = res.getContentText(), body = null;
  try { body = JSON.parse(text); } catch (e) { }
  if (code === 429) throw new Error('Weather API 429：今日配額已用完（台灣時間下午 4 點重置），或到 Cloud Console 提高配額');
  if (code !== 200) throw new Error('Weather API ' + code + '：' + (body && body.error ? body.error.message : text.slice(0, 200)));
  return body;
}
function wGet_(path, lat, lon, extra) { return parse_(UrlFetchApp.fetch(wUrl_(path, lat, lon, extra), { muteHttpExceptions: true })); }

/** 逐時預報：先試一次取完整時數，API 不接受大分頁時改回每頁 24 小時 */
function hoursPage_(lat, lon, hours, token) {
  var p = PropertiesService.getScriptProperties(), small = p.getProperty('SMALL_PAGES') === '1';
  var q = { hours: hours, pageSize: small ? 24 : hours }; if (token) q.pageToken = token;
  try { return wGet_('forecast/hours:lookup', lat, lon, q); }
  catch (e) {
    if (small || String(e.message).indexOf(' 400') < 0) throw e;
    p.setProperty('SMALL_PAGES', '1'); q.pageSize = 24;
    return wGet_('forecast/hours:lookup', lat, lon, q);
  }
}

function fetchWeatherRaw_(lat, lon, days, hourlyHours) {
  var hours = Math.min(240, days * 24, hourlyHours || 48);
  var res = UrlFetchApp.fetchAll([
    { url: wUrl_('forecast/days:lookup', lat, lon, { days: days, pageSize: days }), muteHttpExceptions: true },
    { url: wUrl_('history/hours:lookup', lat, lon, { hours: 24, pageSize: 24 }), muteHttpExceptions: true }
  ]);
  // 只呼叫 3 次：逐日、逐時（一次取完）、過去 24 小時；不呼叫 currentConditions
  var dr = parse_(res[0]), hr = hoursPage_(lat, lon, hours), hist = [];
  try { hist = (parse_(res[1]).historyHours || []); } catch (e) { hist = []; }
  var dl = dr.forecastDays || [], tok = dr.nextPageToken, g = 0;
  while (tok && dl.length < days && g++ < 5) { var m = wGet_('forecast/days:lookup', lat, lon, { days: days, pageSize: days, pageToken: tok }); dl = dl.concat(m.forecastDays || []); tok = m.nextPageToken; }
  var hl = hr.forecastHours || []; tok = hr.nextPageToken; g = 0;
  while (tok && hl.length < hours && g++ < 12) { var n = hoursPage_(lat, lon, hours, tok); hl = hl.concat(n.forecastHours || []); tok = n.nextPageToken; }
  return { days: dl.slice(0, days), hours: hl, history: hist, timeZone: (hr.timeZone && hr.timeZone.id) || '' };
}

function elevation_(lat, lon) {
  try { var r = Maps.newElevationSampler().sampleLocation(lat, lon); if (r && r.results && r.results.length) return Math.max(0, r.results[0].elevation); } catch (e) { }
  return null;
}

// ───────── 寫入工作表 ─────────
function stamp_(tz) { return Utilities.formatDate(new Date(), tz || Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'); }
function v_(x) { return x === null || x === undefined ? '' : x; }
function hhmm_(iso, tz) { return iso ? Utilities.formatDate(new Date(iso), tz, 'HH:mm') : ''; }

/** 由資料集產生四張工作表的列（純函式，可單獨測試） */
function buildRows(ds, stamp, tz) {
  var L = ds.location, s = ds.settings || {};
  var rad = s.provider === 'Open-Meteo' ? 'Open-Meteo 短波輻射' : s.radMethod === 'hargreaves' ? 'Hargreaves 溫差法 (kRs=' + s.krs + ')' : '雲量→日照比 (Angström)';
  var daily = ds.daily.map(function (d) {
    var c = d.calc || {};
    return [stamp, L.place, L.lat, L.lon, L.elev, d.date, '週' + d.dow, d.cond, d.nightCond || '', v_(d.tmax), v_(d.tmin), v_(c.tmean),
      v_(d.rhmax), v_(d.rhmin), v_(d.u2), v_(d.cloud), v_(d.precip), v_(d.pop), v_(d.uv), v_(c.Ra), v_(c.Rs), v_(c.Rn),
      v_(c.es), v_(c.ea), v_(c.vpd), v_(d.et0), v_(d.et0Hourly), d.level ? d.level.label : '', rad, d.source];
  });
  var hourly = ds.hourly.map(function (h) {
    return [stamp, L.place, L.lat, L.lon, h.date, h.hour, h.label, h.kind || '預報', h.cond, v_(h.t), v_(h.feels), v_(h.dew), v_(h.rh),
      v_(h.wind10), v_(h.u2), v_(h.gust), v_(h.windDir), h.windCard || '', v_(h.pressure), v_(h.cloud), v_(h.uv), v_(h.pop), v_(h.precip),
      v_(h.thunder), v_(h.Ra), v_(h.Rs), v_(h.et0)];
  });
  var ten = ds.daily.slice(0, 10).map(function (d, i) {
    return [stamp, L.place, L.lat, L.lon, i + 1, d.date, '週' + d.dow, d.cond, d.nightCond || '', v_(d.tmax), v_(d.tmin), v_(d.rhmax), v_(d.rhmin),
      v_(d.u2), v_(d.cloud), v_(d.precip), v_(d.pop), v_(d.uv), d.calc ? v_(d.calc.Rs) : '', v_(d.et0), d.level ? d.level.label : '',
      hhmm_(d.sunrise, tz), hhmm_(d.sunset, tz)];
  });
  var day = ds.todayDate, byHour = {}, cum = 0, today = [];
  ds.hourly.forEach(function (h) { if (h.date === day) byHour[h.hour] = h; });
  for (var hr = 0; hr < 24; hr++) {
    var h = byHour[hr];
    if (h && h.et0 !== null && h.et0 !== undefined) cum += Math.max(0, h.et0);
    today.push(h ? [stamp, L.place, L.lat, L.lon, day, hr, h.kind || '預報', h.cond, v_(h.t), v_(h.rh), v_(h.dew), v_(h.u2), v_(h.cloud), v_(h.precip), v_(h.Rs), v_(h.et0), Math.round(cum * 1000) / 1000]
      : [stamp, L.place, L.lat, L.lon, day, hr, '無資料', '', '', '', '', '', '', '', '', '', Math.round(cum * 1000) / 1000]);
  }
  return { daily: daily, hourly: hourly, ten: ten, today: today };
}

function writeDataset_(ds, trigger) {
  var tz = (ds.location && ds.location.timeZone) || Session.getScriptTimeZone();
  var stamp = stamp_(tz), rows = buildRows(ds, stamp, tz), ss = SpreadsheetApp.getActiveSpreadsheet();
  replaceRows_(sheet_(ss, SHEETS.daily), SHEETS.daily, rows.daily);
  replaceRows_(sheet_(ss, SHEETS.hourly), SHEETS.hourly, rows.hourly);
  replaceRows_(sheet_(ss, SHEETS.ten), SHEETS.ten, rows.ten);
  replaceRows_(sheet_(ss, SHEETS.today), SHEETS.today, rows.today);
  var L = ds.location;
  log_([stamp, trigger, L.place, L.lat, L.lon, rows.daily.length, rows.hourly.length, rows.ten.length, rows.today.length, '成功', '']);
  var def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  return { ok: true, daily: rows.daily.length, hourly: rows.hourly.length, ten: rows.ten.length, today: rows.today.length, url: ss.getUrl(), stamp: stamp };
}

function sheet_(ss, def) {
  var sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name, Math.min(def.pos - 1, ss.getSheets().length));
    sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers]).setFontWeight('bold').setBackground('#e3efe6');
    sh.setFrozenRows(1);
    def.text.forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'); });
  }
  return sh;
}

function keyNorm_(v) {
  var s = String(v).trim();
  return s !== '' && isFinite(Number(s)) ? Number(s).toFixed(4) : s;
}

/** 刪除與新資料同鍵值的舊列，附加新列，再依地點與時間排序 */
function replaceRows_(sh, def, rows) {
  if (!rows.length) return;
  var last = sh.getLastRow(), keys = def.keys;
  if (last > 1) {
    var lo = Math.min.apply(null, keys), hi = Math.max.apply(null, keys);
    var vals = sh.getRange(2, lo + 1, last - 1, hi - lo + 1).getDisplayValues();
    var want = {};
    rows.forEach(function (r) { want[keys.map(function (k) { return keyNorm_(r[k]); }).join('|')] = true; });
    var del = [];
    vals.forEach(function (r, i) { if (want[keys.map(function (k) { return keyNorm_(r[k - lo]); }).join('|')]) del.push(i + 2); });
    for (var j = del.length - 1; j >= 0;) {      // delete contiguous runs from the bottom
      var end = del[j], start = end;
      while (j > 0 && del[j - 1] === start - 1) { start = del[--j]; }
      sh.deleteRows(start, end - start + 1); j--;
    }
  }
  var from = sh.getLastRow() + 1;
  if (sh.getMaxRows() < from + rows.length - 1) sh.insertRowsAfter(sh.getMaxRows(), from + rows.length - 1 - sh.getMaxRows());
  sh.getRange(from, 1, rows.length, rows[0].length).setValues(rows);
  var n = sh.getLastRow() - 1;
  if (n > 1 && def.sort) sh.getRange(2, 1, n, def.headers.length).sort(def.sort.map(function (c) { return { column: c, ascending: true }; }));
}

function log_(row) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = sheet_(ss, SHEETS.log);
  sh.insertRowBefore(2);
  sh.getRange(2, 1, 1, row.length).setValues([row]);
  if (sh.getLastRow() > 501) sh.deleteRows(502, sh.getLastRow() - 501);
}


// ───────── 以下為 ET₀ 計算核心（FAO-56），請勿修改 ─────────
/**
 * ET0.gs — FAO-56 Penman-Monteith reference evapotranspiration
 * Allen, R.G., Pereira, L.S., Raes, D., Smith, M. (1998). FAO Irrigation and Drainage Paper 56.
 *
 * Pure functions, no Google services: can be unit-tested outside Apps Script.
 * Units: °C, %, m/s (at 2 m), m, MJ m-2 (day or hour), kPa, mm.
 */
var ET0 = (function () {
  var GSC = 0.0820;            // solar constant, MJ m-2 min-1
  var SIGMA_DAY = 4.903e-9;    // Stefan-Boltzmann, MJ K-4 m-2 day-1
  var SIGMA_HOUR = 2.043e-10;  // Stefan-Boltzmann, MJ K-4 m-2 h-1
  var ALBEDO = 0.23;

  function rad(d) { return d * Math.PI / 180; }
  function clamp(x, a, b) { return Math.max(a, Math.min(b, x)); }

  /** Saturation vapour pressure e°(T), kPa (Eq. 11) */
  function svp(T) { return 0.6108 * Math.exp(17.27 * T / (T + 237.3)); }
  /** Slope of the saturation vapour pressure curve Δ, kPa/°C (Eq. 13) */
  function slope(T) { return 4098 * svp(T) / Math.pow(T + 237.3, 2); }
  /** Atmospheric pressure from elevation, kPa (Eq. 7) */
  function pressure(z) { return 101.3 * Math.pow((293 - 0.0065 * z) / 293, 5.26); }
  /** Psychrometric constant γ, kPa/°C (Eq. 8) */
  function psychro(P) { return 0.000665 * P; }
  /** Wind speed at height z (m) converted to 2 m (Eq. 47) */
  function windTo2m(uz, z) { return z === 2 ? uz : uz * 4.87 / Math.log(67.8 * z - 5.42); }
  /** Day of year 1..366 */
  function dayOfYear(y, m, d) {
    return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(y, 0, 0)) / 86400000);
  }
  function solarDecl(J) { return 0.409 * Math.sin(2 * Math.PI * J / 365 - 1.39); } // Eq. 24
  function invDist(J) { return 1 + 0.033 * Math.cos(2 * Math.PI * J / 365); }     // Eq. 23

  /** Daily extraterrestrial radiation Ra (MJ m-2 d-1) and daylight hours N (Eq. 21, 25, 34) */
  function extraterrestrialDaily(latDeg, J) {
    var phi = rad(latDeg), dec = solarDecl(J), dr = invDist(J);
    var ws = Math.acos(clamp(-Math.tan(phi) * Math.tan(dec), -1, 1));
    var Ra = 24 * 60 / Math.PI * GSC * dr *
      (ws * Math.sin(phi) * Math.sin(dec) + Math.cos(phi) * Math.cos(dec) * Math.sin(ws));
    return { Ra: Math.max(Ra, 0), N: 24 / Math.PI * ws, ws: ws };
  }

  /**
   * Hourly extraterrestrial radiation (Eq. 28-33) for the hour starting at utcStartMs.
   * Solar time is computed from UTC and longitude (east positive).
   */
  function extraterrestrialHourly(latDeg, lonDeg, utcStartMs) {
    var mid = new Date(utcStartMs + 30 * 60000);
    var J = dayOfYear(mid.getUTCFullYear(), mid.getUTCMonth() + 1, mid.getUTCDate());
    var b = 2 * Math.PI * (J - 81) / 364;
    var Sc = 0.1645 * Math.sin(2 * b) - 0.1255 * Math.cos(b) - 0.025 * Math.sin(b); // Eq. 32
    var tUtc = mid.getUTCHours() + mid.getUTCMinutes() / 60;
    var solarTime = tUtc + lonDeg / 15 + Sc;
    var w = Math.PI / 12 * (solarTime - 12);                                          // Eq. 31
    var phi = rad(latDeg), dec = solarDecl(J), dr = invDist(J);
    var ws = Math.acos(clamp(-Math.tan(phi) * Math.tan(dec), -1, 1));
    // keep ω in [-π, π]
    while (w > Math.PI) w -= 2 * Math.PI;
    while (w < -Math.PI) w += 2 * Math.PI;
    var w1 = clamp(w - Math.PI / 24, -ws, ws), w2 = clamp(w + Math.PI / 24, -ws, ws);
    var Ra = 0;
    if (w2 > w1) {
      Ra = 12 * 60 / Math.PI * GSC * dr *
        ((w2 - w1) * Math.sin(phi) * Math.sin(dec) + Math.cos(phi) * Math.cos(dec) * (Math.sin(w2) - Math.sin(w1)));
    }
    return { Ra: Math.max(Ra, 0), J: J, omega: w, ws: ws };
  }

  /** Relative sunshine n/N estimated from cloud cover (%) — common approximation n/N ≈ 1 − C. */
  function sunshineFromCloud(cloudPct) { return clamp(1 - cloudPct / 100, 0, 1); }

  /**
   * Daily FAO-56 Penman-Monteith (Eq. 6).
   * p = { tmax, tmin, rhmax?, rhmin?, rhmean?, tdew?, u2, lat, elev, J,
   *       radMethod: 'cloud'|'sunshine'|'hargreaves'|'measured',
   *       cloud?, n?, rs?, krs?, as?, bs? }
   */
  function daily(p) {
    var z = p.elev || 0;
    var tmean = (p.tmax + p.tmin) / 2;
    var esat = (svp(p.tmax) + svp(p.tmin)) / 2;                  // Eq. 12
    var ea, eaMethod;
    if (isNum(p.rhmax) && isNum(p.rhmin)) {                      // Eq. 17
      ea = (svp(p.tmin) * p.rhmax / 100 + svp(p.tmax) * p.rhmin / 100) / 2; eaMethod = 'RHmax/RHmin';
    } else if (isNum(p.tdew)) {                                  // Eq. 14
      ea = svp(p.tdew); eaMethod = 'Tdew';
    } else if (isNum(p.rhmean)) {                                // Eq. 19
      ea = p.rhmean / 100 * esat; eaMethod = 'RHmean';
    } else {                                                     // Eq. 48, Tdew ≈ Tmin
      ea = svp(p.tmin); eaMethod = 'Tmin';
    }
    ea = Math.min(ea, esat);
    var P = pressure(z), gam = psychro(P), D = slope(tmean);
    var g = extraterrestrialDaily(p.lat, p.J);
    var as = isNum(p.as) ? p.as : 0.25, bs = isNum(p.bs) ? p.bs : 0.50;
    var Rso = (0.75 + 2e-5 * z) * g.Ra;                          // Eq. 37
    var Rs, nN = null, method = p.radMethod || 'cloud';
    if (method === 'measured' && isNum(p.rs)) {
      Rs = p.rs;
    } else if (method === 'sunshine' && isNum(p.n)) {
      nN = clamp(p.n / g.N, 0, 1); Rs = (as + bs * nN) * g.Ra;   // Eq. 35
    } else if (method === 'hargreaves') {
      var krs = isNum(p.krs) ? p.krs : 0.16;                     // 0.16 interior, 0.19 coastal
      Rs = krs * Math.sqrt(Math.max(p.tmax - p.tmin, 0)) * g.Ra; // Eq. 50
    } else {
      method = 'cloud';
      nN = sunshineFromCloud(isNum(p.cloud) ? p.cloud : 50);
      Rs = (as + bs * nN) * g.Ra;
    }
    Rs = Math.min(Rs, Rso);
    var Rns = (1 - ALBEDO) * Rs;                                 // Eq. 38
    var ratio = Rso > 0 ? clamp(Rs / Rso, 0.25, 1) : 0.5;
    var Rnl = SIGMA_DAY * (Math.pow(p.tmax + 273.16, 4) + Math.pow(p.tmin + 273.16, 4)) / 2 *
      (0.34 - 0.14 * Math.sqrt(ea)) * (1.35 * ratio - 0.35);    // Eq. 39
    var Rn = Rns - Rnl, G = 0;                                   // Eq. 40, 42
    var u2 = p.u2;
    var num = 0.408 * D * (Rn - G) + gam * 900 / (tmean + 273) * u2 * (esat - ea);
    var den = D + gam * (1 + 0.34 * u2);
    var et0 = Math.max(num / den, 0);
    return {
      et0: et0, tmean: tmean, es: esat, ea: ea, vpd: esat - ea, eaMethod: eaMethod,
      P: P, gamma: gam, delta: D, Ra: g.Ra, N: g.N, nN: nN, Rs: Rs, Rso: Rso,
      Rns: Rns, Rnl: Rnl, Rn: Rn, G: G, u2: u2, radMethod: method,
      radTerm: 0.408 * D * (Rn - G) / den, aeroTerm: gam * 900 / (tmean + 273) * u2 * (esat - ea) / den
    };
  }

  /**
   * Hourly FAO-56 Penman-Monteith (Eq. 53).
   * p = { t, rh, u2, lat, lon, elev, utcStartMs, cloud?, rs? }
   */
  function hourly(p) {
    var z = p.elev || 0;
    var h = extraterrestrialHourly(p.lat, p.lon, p.utcStartMs);
    var Rso = (0.75 + 2e-5 * z) * h.Ra;
    var s = sunshineFromCloud(isNum(p.cloud) ? p.cloud : 50);
    var Rs = isNum(p.rs) ? p.rs : (0.25 + 0.5 * s) * h.Ra;
    Rs = Math.min(Rs, Rso);
    // Rs/Rso: from radiation in daylight; at night (or sun very low) from cloud-based estimate
    var ratio = (isNum(p.rs) && Rso > 0.05) ? Rs / Rso : (0.25 + 0.5 * s) / (0.75 + 2e-5 * z);
    ratio = clamp(ratio, 0.25, 1);
    var e0 = svp(p.t), ea = e0 * clamp(p.rh, 0, 100) / 100;
    var Rnl = SIGMA_HOUR * Math.pow(p.t + 273.16, 4) * (0.34 - 0.14 * Math.sqrt(ea)) * (1.35 * ratio - 0.35);
    var Rn = (1 - ALBEDO) * Rs - Rnl;
    var day = h.Ra > 0;
    var G = day ? 0.1 * Rn : 0.5 * Rn;                           // Eq. 45, 46
    var P = pressure(z), gam = psychro(P), D = slope(p.t);
    var num = 0.408 * D * (Rn - G) + gam * 37 / (p.t + 273) * p.u2 * (e0 - ea);
    var den = D + gam * (1 + 0.34 * p.u2);
    return { et0: num / den, Ra: h.Ra, Rs: Rs, Rso: Rso, Rn: Rn, G: G, ea: ea, es: e0, isDay: day };
  }

  function isNum(x) { return typeof x === 'number' && isFinite(x); }

  /** Simple level classification for display */
  function level(et0) {
    if (et0 < 2) return { code: 'low', label: '低' };
    if (et0 < 4) return { code: 'mid', label: '中' };
    if (et0 < 6) return { code: 'high', label: '高' };
    return { code: 'vhigh', label: '極高' };
  }

  return {
    svp: svp, slope: slope, pressure: pressure, psychro: psychro, windTo2m: windTo2m,
    dayOfYear: dayOfYear, extraterrestrialDaily: extraterrestrialDaily,
    extraterrestrialHourly: extraterrestrialHourly, sunshineFromCloud: sunshineFromCloud,
    daily: daily, hourly: hourly, level: level, isNum: isNum
  };
})();

/**
 * Process.gs — turns Google Weather API responses into hourly / daily records with ET0.
 * Pure functions (depend only on ET0.gs) so they can be tested outside Apps Script.
 */
var WIND_HEIGHT_M = 10; // Google Weather API wind is treated as standard 10 m wind

function gw_num(x) { return (typeof x === 'number' && isFinite(x)) ? x : null; }
function gw_deg(t) { return t && gw_num(t.degrees) !== null ? t.degrees : null; }

/** Convert a Google wind speed object {value, unit} to m/s */
function gw_ms(speed) {
  if (!speed || gw_num(speed.value) === null) return null;
  var v = speed.value;
  switch (speed.unit) {
    case 'MILES_PER_HOUR': return v * 0.44704;
    case 'METERS_PER_SECOND': return v;
    case 'KNOTS': return v * 0.514444;
    default: return v / 3.6; // KILOMETERS_PER_HOUR (METRIC default)
  }
}
function gw_mm(qpf) {
  if (!qpf || gw_num(qpf.quantity) === null) return null;
  return qpf.unit === 'INCHES' ? qpf.quantity * 25.4 : qpf.quantity;
}
function gw_pad(n) { return (n < 10 ? '0' : '') + n; }
function gw_dateKey(d) { return d.year + '-' + gw_pad(d.month) + '-' + gw_pad(d.day); }
function gw_condText(wc) { return wc && wc.description ? wc.description.text : ''; }
function gw_condType(wc) { return wc ? (wc.type || '') : ''; }
function gw_icon(wc) { return wc && wc.iconBaseUri ? wc.iconBaseUri : ''; }
function gw_round(x, d) { if (x === null || x === undefined || !isFinite(x)) return null; var f = Math.pow(10, d || 0); return Math.round(x * f) / f; }
function gw_mean(a) { a = a.filter(function (x) { return x !== null; }); return a.length ? a.reduce(function (s, x) { return s + x; }, 0) / a.length : null; }
function gw_max(a) { a = a.filter(function (x) { return x !== null; }); return a.length ? Math.max.apply(null, a) : null; }
function gw_min(a) { a = a.filter(function (x) { return x !== null; }); return a.length ? Math.min.apply(null, a) : null; }
function gw_sum(a) { a = a.filter(function (x) { return x !== null; }); return a.length ? a.reduce(function (s, x) { return s + x; }, 0) : null; }

/**
 * @param {Object} raw { current, hours: [ForecastHour], days: [ForecastDay], timeZone }
 * @param {Object} o   { lat, lon, elev, place, radMethod, krs }
 */
function buildDataset(raw, o) {
  var lat = o.lat, lon = o.lon, elev = gw_num(o.elev) !== null ? o.elev : 0;
  var radMethod = o.radMethod || 'cloud', krs = gw_num(o.krs) !== null ? o.krs : 0.16;
  var provider = raw.provider || 'Google Weather API';

  // ---------- hourly ----------
  // past hours (history/hours, up to 24 h) come first, then the forecast; overlapping hours keep the forecast-free history value
  var fc = raw.hours || [], firstFc = fc.length ? Date.parse(fc[0].interval.startTime) : Infinity;
  var past = (raw.history || []).filter(function (h) { return Date.parse(h.interval.startTime) < firstFc; })
    .sort(function (a, b) { return Date.parse(a.interval.startTime) - Date.parse(b.interval.startTime); });
  past.forEach(function (h) { h._kind = '歷史'; });
  fc.forEach(function (h) { h._kind = '預報'; });
  var hourly = past.concat(fc).map(function (h) {
    var t = gw_deg(h.temperature), rh = gw_num(h.relativeHumidity);
    var u10 = gw_ms(h.wind && h.wind.speed);
    var u2 = u10 !== null ? ET0.windTo2m(u10, WIND_HEIGHT_M) : null;
    var start = Date.parse(h.interval.startTime);
    var et = null, Rs = null, Ra = null;
    if (t !== null && rh !== null && u2 !== null) {
      var r = ET0.hourly({ t: t, rh: rh, u2: u2, lat: lat, lon: lon, elev: elev, utcStartMs: start, cloud: gw_num(h.cloudCover), rs: gw_num(h._rs) === null ? undefined : h._rs });
      et = r.et0; Rs = r.Rs; Ra = r.Ra;
    }
    var d = h.displayDateTime || {};
    return {
      time: h.interval.startTime, kind: h._kind || '預報',
      date: gw_dateKey(d), hour: d.hours || 0,
      label: gw_pad(d.month) + '/' + gw_pad(d.day) + ' ' + gw_pad(d.hours || 0) + ':00',
      isDay: !!h.isDaytime,
      cond: gw_condText(h.weatherCondition), condType: gw_condType(h.weatherCondition), icon: gw_icon(h.weatherCondition),
      t: t, feels: gw_deg(h.feelsLikeTemperature), dew: gw_deg(h.dewPoint), rh: rh,
      wind10: gw_round(u10, 2), u2: gw_round(u2, 2), gust: gw_round(gw_ms(h.wind && h.wind.gust), 2),
      windDir: h.wind && h.wind.direction ? h.wind.direction.degrees : null,
      windCard: h.wind && h.wind.direction ? h.wind.direction.cardinal : '',
      pressure: h.airPressure ? gw_num(h.airPressure.meanSeaLevelMillibars) : null,
      cloud: gw_num(h.cloudCover), uv: gw_num(h.uvIndex),
      pop: h.precipitation && h.precipitation.probability ? gw_num(h.precipitation.probability.percent) : null,
      precip: gw_mm(h.precipitation && h.precipitation.qpf),
      thunder: gw_num(h.thunderstormProbability),
      Ra: gw_round(Ra, 3), Rs: gw_round(Rs, 3), et0: gw_round(et, 3)
    };
  });
  var byDate = {};
  hourly.forEach(function (h) { (byDate[h.date] = byDate[h.date] || []).push(h); });

  // ---------- daily ----------
  var daily = (raw.days || []).map(function (fd) {
    var key = gw_dateKey(fd.displayDate);
    var hs = byDate[key] || [];
    var dt = fd.daytimeForecast || {}, nt = fd.nighttimeForecast || {};
    var tmax = gw_deg(fd.maxTemperature), tmin = gw_deg(fd.minTemperature);
    var full = hs.length >= 20;
    var rhmax, rhmin, u2, cloud, source;
    if (full) {
      var tmaxH = gw_max(hs.map(function (h) { return h.t; })), tminH = gw_min(hs.map(function (h) { return h.t; }));
      if (tmax === null) tmax = tmaxH; if (tmin === null) tmin = tminH;
      rhmax = gw_max(hs.map(function (h) { return h.rh; }));
      rhmin = gw_min(hs.map(function (h) { return h.rh; }));
      u2 = gw_mean(hs.map(function (h) { return h.u2; }));
      var dayHours = hs.filter(function (h) { return h.isDay; });
      cloud = gw_mean((dayHours.length ? dayHours : hs).map(function (h) { return h.cloud; }));
      source = '逐時 (' + hs.length + ' h)';
    } else {
      // daytime / nighttime summaries: night RH ≈ RHmax, day RH ≈ RHmin
      rhmax = gw_max([gw_num(nt.relativeHumidity), gw_num(dt.relativeHumidity)]);
      rhmin = gw_min([gw_num(nt.relativeHumidity), gw_num(dt.relativeHumidity)]);
      var ud = gw_ms(dt.wind && dt.wind.speed), un = gw_ms(nt.wind && nt.wind.speed);
      var u10 = gw_mean([ud, un]);
      u2 = u10 !== null ? ET0.windTo2m(u10, WIND_HEIGHT_M) : null;
      cloud = gw_num(dt.cloudCover);
      if (cloud === null) cloud = gw_num(nt.cloudCover);
      source = '日/夜摘要';
    }
    var precip = gw_sum([gw_mm(dt.precipitation && dt.precipitation.qpf), gw_mm(nt.precipitation && nt.precipitation.qpf)]);
    var pop = gw_max([
      dt.precipitation && dt.precipitation.probability ? gw_num(dt.precipitation.probability.percent) : null,
      nt.precipitation && nt.precipitation.probability ? gw_num(nt.precipitation.probability.percent) : null]);
    var d = fd.displayDate;
    var rec = {
      date: key, dow: ['日', '一', '二', '三', '四', '五', '六'][new Date(Date.UTC(d.year, d.month - 1, d.day)).getUTCDay()],
      cond: gw_condText(dt.weatherCondition) || gw_condText(nt.weatherCondition),
      condType: gw_condType(dt.weatherCondition) || gw_condType(nt.weatherCondition),
      icon: gw_icon(dt.weatherCondition),
      nightCond: gw_condText(nt.weatherCondition),
      tmax: tmax, tmin: tmin, rhmax: rhmax, rhmin: rhmin,
      u2: gw_round(u2, 2), cloud: gw_round(cloud, 0), precip: gw_round(precip, 1), pop: pop,
      uv: gw_num(dt.uvIndex), windCard: dt.wind && dt.wind.direction ? dt.wind.direction.cardinal : '',
      sunrise: fd.sunEvents ? fd.sunEvents.sunriseTime : null, sunset: fd.sunEvents ? fd.sunEvents.sunsetTime : null,
      source: (provider === 'Open-Meteo' ? 'Open-Meteo · ' : '') + source, hoursAvailable: hs.length,
      et0Ref: gw_round(gw_num(fd._et0ref), 2),
      et0: null, et0Hourly: null
    };
    if (tmax !== null && tmin !== null && u2 !== null) {
      var r = ET0.daily({
        tmax: tmax, tmin: tmin, rhmax: rhmax, rhmin: rhmin, u2: u2, lat: lat, elev: elev,
        J: ET0.dayOfYear(d.year, d.month, d.day), radMethod: gw_num(fd._rs) !== null ? 'measured' : radMethod, rs: gw_num(fd._rs), cloud: cloud, krs: krs
      });
      rec.et0 = gw_round(r.et0, 2);
      rec.level = ET0.level(r.et0);
      rec.calc = {
        tmean: gw_round(r.tmean, 2), es: gw_round(r.es, 3), ea: gw_round(r.ea, 3), vpd: gw_round(r.vpd, 3),
        delta: gw_round(r.delta, 4), gamma: gw_round(r.gamma, 4), P: gw_round(r.P, 2),
        Ra: gw_round(r.Ra, 2), N: gw_round(r.N, 2), nN: gw_round(r.nN, 3), Rs: gw_round(r.Rs, 2), Rso: gw_round(r.Rso, 2),
        Rns: gw_round(r.Rns, 2), Rnl: gw_round(r.Rnl, 2), Rn: gw_round(r.Rn, 2),
        radTerm: gw_round(r.radTerm, 2), aeroTerm: gw_round(r.aeroTerm, 2), eaMethod: r.eaMethod, radMethod: r.radMethod
      };
    }
    if (hs.length === 24) rec.et0Hourly = gw_round(gw_sum(hs.map(function (h) { return h.et0 === null ? null : Math.max(h.et0, 0); })), 2);
    return rec;
  });

  // ---------- current ----------
  // without a currentConditions call, "now" = the forecast for the current hour (saves one API call)
  var fromFc = !raw.current && fc.length > 0;
  var c = raw.current || (fromFc ? fc[0] : {}), current = null;
  if (raw.current || fromFc) {
    current = {
      time: c.currentTime || (c.interval && c.interval.startTime), fromForecast: fromFc, isDay: !!c.isDaytime,
      cond: gw_condText(c.weatherCondition), condType: gw_condType(c.weatherCondition), icon: gw_icon(c.weatherCondition),
      t: gw_deg(c.temperature), feels: gw_deg(c.feelsLikeTemperature), dew: gw_deg(c.dewPoint),
      rh: gw_num(c.relativeHumidity), uv: gw_num(c.uvIndex), cloud: gw_num(c.cloudCover),
      wind10: gw_round(gw_ms(c.wind && c.wind.speed), 2),
      windCard: c.wind && c.wind.direction ? c.wind.direction.cardinal : '',
      windDir: c.wind && c.wind.direction ? c.wind.direction.degrees : null,
      pressure: c.airPressure ? gw_num(c.airPressure.meanSeaLevelMillibars) : null,
      visibility: c.visibility ? gw_num(c.visibility.distance) : null,
      precip: gw_mm(c.precipitation && c.precipitation.qpf),
      pop: c.precipitation && c.precipitation.probability ? gw_num(c.precipitation.probability.percent) : null,
      todayMax: c.currentConditionsHistory ? gw_deg(c.currentConditionsHistory.maxTemperature) : null,
      todayMin: c.currentConditionsHistory ? gw_deg(c.currentConditionsHistory.minTemperature) : null
    };
  }

  var todayKey = daily.length ? daily[0].date : (hourly.length ? hourly[hourly.length - 1].date : '');
  return {
    todayDate: todayKey,
    location: { lat: lat, lon: lon, elev: gw_round(elev, 0), place: o.place || '', timeZone: raw.timeZone || '' },
    settings: { radMethod: radMethod, krs: krs, windHeight: WIND_HEIGHT_M, provider: provider },
    fetchedAt: new Date().toISOString(),
    current: current, hourly: hourly, daily: daily
  };
}


// ───────── Open-Meteo（免金鑰）→ 與 Google 相同的內部格式 ─────────
// https://open-meteo.com  資料授權 CC BY 4.0；一次呼叫取得過去 1 天 + 未來預報、逐時太陽輻射與海拔。
var OM_WMO = { 0: ['晴朗', 'CLEAR'], 1: ['大致晴朗', 'MOSTLY_CLEAR'], 2: ['局部多雲', 'PARTLY_CLOUDY'], 3: ['陰天', 'CLOUDY'],
  45: ['霧', 'FOG'], 48: ['霧凇', 'FOG'], 51: ['毛毛雨', 'LIGHT_RAIN'], 53: ['毛毛雨', 'LIGHT_RAIN'], 55: ['濃毛毛雨', 'RAIN'],
  56: ['凍毛毛雨', 'LIGHT_FREEZING_RAIN'], 57: ['凍毛毛雨', 'FREEZING_RAIN'], 61: ['小雨', 'LIGHT_RAIN'], 63: ['雨', 'RAIN'], 65: ['大雨', 'HEAVY_RAIN'],
  66: ['凍雨', 'LIGHT_FREEZING_RAIN'], 67: ['凍雨', 'FREEZING_RAIN'], 71: ['小雪', 'LIGHT_SNOW'], 73: ['雪', 'SNOW'], 75: ['大雪', 'HEAVY_SNOW'], 77: ['雪粒', 'SNOW'],
  80: ['陣雨', 'RAIN_SHOWERS'], 81: ['陣雨', 'RAIN_SHOWERS'], 82: ['強陣雨', 'HEAVY_RAIN'], 85: ['陣雪', 'SNOW_SHOWERS'], 86: ['強陣雪', 'SNOW_SHOWERS'],
  95: ['雷雨', 'THUNDERSTORM'], 96: ['雷雨伴冰雹', 'THUNDERSTORM'], 99: ['雷雨伴冰雹', 'THUNDERSTORM'] };
var OM_HOURLY = 'temperature_2m,relative_humidity_2m,dew_point_2m,apparent_temperature,precipitation_probability,precipitation,weather_code,pressure_msl,cloud_cover,visibility,wind_speed_10m,wind_direction_10m,wind_gusts_10m,shortwave_radiation,uv_index,is_day';
var OM_DAILY = 'weather_code,temperature_2m_max,temperature_2m_min,precipitation_sum,precipitation_probability_max,uv_index_max,sunrise,sunset,shortwave_radiation_sum,et0_fao_evapotranspiration';
var OM_CARD = ['NORTH', 'NORTH_NORTHEAST', 'NORTHEAST', 'EAST_NORTHEAST', 'EAST', 'EAST_SOUTHEAST', 'SOUTHEAST', 'SOUTH_SOUTHEAST', 'SOUTH', 'SOUTH_SOUTHWEST', 'SOUTHWEST', 'WEST_SOUTHWEST', 'WEST', 'WEST_NORTHWEST', 'NORTHWEST', 'NORTH_NORTHWEST'];

function openMeteoUrl(lat, lon, days) {
  return 'https://api.open-meteo.com/v1/forecast?latitude=' + lat + '&longitude=' + lon + '&hourly=' + OM_HOURLY + '&daily=' + OM_DAILY +
    '&timezone=auto&forecast_days=' + Math.min(16, Math.max(1, days)) + '&past_days=1&wind_speed_unit=ms';
}
function om_cond(code) { var w = OM_WMO[code]; return w ? { description: { text: w[0] }, type: w[1] } : null; }
function om_at(a, i) { return a && i >= 0 && i < a.length && a[i] !== null && a[i] !== undefined ? a[i] : null; }
function om_mode(list) { var c = {}, best = null; list.forEach(function (x) { if (x === null) return; c[x] = (c[x] || 0) + 1; if (best === null || c[x] > c[best] || (c[x] === c[best] && x > best)) best = x; }); return best === null ? null : Number(best); }

/** @param {Object} j Open-Meteo JSON  @param {number} nowMs current time (ms) */
function openMeteoToRaw(j, nowMs) {
  var off = (j.utc_offset_seconds || 0) * 1000, H = j.hourly || {}, D = j.daily || {};
  var utcOf = function (local) { return Date.parse(local.length === 10 ? local + 'T00:00:00Z' : local + (local.length === 16 ? ':00' : '') + 'Z') - off; };
  var nowHour = Math.floor(nowMs / 3600000) * 3600000;
  var all = (H.time || []).map(function (t, i) {
    var u = utcOf(t), dir = om_at(H.wind_direction_10m, i), sw = om_at(H.shortwave_radiation, i + 1), pr = om_at(H.precipitation, i + 1);
    return {
      interval: { startTime: new Date(u).toISOString(), endTime: new Date(u + 3600000).toISOString() },
      displayDateTime: { year: +t.slice(0, 4), month: +t.slice(5, 7), day: +t.slice(8, 10), hours: +t.slice(11, 13) || 0 },
      isDaytime: om_at(H.is_day, i) === 1, _code: om_at(H.weather_code, i), weatherCondition: om_cond(om_at(H.weather_code, i)),
      temperature: { degrees: om_at(H.temperature_2m, i) }, feelsLikeTemperature: { degrees: om_at(H.apparent_temperature, i) },
      dewPoint: { degrees: om_at(H.dew_point_2m, i) }, relativeHumidity: om_at(H.relative_humidity_2m, i),
      precipitation: { probability: { percent: om_at(H.precipitation_probability, i) }, qpf: { quantity: pr, unit: 'MILLIMETERS' } },
      airPressure: { meanSeaLevelMillibars: om_at(H.pressure_msl, i) }, cloudCover: om_at(H.cloud_cover, i), uvIndex: om_at(H.uv_index, i),
      visibility: { distance: om_at(H.visibility, i) === null ? null : H.visibility[i] / 1000 },
      wind: { direction: { degrees: dir, cardinal: dir === null ? '' : OM_CARD[Math.round(dir / 22.5) % 16] },
        speed: { value: om_at(H.wind_speed_10m, i), unit: 'METERS_PER_SECOND' }, gust: { value: om_at(H.wind_gusts_10m, i), unit: 'METERS_PER_SECOND' } },
      // Open-Meteo radiation and precipitation are means / sums over the PRECEDING hour → value at t+1 belongs to [t, t+1)
      _rs: sw === null ? null : sw * 0.0036, _u: u
    };
  }).filter(function (h) { return h.temperature.degrees !== null; });
  var history = all.filter(function (h) { return h._u < nowHour && h._u >= nowHour - 24 * 3600000; });
  var hours = all.filter(function (h) { return h._u >= nowHour; });
  var today = new Date(nowMs + off).toISOString().slice(0, 10);
  var mean = function (a) { a = a.filter(function (x) { return x !== null && x !== undefined; }); return a.length ? a.reduce(function (s, x) { return s + x; }, 0) / a.length : null; };
  var part = function (hs, code) {
    return { weatherCondition: om_cond(code), relativeHumidity: mean(hs.map(function (h) { return h.relativeHumidity; })),
      cloudCover: mean(hs.map(function (h) { return h.cloudCover; })),
      wind: { speed: { value: mean(hs.map(function (h) { return h.wind.speed.value; })), unit: 'METERS_PER_SECOND' } } };
  };
  var days = [];
  (D.time || []).forEach(function (d, i) {
    if (d < today) return;
    var hs = all.filter(function (h) { return h.interval && (h.displayDateTime.year + '-' + gw_pad(h.displayDateTime.month) + '-' + gw_pad(h.displayDateTime.day)) === d; });
    var dayH = hs.filter(function (h) { return h.isDaytime; }), nightH = hs.filter(function (h) { return !h.isDaytime; });
    var dt = part(dayH.length ? dayH : hs, om_at(D.weather_code, i));
    dt.uvIndex = om_at(D.uv_index_max, i);
    dt.precipitation = { probability: { percent: om_at(D.precipitation_probability_max, i) }, qpf: { quantity: om_at(D.precipitation_sum, i), unit: 'MILLIMETERS' } };
    var nt = part(nightH.length ? nightH : hs, om_mode(nightH.map(function (h) { return h._code; })));
    nt.precipitation = { probability: { percent: null }, qpf: { quantity: 0, unit: 'MILLIMETERS' } };
    var sr = om_at(D.sunrise, i), ss = om_at(D.sunset, i);
    days.push({
      displayDate: { year: +d.slice(0, 4), month: +d.slice(5, 7), day: +d.slice(8, 10) },
      maxTemperature: { degrees: om_at(D.temperature_2m_max, i) }, minTemperature: { degrees: om_at(D.temperature_2m_min, i) },
      daytimeForecast: dt, nighttimeForecast: nt,
      sunEvents: { sunriseTime: sr ? new Date(utcOf(sr)).toISOString() : null, sunsetTime: ss ? new Date(utcOf(ss)).toISOString() : null },
      _rs: om_at(D.shortwave_radiation_sum, i), _et0ref: om_at(D.et0_fao_evapotranspiration, i)
    });
  });
  return { hours: hours, history: history, days: days, timeZone: j.timezone || '', elevation: gw_num(j.elevation), provider: 'Open-Meteo' };
}
