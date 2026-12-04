const BASE = 'https://us-or-rly101.zwift.com/api';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Zwift').addItem('Загрузить результаты', 'importEvent').addItem('Установить токен', 'setToken').addToUi();
}

function setToken() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.prompt('Токен Zwift', 'Вставьте действующий Bearer-токен:', ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton() !== ui.Button.OK) return;
  const token = result.getResponseText().trim().replace(/^Bearer\s+/i, '');
  if (!token) throw new Error('Токен не указан');
  PropertiesService.getUserProperties().setProperty('ZWIFT_TOKEN', token);
  ui.alert('Токен сохранён для текущего пользователя.');
}

function getJson(path, token) {
  const response = UrlFetchApp.fetch(BASE + path, {headers: {Authorization: 'Bearer ' + token, Accept: 'application/json'}, muteHttpExceptions: true});
  const status = response.getResponseCode();
  if (status !== 200) throw new Error('Zwift вернул HTTP ' + status + (status === 401 ? '. Токен истёк или недействителен.' : status === 403 ? '. Нет доступа к событию.' : '.'));
  return JSON.parse(response.getContentText());
}

function importEvent() {
  const ui = SpreadsheetApp.getUi();
  const token = PropertiesService.getUserProperties().getProperty('ZWIFT_TOKEN');
  if (!token) { ui.alert('Сначала установите токен через меню Zwift.'); return; }
  const answer = ui.prompt('Результаты Zwift', 'Введите ID события:', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  const id = answer.getResponseText().trim();
  if (!/^\d+$/.test(id)) throw new Error('ID должен состоять из цифр.');
  const event = getJson('/events/' + id, token);
  const rows = [];
  for (const group of (event.eventSubgroups || [])) {
    for (let start = 0; ; start += 50) {
      const result = getJson('/race-results/entries?event_subgroup_id=' + encodeURIComponent(group.id) + '&limit=50&start=' + start, token);
      const entries = result.entries || [];
      for (const e of entries) {
        const a=e.activityData || {}, p=e.profileData || {}, s=e.sensorData || {}, c=e.criticalP || {}, h=s.heartRateData || {};
        const kg = p.weightInGrams ? p.weightInGrams / 1000 : '';
        const ratio = w => kg && w != null ? w / kg : '';
        rows.push([group.label, e.rank, [p.firstName,p.lastName].filter(Boolean).join(' '), String(e.profileId || ''), a.durationInMilliseconds, a.endDate || '', s.avgWatts, kg, ratio(s.avgWatts), h.heartRateMonitor ? h.avgHeartRate : '', c.criticalP15Seconds, c.criticalP1Minute, c.criticalP5Minutes, c.criticalP20Minutes, e.rankingValueWinnerDifference, a.segmentDistanceInMeters, a.elevationInMeters]);
      }
      if (entries.length < 50) break;
    }
  }
  const ss = SpreadsheetApp.getActive();
  const name = 'Zwift ' + id;
  const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  sheet.clearContents();
  const headers = ['Группа','Место','Участник','Zwift ID','Время, мс','Финиш UTC','Средние Вт','Вес, кг','Вт/кг','Пульс','15 сек, Вт','1 мин, Вт','5 мин, Вт','20 мин, Вт','Отставание, мс','Дистанция, м','Набор, м'];
  sheet.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold');
  if (rows.length) sheet.getRange(2,1,rows.length,headers.length).setValues(rows);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
  ui.alert('Загружено результатов: ' + rows.length);
}

