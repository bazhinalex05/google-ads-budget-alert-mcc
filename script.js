/* MCC: перевірка бюджетів і підготовка повідомлень. Чернетка. */
var CONTROL_SPREADSHEET_URL = 'PASTE_CONTROL_SPREADSHEET_URL_HERE';
var SHEET_NAME = 'Budget Alerts';
var DAYS_LEFT_THRESHOLD = 3;
var ALERT_TIME_ZONE = 'Europe/Kiev';
var ALERT_START_HOUR = 9;
var ALERT_END_HOUR = 18;

function main() {
  var sheet = SpreadsheetApp.openByUrl(CONTROL_SPREADSHEET_URL).getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Не знайдено лист Budget Alerts.');
  var rows = sheet.getDataRange().getValues();
  var expected = ['Увімкнено', 'Клієнт', 'Google Ads ID', 'Telegram Chat ID', 'Мова', 'Денний бюджет', 'Залишок', 'Днів залишилось'];
  expected.forEach(function (name, i) { if (rows[0][i] !== name) throw new Error('Перевірте заголовки Budget Alerts.'); });
  var clients = {};
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] !== true) continue;
    var id = String(rows[i][2]).replace(/[-\s]/g, '');
    var language = String(rows[i][4]).trim().toLowerCase();
    if (!/^\d{10}$/.test(id) || ['uk', 'ru'].indexOf(language) < 0) throw new Error('Некоректні дані в рядку ' + (i + 1));
    if (clients[id]) throw new Error('Повторний Google Ads ID у рядку ' + (i + 1));
    clients[id] = {id: id, language: language};
  }
  var ids = Object.keys(clients);
  if (!ids.length) { Logger.log('Немає увімкнених клієнтів.'); return; }
  if (ids.length > 50) throw new Error('За один запуск можна обробити до 50 акаунтів.');
  var selector = AdsManagerApp.accounts().withIds(ids);
  var found = {}, it = selector.get();
  while (it.hasNext()) found[it.next().getCustomerId().replace(/-/g, '')] = true;
  var missing = ids.filter(function (id) { return !found[id]; });
  if (missing.length) throw new Error('Немає доступу до акаунтів: ' + missing.join(', '));
  selector.executeInParallel('processBudget', 'finishBudgets', JSON.stringify(clients));
}

function processBudget(input) {
  var account = AdsApp.currentAccount(), id = account.getCustomerId().replace(/-/g, '');
  var client = JSON.parse(input)[id];
  try {
    var dailyBudget = getEnabledDailyBudget_();
    var remaining = getSingleFiniteAccountBudget_();
    var weekday = Utilities.formatDate(new Date(), ALERT_TIME_ZONE, 'u');
    var threshold = DAYS_LEFT_THRESHOLD + (weekday === '5' ? 2 : 0);
    var currency = account.getCurrencyCode();
    if (remaining === null) return JSON.stringify({id: id, daily: dailyBudget, remaining: null, days: null, threshold: dailyBudget * threshold, currency: currency, status: '✅ Необмежений бюджет: залишок передоплати недоступний'});
    var days = dailyBudget > 0 ? remaining / dailyBudget : null;
    var status = '✅ Все ок';
    if (days !== null && days <= threshold) status = sendAlert_(client, account, dailyBudget, remaining, days);
    return JSON.stringify({id: id, daily: dailyBudget, remaining: remaining, days: days === null ? null : Math.round(days * 100) / 100, threshold: dailyBudget * threshold, currency: currency, status: status});
  } catch (e) {
    Logger.log('Помилка для ' + id + ': ' + String(e));
    return JSON.stringify({id: id, error: String(e)});
  }
}

function getEnabledDailyBudget_() {
  var selectors = [AdsApp.campaigns(), AdsApp.shoppingCampaigns(), AdsApp.performanceMaxCampaigns(), AdsApp.videoCampaigns()];
  var seen = {}, total = 0;
  selectors.forEach(function (selector) {
    var it = selector.withCondition('Status = ENABLED').get();
    while (it.hasNext()) {
      var budget = it.next().getBudget(), id = String(budget.getId());
      if (!seen[id]) { seen[id] = true; total += budget.getAmount(); }
    }
  });
  return total;
}

function getSingleFiniteAccountBudget_() {
  var it = AdsApp.search('SELECT account_budget.status, account_budget.approved_start_date_time, account_budget.proposed_start_date_time, account_budget.approved_end_date_time, account_budget.adjusted_spending_limit_micros, account_budget.adjusted_spending_limit_type, account_budget.amount_served_micros FROM account_budget WHERE account_budget.status = APPROVED');
  var now = Utilities.formatDate(new Date(), AdsApp.currentAccount().getTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  var candidates = [], unlimited = false;
  while (it.hasNext()) {
    var b = it.next().accountBudget;
    var start = b.approvedStartDateTime || b.proposedStartDateTime;
    if ((start && start > now) || (b.approvedEndDateTime && b.approvedEndDateTime <= now)) continue;
    if (b.adjustedSpendingLimitType === 'INFINITE') { unlimited = true; continue; }
    if (b.adjustedSpendingLimitMicros == null || b.amountServedMicros == null) continue;
    candidates.push((Number(b.adjustedSpendingLimitMicros) - Number(b.amountServedMicros)) / 1000000);
  }
  if (!candidates.length && unlimited) return null;
  if (candidates.length !== 1 || !isFinite(candidates[0])) throw new Error('Неможливо однозначно визначити залишок бюджету акаунта.');
  return candidates[0];
}

function sendAlert_(client, account, daily, remaining, days) {
  var now = new Date();
  var hour = Number(Utilities.formatDate(now, ALERT_TIME_ZONE, 'H'));
  var endHour = Utilities.formatDate(now, ALERT_TIME_ZONE, 'u') === '5' ? 16 : ALERT_END_HOUR;
  if (hour < ALERT_START_HOUR || hour >= endHour) return 'очікує робочого часу';
  var uk = client.language === 'uk';
  var currency = account.getCurrencyCode();
  var message = (uk ? 'Увага: кошти на рекламу закінчуються' : 'Внимание: средства на рекламу заканчиваются') + '\n' + account.getName() + '\n' + (uk ? 'Денний бюджет: ' : 'Дневной бюджет: ') + daily.toFixed(2) + ' ' + currency + '\n' + (uk ? 'Орієнтовний залишок рекламного бюджету: ' : 'Ориентировочный остаток рекламного бюджета: ') + remaining.toFixed(2) + ' ' + currency + '\n' + (uk ? 'Орієнтовно днів залишилось: ' : 'Примерно дней осталось: ') + days.toFixed(1);
  return message;
}

function finishBudgets(results) {
  var sheet = SpreadsheetApp.openByUrl(CONTROL_SPREADSHEET_URL).getSheetByName(SHEET_NAME);
  var rows = sheet.getDataRange().getValues();
  var timestampColumn = rows[0].indexOf('Остання успішна обробка') + 1;
  var statusColumn = rows[0].indexOf('Статус') + 1;
  var thresholdColumn = rows[0].indexOf('Поріг сповіщення') + 1;
  var currencyColumn = rows[0].indexOf('Валюта') + 1;
  if (!timestampColumn || !statusColumn || !thresholdColumn || !currencyColumn) throw new Error('Не знайдено колонки діагностики.');
  var failures = [];
  results.forEach(function (result) {
    var payload;
    try { payload = JSON.parse(result.getReturnValue() || '{}'); } catch (e) { payload = {}; }
    var id = result.getCustomerId().replace(/-/g, '');
    var error = result.getStatus() !== 'OK' || payload.error || payload.id !== id ? String(payload.error || result.getError() || 'Некоректна відповідь обробника') : '';
    if (error) failures.push(id);
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === true && String(rows[i][2]).replace(/[-\s]/g, '') === id) {
        if (error) {
          sheet.getRange(i + 1, 6, 1, 3).clearContent();
          sheet.getRange(i + 1, statusColumn).setValue('Помилка: ' + error);
          Logger.log('Не оброблено ' + id + ': ' + error);
          return;
        }
        sheet.getRange(i + 1, 6, 1, 3).setValues([[payload.daily, payload.remaining === null ? '' : payload.remaining, payload.days === null ? '' : payload.days]]);
        sheet.getRange(i + 1, 8).setNumberFormat('0.##');
        sheet.getRange(i + 1, thresholdColumn).setValue(payload.threshold);
        sheet.getRange(i + 1, currencyColumn).setValue(payload.currency);
        if (payload.remaining !== null) sheet.getRange(i + 1, timestampColumn).setValue(new Date()).setNumberFormat('dd.MM.yyyy HH:mm:ss');
        sheet.getRange(i + 1, statusColumn).setValue(payload.status);
        Logger.log('Оброблено ' + id + ': ' + payload.status);
      }
    }
  });
  if (failures.length) throw new Error('Не вдалося перевірити акаунти: ' + failures.join(', '));
}

