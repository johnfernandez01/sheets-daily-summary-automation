/**
 * Daily summary automation — sample / demo Apps Script.
 *
 * Formats a "Daily Tracker" sheet and emails a short HTML summary of
 * the current day's rows. Designed to be pasted into a bound Google
 * Apps Script project and run from a custom menu or a time-driven
 * trigger.
 *
 * This is a portfolio sample, not a client project. Swap CONFIG.EMAIL_TO
 * and the column layout to match a real workbook before using it.
 */

const CONFIG = {
  SHEET_NAME: 'Daily Tracker',
  HEADER_BACKGROUND: '#0F2C4C',
  HEADER_COLOR: '#FFFFFF',
  ZEBRA_COLOR: '#F4F7FA',
  CURRENCY_COLUMNS: ['D', 'E', 'F'], // Revenue, Refunds, Net
  DATE_COLUMN: 'A',
  STATUS_COLUMN: 'H',
  EMAIL_SUBJECT_PREFIX: 'Daily operations summary',
  // Leave blank to email the account that runs the script.
  EMAIL_TO: '',
};

/**
 * Adds a custom menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Daily summary')
    .addItem('Format the sheet', 'formatSheet')
    .addItem("Email today's summary", 'emailDailySummary')
    .addSeparator()
    .addItem('Install a daily 8:00 AM trigger', 'installDailyTrigger')
    .addToUi();
}

/**
 * Applies header styling, number formats, freeze, filter, and
 * simple status colors. Safe to run more than once.
 */
function formatSheet() {
  const sheet = getTrackerSheet_();
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol);
  const data = sheet.getRange(1, 1, lastRow, lastCol);

  header.setFontFamily('Arial');
  header.setFontWeight('bold');
  header.setFontColor(CONFIG.HEADER_COLOR);
  header.setBackground(CONFIG.HEADER_BACKGROUND);
  header.setHorizontalAlignment('left');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);

  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, lastCol).setFontFamily('Arial');
    for (let row = 2; row <= lastRow; row++) {
      const fill = row % 2 === 0 ? CONFIG.ZEBRA_COLOR : '#FFFFFF';
      sheet.getRange(row, 1, 1, lastCol).setBackground(fill);
    }
    sheet.getRange(CONFIG.DATE_COLUMN + '2:' + CONFIG.DATE_COLUMN + lastRow)
      .setNumberFormat('yyyy-mm-dd');
    CONFIG.CURRENCY_COLUMNS.forEach(function (col) {
      sheet.getRange(col + '2:' + col + lastRow).setNumberFormat('$#,##0.00');
    });
  }

  data.createFilter();
  applyStatusColors_(sheet, lastRow);
  sheet.autoResizeColumns(1, lastCol);
}

/**
 * Builds and sends the daily summary email for today's rows.
 */
function emailDailySummary() {
  const sheet = getTrackerSheet_();
  const today = toIsoDate_(new Date());
  const rows = readDataRows_(sheet).filter(function (row) {
    return row.date === today;
  });

  const recipient = CONFIG.EMAIL_TO || Session.getActiveUser().getEmail();
  if (!recipient) {
    throw new Error('No email recipient is available. Set CONFIG.EMAIL_TO.');
  }

  const summary = summarize_(rows, today);
  MailApp.sendEmail({
    to: recipient,
    subject: CONFIG.EMAIL_SUBJECT_PREFIX + ' — ' + today,
    htmlBody: renderEmail_(summary),
  });
}

/**
 * Replaces any existing daily trigger for emailDailySummary with one
 * that runs at 8:00 in the script timezone (America/Denver in the
 * sample manifest).
 */
function installDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'emailDailySummary') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  ScriptApp.newTrigger('emailDailySummary')
    .timeBased()
    .atHour(8)
    .everyDays(1)
    .create();
}

function getTrackerSheet_() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    throw new Error('No sheet named "' + CONFIG.SHEET_NAME + '".');
  }
  return sheet;
}

function readDataRows_(sheet) {
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  const index = {};
  headers.forEach(function (name, i) {
    index[String(name).trim().toLowerCase()] = i;
  });

  return values
    .filter(function (row) {
      return row.some(function (cell) {
        return cell !== '' && cell !== null;
      });
    })
    .map(function (row) {
      return {
        date: toIsoDate_(row[index.date]),
        channel: String(row[index.channel] || ''),
        orders: Number(row[index.orders] || 0),
        revenue: Number(row[index.revenue] || 0),
        refunds: Number(row[index.refunds] || 0),
        net: Number(row[index.net] || 0),
        notes: String(row[index.notes] || ''),
        status: String(row[index.status] || ''),
      };
    });
}

function summarize_(rows, today) {
  const byChannel = {};
  let orders = 0;
  let revenue = 0;
  let refunds = 0;
  let net = 0;
  const exceptions = [];

  rows.forEach(function (row) {
    orders += row.orders;
    revenue += row.revenue;
    refunds += row.refunds;
    net += row.net;
    if (!byChannel[row.channel]) {
      byChannel[row.channel] = { channel: row.channel, orders: 0, revenue: 0, refunds: 0, net: 0 };
    }
    byChannel[row.channel].orders += row.orders;
    byChannel[row.channel].revenue += row.revenue;
    byChannel[row.channel].refunds += row.refunds;
    byChannel[row.channel].net += row.net;
    if (row.status !== 'Closed' || row.refunds > 0) {
      exceptions.push(row);
    }
  });

  const channels = Object.keys(byChannel)
    .map(function (key) { return byChannel[key]; })
    .sort(function (a, b) { return b.net - a.net; });

  return { today: today, rowCount: rows.length, orders: orders, revenue: revenue, refunds: refunds, net: net, channels: channels, exceptions: exceptions };
}

function renderEmail_(summary) {
  const money = function (value) {
    return '$' + Number(value).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  };
  const channelRows = summary.channels.map(function (row) {
    return '<tr><td>' + escapeHtml_(row.channel) + '</td><td>' + row.orders + '</td><td>' + money(row.revenue) + '</td><td>' + money(row.refunds) + '</td><td>' + money(row.net) + '</td></tr>';
  }).join('');
  const exceptionRows = summary.exceptions.length
    ? summary.exceptions.map(function (row) {
        return '<tr><td>' + escapeHtml_(row.channel) + '</td><td>' + escapeHtml_(row.status) + '</td><td>' + money(row.refunds) + '</td><td>' + escapeHtml_(row.notes) + '</td></tr>';
      }).join('')
    : '<tr><td colspan="4">No open rows or refunds today.</td></tr>';

  return (
    '<div style="font:14px/1.5 Arial,sans-serif;color:#102033;">' +
    '<p style="letter-spacing:.08em;text-transform:uppercase;color:#5b6b7c;font-size:11px;margin:0 0 6px;">Sample / demo email</p>' +
    '<h1 style="font-size:20px;margin:0 0 8px;">Daily operations summary</h1>' +
    '<p style="margin:0 0 16px;">' + escapeHtml_(summary.today) + ' · ' + summary.rowCount + ' rows · ' +
    summary.orders + ' orders · Net ' + money(summary.net) + '</p>' +
    '<table cellpadding="8" cellspacing="0" style="border-collapse:collapse;min-width:480px;">' +
    '<thead><tr style="background:#0F2C4C;color:#fff;text-align:left;">' +
    '<th>Channel</th><th>Orders</th><th>Revenue</th><th>Refunds</th><th>Net</th></tr></thead>' +
    '<tbody>' + channelRows + '</tbody></table>' +
    '<h2 style="font-size:16px;margin:20px 0 8px;">Exceptions</h2>' +
    '<table cellpadding="8" cellspacing="0" style="border-collapse:collapse;min-width:480px;">' +
    '<thead><tr style="background:#f4f7fa;text-align:left;"><th>Channel</th><th>Status</th><th>Refunds</th><th>Notes</th></tr></thead>' +
    '<tbody>' + exceptionRows + '</tbody></table>' +
    '<p style="color:#5b6b7c;font-size:12px;margin-top:20px;">Sent by a sample Apps Script. This is a portfolio demo, not a live client report.</p>' +
    '</div>'
  );
}

function applyStatusColors_(sheet, lastRow) {
  if (lastRow < 2) {
    return;
  }
  const range = sheet.getRange(CONFIG.STATUS_COLUMN + '2:' + CONFIG.STATUS_COLUMN + lastRow);
  sheet.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Closed').setBackground('#D9F2E6').setFontColor('#0B6B3A').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Open').setBackground('#FFF4D6').setFontColor('#8A5A00').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Issue').setBackground('#FDE2E1').setFontColor('#9B1C1C').setRanges([range]).build(),
  ]);
}

function toIsoDate_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  return String(value || '').slice(0, 10);
}

function escapeHtml_(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
