/**
 * One Job Automated – Video 2: Termin-Erinnerungen per E-Mail
 * Google Kalender + Apps Script + Mail. Kostenlos.
 *
 * Einmal ausführen: setup()
 * Danach läuft alles automatisch (stündlich).
 * Am Ende: summary()  -> schreibt die Messwerte ins Blatt "Summary".
 */

const CALENDAR_NAME = 'OJA Test';
const BUSINESS_NAME = 'OJA Test Practice';
const ADDRESS = 'Main Street 12';

// ---------- 1. Einrichtung ----------
function setup() {
  const cal = getCal_();
  const props = PropertiesService.getScriptProperties();

  // Log-Tabelle anlegen
  if (!props.getProperty('SHEET_ID')) {
    const ss = SpreadsheetApp.create('OJA Reminder Log');
    const log = ss.getActiveSheet().setName('Log');
    log.appendRow(['time', 'appointment', 'start', 'stage', 'to', 'status', 'run_ms']);
    ss.insertSheet('Summary');
    props.setProperty('SHEET_ID', ss.getId());
  }

  createTestAppointments_(cal);

  // Stündlicher Lauf + einmaliger Fehlertest nach 26 Stunden
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendReminders').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('moveAndCancel').timeBased().after(26 * 3600 * 1000).create();

  props.setProperty('SETUP_AT', new Date().toISOString());
  sendReminders(); // erster Lauf sofort
  Logger.log('Fertig. Log: ' + SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getUrl());
}

// ---------- 2. Das eigentliche System ----------
function sendReminders() {
  const t0 = Date.now();
  const cal = getCal_();
  const now = new Date();
  const in24h = new Date(now.getTime() + 24 * 3600 * 1000);
  const events = cal.getEvents(now, in24h);

  events.forEach(ev => {
    const start = ev.getStartTime();
    const startKey = String(start.getTime());
    const hoursLeft = (start - now) / 3600000;
    const to = findEmail_(ev);

    if (!to) {
      if (!ev.getTag('callList')) {
        ev.setTag('callList', '1');
        log_(ev, 'call-list', '', 'NO_EMAIL', t0);
      }
      return;
    }

    if (hoursLeft <= 2) {
      // Stufe 2: kurze Erinnerung 2 Stunden vorher
      if (ev.getTag('rem2') !== startKey) {
        send_(to, ev, 'Today at ' + fmt_(start, 'HH:mm'),
          'Hi ' + clientName_(ev) + ',\n\nsee you today at ' + fmt_(start, 'HH:mm') +
          ' at ' + ADDRESS + '.\n\n' + BUSINESS_NAME);
        ev.setTag('rem2', startKey);
        log_(ev, '2h', to, 'SENT', t0);
      }
    } else {
      // Stufe 1: Erinnerung bis 24 Stunden vorher (bei Verschiebung erneut)
      const sent = ev.getTag('rem24');
      if (sent !== startKey) {
        const moved = !!sent;
        send_(to, ev, (moved ? 'Updated time: ' : 'Reminder: ') + fmt_(start, 'EEE d MMM, HH:mm'),
          'Hi ' + clientName_(ev) + ',\n\n' +
          (moved ? 'your appointment has moved. New time: ' : 'a reminder: your appointment is on ') +
          fmt_(start, 'EEEE d MMMM, HH:mm') + ' at ' + ADDRESS + '.\n\n' +
          'Need to move it? Just reply to this email.\n\n' + BUSINESS_NAME);
        ev.setTag('rem24', startKey);
        log_(ev, moved ? '24h-moved' : '24h', to, 'SENT', t0);
      }
    }
  });
}

// ---------- 3. Fehlertest: ein Termin wird verschoben, einer abgesagt ----------
function moveAndCancel() {
  const cal = getCal_();
  const now = new Date();
  const evs = cal.getEvents(now, new Date(now.getTime() + 72 * 3600 * 1000));
  const moved = evs.find(e => e.getTag('rem24') && !e.getTag('rem2'));
  if (moved) {
    const s = new Date(moved.getStartTime().getTime() + 3 * 3600 * 1000);
    moved.setTime(s, new Date(s.getTime() + 30 * 60 * 1000));
    log_(moved, 'test', '', 'MOVED_BY_TEST', Date.now());
  }
  const cancel = evs.find(e => e !== moved && e.getTag('rem24') && !e.getTag('rem2'));
  if (cancel) {
    log_(cancel, 'test', '', 'CANCELLED_BY_TEST', Date.now());
    cancel.deleteEvent();
  }
}

// ---------- 4. Messwerte ----------
function summary() {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  const rows = ss.getSheetByName('Log').getDataRange().getValues().slice(1);
  const count = (f) => rows.filter(f).length;
  const sentKeys = rows.filter(r => r[5] === 'SENT').map(r => r[1] + '|' + r[2] + '|' + r[3]);
  const dupes = sentKeys.length - new Set(sentKeys).size;
  const runs = rows.filter(r => r[6] !== '').map(r => Number(r[6]));
  const out = [
    ['metric', 'value'],
    ['reminders sent (24h)', count(r => r[3] === '24h' && r[5] === 'SENT')],
    ['reminders sent (2h)', count(r => r[3] === '2h' && r[5] === 'SENT')],
    ['updated-time reminders', count(r => r[3] === '24h-moved')],
    ['call list (no email)', count(r => r[5] === 'NO_EMAIL')],
    ['test: moved', count(r => r[5] === 'MOVED_BY_TEST')],
    ['test: cancelled', count(r => r[5] === 'CANCELLED_BY_TEST')],
    ['duplicates', dupes],
    ['max run time (ms)', runs.length ? Math.max.apply(null, runs) : 0],
    ['send errors', count(r => String(r[5]).indexOf('ERROR') === 0)],
    ['mail quota left today', MailApp.getRemainingDailyQuota()],
    ['setup at', PropertiesService.getScriptProperties().getProperty('SETUP_AT')],
  ];
  const sh = ss.getSheetByName('Summary');
  sh.clear();
  sh.getRange(1, 1, out.length, 2).setValues(out);
  Logger.log(out.map(r => r.join(': ')).join('\n'));
}

// ---------- Hilfsfunktionen ----------
function createTestAppointments_(cal) {
  const me = Session.getEffectiveUser().getEmail();
  const [user, domain] = me.split('@');
  const base = new Date();
  base.setMinutes(0, 0, 0);
  for (let i = 1; i <= 20; i++) {
    // verteilt über die nächsten ~48 Stunden, nur zwischen 8 und 19 Uhr
    let start = new Date(base.getTime() + (3 + i * 2.3) * 3600 * 1000);
    if (start.getHours() < 8) start.setHours(8 + (i % 5));
    if (start.getHours() > 18) start.setHours(9 + (i % 6));
    start.setMinutes(i % 2 ? 0 : 30);
    const end = new Date(start.getTime() + 30 * 60 * 1000);
    const noEmail = (i === 5 || i === 12); // Fehlerfall: keine E-Mail
    cal.createEvent('Appointment ' + i + ' – Client ' + i, start, end, {
      description: noEmail ? 'phone only' : 'email: ' + user + '+oja' + i + '@' + domain,
    });
  }
}

function findEmail_(ev) {
  const m = (ev.getDescription() || '').match(/[\w.+-]+@[\w-]+\.[\w.]+/);
  if (m) return m[0];
  const g = ev.getGuestList();
  return g.length ? g[0].getEmail() : null;
}

function send_(to, ev, subject, body) {
  try {
    MailApp.sendEmail({ to: to, subject: subject, body: body, name: BUSINESS_NAME });
  } catch (e) {
    log_(ev, 'send', to, 'ERROR ' + e.message, Date.now());
    throw e;
  }
}

function log_(ev, stage, to, status, t0) {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  SpreadsheetApp.openById(id).getSheetByName('Log').appendRow([
    new Date(), ev.getTitle(), ev.getStartTime(), stage, to, status, Date.now() - t0,
  ]);
}

function clientName_(ev) { return ev.getTitle().split('–').pop().trim(); }
function fmt_(d, p) { return Utilities.formatDate(d, Session.getScriptTimeZone(), p); }
function getCal_() {
  const c = CalendarApp.getCalendarsByName(CALENDAR_NAME)[0];
  if (!c) throw new Error('Kalender "' + CALENDAR_NAME + '" nicht gefunden. Bitte zuerst anlegen.');
  return c;
}
