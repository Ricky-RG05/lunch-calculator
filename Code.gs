/**
 * Lunch benefit calculator: saves each request in this Google Sheet, emails the breakdown and sets a sales task.
 * Case study demo. Run setup() once from the editor, then deploy as a web app (see README.md).
 */
const SHEET = 'Leads'
const ZONE = 'Europe/Berlin'
const BOOKING_LINK = 'https://example.com/tasting'                       // placeholder
const PER_ADDRESS = 3, PER_DAY = 30, ROWS_PER_DAY = 200                  // emails to one address, emails in total, saved requests
const COLUMNS = ['timestamp', 'name', 'role', 'company', 'email', 'people_on_site', 'current_lunch', 'postcode', 'days', 'participation', 'price', 'subsidy',
  'monthly_cost', 'contact_allowed', 'source', 'status', 'next_step', 'task_due', 'email_sent']
const FORMATS = { timestamp: 'yyyy-mm-dd hh:mm:ss', people_on_site: '0', days: '0', participation: '0', price: '0.00', subsidy: '0.00', monthly_cost: '0.00', task_due: 'yyyy-mm-dd' }
const ROLES = ['', 'office', 'hr', 'finance', 'management', 'other']
const LUNCH = ['', 'nothing', 'own_canteen', 'canteen_unused', 'vouchers', 'delivery', 'other']

// ---- calculation: start (the same block is in Code.gs; test.mjs checks that they are equal) ----
const VALUES = {
  year: 2027,
  mealValue: 4.70,          // official value of a lunch (Sachbezugswert)
  maxOnTop: 3.10,           // the employer may add this much: 7.80 per working day
  wageTax: 0.25,            // flat-rate wage tax
  solidarity: 0.055,        // on that tax
  source: '17. Verordnung zur Änderung der SvEV, BGBl. 2026 I Nr. 324',
}
const LIMITS = { people: [1, 5000], days: [1, 5], participation: [10, 100], price: [7.90, 10.40], subsidy: [0, 7.80] }

function calculate({ people, days, participation, price, subsidy }) {
  const cents = euro => Math.round(euro * 100)                          // whole cents, so that 9.00 - 4.30 is exactly 4.70
  const meals = people * participation * days * 52 / 12 / 100
  const employeePays = (cents(price) - cents(subsidy)) / 100
  const taxable = Math.max(0, cents(VALUES.mealValue) - cents(employeePays)) / 100
  const taxPerMeal = taxable * VALUES.wageTax * (1 + VALUES.solidarity)
  const monthlyCost = meals * (subsidy + taxPerMeal)
  const taxFreeUpTo = Math.min(cents(price) - cents(VALUES.mealValue), cents(VALUES.mealValue) + cents(VALUES.maxOnTop)) / 100
  return { meals, employeePays, taxPerMeal, monthlyCost, costPerPerson: monthlyCost / people, taxFreeUpTo }
}
// ---- calculation: end ----

/** Run this once by hand. It asks for the permissions, remembers this Sheet and writes the header row. */
function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet()
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', book.getId())       // a web app cannot rely on "the active Sheet"
  const sheet = book.getSheetByName(SHEET) || book.insertSheet(SHEET)
  if (sheet.getLastRow() === 0) sheet.appendRow(COLUMNS)
  sheet.setFrozenRows(1)
  sheet.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold')
  console.log('Ready. Emails left today: ' + MailApp.getRemainingDailyQuota())
}

function doGet() {
  return answer({ ok: true, service: 'lunch-calculator' })
}

function doPost(e) {
  try {
    return answer(receive(JSON.parse(e.postData.contents), new Date()))
  } catch (error) {
    console.error(error)
    return answer({ ok: false, error: 'failed' })
  }
}

function answer(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON)
}

function receive(data, now) {
  if (data && data.website) return { ok: true, emailed: true }           // honeypot: a person never fills this in. Nothing is saved
  const lead = validate(data)
  if (!lead) return { ok: false, error: 'invalid' }
  const result = calculate(lead)
  const lock = LockService.getScriptLock()
  lock.waitLock(20000)                                                   // one request after the other, so that the limits hold
  try {
    const sheet = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName(SHEET)
    const today = todaysRows(sheet, now)
    if (today.length >= ROWS_PER_DAY) return { ok: false, error: 'busy' }
    const sent = today.filter(r => r.email_sent === 'yes')
    const allowed = sent.length < PER_DAY && sent.filter(r => String(r.email).toLowerCase() === lead.email).length < PER_ADDRESS
    const row = Object.assign({ timestamp: now, monthly_cost: result.monthlyCost, email_sent: allowed ? 'pending' : 'no: daily limit' }, lead, task(lead, now),
      { contact_allowed: lead.contact_allowed ? 'yes' : 'no' })
    const at = sheet.getLastRow() + 1
    sheet.getRange(at, 1, 1, COLUMNS.length).setNumberFormats([COLUMNS.map(c => FORMATS[c] || '@')]).setValues([COLUMNS.map(c => safe(row[c]))])
    if (!allowed) return { ok: true, emailed: false }
    let state = 'yes'
    try {
      const mail = message(lead, result)
      MailApp.sendEmail({ to: lead.email, subject: mail.subject, body: mail.body, name: 'Lunch-Rechner (Case-Study-Demo)' })
    } catch (error) {
      console.error(error)
      state = 'no: sending failed'
    }
    sheet.getRange(at, COLUMNS.indexOf('email_sent') + 1).setValue(state)
    return { ok: true, emailed: state === 'yes' }
  } finally {
    SpreadsheetApp.flush()
    lock.releaseLock()
  }
}

/** Never trusts the page. Returns null if something is wrong. The costs are calculated here again. */
function validate(d) {
  if (!d || typeof d !== 'object' || d.consent !== true) return null
  const lead = { name: cleanText(d.name), company: cleanText(d.company), email: String(d.email || '').trim().toLowerCase(), role: d.role || '', current_lunch: d.current_lunch || '',
    postcode: String(d.postcode || '').trim(), contact_allowed: d.contact_allowed === true, source: /^[\w-]{1,40}$/.test(d.source) ? d.source : 'direct' }
  for (const field in LIMITS) {
    const value = d[field]
    if (typeof value !== 'number' || !(value >= LIMITS[field][0] && value <= LIMITS[field][1])) return null
    if ((field === 'people' || field === 'days') && value % 1 !== 0) return null
    lead[field] = value
  }
  lead.people_on_site = lead.people
  if (lead.name.length < 2 || lead.company.length < 2) return null
  if (lead.email.length > 120 || !/^[a-z0-9][\w.+-]*@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(lead.email)) return null
  if (ROLES.indexOf(lead.role) < 0 || LUNCH.indexOf(lead.current_lunch) < 0 || !/^(\d{5})?$/.test(lead.postcode)) return null
  return lead
}

/** Names and companies: letters, numbers and a few signs, one line, no links. They are the only text from the form that gets into the email. */
function cleanText(value) {
  return String(value || '').normalize('NFC').replace(/https?:|www\./gi, ' ').replace(/[^\p{L}\p{M}\p{N} .,&'’()+-]/gu, ' ').replace(/\.(?=[^\s.,)])/g, '. ').replace(/\s+/g, ' ').replace(/^[^\p{L}\p{N}]+/u, '').trim().slice(0, 80).trim()
}

/** A value that starts like a formula is written as text. */
function safe(value) {
  return typeof value === 'string' && /^[=+\-@\t\r]/.test(value) ? "'" + value : value
}

function todaysRows(sheet, now) {
  const last = sheet.getLastRow(), count = Math.min(last - 1, ROWS_PER_DAY)
  if (count < 1) return []
  const day = d => Utilities.formatDate(d, ZONE, 'yyyy-MM-dd')
  return sheet.getRange(last - count + 1, 1, count, COLUMNS.length).getValues().map(v => Object.fromEntries(COLUMNS.map((c, i) => [c, v[i]])))
    .filter(r => r.timestamp instanceof Date && day(r.timestamp) === day(now))
}

/** What the sales team should do. The first rule that fits counts. */
function task(lead, now) {
  if (!lead.contact_allowed) return { status: 'closed', next_step: 'Nicht kontaktieren, nur Auswertung', task_due: '' }
  if (lead.people_on_site < 50) return { status: 'closed', next_step: 'zu klein, nur Auswertung', task_due: '' }
  if (lead.current_lunch === 'own_canteen') return { status: 'later', next_step: 'später nachfassen', task_due: '' }
  const due = nextWorkingDay(Utilities.formatDate(now, ZONE, 'yyyy-MM-dd'))
  return { status: 'open', next_step: lead.current_lunch ? 'Tasting anbieten' : 'Tasting anbieten, vorher klären: Gibt es eine Kantine?', task_due: due }
}

/** Monday to Friday, without public holidays in Nuremberg. Takes and returns 'yyyy-MM-dd'. */
function nextWorkingDay(today) {
  const day = new Date(today + 'T12:00:00Z'), text = d => d.toISOString().slice(0, 10)
  do day.setUTCDate(day.getUTCDate() + 1)
  while ([0, 6].indexOf(day.getUTCDay()) >= 0 || holidays(day.getUTCFullYear()).indexOf(text(day)) >= 0)
  return text(day)
}

function holidays(year) {
  const a = year % 19, b = Math.floor(year / 100), c = year % 100, h = (19 * a + b - Math.floor(b / 4) - Math.floor((b - Math.floor((b + 8) / 25) + 1) / 3) + 15) % 30
  const l = (32 + 2 * (b % 4) + 2 * Math.floor(c / 4) - h - c % 4) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451)
  const n = h + l - 7 * m + 114, easter = Date.UTC(year, Math.floor(n / 31) - 1, n % 31 + 1, 12)
  const moving = [-2, 1, 39, 50, 60].map(days => new Date(easter + days * 86400000).toISOString().slice(0, 10))     // Good Friday, Easter Monday, Ascension, Whit Monday, Corpus Christi
  return ['01-01', '01-06', '05-01', '10-03', '11-01', '12-25', '12-26'].map(d => year + '-' + d).concat(moving)
}

function german(value, digits) {
  const parts = value.toFixed(digits).split('.')
  return parts[0].replace(/\B(?=(\d{3})+$)/g, '.') + (parts[1] ? ',' + parts[1] : '')
}

function message(lead, r) {
  const euro = value => german(Math.round(value * 100) / 100, 2) + ' €', least = euro(VALUES.mealValue)
  const meaning = r.taxPerMeal
    ? 'Ihre Mitarbeitenden zahlen weniger als ' + least + ' pro Essen selbst. Für die Differenz fällt Pauschalsteuer an, hier ' + german(r.taxPerMeal, 4) + ' € pro Essen. Sie ist in den Kosten enthalten. Bei diesem Essenspreis fällt bis '
      + euro(r.taxFreeUpTo) + ' Zuschuss keine Pauschalsteuer an.'
    : 'Ihre Mitarbeitenden zahlen mindestens ' + least + ' pro Essen selbst. Deshalb fällt in dieser Rechnung keine Pauschalsteuer an.'
  return {
    subject: 'Ihre Auswertung: Essenszuschuss (Case-Study-Demo)',
    body: ['Case-Study-Demo von Ricardo Ramirez Gutierrez. Keine offizielle E-Mail von Bella&Bona.', '',
      'Guten Tag ' + lead.name + ',', '',
      'hier ist die Auswertung für ' + lead.company + ':', '',
      'Kosten pro Monat: ' + euro(r.monthlyCost),
      'Kosten pro Person vor Ort: ' + euro(r.costPerPerson),
      'Essen pro Monat: ' + german(r.meals, 0),
      'Mitarbeitende zahlen pro Essen: ' + euro(r.employeePays), '',
      'Ihre Angaben:',
      '- Personen vor Ort: ' + german(lead.people, 0),
      '- Tage pro Woche: ' + lead.days,
      '- Beteiligung (Ihre Annahme): ' + german(lead.participation, 0) + ' %',
      '- Preis pro Essen: ' + euro(lead.price),
      '- Zuschuss pro Essen: ' + euro(lead.subsidy), '',
      'Was das bedeutet:', meaning, '',
      'Kostenloses Tasting vereinbaren (Platzhalter, in dieser Demo ohne Funktion):', BOOKING_LINK, '',
      'Vereinfachte Rechnung mit den Werten für ' + VALUES.year + ', ohne Kirchensteuer. Keine Steuerberatung. Bitte klären Sie die Details mit Ihrer Lohnbuchhaltung.', '',
      'Sie bekommen diese E-Mail, weil Ihre Adresse im Rechner eingetragen wurde. Ihre Angaben löschen? Antworten Sie mit „Löschen“.'].join('\n'),
  }
}
