// Run: node --test    (no packages needed; Google's services are replaced by simple stand-ins)
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import test from 'node:test'
import vm from 'node:vm'

const read = name => readFileSync(new URL(name, import.meta.url), 'utf8')
const page = read('index.html'), script = read('Code.gs')
const block = text => text.match(/\/\/ ---- calculation: start[^]*?\/\/ ---- calculation: end ----/)[0].replaceAll('\r', '')
const { calculate, VALUES, LIMITS } = vm.runInNewContext(`${block(page)}\n;({ calculate, VALUES, LIMITS })`)
const DEFAULT = { people: 100, days: 3, participation: 60, price: 9, subsidy: 4 }

export function google() {
  const rows = [], mails = [], stored = {}, state = { quota: 100, broken: false }
  const sheet = {
    getLastRow: () => rows.length, appendRow: r => rows.push([...r]), setFrozenRows() {},
    getRange: (row, column, height = 1, width = 1) => ({
      setFontWeight() {}, setNumberFormats() { return this },
      setValues(v) { v.forEach((r, i) => { rows[row - 1 + i] = [...r] }); return this },
      setValue(v) { rows[row - 1][column - 1] = v },
      getValues: () => rows.slice(row - 1, row - 1 + height).map(r => r.slice(column - 1, column - 1 + width)),
    }),
  }
  const book = { getId: () => 'sheet-1', getSheetByName: () => sheet }
  const world = {
    console: { log() {}, error() {} }, Date,
    SpreadsheetApp: { getActiveSpreadsheet: () => book, openById: id => { assert.equal(id, 'sheet-1'); return book }, flush() {} },
    PropertiesService: { getScriptProperties: () => ({ setProperty: (k, v) => { stored[k] = v }, getProperty: k => stored[k] }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    MailApp: { getRemainingDailyQuota: () => state.quota, sendEmail: m => { if (state.broken) throw new Error('quota'); mails.push(m) } },
    Utilities: { formatDate: (d, zone) => new Intl.DateTimeFormat('sv-SE', { timeZone: zone }).format(d) },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: text => ({ text, setMimeType() { return this } }) },
  }
  vm.createContext(world)
  vm.runInContext(script, world)
  world.setup()
  const post = data => JSON.parse(world.doPost({ postData: { contents: typeof data === 'string' ? data : JSON.stringify(data) } }).text)
  const lead = (i = rows.length - 1) => Object.fromEntries(rows[0].map((c, n) => [c, rows[i][n]]))
  return { world, rows, mails, state, post, lead }
}
const FORM = { ...DEFAULT, name: 'Erika Beispiel', company: 'Beispiel GmbH', email: 'erika@beispiel.example', role: 'hr', current_lunch: 'nothing', postcode: '90402', consent: true, contact_allowed: true, source: 'ad-1', website: '' }

test('the calculation matches the table in the brief', () => {
  for (const [subsidy, pays, tax, cost] of [[4, '5.00', '0.0000', '3120.00'], [5, '4.00', '0.1846', '4044.01'], [7.8, '1.20', '0.9231', '6804.04']]) {
    const r = calculate({ ...DEFAULT, subsidy })
    assert.deepEqual([r.meals, r.employeePays.toFixed(2), r.taxPerMeal.toFixed(4), r.monthlyCost.toFixed(2)], [780, pays, tax, cost])
    assert.equal(r.costPerPerson, r.monthlyCost / 100)
  }
})

test('the tax starts exactly above the limit, for every price and subsidy on the page', () => {
  for (let p = 790; p <= 1040; p += 10) for (let s = 0; s <= 780; s += 10) {
    const r = calculate({ ...DEFAULT, price: p / 100, subsidy: s / 100 })
    assert.equal(r.taxPerMeal > 0, p - s < 470, `${p} ${s}`)
    assert.equal(s / 100 <= r.taxFreeUpTo, r.taxPerMeal === 0, `${p} ${s}`)
    assert.ok(Math.abs(r.monthlyCost - 780 * (s / 100 + Math.max(0, 470 - (p - s)) / 100 * 0.25 * 1.055)) < 1e-6)
  }
})

test('page and script calculate the same, and the sliders keep to the limits', () => {
  assert.equal(block(script), block(page))
  assert.equal(Math.round((VALUES.mealValue + VALUES.maxOnTop) * 100), Math.round(LIMITS.subsidy[1] * 100))
  for (const id of ['participation', 'price', 'subsidy']) {
    const [, min, max, value] = page.match(new RegExp(`id="${id}" type="range" min="([\\d.]+)" max="([\\d.]+)" step="[\\d.]+" value="([\\d.]+)"`))
    assert.deepEqual([Number(min), Number(max), Number(value)], [...LIMITS[id], DEFAULT[id]])
  }
})

test('a request is saved, emailed and gets a task', () => {
  const g = google()
  assert.deepEqual(g.post(FORM), { ok: true, emailed: true })
  const { timestamp, monthly_cost, task_due, ...row } = g.lead()
  assert.ok(timestamp instanceof Date)
  assert.equal(monthly_cost, 3120)
  assert.match(task_due, /^\d{4}-\d\d-\d\d$/)
  assert.deepEqual(row, { name: 'Erika Beispiel', role: 'hr', company: 'Beispiel GmbH', email: 'erika@beispiel.example', people_on_site: 100, current_lunch: 'nothing', postcode: '90402', days: 3, participation: 60, price: 9,
    subsidy: 4, contact_allowed: 'yes', source: 'ad-1', status: 'open', next_step: 'Tasting anbieten', email_sent: 'yes' })
  const [mail] = g.mails
  assert.equal(mail.to, 'erika@beispiel.example')
  assert.match(mail.body.split('\n')[0], /^Case-Study-Demo .* Keine offizielle/)
  for (const part of ['Kosten pro Monat: 3.120,00 €', 'Kosten pro Person vor Ort: 31,20 €', 'keine Pauschalsteuer', 'Keine Steuerberatung']) assert.ok(mail.body.includes(part), part)
  g.post({ ...FORM, subsidy: 7.8 })
  for (const part of ['6.804,04 €', '0,9231 €', 'bis 4,30 € Zuschuss']) assert.ok(g.mails[1].body.includes(part), part)
})

test('the task follows consent, size and lunch', () => {
  const { world } = google(), at = new Date('2026-12-29T18:00:00Z')
  const next = change => { const t = world.task({ contact_allowed: true, people_on_site: 100, current_lunch: 'nothing', ...change }, at); return [t.status, t.next_step, t.task_due] }
  assert.deepEqual(next({}), ['open', 'Tasting anbieten', '2026-12-30'])
  assert.deepEqual(next({ current_lunch: 'canteen_unused', people_on_site: 50 }), ['open', 'Tasting anbieten', '2026-12-30'])
  assert.deepEqual(next({ current_lunch: 'own_canteen' }), ['later', 'später nachfassen', ''])
  assert.deepEqual(next({ people_on_site: 49 }), ['closed', 'zu klein, nur Auswertung', ''])
  assert.deepEqual(next({ contact_allowed: false }), ['closed', 'Nicht kontaktieren, nur Auswertung', ''])
  assert.match(next({ current_lunch: '' })[1], /^Tasting anbieten, vorher klären/)
  for (const [day, due] of [['2026-12-31', '2027-01-04'], ['2027-01-05', '2027-01-07'], ['2027-03-25', '2027-03-30'], ['2027-05-05', '2027-05-07'], ['2027-05-14', '2027-05-18'], ['2027-05-26', '2027-05-28']])
    assert.equal(world.nextWorkingDay(day), due)
})

test('bad or hostile requests are refused', () => {
  const g = google()
  const bad = [{ people: 0 }, { people: 5001 }, { people: 10.5 }, { people: '100' }, { days: 6 }, { participation: 5 }, { price: 7 }, { subsidy: 7.9 }, { subsidy: null }, { consent: 'yes' }, { name: '' }, { company: '=' },
    { email: 'x' }, { email: 'a@b.example, c@d.example' }, { email: '=a@b.example' }, { email: 'a@b.example\nBcc: c@d.example' }, { role: 'chef' }, { current_lunch: '=1' }, { postcode: '9040' }]
  for (const change of bad) assert.deepEqual(g.post({ ...FORM, ...change }), { ok: false, error: 'invalid' }, JSON.stringify(change))
  for (const text of ['null', '[]', '"x"']) assert.equal(g.post(text).ok, false)
  assert.deepEqual(g.post('no json'), { ok: false, error: 'failed' })
  assert.equal(g.post({ ...FORM, website: 'https://spam.example' }).ok, true)          // the honeypot looks like a success
  assert.deepEqual([g.rows.length, g.mails.length], [1, 0])                             // only the header row
})

test('text from the form is harmless in Sheet and email', () => {
  const g = google()
  g.post({ ...FORM, name: '=HYPERLINK("https://evil.example")\nKlicken Sie', company: '+Müller & Söhne e.V. <b>www.evil.example</b>', source: '=1+1' })
  const row = g.lead()
  assert.ok(!/[=<>"\n/:]|evil\.example/.test(row.name + row.company), row.name + row.company)
  assert.ok(row.company.startsWith('Müller & Söhne e. V.'))
  assert.equal(row.source, 'direct')
  assert.ok(!g.mails[0].body.includes('evil.example'))
  assert.deepEqual(['=1', '+1', '-1', '@a', 'a', -1].map(g.world.safe), ["'=1", "'+1", "'-1", "'@a", 'a', -1])
})

test('3 emails per address and 30 in total per day; the request is still saved', () => {
  const g = google()
  for (let i = 0; i < 4; i++) assert.equal(g.post({ ...FORM, email: i % 2 ? 'Erika@Beispiel.example' : FORM.email }).emailed, i < 3)
  assert.equal(g.lead().email_sent, 'no: daily limit')
  for (let i = 0; i < 30; i++) g.post({ ...FORM, email: `p${i}@beispiel.example` })
  assert.deepEqual([g.mails.length, g.rows.length], [30, 35])
  g.rows.slice(1).forEach(r => { r[0] = new Date(Date.now() - 86400000 * 2) })          // two days later
  assert.equal(g.post(FORM).emailed, true)
})

test('a failed email is noted and the request is not lost', () => {
  const g = google()
  g.state.broken = true
  assert.deepEqual(g.post(FORM), { ok: true, emailed: false })
  assert.equal(g.lead().email_sent, 'no: sending failed')
})

test('the page says that it is a demo and loads nothing from elsewhere', () => {
  for (const part of ['Case-Study-Demo von Ricardo Ramirez Gutierrez. Keine offizielle Seite von Bella&amp;Bona.', 'noindex', 'Bitte nur Testdaten eingeben.', 'Das ist Ihre Annahme.',
    'Vereinfachte Rechnung mit den Werten für 2027, ohne Kirchensteuer. Keine Steuerberatung. Bitte klären Sie die Details mit Ihrer Lohnbuchhaltung.']) assert.ok(page.includes(part), part)
  assert.ok(!/<(script|img|link|iframe)[^>]+(src|href)="(?!data:)/.test(page))
  assert.ok(!/type="checkbox"[^>]*checked/.test(page))                                  // no box is ticked in advance
})
